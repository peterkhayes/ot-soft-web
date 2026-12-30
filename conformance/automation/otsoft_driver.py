"""
pywinauto driver for VB6 OTSoft.

One driver session = one OTSoft process = one case. `start()` launches
OTSoft with the input file on the command line (VB6 reads `Command()`;
there is no file dialog) and attaches a `ProcessMonitor`. Every wait goes
through the monitor, so dialogs, crashes and hangs abort the case at once.

Options are mostly set beforehand through the settings file (see
settings_file.py); the GUI methods here verify them and set what the
settings file can't (Options-menu toggles, MaxEnt text boxes).
"""

import logging
import threading
import time
from collections.abc import Callable

from pywinauto import Application

import settings_file
import win32_watch
from supervisor import CaseAborted, CaseStatus, EventLog, Incident, ProcessMonitor, DialogRule

logger = logging.getLogger(__name__)

# How long OTSoft may take to show its main window.
LAUNCH_TIMEOUT = 20
# How long a single GUI step (click, menu select...) may take.
STEP_TIMEOUT = 15
# Default time allowed for an algorithm run; cases can override with "timeout".
ALGORITHM_TIMEOUT = 120
# Factorial typology can be slow.
ALGORITHM_TIMEOUT_LONG = 600
# A run is complete once these many consecutive polls see an idle UI and an
# unchanged, fresh output file.
STABLE_POLLS = 3
POLL_INTERVAL = 0.5

MAIN_FORM_CLASS_PREFIX = "ThunderRT6Form"
VB_BUTTON = "ThunderRT6CommandButton"
VB_TEXTBOX = "ThunderRT6TextBox"

# Menu paths used in multiple places
APRIORI_MENU_PATH = (
    "&A Priori Rankings",
    "Rank constraints constrained by a priori rankings",
)

# GLA framework param → (main-window option button, GLA form title regex).
GLA_FRAMEWORKS = {
    "stochastic_ot": ("Stochastic OT", r".*GLA-StochasticOT.*"),
    "maxent": ("Maximum Entropy", r".*GLA-MaxEnt.*"),
}
# History options (not persisted in the settings file): manifest param → menu path.
GLA_HISTORY_MENUS = {
    "history": ("&Options", "Print file with history of weights/ranking values"),
    "full_history": ("&Options", "Print same but more annotations"),
    "candidate_history": ("&Options", "Print history of candidate probabilities (MaxEnt only)"),
}
SCHEDULE_MENU = ("&Learning schedule", "&Use custom learning schedule from file")
NHG_HISTORY_MENUS = {
    "history": ("&Options", "Print file with history of ranking values"),
    "full_history": ("&Options", "Print file with history of all actions "),
}


class StepTimeoutError(TimeoutError):
    """A GUI step didn't return in time (usually blocked by a modal window)."""


def _run_with_timeout(fn, *, label: str, timeout: float = STEP_TIMEOUT):
    """
    Run a blocking pywinauto call in a thread with a timeout.

    pywinauto calls are synchronous and can block indefinitely on a window
    whose thread is busy or behind a modal dialog.
    """
    result, error = [None], [None]

    def wrapper():
        try:
            result[0] = fn()
        except Exception as e:
            error[0] = e

    thread = threading.Thread(target=wrapper, daemon=True)
    thread.start()
    thread.join(timeout=timeout)
    if thread.is_alive():
        raise StepTimeoutError(f"{label} did not complete within {timeout}s")
    if error[0] is not None:
        raise error[0]
    return result[0]


class OTSoftDriver:
    """Drives one OTSoft process via pywinauto."""

    def __init__(self, otsoft_path: str):
        self.otsoft_path = otsoft_path
        self.app: Application | None = None
        self.main_win = None
        self.monitor: ProcessMonitor | None = None

    # ── Lifecycle ─────────────────────────────────────────────────────

    @property
    def pid(self) -> int | None:
        return self.app.process if self.app else None

    def start(self, input_path: str, *, case_id: str, rules: list[DialogRule], events: EventLog):
        """Launch OTSoft on an input file and wait for its main window."""
        cmd = f'"{self.otsoft_path}" "{input_path}"'
        logger.info("Launching: %s", cmd)
        self.app = Application(backend="win32").start(cmd, wait_for_idle=False)
        self.monitor = ProcessMonitor(self.app.process, case_id=case_id, rules=rules, events=events)
        self.monitor.start()

        found: list[int] = []

        def main_window_ready() -> bool:
            forms = [w for w in win32_watch.top_level_windows(pid=self.pid)
                     if w.cls.startswith(MAIN_FORM_CLASS_PREFIX) and w.title.startswith("OTSoft")]
            if not forms:
                return False
            main = max(forms, key=lambda w: (w.rect[2] - w.rect[0]) * (w.rect[3] - w.rect[1]))
            if not win32_watch.is_responsive(main.hwnd):
                return False
            found.append(main.hwnd)
            return True

        self.monitor.wait_until(main_window_ready, timeout=LAUNCH_TIMEOUT, label="main window")
        hwnd = found[-1]
        self.monitor.main_hwnd = hwnd
        self.main_win = self.app.window(handle=hwnd)
        logger.info("Main window ready: %s", self.main_win.window_text())

        # Confirm the file loaded: the Rank button's caption names the file.
        caption = self._step(lambda: self._rank_button().window_text(), label="read Rank caption")
        logger.info("Rank button caption: %s", caption)

    def close(self):
        """End the OTSoft process (always forcefully: state must not carry over)."""
        if self.monitor:
            self.monitor.expect_exit()
        if self.pid is not None:
            try:
                win32_watch.kill_tree(self.pid)
            except Exception as e:
                logger.warning("kill failed: %s", e)
        if self.monitor:
            self.monitor.stop()
        self.app = self.main_win = self.monitor = None

    # ── Step helpers ──────────────────────────────────────────────────

    def _step(self, fn, *, label: str, timeout: float = STEP_TIMEOUT):
        """Run one GUI step; convert a stuck step into a classified CaseAborted."""
        self.monitor.check()
        try:
            return _run_with_timeout(fn, label=label, timeout=timeout)
        except StepTimeoutError as e:
            time.sleep(1)  # give the monitor a poll to explain why
            self.monitor.check()
            hung = self.monitor.hung_seconds()
            status = CaseStatus.HANG if hung else CaseStatus.DRIVER_ERROR
            raise CaseAborted(Incident(status, str(e))) from e

    def _fail(self, detail: str):
        raise CaseAborted(Incident(CaseStatus.DRIVER_ERROR, detail))

    def _rank_button(self):
        return self.main_win.child_window(class_name=VB_BUTTON, title_re=r"(?i)(rank|compute)\b.*")

    def wait_for_completion(
        self,
        *,
        window,
        button,
        output_ready: Callable[[], bool],
        timeout: float,
        label: str,
    ):
        """
        Wait until a run is finished: the window's UI thread answers messages,
        the button is enabled, and output_ready() holds, for STABLE_POLLS polls
        in a row. output_ready should require a fresh, size-stable output file.
        """
        hwnd = window.handle
        streak = [0]

        def done() -> bool:
            idle = (win32_watch.is_responsive(hwnd)
                    and button.is_enabled() and window.is_enabled() and output_ready())
            streak[0] = streak[0] + 1 if idle else 0
            return streak[0] >= STABLE_POLLS

        start = time.monotonic()
        self.monitor.wait_until(done, timeout=timeout, label=label, interval=POLL_INTERVAL)
        logger.info("%s completed in %.1fs", label, time.monotonic() - start)

    # ── Framework selection ───────────────────────────────────────────

    def select_option(self, title: str):
        self._step(lambda: self.main_win.child_window(title=title).click(), label=f"select {title}")
        logger.info("Selected: %s", title)

    def select_classical_ot(self):
        self.select_option("Classical OT")

    def select_maximum_entropy(self):
        self.select_option("Maximum Entropy")

    # ── Menus and checkboxes ──────────────────────────────────────────

    def _click_menu(self, window, *path):
        self._step(lambda: window.menu_select("->".join(path)), label=f"menu {path[-1]}")

    def set_menu_checked(self, desired: bool, *path, window=None):
        """Set a checkable menu item, toggling only if needed, and verify it."""
        window = window or self.main_win
        menu_path = "->".join(path)

        def checked() -> bool:
            return window.menu().get_menu_path(menu_path)[-1].is_checked()

        if self._step(checked, label=f"read menu {path[-1]}") != desired:
            self._click_menu(window, *path)
            if self._step(checked, label=f"verify menu {path[-1]}") != desired:
                self._fail(f"menu {menu_path!r} did not become {desired}")
            logger.info("%s: %s", "Checked" if desired else "Unchecked", path[-1])

    def set_checkbox(self, title: str, desired: bool):
        """Set a checkbox, toggling only if needed, and verify it."""
        cb = self.main_win.child_window(title=title)

        def state() -> bool:
            return cb.get_check_state() == 1

        if self._step(state, label=f"read checkbox {title}") != desired:
            self._step(cb.click, label=f"checkbox {title}")
            if self._step(state, label=f"verify checkbox {title}") != desired:
                self._fail(f"checkbox {title!r} did not become {desired}")
            logger.info("Set '%s' to %s", title, desired)

    def set_algorithm_variant(self, algorithm: str, params: dict):
        """Options-menu toggles for the Classical OT variant (not in the settings file)."""
        self.set_menu_checked(algorithm == "bcd", "&Options", "Use Biased Constraint Demotion")
        self.set_menu_checked(algorithm == "lfcd", "&Options", "Use the Low Faithfulness version of RCD")
        if algorithm == "bcd" and params.get("specific", False):
            # mnuSpecificBCD has Visible=0 in VB6 2.7, so it can't be clicked.
            self._fail("BCD 'specific' is not reachable in VB6 2.7 (mnuSpecificBCD is hidden)")

    def configure_ranking_options(self, params: dict):
        """Verify the FRed / MIB / details / mini-tableaux checkboxes (set via the settings file)."""
        include_fred = params.get("include_fred", True)
        self.set_checkbox("Include ranking arguments", include_fred)
        if not include_fred:
            return  # the FRed sub-options are hidden (and unused) when FRed is off
        self.set_checkbox("Use Most Informative Basis", params.get("use_mib", False))
        self.set_checkbox("Show details of argumentation", params.get("show_details", False))
        self.set_checkbox("Include illustrative minitableaux", params.get("include_mini_tableaux", True))

    def set_apriori(self, enabled: bool):
        """The a priori menu toggle (the file must already be in place)."""
        self.set_menu_checked(enabled, *APRIORI_MENU_PATH)

    def configure_factorial_typology(self, params: dict):
        self.set_menu_checked(
            params.get("include_full_listing", False),
            "&Factorial Typology", "Include &rankings in results",
        )

    # ── Running algorithms ────────────────────────────────────────────

    def run_rank(self, *, output_ready: Callable[[], bool], timeout: float = ALGORITHM_TIMEOUT):
        btn = self._rank_button()
        logger.info("Clicking %r", self._step(btn.window_text, label="read Rank caption"))
        self._step(btn.click, label="click Rank")
        self.wait_for_completion(window=self.main_win, button=btn, output_ready=output_ready,
                                 timeout=timeout, label="ranking")

    def run_factorial_typology(self, *, output_ready: Callable[[], bool],
                               timeout: float = ALGORITHM_TIMEOUT_LONG):
        btn = self.main_win.child_window(class_name=VB_BUTTON, title_re=".*[Ff]actorial.*")
        self._step(btn.click, label="click Factorial Typology")
        self.wait_for_completion(window=self.main_win, button=btn, output_ready=output_ready,
                                 timeout=timeout, label="factorial typology")

    def open_learner_form(self, framework_option: str, title_re: str):
        """Select a learner framework and click Rank; return its (non-modal) form."""
        self.select_option(framework_option)
        btn = self._rank_button()
        self._step(btn.click, label=f"click Rank ({framework_option})")
        form = self.app.window(title_re=title_re)
        self._step(lambda: form.wait("visible enabled", timeout=STEP_TIMEOUT),
                   label=f"wait for {framework_option} form", timeout=STEP_TIMEOUT + 5)
        return form

    def run_form_until_unloaded(self, form, start_run: Callable[[], None], *, output_ready: Callable[[], bool],
                                timeout: float, label: str):
        """
        Start a learner form's run (`start_run` clicks) and wait for the run to finish.

        GLA, NHG and batch MaxEnt forms `Unload Me` on success, so "done" is:
        the form is gone, the main window answers messages, and output is ready.
        On failure or cancel the form stays, and this times out. The handle is
        taken before clicking because pywinauto can't resolve a vanished form.
        """
        hwnd = self._step(lambda: form.wrapper_object().handle, label=f"{label} form handle")
        self._step(start_run, label=f"click Run ({label})")
        streak = [0]

        def done() -> bool:
            idle = (not win32_watch.window_exists(hwnd)
                    and win32_watch.is_responsive(self.monitor.main_hwnd) and output_ready())
            streak[0] = streak[0] + 1 if idle else 0
            return streak[0] >= STABLE_POLLS

        start = time.monotonic()
        self.monitor.wait_until(done, timeout=timeout, label=label, interval=POLL_INTERVAL)
        logger.info("%s completed in %.1fs", label, time.monotonic() - start)

    def run_maxent(self, params: dict, *, output_ready: Callable[[], bool],
                   timeout: float = ALGORITHM_TIMEOUT):
        """
        Batch MaxEnt: Maximum Entropy framework → Rank opens the GLA form →
        MaxEnt menu → batch MaxEnt form → set text boxes → Run maxent.
        """
        if params.get("use_prior", False):
            self._fail("MaxEnt Gaussian prior has no UI in VB6 2.7")
        gla_win = self.open_learner_form("Maximum Entropy", r".*GLA-MaxEnt.*")

        self._click_menu(gla_win, "&MaxEnt", "Run the batch version of MaxEnt")
        # " - MaxEnt - " distinguishes it from the GLA window ("... - GLA-MaxEnt - ...").
        maxent_win = self.app.window(title_re=r".* - MaxEnt - .*")
        self._step(lambda: maxent_win.wait("visible enabled", timeout=STEP_TIMEOUT),
                   label="wait for MaxEnt form", timeout=STEP_TIMEOUT + 5)

        if "iterations" not in params:
            self._fail("maxent cases must set params.iterations (VB6's default comes from settings)")
        # Each box is identified by its text at load (MyMaxEnt.frm defaults; the
        # iterations box shows the settings file's "Times to go through forms",
        # which settings_file sets to a sentinel for MaxEnt cases).
        initial = {
            "weight_min": "0",
            "weight_max": "50",
            "iterations": settings_file.MAXENT_ITERATIONS_SENTINEL,
            "decimal_places": "3",
        }
        boxes = self.find_textboxes(maxent_win, initial)
        for param, box in boxes.items():
            if param in params:
                self.set_textbox(box, params[param], label=param)

        run_btn = maxent_win.child_window(class_name=VB_BUTTON, title_re=r"(?i)&?run maxent")
        self.run_form_until_unloaded(maxent_win, run_btn.click, output_ready=output_ready,
                                     timeout=timeout, label="MaxEnt")

    def run_learner(self, algorithm: str, params: dict, *, custom_schedule: bool,
                    output_ready: Callable[[], bool], timeout: float = ALGORITHM_TIMEOUT_LONG):
        """
        GLA (Stochastic OT or online MaxEnt) or NHG. Numeric options come from
        the settings file; history menus aren't persisted, so they're set here.
        """
        if algorithm == "gla":
            framework = params.get("framework", "stochastic_ot")
            option, title_re = GLA_FRAMEWORKS[framework]
            history_menus = GLA_HISTORY_MENUS
        elif algorithm == "nhg":
            option, title_re = "Noisy Harmonic Grammar", r".*Noisy Harmonic Grammar.*"
            history_menus = NHG_HISTORY_MENUS
        else:
            raise ValueError(f"not a learner: {algorithm}")

        form = self.open_learner_form(option, title_re)
        for param, menu in history_menus.items():
            self.set_menu_checked(bool(params.get(param, False)), *menu, window=form)

        self.set_menu_checked(custom_schedule, *SCHEDULE_MENU, window=form)

        runs = params.get("multiple_runs")
        if runs:
            def start_run():
                form.menu_select(f"&Options->Multiple runs->{runs} runs")
        else:
            start_run = form.child_window(class_name=VB_BUTTON, title_re=r"(?i)&run.*").click
        self.run_form_until_unloaded(form, start_run, output_ready=output_ready,
                                     timeout=timeout, label=algorithm)

    def find_textboxes(self, window, initial_texts: dict[str, str]) -> dict:
        """
        Map labels to VB6 text boxes by their current text. VB6 control names
        aren't visible to pywinauto and layout varies, so the caller arranges
        for each box to start with a distinct text. Fails unless each text
        matches exactly one visible box.
        """
        def texts():
            return [(tb, tb.window_text().strip())
                    for tb in window.children(class_name=VB_TEXTBOX) if tb.is_visible()]

        found = self._step(texts, label="list text boxes")
        result = {}
        for label, text in initial_texts.items():
            matches = [tb for tb, t in found if t == text]
            if len(matches) != 1:
                self._fail(f"text box {label}: {len(matches)} boxes show {text!r} "
                           f"(all: {[t for _, t in found]})")
            result[label] = matches[0]
        return result

    def set_textbox(self, tb, value, *, label: str):
        """Set a text box and verify it took the value."""
        text = "" if value is None else str(value)
        old = self._step(tb.window_text, label=f"read {label}")
        self._step(lambda: tb.set_text(text), label=f"set {label}")
        if self._step(tb.window_text, label=f"verify {label}").strip() != text:
            self._fail(f"text box {label} did not take value {text!r}")
        logger.info("Set %s: %r -> %r", label, old, text)
