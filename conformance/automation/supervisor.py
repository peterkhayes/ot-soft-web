"""
Per-case supervision of a running OTSoft process.

Every case ends with exactly one `CaseStatus`. A background `ProcessMonitor`
watches the OTSoft process by PID and records the first *incident*
(unscripted dialog, runtime error, crash, unexpected exit). Driver waits
check `monitor.incident` on every poll and abort with `CaseAborted`, so a
problem in VB6 surfaces in about a second instead of after a timeout.

Progress goes to an `EventLog` (JSON lines; see README for the event types),
which the HTTP server streams to the Mac.

The data types and matching helpers at the top are pure; `ProcessMonitor`
and `capture_evidence` need Windows.
"""

import json
import logging
import os
import re
import threading
import time
from dataclasses import asdict, dataclass, field
from datetime import datetime
from enum import Enum

logger = logging.getLogger(__name__)

POLL_SECONDS = 0.25
# How long a scripted dialog may stay open after we click before it counts as stuck.
DIALOG_CLICK_GRACE_SECONDS = 3.0
# Exit codes at or above this are NTSTATUS failures (access violation, stack overflow...).
NTSTATUS_ERROR = 0xC0000000


class CaseStatus(str, Enum):
    """Final outcome of one case. Everything except OK is a failure."""

    OK = "ok"
    DIALOG = "dialog"  # an unscripted MsgBox appeared
    RUNTIME_ERROR = "runtime_error"  # a VB6 "Run-time error" box appeared
    CRASH = "crash"  # NTSTATUS exit code, or Windows Error Reporting UI
    EXITED = "exited"  # OTSoft exited on its own (e.g. a VB6 `End`)
    HANG = "hang"  # timed out while the UI thread was unresponsive
    TIMEOUT = "timeout"  # timed out while the UI was still responsive
    MISSING_OUTPUT = "missing_output"
    STALE_OUTPUT = "stale_output"  # output file older than the case start
    DRIVER_ERROR = "driver_error"  # bug or GUI mismatch in the automation itself


class CaseAborted(Exception):
    """Raised by driver waits when the monitor has recorded an incident."""

    def __init__(self, incident: "Incident"):
        self.incident = incident
        super().__init__(f"{incident.status.value}: {incident.detail}")


@dataclass(frozen=True)
class Incident:
    status: CaseStatus
    detail: str


@dataclass(frozen=True)
class DialogRule:
    """
    A scripted answer to a dialog, from a manifest case's `dialogs` list.

    `match` is a case-insensitive regex searched in "<title>\\n<text>";
    `button` is the caption to click (mnemonic `&` ignored); `record` keeps
    the dialog's text as part of the golden output.
    """

    match: str
    button: str
    record: bool = True

    @classmethod
    def from_manifest(cls, data: dict) -> "DialogRule":
        unknown = set(data) - {"match", "button", "record"}
        if unknown or "match" not in data or "button" not in data:
            raise ValueError(f"bad dialog rule {data!r}: needs match and button only (record optional)")
        re.compile(data["match"])
        return cls(match=data["match"], button=data["button"], record=bool(data.get("record", True)))


@dataclass
class DialogRecord:
    title: str
    text: str
    button: str | None  # None if we didn't click anything
    scripted: bool
    record: bool


def parse_dialog_rules(case: dict) -> list[DialogRule]:
    return [DialogRule.from_manifest(d) for d in case.get("dialogs") or []]


def find_rule(rules: list[DialogRule], title: str, text: str) -> DialogRule | None:
    haystack = f"{title}\n{text}"
    for rule in rules:
        if re.search(rule.match, haystack, flags=re.IGNORECASE | re.DOTALL):
            return rule
    return None


def normalize_caption(caption: str) -> str:
    return caption.replace("&", "").strip().lower()


def classify_dialog(title: str, text: str) -> CaseStatus:
    if re.search(r"run-time error", f"{title}\n{text}", flags=re.IGNORECASE):
        return CaseStatus.RUNTIME_ERROR
    return CaseStatus.DIALOG


def classify_exit(code: int) -> CaseStatus:
    return CaseStatus.CRASH if code >= NTSTATUS_ERROR else CaseStatus.EXITED


def timeout_status(hung_seconds: float) -> CaseStatus:
    """A timeout counts as a hang if the UI thread was unresponsive when it fired."""
    return CaseStatus.HANG if hung_seconds > 0 else CaseStatus.TIMEOUT


def format_dialog_records(records: list[DialogRecord]) -> str:
    """Render recorded dialogs as the `dialogs.txt` golden side file."""
    blocks = []
    for r in records:
        if not r.record:
            continue
        blocks.append(f"# {r.title}\n{r.text}\n> {r.button or '(not answered)'}\n")
    return "\n".join(blocks)


# ── Event log ─────────────────────────────────────────────────────────────


class EventLog:
    """Append-only JSON-lines event stream (thread-safe). Path None = log only."""

    def __init__(self, path: str | None):
        self._lock = threading.Lock()
        self._file = open(path, "a", encoding="utf-8") if path else None

    def emit(self, type: str, **fields):
        event = {"t": datetime.now().isoformat(timespec="milliseconds"), "type": type, **fields}
        line = json.dumps(event, default=str)
        logger.debug("event %s", line)
        if self._file:
            with self._lock:
                self._file.write(line + "\n")
                self._file.flush()

    def close(self):
        if self._file:
            self._file.close()
            self._file = None


# ── Process monitor ───────────────────────────────────────────────────────


@dataclass
class _HangTracker:
    since: float | None = None

    def update(self, hung: bool, now: float):
        self.since = (self.since or now) if hung else None

    def seconds(self, now: float) -> float:
        return 0.0 if self.since is None else now - self.since


@dataclass
class _OpenDialog:
    clicked_at: float | None = None


class ProcessMonitor:
    """
    Watches one OTSoft process. Records the first incident; answers scripted
    dialogs; tracks how long the main window has been hung.
    """

    def __init__(self, pid: int, *, case_id: str, rules: list[DialogRule], events: EventLog):
        self.pid = pid
        self.case_id = case_id
        self.rules = rules
        self.events = events
        self.main_hwnd: int | None = None
        self.dialogs: list[DialogRecord] = []
        self._incident: Incident | None = None
        self._expect_exit = False
        self._open: dict[int, _OpenDialog] = {}
        self._hang = _HangTracker()
        self._lock = threading.Lock()
        self._stop = threading.Event()
        self._thread = threading.Thread(target=self._run, name=f"monitor-{pid}", daemon=True)

    # Public API -----------------------------------------------------------

    def start(self):
        self._thread.start()

    def stop(self):
        self._stop.set()
        self._thread.join(timeout=5)

    def expect_exit(self):
        """Call before closing OTSoft deliberately, so the exit isn't an incident."""
        self._expect_exit = True

    @property
    def incident(self) -> Incident | None:
        with self._lock:
            return self._incident

    def hung_seconds(self) -> float:
        return self._hang.seconds(time.monotonic())

    def check(self):
        """Raise CaseAborted if an incident has been recorded."""
        incident = self.incident
        if incident:
            raise CaseAborted(incident)

    def wait_until(self, condition, *, timeout: float, label: str, interval: float = 0.5):
        """
        Poll condition() until true. Raises CaseAborted on an incident or on
        timeout (HANG if the UI is unresponsive at that point, else TIMEOUT).
        Exceptions from condition() count as "not yet".
        """
        deadline = time.monotonic() + timeout
        while True:
            self.check()
            try:
                if condition():
                    return
            except Exception as e:
                logger.debug("%s: condition raised %s", label, e)
            if time.monotonic() >= deadline:
                hung = self.hung_seconds()
                status = timeout_status(hung)
                detail = f"{label} not done after {timeout:.0f}s"
                if hung:
                    detail += f"; main window unresponsive for {hung:.0f}s"
                self._set_incident(Incident(status, detail))
                self.check()
            time.sleep(interval)

    # Monitoring loop ------------------------------------------------------

    def _set_incident(self, incident: Incident):
        with self._lock:
            if self._incident is None:
                self._incident = incident
                logger.error("[%s] %s: %s", self.case_id, incident.status.value, incident.detail)

    def _run(self):
        import win32_watch as w

        while not self._stop.is_set():
            try:
                self._poll(w)
            except Exception as e:  # never let the watcher die silently
                logger.warning("monitor poll failed: %s", e)
            self._stop.wait(POLL_SECONDS)

    def _poll(self, w):
        now = time.monotonic()
        code = w.exit_code(self.pid)
        if code is not None:
            if not self._expect_exit:
                self._set_incident(Incident(classify_exit(code), f"OTSoft exited with code {code:#x}"))
            self._stop.set()
            return

        for crash in w.crash_ui_windows():
            self._set_incident(Incident(CaseStatus.CRASH, f"crash dialog: {crash.title}: "
                                        + " | ".join(c.text for c in crash.children if c.text)))

        live = set()
        for win in w.top_level_windows(pid=self.pid):
            if win.cls != w.DIALOG_CLASS:
                continue
            live.add(win.hwnd)
            self._handle_dialog(w, win, now)
        for hwnd in list(self._open):
            if hwnd not in live:
                del self._open[hwnd]

        if self.main_hwnd:
            self._hang.update(w.is_hung(self.main_hwnd), now)

    def _handle_dialog(self, w, win, now: float):
        state = self._open.get(win.hwnd)
        if state is not None:
            if state.clicked_at is not None and now - state.clicked_at > DIALOG_CLICK_GRACE_SECONDS:
                self._set_incident(Incident(CaseStatus.DIALOG, f"dialog did not close after click: {win.title}"))
            return

        state = self._open[win.hwnd] = _OpenDialog()
        time.sleep(0.2)  # let the dialog finish creating its controls
        win.children = w.children(win.hwnd)
        title, text = win.title, win.body_text()
        rule = find_rule(self.rules, title, text)
        button = None
        if rule:
            button = next((b for b in win.buttons()
                           if normalize_caption(b.text) == normalize_caption(rule.button)), None)
        if button is None:
            # Leave it open: the evidence screenshot should show it.
            record = DialogRecord(title, text, None, scripted=False, record=True)
            reason = f"no button {rule.button!r}" if rule else "unscripted"
            self._set_incident(Incident(classify_dialog(title, text), f"{reason} dialog {title!r}: {text}"))
        else:
            record = DialogRecord(title, text, button.text, scripted=True, record=rule.record)
            w.click_dialog_button(win.hwnd, button)
            state.clicked_at = now
        self.dialogs.append(record)
        self.events.emit("dialog", case=self.case_id, title=title, text=text,
                         button=record.button, scripted=record.scripted)


# ── Evidence ──────────────────────────────────────────────────────────────


def capture_evidence(directory: str, *, pid: int | None, info: dict) -> str:
    """
    Save what's needed to diagnose a failed case without a person at the
    machine: screenshot, every window's text, recent crash events, `info`.
    Returns the directory.
    """
    import win32_watch as w

    os.makedirs(directory, exist_ok=True)
    w.screenshot(os.path.join(directory, "screenshot.png"))
    if pid is not None:
        try:
            w.dump_windows(os.path.join(directory, "windows.json"), pid)
        except Exception as e:
            logger.warning("window dump failed: %s", e)
    with open(os.path.join(directory, "app_events.txt"), "w", encoding="utf-8") as f:
        f.write(w.recent_application_errors())
    with open(os.path.join(directory, "info.json"), "w", encoding="utf-8") as f:
        json.dump(info, f, indent=2, default=lambda o: asdict(o) if hasattr(o, "__dataclass_fields__") else str(o))
    return directory


@dataclass
class CaseResult:
    case_id: str
    status: CaseStatus
    detail: str = ""
    duration: float = 0.0
    evidence: str | None = None
    dialogs: list[DialogRecord] = field(default_factory=list)
    collected: list[str] = field(default_factory=list)
