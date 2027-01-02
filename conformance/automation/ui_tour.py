#!/usr/bin/env python3
"""
Screenshot tour of VB6 OTSoft's UI, for comparing the web port's layout with the original.

Walks one OTSoft process through the main flows on TinyIllustrativeFile.txt: every form's
menus, the classical ranking, factorial typology, the GLA (Stochastic OT and MaxEnt), batch
MaxEnt and NHG windows (during and after a run), and the small dialogs. Each MsgBox is
screenshotted before it is answered.

Writes to --out: `NN-<name>.png` (cropped to OTSoft's windows; a MsgBox is named from its text),
`tour.json` (step, name, file, caption per shot), `menus-<form>.txt` (each form's menu tree: checked,
disabled) and `tour.md` (the steps, captions, MsgBox texts). The web tour (`make web-tour`) takes
the same steps and shot names; `make ui-compare` pairs the two.

Unlike run_tests.py this is not a test: a failing step is logged and the tour goes on.
Clicks and menu commands are posted, so a MsgBox opened by a handler never blocks the script.

Usage:
    python ui_tour.py --otsoft-path "C:\\OTSoft\\OTSoft2.7.exe" --out runs\\tour
"""

import argparse
import json
import logging
import os
import re
import sys
import time
from collections.abc import Callable

from pywinauto import Application
from pywinauto.keyboard import send_keys

import file_collector as fc
import settings_file
import win32_watch as w
from run_tests import ensure_aux_locations, find_repo_root

logger = logging.getLogger("ui_tour")

INPUT_FILE = os.path.join("examples", "TinyIllustrativeFile.txt")
FORM_CLASS_PREFIX = "ThunderRT6Form"
MENU_POPUP_CLASS = "#32768"
# Buttons tried, in order, when answering a MsgBox (Cancel last: some VB6 Cancels exit OTSoft).
ANSWER_ORDER = ("OK", "No", "Yes", "Cancel")
# Time to let a learner run before the mid-run screenshot.
MID_RUN_DELAY = 1.5
LEARNER_TIMEOUT = 600
# The learner boxes as in OTSoft's shipped settings file (the conformance baseline has 0s).
TOUR_SETTINGS = {
    "Times to go through forms": "1000000",
    "Initial plasticity": ".01",
    "Final plasticity": ".0001",
    "Number of times to test grammar": "100000",
}
PAD = 8
# Words of a MsgBox's text in its shot name (web-tour.test.tsx MSGBOX_NAME_WORDS).
MSGBOX_NAME_WORDS = 6
# Characters of a MsgBox's text in its caption.
MSGBOX_CAPTION_LENGTH = 100


def plain(caption: str) -> str:
    """A caption without access-key `&`s, lowercased, for matching."""
    return caption.replace("&", "").strip().lower()


class Tour:
    def __init__(self, otsoft_path: str, out_dir: str, repo_root: str):
        self.otsoft_path = otsoft_path
        self.out_dir = out_dir
        self.input_path = os.path.abspath(os.path.join(repo_root, INPUT_FILE))
        self.app: Application | None = None
        self.log: list[str] = ["# VB6 OTSoft UI tour", ""]
        # tour.json: {step, name, file, caption} per shot, in order (paired with the web tour by name).
        self.shots: list[dict[str, str]] = []
        self.step_title = ""

    # ── Windows ───────────────────────────────────────────────────────

    @property
    def pid(self) -> int:
        return self.app.process

    def windows(self) -> list[w.WindowInfo]:
        return w.top_level_windows(pid=self.pid, with_children=True)

    def form(self, title_re: str) -> w.WindowInfo | None:
        forms = [x for x in self.windows()
                 if x.cls.startswith(FORM_CLASS_PREFIX) and re.search(title_re, x.title)]
        return max(forms, key=lambda x: area(x.rect), default=None)

    def wait_form(self, title_re: str, timeout: float = 15) -> w.WindowInfo | None:
        return self.wait(lambda: self.form(title_re), timeout=timeout, label=f"form {title_re}")

    def dialogs(self) -> list[w.WindowInfo]:
        return [x for x in self.windows() if x.cls == w.DIALOG_CLASS]

    def wait(self, find: Callable, *, timeout: float, label: str, answer_dialogs: bool = True):
        """Poll `find` until it returns something truthy, answering MsgBoxes meanwhile."""
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            found = find()
            if found:
                return found
            if answer_dialogs:
                self.answer_dialogs()
            time.sleep(0.3)
        logger.warning("Timed out waiting for %s", label)
        self.note(f"(timed out waiting for {label})")
        return None

    def child(self, form: w.WindowInfo, caption_re: str) -> w.ChildInfo | None:
        for c in w.children(form.hwnd):
            if re.fullmatch(caption_re, plain(c.text)):
                return c
        return None

    def click(self, form_re: str, caption_re: str) -> bool:
        form = self.form(form_re)
        target = form and self.child(form, caption_re)
        if not target:
            self.note(f"(no control {caption_re!r} in {form_re!r})")
            return False
        w.post_click(target.hwnd)
        time.sleep(0.5)
        return True

    # ── Menus ─────────────────────────────────────────────────────────

    def menu(self, form: w.WindowInfo):
        return self.app.window(handle=form.hwnd).menu()

    def menu_item(self, form: w.WindowInfo, *path: str):
        items = self.menu(form).items()
        item = None
        for caption in path:
            item = next((i for i in items if plain(i.text()) == plain(caption)), None)
            if item is None:
                return None
            sub = item.sub_menu()
            items = sub.items() if sub else []
        return item

    def choose(self, form_re: str, *path: str) -> bool:
        """Post a menu item's command (as if chosen) without waiting for its handler."""
        form = self.form(form_re)
        item = form and self.menu_item(form, *path)
        if not item:
            self.note(f"(no menu item {' > '.join(path)} in {form_re!r})")
            return False
        w.post_menu_command(form.hwnd, item.item_id())
        time.sleep(0.7)
        return True

    def dump_menus(self, form_re: str, name: str):
        """Write the form's menu tree (VB6 removes hidden items from the native menu)."""
        form = self.form(form_re)
        if not form:
            return
        lines: list[str] = []

        def walk(items, depth):
            for i in items:
                text = i.text()
                if not text:
                    lines.append("  " * depth + "----")
                    continue
                flags = [f for f, on in (("checked", i.is_checked()), ("disabled", not i.is_enabled())) if on]
                lines.append("  " * depth + text + (f"  [{', '.join(flags)}]" if flags else ""))
                sub = i.sub_menu()
                if sub:
                    walk(sub.items(), depth + 1)

        try:
            walk(self.menu(form).items(), 0)
        except Exception as e:
            lines.append(f"(error reading menus: {e})")
        with open(os.path.join(self.out_dir, f"menus-{name}.txt"), "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        self.note(f"Menus of {form.title!r}: `menus-{name}.txt`")

    def shoot_menus(self, form_re: str, name: str):
        """Open each top-level menu of a form with the mouse and screenshot it."""
        form = self.form(form_re)
        if not form:
            return
        try:
            win = self.app.window(handle=form.hwnd)
            win.set_focus()
            for item in self.menu(form).items():
                if not item.sub_menu():
                    continue
                item.click_input()
                time.sleep(0.5)
                self.shot(f"{name}-menu-{slug(item.text())}", f"{form.title}: {plain(item.text())} menu")
                send_keys("{ESC}{ESC}")
                time.sleep(0.3)
        except Exception as e:
            self.note(f"(menu screenshots failed: {e})")
            send_keys("{ESC}{ESC}")

    # ── Screenshots and log ───────────────────────────────────────────

    def note(self, text: str):
        logger.info(text)
        self.log.append(f"- {text}")

    def shot(self, name: str, caption: str):
        """Screenshot OTSoft's visible windows (and open menus), cropped to them."""
        name = unique_name(name, [s["name"] for s in self.shots])
        file = f"{len(self.shots) + 1:02d}-{name}.png"
        self.shots.append({"step": self.step_title, "name": name, "file": file, "caption": caption})
        rects = [x.rect for x in self.windows()]
        rects += [x.rect for x in w.top_level_windows() if x.cls == MENU_POPUP_CLASS]
        bbox = None
        if rects:
            left = max(min(r[0] for r in rects) - PAD, 0)
            top = max(min(r[1] for r in rects) - PAD, 0)
            bbox = (left, top, max(r[2] for r in rects) + PAD, max(r[3] for r in rects) + PAD)
        w.grab(os.path.join(self.out_dir, file), bbox)
        self.log.append(f"- **{caption}**: `{file}`")
        logger.info("Shot %s: %s", file, caption)

    def answer_dialogs(self, prefer: tuple[str, ...] = ANSWER_ORDER) -> int:
        """Screenshot and answer every open MsgBox. Returns how many were answered."""
        answered = 0
        for dialog in self.dialogs():
            buttons = {plain(b.text): b for b in dialog.buttons()}
            text = " ".join(dialog.body_text().split())
            self.shot(msgbox_shot_name(text), f"MsgBox: {text[:MSGBOX_CAPTION_LENGTH]}")
            self.log.append("")
            self.log.append("  ```")
            self.log.extend(f"  {line}" for line in dialog.body_text().splitlines())
            self.log.append(f"  [{' | '.join(b.text for b in dialog.buttons())}]")
            self.log.append("  ```")
            choice = next((buttons[b.lower()] for b in prefer if b.lower() in buttons), None)
            if choice is None:
                self.note("(MsgBox with no known button)")
                continue
            self.log.append(f"  Answered {choice.text!r}.")
            w.click_dialog_button(dialog.hwnd, choice)
            answered += 1
            time.sleep(0.7)
        return answered

    def section(self, title: str):
        self.step_title = title
        self.log += ["", f"## {title}", ""]
        logger.info("== %s", title)

    def step(self, title: str, fn: Callable[[], None], *, fresh: bool = False):
        """
        Run one part of the tour; a failure is logged and the tour goes on. `fresh`: in a new
        OTSoft process with fresh settings and no output files (VB6 keeps state across runs).
        """
        self.section(title)
        try:
            if fresh or not self.alive():
                self.start()
            fn()
        except Exception as e:
            logger.exception("Step %s failed", title)
            self.note(f"(step failed: {e!r})")
        self.answer_dialogs()
        self.close_extra_forms()

    def close_extra_forms(self):
        """Close every form but the main one (they stay open after a failed step)."""
        main = self.form(r"^OTSoft")
        for x in self.windows():
            if x.cls.startswith(FORM_CLASS_PREFIX) and main and x.hwnd != main.hwnd:
                try:
                    self.app.window(handle=x.hwnd).close()
                except Exception:
                    pass
        self.answer_dialogs()

    # ── The tour ──────────────────────────────────────────────────────

    def alive(self) -> bool:
        return bool(self.app and w.exit_code(self.pid) is None)

    def start(self):
        if self.app:
            w.kill_tree(self.pid)
            time.sleep(1)
        fc.reset_output_dir(self.input_path)
        overrides = settings_file.settings_for_case({"algorithm": "rcd"}, self.input_path)
        text = settings_file.render_settings(settings_file.load_baseline(), overrides | TOUR_SETTINGS)
        otsoft_dir = os.path.dirname(self.otsoft_path)
        settings_file.install_settings(text, otsoft_dir)
        ensure_aux_locations(otsoft_dir)
        self.app = Application(backend="win32").start(
            f'"{self.otsoft_path}" "{self.input_path}"', wait_for_idle=False)
        self.wait_form(r"^OTSoft", timeout=30)
        time.sleep(1)

    def main_window(self):
        self.shot("main-startup", "Main window at startup")
        self.dump_menus(r"^OTSoft", "main")
        self.shoot_menus(r"^OTSoft", "main")

    def what_is_it(self):
        form = self.form(r"^OTSoft")
        buttons = [c for c in w.children(form.hwnd) if plain(c.text) == "what is it?"]
        for b in buttons:
            w.post_click(b.hwnd)
            self.wait(self.dialogs, timeout=5, label="What is it? MsgBox", answer_dialogs=False)
            self.answer_dialogs()

    def classical(self):
        self.click(r"^OTSoft", r"classical ot")
        self.shot("main-classical-selected", "Classical OT selected")
        self.click(r"^OTSoft", r"(rank|compute).*")
        time.sleep(2)
        self.answer_dialogs()
        self.shot("main-after-rank", "Main window after ranking")
        self.click(r"^OTSoft", r"view results")
        time.sleep(1.5)
        self.answer_dialogs()
        self.shot("main-viewer", "View Results (internal viewer)")
        self.dump_menus(r"^OTSoft", "main-viewer")
        self.shoot_menus(r"^OTSoft", "main-viewer")
        self.choose(r"^OTSoft", "Return to main menu")
        time.sleep(0.5)
        self.shot("main-returned", "After Return to main menu")

    def show_how_ranked(self):
        self.choose(r"^OTSoft", "&View", "Show &how ranking was done")
        time.sleep(1.5)
        self.answer_dialogs()
        self.shot("main-how-ranked", "View > Show how ranking was done")
        self.choose(r"^OTSoft", "Return to main menu")

    def hasse(self):
        self.choose(r"^OTSoft", "&Hasse", "View Hasse diagram")
        time.sleep(2)
        self.answer_dialogs()
        self.shot("hasse", "Hasse > View Hasse diagram")

    def factorial_typology(self):
        self.click(r"^OTSoft", r"factorial typology.*")
        time.sleep(0.3)
        self.shot("ft-running", "Factorial typology, just after clicking")
        self.wait(lambda: self.is_idle(r"^OTSoft"), timeout=120, label="factorial typology")
        time.sleep(1)
        self.answer_dialogs()
        self.shot("ft-after", "Main window after factorial typology")
        self.click(r"^OTSoft", r"view results")
        time.sleep(1.5)
        self.shot("ft-viewer", "Factorial typology results in the viewer")
        self.choose(r"^OTSoft", "Return to main menu")

    def is_idle(self, form_re: str) -> bool:
        form = self.form(form_re)
        return bool(form and w.is_responsive(form.hwnd) and form.enabled)

    def apriori(self):
        self.choose(r"^OTSoft", "&A Priori Rankings", "Make or edit a file containing a priori rankings")
        self.wait(self.dialogs, timeout=10, label="a priori MsgBox", answer_dialogs=False)
        self.answer_dialogs(prefer=("No", "OK"))
        self.shot("main-apriori-on", "After making the a priori file (answered No to editing)")

    def small_dialogs(self):
        for path, form_re, name, close_re in (
            (("&Print", "Draft print (Microsoft Word not needed)"), r"Print|Draft", "print", r"exit.*"),
            (("Hel&p", "&About OTSoft"), r"About|OTSoft \d", "about", r"close"),
        ):
            before = {x.hwnd for x in self.windows()}
            self.choose(r"^OTSoft", *path)
            new = self.wait(lambda: [x for x in self.windows() if x.hwnd not in before
                                     and x.cls.startswith(FORM_CLASS_PREFIX)],
                            timeout=8, label=name)
            self.shot(name, " > ".join(plain(p) for p in path))
            if new:
                target = self.child(new[0], close_re)
                if target:
                    w.post_click(target.hwnd)
                    time.sleep(0.7)

    def learner(self, *, option: str, title_re: str, name: str, extra: Callable | None = None):
        self.click(r"^OTSoft", re.escape(option.lower()))
        self.shot(f"main-{name}-selected", f"{option} selected")
        self.click(r"^OTSoft", r"(rank|compute).*")
        form = self.wait_form(title_re)
        if not form:
            return
        time.sleep(0.5)
        self.shot(f"{name}-window", f"{form.title}")
        self.dump_menus(title_re, name)
        self.shoot_menus(title_re, name)
        if extra:
            extra()
        self.run_learner(title_re, name, run_re=r"run.*")

    def run_learner(self, title_re: str, name: str, *, run_re: str):
        form = self.form(title_re)
        if not form:
            return
        hwnd = form.hwnd
        self.click(title_re, run_re)
        time.sleep(MID_RUN_DELAY)
        self.answer_dialogs()
        self.shot(f"{name}-running", f"{form.title} while running")
        self.wait(lambda: not w.window_exists(hwnd) and self.is_idle(r"^OTSoft"),
                  timeout=LEARNER_TIMEOUT, label=f"{name} run")
        time.sleep(1)
        self.answer_dialogs()
        self.shot(f"main-after-{name}", f"Main window after {name}")
        self.click(r"^OTSoft", r"view results")
        time.sleep(1.5)
        self.shot(f"{name}-viewer", f"{name} results in the viewer")
        self.choose(r"^OTSoft", "Return to main menu")

    def gla_initial_rankings_dialog(self):
        title_re = r"GLA-StochasticOT"
        form = self.form(title_re)
        item = next((i for i in self.menu(form).items()
                     if "initial" in plain(i.text())), None) if form else None
        sub = item and item.sub_menu()
        target = sub and next((i for i in sub.items() if "separate" in plain(i.text())), None)
        if not target:
            self.note("(no 'Specify separate...' item)")
            return
        w.post_menu_command(form.hwnd, target.item_id())
        dialog = self.wait_form(r"Customize Initial", timeout=8)
        self.shot("initial-rankings", "Customize Initial Rankings dialog")
        if dialog:
            cancel = self.child(dialog, r"cancel")
            if cancel:
                w.post_click(cancel.hwnd)
                time.sleep(0.5)

    def batch_maxent(self):
        self.click(r"^OTSoft", r"maximum entropy")
        self.click(r"^OTSoft", r"(rank|compute).*")
        gla = self.wait_form(r"GLA-MaxEnt")
        if not gla:
            return
        self.choose(r"GLA-MaxEnt", "&MaxEnt", "Run the batch version of MaxEnt")
        form = self.wait_form(r" - MaxEnt - ")
        if not form:
            return
        self.shot("batch-maxent-window", form.title)
        self.dump_menus(r" - MaxEnt - ", "batch-maxent")
        self.shoot_menus(r" - MaxEnt - ", "batch-maxent")
        self.run_learner(r" - MaxEnt - ", "batch-maxent", run_re=r"run maxent")

    def run(self):
        self.step("Main window", self.main_window)
        self.step("What is it? buttons", self.what_is_it)
        self.step("Classical OT", self.classical)
        self.step("Show how ranking was done", self.show_how_ranked)
        self.step("Hasse diagram", self.hasse)
        self.step("Factorial typology", self.factorial_typology)
        self.step("A priori rankings", self.apriori)
        self.step("Print and About", self.small_dialogs)
        self.step("Stochastic OT (GLA)", lambda: self.learner(
            option="Stochastic OT", title_re=r"GLA-StochasticOT", name="gla-sot",
            extra=self.gla_initial_rankings_dialog), fresh=True)
        self.step("Online MaxEnt (GLA)", lambda: self.learner(
            option="Maximum Entropy", title_re=r"GLA-MaxEnt", name="gla-maxent"), fresh=True)
        self.step("Batch MaxEnt", self.batch_maxent, fresh=True)
        self.step("Noisy Harmonic Grammar", lambda: self.learner(
            option="Noisy Harmonic Grammar", title_re=r"Noisy Harmonic Grammar", name="nhg"), fresh=True)

    def close(self):
        if self.app:
            w.kill_tree(self.pid)
        with open(os.path.join(self.out_dir, "tour.md"), "w", encoding="utf-8") as f:
            f.write("\n".join(self.log) + "\n")
        with open(os.path.join(self.out_dir, "tour.json"), "w", encoding="utf-8") as f:
            json.dump(self.shots, f, indent=2)


def area(rect) -> int:
    return (rect[2] - rect[0]) * (rect[3] - rect[1])


def slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", plain(text)).strip("-")


def msgbox_shot_name(text: str) -> str:
    """A MsgBox's shot name, from its first words (the same in VB6 and the web: texts are verbatim)."""
    return "msgbox-" + "-".join(slug(text).split("-")[:MSGBOX_NAME_WORDS])


def unique_name(name: str, taken: list[str]) -> str:
    """`name`, or `name~N` for its Nth use (web-tour.test.tsx `shot`)."""
    count = sum(1 for t in taken if t == name or t.startswith(f"{name}~"))
    return f"{name}~{count + 1}" if count else name


def main() -> int:
    parser = argparse.ArgumentParser(description="Screenshot tour of VB6 OTSoft's UI.")
    parser.add_argument("--otsoft-path", required=True)
    parser.add_argument("--out", required=True, help="Output directory for screenshots")
    args = parser.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    os.makedirs(args.out, exist_ok=True)
    tour = Tour(args.otsoft_path, args.out, find_repo_root())
    w.suppress_crash_ui()
    try:
        tour.run()
    finally:
        tour.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
