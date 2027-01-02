"""
Low-level Win32 observation of a running process, via ctypes.

Everything here works by process ID and never blocks on a hung target:
window text is read with SendMessageTimeout, and button clicks are posted
rather than sent. This is what lets the supervisor see dialogs, crashes and
hangs that pywinauto calls would block on.

Windows-only; importing on another OS is allowed (for tests of other
modules), but calling any function raises.
"""

import ctypes
import json
import logging
import os
import subprocess
import sys
from dataclasses import asdict, dataclass, field

logger = logging.getLogger(__name__)

IS_WINDOWS = sys.platform == "win32"

if IS_WINDOWS:
    from ctypes import wintypes

    _user32 = ctypes.WinDLL("user32", use_last_error=True)
    _kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

    _WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    _user32.EnumWindows.argtypes = [_WNDENUMPROC, wintypes.LPARAM]
    _user32.EnumChildWindows.argtypes = [wintypes.HWND, _WNDENUMPROC, wintypes.LPARAM]
    _user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
    _user32.GetWindowThreadProcessId.restype = wintypes.DWORD
    _user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
    _user32.IsWindowVisible.argtypes = [wintypes.HWND]
    _user32.IsWindowEnabled.argtypes = [wintypes.HWND]
    _user32.IsHungAppWindow.argtypes = [wintypes.HWND]
    _user32.IsWindow.argtypes = [wintypes.HWND]
    _user32.GetDlgCtrlID.argtypes = [wintypes.HWND]
    _user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    _user32.SendMessageTimeoutW.argtypes = [
        wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
        wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t),
    ]
    _user32.SendMessageTimeoutW.restype = ctypes.c_size_t
    _user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    _kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    _kernel32.OpenProcess.restype = wintypes.HANDLE
    _kernel32.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
    _kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
    _kernel32.QueryFullProcessImageNameW.argtypes = [
        wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD),
    ]

WM_NULL = 0x0000
WM_GETTEXT = 0x000D
WM_GETTEXTLENGTH = 0x000E
WM_COMMAND = 0x0111
BN_CLICKED = 0
BM_CLICK = 0x00F5
SMTO_ABORTIFHUNG = 0x0002
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
STILL_ACTIVE = 259

SEM_FAILCRITICALERRORS = 0x0001
SEM_NOGPFAULTERRORBOX = 0x0002
SEM_NOOPENFILEERRORBOX = 0x8000

# Class of standard Win32 dialogs, including VB6 MsgBox and runtime-error boxes.
DIALOG_CLASS = "#32770"
# Image names of the processes that show Windows' "has stopped working" UI.
CRASH_UI_IMAGES = ("werfault.exe", "werfaultsecure.exe")

TEXT_TIMEOUT_MS = 500


def _require_windows():
    if not IS_WINDOWS:
        raise OSError("win32_watch requires Windows")


@dataclass
class ChildInfo:
    hwnd: int
    cls: str
    text: str
    ctrl_id: int


@dataclass
class WindowInfo:
    hwnd: int
    pid: int
    cls: str
    title: str
    visible: bool
    enabled: bool
    rect: tuple[int, int, int, int]
    image: str = ""
    children: list[ChildInfo] = field(default_factory=list)

    def body_text(self) -> str:
        """Text of the dialog's static (label) controls, joined by newlines."""
        return "\n".join(c.text for c in self.children if c.cls == "Static" and c.text.strip())

    def buttons(self) -> list[ChildInfo]:
        return [c for c in self.children if c.cls in ("Button", "ThunderRT6CommandButton")]


# ── Process-wide setup ────────────────────────────────────────────────────


def suppress_crash_ui():
    """
    Make crashes of child processes end the process instead of showing a dialog.

    The error mode is inherited by processes we start, so a crashing OTSoft
    exits with an NTSTATUS code we can see. Also turns off the Windows Error
    Reporting UI for this user (best effort; WER runs out of process, so the
    error mode alone doesn't always suppress it).
    """
    _require_windows()
    _kernel32.SetErrorMode(SEM_FAILCRITICALERRORS | SEM_NOGPFAULTERRORBOX | SEM_NOOPENFILEERRORBOX)
    try:
        import winreg

        key = winreg.CreateKey(
            winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\Windows Error Reporting"
        )
        with key:
            winreg.SetValueEx(key, "DontShowUI", 0, winreg.REG_DWORD, 1)
    except OSError as e:
        logger.warning("Could not disable WER UI: %s", e)


# ── Processes ─────────────────────────────────────────────────────────────


def exit_code(pid: int) -> int | None:
    """The process's exit code, or None if it is still running."""
    _require_windows()
    handle = _kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return None  # access denied or reaped; treat as unknown rather than exited
    try:
        code = wintypes.DWORD()
        if not _kernel32.GetExitCodeProcess(handle, ctypes.byref(code)):
            return None
        return None if code.value == STILL_ACTIVE else code.value
    finally:
        _kernel32.CloseHandle(handle)


def image_name(pid: int) -> str:
    """Lowercased executable file name of a process, or "" if unavailable."""
    _require_windows()
    handle = _kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return ""
    try:
        size = wintypes.DWORD(1024)
        buf = ctypes.create_unicode_buffer(size.value)
        if not _kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
            return ""
        return os.path.basename(buf.value).lower()
    finally:
        _kernel32.CloseHandle(handle)


def kill_tree(pid: int):
    """Forcefully end a process and its children."""
    _require_windows()
    subprocess.run(
        ["taskkill", "/T", "/F", "/PID", str(pid)],
        capture_output=True, text=True, timeout=30,
    )


# ── Windows ───────────────────────────────────────────────────────────────


def _class_name(hwnd) -> str:
    buf = ctypes.create_unicode_buffer(256)
    _user32.GetClassNameW(hwnd, buf, 256)
    return buf.value


def window_text(hwnd) -> str:
    """Window text via WM_GETTEXT with a timeout, so a hung owner can't block us."""
    _require_windows()
    length = ctypes.c_size_t()
    if not _user32.SendMessageTimeoutW(
        hwnd, WM_GETTEXTLENGTH, 0, 0, SMTO_ABORTIFHUNG, TEXT_TIMEOUT_MS, ctypes.byref(length)
    ):
        return ""
    n = length.value + 1
    buf = ctypes.create_unicode_buffer(n)
    result = ctypes.c_size_t()
    if not _user32.SendMessageTimeoutW(
        hwnd, WM_GETTEXT, n, ctypes.cast(buf, ctypes.c_void_p).value,
        SMTO_ABORTIFHUNG, TEXT_TIMEOUT_MS, ctypes.byref(result),
    ):
        return ""
    return buf.value


def _window_pid(hwnd) -> int:
    pid = wintypes.DWORD()
    _user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    return pid.value


def _rect(hwnd) -> tuple[int, int, int, int]:
    r = wintypes.RECT()
    _user32.GetWindowRect(hwnd, ctypes.byref(r))
    return (r.left, r.top, r.right, r.bottom)


def children(hwnd) -> list[ChildInfo]:
    """All descendant controls of a window, with their text."""
    _require_windows()
    found: list[ChildInfo] = []

    def cb(child, _lparam):
        found.append(ChildInfo(
            hwnd=int(child), cls=_class_name(child), text=window_text(child),
            ctrl_id=int(_user32.GetDlgCtrlID(child)),
        ))
        return True

    _user32.EnumChildWindows(hwnd, _WNDENUMPROC(cb), 0)
    return found


def top_level_windows(
    *, pid: int | None = None, visible_only: bool = True, with_children: bool = False
) -> list[WindowInfo]:
    """Top-level windows, optionally only those of one process."""
    _require_windows()
    handles: list[int] = []

    def cb(hwnd, _lparam):
        handles.append(int(hwnd))
        return True

    _user32.EnumWindows(_WNDENUMPROC(cb), 0)

    result = []
    for hwnd in handles:
        owner = _window_pid(hwnd)
        if pid is not None and owner != pid:
            continue
        visible = bool(_user32.IsWindowVisible(hwnd))
        if visible_only and not visible:
            continue
        info = WindowInfo(
            hwnd=hwnd, pid=owner, cls=_class_name(hwnd), title=window_text(hwnd),
            visible=visible, enabled=bool(_user32.IsWindowEnabled(hwnd)), rect=_rect(hwnd),
        )
        if with_children:
            info.children = children(hwnd)
        result.append(info)
    return result


def crash_ui_windows() -> list[WindowInfo]:
    """Visible windows shown by Windows Error Reporting (any process)."""
    windows = top_level_windows()
    hits = []
    for w in windows:
        w.image = image_name(w.pid)
        if w.image in CRASH_UI_IMAGES:
            w.children = children(w.hwnd)
            hits.append(w)
    return hits


def window_exists(hwnd) -> bool:
    _require_windows()
    return bool(_user32.IsWindow(hwnd))


def is_hung(hwnd) -> bool:
    """True if Windows considers the window's thread unresponsive (~5s without pumping)."""
    _require_windows()
    return bool(_user32.IsHungAppWindow(hwnd))


def is_responsive(hwnd, timeout_ms: int = 1000) -> bool:
    """True if the window's thread processes a no-op message within the timeout."""
    _require_windows()
    result = ctypes.c_size_t()
    return bool(_user32.SendMessageTimeoutW(
        hwnd, WM_NULL, 0, 0, SMTO_ABORTIFHUNG, timeout_ms, ctypes.byref(result)
    ))


def click_dialog_button(dialog_hwnd, button: ChildInfo):
    """Post a button click to a dialog without waiting for it to be processed."""
    _require_windows()
    wparam = (BN_CLICKED << 16) | (button.ctrl_id & 0xFFFF)
    _user32.PostMessageW(dialog_hwnd, WM_COMMAND, wparam, button.hwnd)



def post_click(hwnd):
    """Post a click to a button (or option button) without waiting for its handler."""
    _require_windows()
    _user32.PostMessageW(hwnd, BM_CLICK, 0, 0)


def post_menu_command(form_hwnd, item_id: int):
    """Post a menu item's command to its form without waiting (the handler may show a MsgBox)."""
    _require_windows()
    _user32.PostMessageW(form_hwnd, WM_COMMAND, item_id & 0xFFFF, 0)


def grab(path: str, bbox: tuple[int, int, int, int] | None = None) -> bool:
    """Save a screenshot of a screen area (all screens if None). Returns False on failure."""
    try:
        from PIL import ImageGrab

        ImageGrab.grab(bbox=bbox, all_screens=bbox is None).save(path)
        return True
    except Exception as e:
        logger.warning("Screenshot failed: %s", e)
        return False


# ── Evidence ──────────────────────────────────────────────────────────────


def screenshot(path: str) -> bool:
    """Save a screenshot of all screens. Returns False if it couldn't be taken."""
    return grab(path)


def dump_windows(path: str, pid: int):
    """Write the process's windows (and any crash UI) with all control text, as JSON."""
    data = {
        "process": [asdict(w) for w in top_level_windows(pid=pid, visible_only=False, with_children=True)
                    if w.visible or w.title],
        "crash_ui": [asdict(w) for w in crash_ui_windows()],
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def recent_application_errors(minutes: int = 10, limit: int = 5) -> str:
    """Recent Application-log crash/hang/.NET error events, as wevtutil text."""
    query = (
        "*[System[(EventID=1000 or EventID=1001 or EventID=1002) and "
        f"TimeCreated[timediff(@SystemTime) <= {minutes * 60_000}]]]"
    )
    try:
        out = subprocess.run(
            ["wevtutil", "qe", "Application", f"/q:{query}", "/rd:true", f"/c:{limit}", "/f:text"],
            capture_output=True, text=True, timeout=30,
        )
        return out.stdout or out.stderr
    except Exception as e:
        return f"(wevtutil failed: {e})"
