"""
Thin, defensive wrapper around SAP GUI Scripting (same API as the .vbs recording).

Reused from the MIRO robot with identical conventions:
  * fields addressed by technical name, not Tab counts
  * status-bar messages read reliably
  * watchdog kills frozen SAP

Prerequisites on the robot PC / SAP server:
  * SAP GUI option  "Enable scripting"  ON, "Notify when a script attaches" OFF
  * server parameter  sapgui/user_scripting = TRUE  (Basis) for the robot user
  * pywin32 installed (pip install pywin32)
"""
from __future__ import annotations

import os
import subprocess
import threading
import time
from pathlib import Path

from .config import Config


class SapError(Exception):
    """SAP showed an error message or did not reach the expected screen."""
    ROBOT_SUPPRESS_NAME = True


class SapLogonError(SapError):
    """SAP refused the logon (wrong / expired password, locked user)."""


class SapTimeoutError(SapError):
    """SAP did not answer in time (busy / frozen)."""


class PODataError(Exception):
    """Business-data problem (missing PR, bad source of supply, etc.). Never retried."""
    ROBOT_SUPPRESS_NAME = True


class POException(PODataError):
    """The PO cannot be made for a data reason that is not a PO validation error (e.g. vendor missing in the vendor
    master). Status EXCEPTION, the PO is discarded and the run goes on with the next PR."""


FIELD_TYPES = ("GuiCTextField", "GuiTextField", "GuiComboBox", "GuiPasswordField",
               "GuiCheckBox", "GuiRadioButton", "GuiButton", "GuiTableControl",
               "GuiLabel", "GuiShell")


def _find_logon_exe(cfg: Config):
    cands = [cfg.sap_logon_exe,
             cfg.sap_logon_exe.replace("Program Files\\", "Program Files (x86)\\", 1),
             r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe",
             r"C:\Program Files\SAP\FrontEnd\SAPgui\saplogon.exe"]
    for c in cands:
        if c and Path(c).exists():
            return c
    return None


def get_scripting_application(cfg: Config):
    """Return the SAP GUI scripting engine (starts SAP Logon if needed)."""
    import pythoncom  # noqa: F401
    import win32com.client

    def _engine():
        return win32com.client.GetObject("SAPGUI").GetScriptingEngine

    try:
        return _engine()
    except Exception:
        exe = _find_logon_exe(cfg)
        if exe is None:
            raise SapError(f"SAP Logon not running and not found at {cfg.sap_logon_exe}")
        subprocess.Popen([exe])
        deadline = time.time() + 60
        while time.time() < deadline:
            time.sleep(2)
            try:
                return _engine()
            except Exception:
                continue
        raise SapError("SAP Logon started but scripting engine not available")


class SapSession:
    def __init__(self, session, cfg: Config):
        self.s = session
        self.cfg = cfg
        self.say = print

    # ------------------------------------------------------------ watch mode
    def _show(self, el, text: str) -> None:
        self.say(f"  > {text}")
        if self.cfg.step_delay > 0:
            if el is not None:
                try:
                    el.Visualize(True)
                except Exception:
                    pass
            time.sleep(self.cfg.step_delay)
            if el is not None:
                try:
                    el.Visualize(False)
                except Exception:
                    pass

    # ------------------------------------------------------------ element access
    def find(self, element_id: str, required: bool = True):
        try:
            return self.s.FindById(element_id)
        except Exception:
            if required:
                raise SapError(f"SAP element not found: {element_id}")
            return None

    def exists(self, element_id: str) -> bool:
        return self.find(element_id, required=False) is not None

    def find_name(self, name: str, types=FIELD_TYPES, container: str = "wnd[0]/usr",
                  required: bool = True):
        cont = self.find(container, required=required)
        if cont is not None:
            for t in types:
                try:
                    el = cont.FindByName(name, t)
                    if el is not None:
                        return el
                except Exception:
                    continue
        if required:
            raise SapError(f"Field '{name}' not found on screen {self.screen_info()}")
        return None

    def set_field(self, name: str, value: str, container: str = "wnd[0]/usr") -> None:
        el = self.find_name(name, container=container)
        t = getattr(el, "Type", "")
        self._show(el, f"Type {name} = {value}")
        if t == "GuiComboBox":
            el.Key = str(value)
        elif t == "GuiCheckBox":
            el.Selected = bool(value)
        else:
            el.Text = str(value)
            try:
                el.SetFocus()
                el.CaretPosition = len(str(value))
            except Exception:
                pass

    def set_field_by_id(self, element_id: str, value: str) -> None:
        """Set a field by its full SAP GUI element ID."""
        el = self.find(element_id)
        t = getattr(el, "Type", "")
        self._show(el, f"Type {element_id} = {value}")
        if t == "GuiComboBox":
            el.Key = str(value)
        elif t == "GuiCheckBox":
            el.Selected = bool(value)
        else:
            el.Text = str(value)
            try:
                el.SetFocus()
                el.CaretPosition = len(str(value))
            except Exception:
                pass

    def get_text(self, name: str, container: str = "wnd[0]/usr", required: bool = True) -> str:
        el = self.find_name(name, container=container, required=required)
        return "" if el is None else str(el.Text or "")

    def get_text_by_id(self, element_id: str) -> str:
        """Read field text by full SAP GUI element ID."""
        el = self.find(element_id, required=False)
        return "" if el is None else str(el.Text or "")

    def press_name(self, name: str, container: str = "wnd[0]/usr", required: bool = True) -> bool:
        el = self.find_name(name, types=("GuiButton",), container=container, required=required)
        if el is None:
            return False
        self._show(el, f"Press button {name}")
        el.Press()
        self.wait_ready()
        return True

    def press_by_id(self, element_id: str) -> None:
        """Press a button by its full SAP GUI element ID."""
        el = self.find(element_id)
        self._show(el, f"Press {element_id}")
        el.Press()
        self.wait_ready()

    # ------------------------------------------------------------ keys / transactions
    def enter(self, wnd: int = 0) -> None:
        self._show(None, "Press Enter" + (" (popup)" if wnd else ""))
        self.find(f"wnd[{wnd}]").SendVKey(0)
        self.wait_ready()

    def vkey(self, key: int, wnd: int = 0) -> None:
        names = {11: "Save (Ctrl+S)", 12: "Cancel (F12)", 3: "Back (F3)", 8: "Execute (F8)"}
        self._show(None, f"Press {names.get(key, f'key {key}')}" + (" (popup)" if wnd else ""))
        self.find(f"wnd[{wnd}]").SendVKey(key)
        self.wait_ready()

    def okcode(self, code: str) -> None:
        el = self.find("wnd[0]/tbar[0]/okcd")
        self._show(el, f"Command field: {code}")
        el.Text = code
        self.enter()

    def wait_ready(self) -> None:
        limit = getattr(self, "_wait_limit", None) or getattr(self.cfg, "sap_response_timeout", 15.0)
        deadline = time.time() + limit
        while time.time() < deadline:
            try:
                if not self.s.Busy:
                    return
            except Exception:
                return
            time.sleep(self.cfg.poll_interval)
        raise SapTimeoutError(f"SAP timeout - no response after {limit:g}s")

    def long_wait(self, seconds: float):
        from contextlib import contextmanager

        @contextmanager
        def _cm():
            old = getattr(self, "_wait_limit", None)
            self._wait_limit = seconds
            try:
                yield
            finally:
                self._wait_limit = old
        return _cm()

    def is_responding(self) -> bool:
        try:
            self.wait_ready()
            _ = self.s.Info.SystemName
            return True
        except Exception:
            return False

    # ------------------------------------------------------------ status bar / popups
    def status(self) -> tuple[str, str]:
        sb = self.find("wnd[0]/sbar", required=False)
        if sb is None:
            return "", ""
        return str(sb.MessageType or ""), str(sb.Text or "")

    def popup_open(self) -> bool:
        return self.exists("wnd[1]")

    def popup_text(self) -> str:
        w = self.find("wnd[1]", required=False)
        if w is None:
            return ""
        parts = [str(getattr(w, "Text", "") or "")]
        usr = self.find("wnd[1]/usr", required=False)
        if usr is not None:
            try:
                for i in range(usr.Children.Count):
                    t = str(getattr(usr.Children.ElementAt(i), "Text", "") or "").strip()
                    if t:
                        parts.append(t)
            except Exception:
                pass
        return " | ".join(p for p in parts if p)

    def screen_info(self) -> str:
        try:
            i = self.s.Info
            return f"{i.Transaction}/{i.Program}/{i.ScreenNumber}"
        except Exception:
            return "?"

    def transaction(self) -> str:
        try:
            return str(self.s.Info.Transaction or "")
        except Exception:
            return ""

    def screenshot(self, path: Path) -> str:
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            self.find("wnd[0]").HardCopy(str(path), "PNG")
            return str(path)
        except Exception:
            return ""

    # ------------------------------------------------------------ ALV grid helpers
    def grid_shell(self, container_id: str = "wnd[0]/usr/cntlGRID1/shellcont/shell"):
        """Return the ALV grid shell object (GuiGridView)."""
        return self.find(container_id)

    def grid_row_count(self, grid) -> int:
        try:
            return int(grid.RowCount)
        except Exception:
            return 0

    def grid_cell_value(self, grid, row: int, col: str) -> str:
        try:
            return str(grid.GetCellValue(row, col) or "").strip()
        except Exception:
            return ""

    def grid_double_click(self, grid, row: int, col: str) -> None:
        """Double-click a cell in the ALV grid."""
        self._show(None, f"Double-click grid row {row}, column {col}")
        try:
            grid.FirstVisibleRow = max(0, row - 1)                  # bring the row into view (the grid loads rows on scroll)
        except Exception:
            pass
        grid.SetCurrentCell(row, col)
        grid.DoubleClickCurrentCell()
        self.wait_ready()

    def grid_select_row(self, grid, row: int) -> None:
        grid.SelectedRows = str(row)
        self.wait_ready()


# --------------------------------------------------------------------------- process helpers

SAP_PROCESSES = ("saplogon.exe", "sapgui.exe", "saplgpad.exe")


def dismiss_crash_dialogs() -> int:
    if os.name != "nt":
        return 0
    try:
        import ctypes
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        found: list = []

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def _cb(hwnd, _lparam):
            if user32.IsWindowVisible(hwnd):
                n = user32.GetWindowTextLengthW(hwnd)
                buf = ctypes.create_unicode_buffer(n + 1)
                user32.GetWindowTextW(hwnd, buf, n + 1)
                if buf.value.lower().startswith("sapfewdbg"):
                    found.append(hwnd)
            return True

        user32.EnumWindows(_cb, 0)
        for h in found:
            user32.PostMessageW(h, 0x0010, 0, 0)
        return len(found)
    except Exception:
        return 0


def sap_not_responding() -> bool:
    if os.name != "nt":
        return False
    try:
        out = subprocess.run(["tasklist", "/FI", "STATUS eq NOT RESPONDING", "/FO", "CSV", "/NH"],
                             capture_output=True, text=True, timeout=20).stdout.lower()
        return any(p in out for p in ("saplogon.exe", "sapgui.exe"))
    except Exception:
        return False


def kill_sap(wait: float = 20.0) -> bool:
    if os.name != "nt":
        return True
    dismiss_crash_dialogs()
    for p in SAP_PROCESSES:
        try:
            subprocess.run(["taskkill", "/F", "/T", "/IM", p], capture_output=True, timeout=30)
        except Exception:
            pass
    deadline = time.time() + wait
    while time.time() < deadline:
        try:
            out = subprocess.run(["tasklist", "/FO", "CSV", "/NH"],
                                 capture_output=True, text=True, timeout=20).stdout.lower()
        except Exception:
            return True
        if not any(p in out for p in SAP_PROCESSES):
            return True
        time.sleep(1)
    return False


class SapWatchdog(threading.Thread):
    """Kills SAP when it stays 'Not Responding' for too long."""

    def __init__(self, limit: float = 30.0, poll: float = 3.0, on_kill=None):
        super().__init__(daemon=True, name="sap-watchdog")
        self.limit, self.poll, self.on_kill = limit, poll, on_kill
        self.kills = 0
        self._stop_evt = threading.Event()

    def stop(self) -> None:
        self._stop_evt.set()

    def run(self) -> None:
        since = None
        while not self._stop_evt.wait(self.poll):
            if sap_not_responding():
                since = since or time.time()
                if time.time() - since >= self.limit:
                    self.kills += 1
                    kill_sap()
                    if self.on_kill:
                        try:
                            self.on_kill()
                        except Exception:
                            pass
                    since = None
            else:
                since = None
