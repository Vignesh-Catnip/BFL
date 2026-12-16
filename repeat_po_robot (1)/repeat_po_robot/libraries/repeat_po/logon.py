"""SAP logon / session reuse - same behaviour as the MIRO robot (never touches the user's own windows)."""
from __future__ import annotations

import logging
import time

from .config import Config
from .sapgui import (SapError, SapLogonError, SapSession, dismiss_crash_dialogs,
                     get_scripting_application)

log = logging.getLogger("repeat_po.logon")


def _logged_on(sess) -> bool:
    try:
        return bool(sess.Info.User) and sess.Info.Program != "SAPMSYST"
    except Exception:
        return False


class _Retry(Exception):
    pass


def describe_sessions(app) -> str:
    """One line per SAP connection / session - goes into logon error messages so a failure can be understood."""
    parts = []
    try:
        for ci in range(app.Children.Count):
            conn = app.Children.ElementAt(ci)
            desc = str(getattr(conn, "Description", "?"))
            sess_txt = []
            for si in range(conn.Children.Count):
                try:
                    i = conn.Children.ElementAt(si).Info
                    sess_txt.append(f"{i.SystemName}/{i.Client}/user '{i.User}'/{i.Transaction or i.Program}")
                except Exception:
                    sess_txt.append("unreadable (closed?)")
            parts.append(f"[{desc}: {'; '.join(sess_txt) or 'no session'}]")
    except Exception as exc:
        return f"unavailable ({exc})"
    return " ".join(parts) or "no SAP connection open"


def _with_sessions(exc: Exception, app) -> Exception:
    return type(exc)(f"{exc} | SAP connections: {describe_sessions(app)} | "
                     f"SAP_CONNECTION is the Logon-pad entry name, SAP_CLIENT/SAP_USER must be the ones you use by hand")


def connect_sap(cfg: Config) -> SapSession:
    if dismiss_crash_dialogs():
        log.warning("closed a SAP GUI crash dialog before connecting")
        time.sleep(2)
    app = get_scripting_application(cfg)

    # 1) reuse an already logged-on session of the right client / user
    try:
        for ci in range(app.Children.Count):
            conn = app.Children.ElementAt(ci)
            for si in range(conn.Children.Count):
                sess = conn.Children.ElementAt(si)
                try:
                    if not _logged_on(sess):
                        continue
                    if cfg.sap_client and str(sess.Info.Client) != str(cfg.sap_client):
                        continue
                    if cfg.sap_user and str(sess.Info.User).upper() != cfg.sap_user.upper():
                        continue
                except Exception:
                    continue
                s = SapSession(sess, cfg)
                s.opened_by_robot = False
                try:
                    s.find("wnd[0]").Maximize()
                except Exception as exc:
                    log.warning("could not maximize reused SAP window (%s)", exc)
                return s
    except Exception as exc:
        log.warning("SAP session scan failed (%s)", exc)

    # 2) an open connection of this system still on the logon screen
    if cfg.sap_connection:
        try:
            for ci in range(app.Children.Count):
                conn = app.Children.ElementAt(ci)
                if str(getattr(conn, "Description", "")).strip().lower() != cfg.sap_connection.strip().lower():
                    continue
                for si in range(conn.Children.Count):
                    sess = conn.Children.ElementAt(si)
                    if not _logged_on(sess):
                        s = SapSession(sess, cfg)
                        s.opened_by_robot = False
                        try:
                            s.find("wnd[0]").Maximize()
                            logon(s, cfg)
                            return s
                        except SapLogonError as exc:
                            raise _with_sessions(exc, app) from exc
                        except Exception as exc:
                            log.warning("open logon window unusable (%s) - closing it", exc)
                            try:
                                conn.CloseConnection()
                                time.sleep(3)
                            except Exception:
                                pass
                            raise _Retry()
        except _Retry:
            pass
        except SapError:
            raise
        except Exception as exc:
            log.warning("could not reuse the open logon screen (%s)", exc)

    # 3) open a new connection from the SAP Logon pad
    if not cfg.sap_connection:
        raise SapError("No logged-on SAP session found and SAP_CONNECTION is not set "
                       "(name of the system in SAP Logon)")
    conn = app.OpenConnection(cfg.sap_connection, True)
    sess = conn.Children.ElementAt(0)
    s = SapSession(sess, cfg)
    s.opened_by_robot = True
    s.connection = conn
    try:
        s.find("wnd[0]").Maximize()
        logon(s, cfg)
    except SapError as exc:
        seen = describe_sessions(app)
        close_sap(s)
        raise type(exc)(f"{exc} | SAP connections at that moment: {seen}") from exc
    except Exception:
        close_sap(s)
        raise
    return s


def close_sap(s) -> None:
    """Close the SAP window ONLY if the robot opened it."""
    if s is None or not getattr(s, "opened_by_robot", False):
        return
    try:
        s.connection.CloseConnection()
    except Exception as exc:
        log.warning("could not close the SAP connection the robot opened: %s", exc)


def _wait_logon_screen(s: SapSession, seconds: float = 12.0) -> str:
    deadline = time.time() + seconds
    while True:
        if s.exists("wnd[0]/usr/txtRSYST-BNAME"):
            return "fields"
        if s.popup_open():
            return "popup"
        if time.time() >= deadline:
            return ""
        time.sleep(0.5)


def logon(s: SapSession, cfg: Config) -> None:
    """Same fields as the recorded script: txtRSYST-BNAME / pwdRSYST-BCODE, then Enter."""
    if _logged_on(s.s):
        return
    if not (cfg.sap_user and cfg.sap_password):
        raise SapLogonError("SAP_USER / SAP_PASSWORD are not set (environment variable / .env)")
    state = _wait_logon_screen(s)
    if state == "":
        raise SapError(f"SAP logon screen is not available - screen {s.screen_info()}")
    if state == "fields":
        if s.exists("wnd[0]/usr/txtRSYST-MANDT") and cfg.sap_client:
            s.find("wnd[0]/usr/txtRSYST-MANDT").Text = cfg.sap_client
        s.find("wnd[0]/usr/txtRSYST-BNAME").Text = cfg.sap_user
        s.find("wnd[0]/usr/pwdRSYST-BCODE").Text = cfg.sap_password
        if s.exists("wnd[0]/usr/txtRSYST-LANGU") and cfg.sap_language:
            s.find("wnd[0]/usr/txtRSYST-LANGU").Text = cfg.sap_language
        s.enter()

    deadline = time.time() + 40.0                          # logon can take a while (popups, license info, slow server)
    dead = 0
    while time.time() < deadline:
        dead = dead + 1 if s.screen_info() == "?" else 0
        if dead >= 6:                                      # ~3 s: the session cannot be read any more
            raise SapLogonError("SAP closed the connection during logon - wrong password / locked user / wrong client? "
                                "Log in by hand once with exactly the SAP_USER / SAP_PASSWORD / SAP_CLIENT from .env "
                                "(a locked user must be unlocked in SU01)")
        mt, txt = s.status()
        popup = s.popup_open()
        if mt in ("E", "A") and not _logged_on(s.s) and not popup:
            raise SapLogonError(f"SAP logon failed: {txt}")
        if popup:
            if s.exists("wnd[1]/usr/pwdRSYST-NCODE"):
                raise SapLogonError("SAP asks for a NEW password for the robot user - change it manually")
            opt = f"wnd[1]/usr/radMULTI_LOGON_OPT{cfg.sap_multi_logon_option}"
            if s.exists(opt):
                s.find(opt).Select()
            if s.exists("wnd[1]/tbar[0]/btn[0]"):
                s.find("wnd[1]/tbar[0]/btn[0]").Press()
                s.wait_ready()
            else:
                s.enter(1)
            continue
        if _logged_on(s.s):
            return
        time.sleep(0.5)

    _, txt = s.status()
    raise SapError(f"SAP logon not completed after 40 s (screen {s.screen_info()}, status '{txt}', "
                   f"popup '{s.popup_text() if s.popup_open() else ''}') - check SAP_CONNECTION / SAP_CLIENT / SAP_USER / SAP_PASSWORD")


def open_second_session(s: SapSession, timeout: float = 25.0) -> SapSession:
    """Same as the recorded 'session.createSession': a new SAP window of the same connection (ME21N runs there,
    the ME5A list stays open in the first window)."""
    conn = s.s.Parent
    before = {str(conn.Children.ElementAt(i).Id) for i in range(int(conn.Children.Count))}
    s.s.CreateSession()
    deadline = time.time() + timeout
    while time.time() < deadline:
        for i in range(int(conn.Children.Count)):
            ch = conn.Children.ElementAt(i)
            if str(ch.Id) not in before:
                new = SapSession(ch, s.cfg)
                new.say = s.say
                new.opened_by_robot = False
                new.extra_session = True
                time.sleep(1.0)
                try:
                    new.find("wnd[0]").Maximize()
                except Exception:
                    pass
                return new
        time.sleep(0.5)
    raise SapError("The second SAP window did not open (maximum number of sessions reached?)")


def close_second_session(s) -> None:
    if s is None or not getattr(s, "extra_session", False):
        return
    try:
        s.s.Parent.CloseSession(s.s.Id)
    except Exception as exc:
        log.warning("could not close the second SAP window: %s", exc)
