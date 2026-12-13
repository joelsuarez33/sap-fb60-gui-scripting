"""SAP GUI Scripting connection helpers that work on an ALREADY authenticated session.

This module never opens new connections and never handles credentials: if there is no
logged-on connection to the configured system, it fails with a clear message.

Configuration through environment variables (see config/.env.example):
    SAP_SYSTEM                 exact connection description as shown in SAP Logon
    SAP_SYSTEM_IS_PRODUCTION   "true" if SAP_SYSTEM is a production system
    SAP_LOGON_LNK              (optional) shortcut used to start SAP Logon if it is not running
"""
import os
import time

SESSION_TIMEOUT = 30
LOGON_STARTUP_WAIT = 4
MAX_SESSIONS = 6
IDLE_TRANSACTIONS = {"SESSION_MANAGER", "SMEN", "S000", ""}


class ConfigError(RuntimeError):
    pass


def env_bool(name, default=False):
    value = os.environ.get(name)
    if value is None or not value.strip():
        return default
    return value.strip().lower() in {"1", "true", "yes", "y"}


def read_sap_config():
    system = os.environ.get("SAP_SYSTEM", "").strip()
    if not system:
        raise ConfigError("SAP_SYSTEM is not set (exact connection description in SAP Logon).")
    return {
        "system": system,
        "is_production": env_bool("SAP_SYSTEM_IS_PRODUCTION", False),
        "logon_lnk": os.environ.get("SAP_LOGON_LNK", "").strip(),
    }


def _scripting_engine(logon_lnk=""):
    import win32com.client  # pywin32, Windows only

    launched = False
    for _ in range(15):
        try:
            app = win32com.client.GetObject("SAPGUI").GetScriptingEngine
            if app is not None:
                return app
        except Exception:
            pass
        if logon_lnk and not launched:
            os.startfile(logon_lnk)  # noqa: S606 - path configured by the user
            launched = True
            time.sleep(LOGON_STARTUP_WAIT)
            continue
        time.sleep(1)
    raise RuntimeError("SAP GUI does not expose the scripting engine (open SAP Logon and enable scripting).")


def _is_logged_on(s):
    try:
        return bool(str(s.Info.User).strip())
    except Exception:
        return False


def _transaction(s):
    try:
        return str(s.Info.Transaction).strip().upper()
    except Exception:
        return "?"


def _is_busy(s):
    try:
        return bool(s.Busy)
    except Exception:
        return True


def _sessions(conn):
    out = []
    for i in range(conn.Children.Count):
        try:
            out.append(conn.Children(i))
        except Exception:
            pass
    return out


def close_popups(s):
    for _ in range(5):
        if s.Children.Count <= 1:
            break
        try:
            s.findById("wnd[1]").close()
        except Exception:
            break


def _reuse_session(conn):
    candidates = [s for s in _sessions(conn) if _is_logged_on(s) and not _is_busy(s)]
    if not candidates:
        raise RuntimeError("The connection has {} sessions and all of them are busy.".format(MAX_SESSIONS))
    idle = [s for s in candidates if _transaction(s) in IDLE_TRANSACTIONS]
    chosen = idle[0] if idle else candidates[-1]
    print("WARNING: session limit reached; reusing {}.".format(chosen.Id))
    return chosen


def _create_extra_session(conn, base):
    before = {str(s.Id) for s in _sessions(conn)}
    if len(before) >= MAX_SESSIONS:
        return _reuse_session(conn), False
    base.CreateSession()
    deadline = time.time() + SESSION_TIMEOUT
    while time.time() < deadline:
        time.sleep(0.5)
        for s in _sessions(conn):
            try:
                if str(s.Id) not in before and not s.Busy and _is_logged_on(s):
                    return s, True
            except Exception:
                continue
    return _reuse_session(conn), False


def get_session(cfg):
    """Return (session, connection, is_extra) on an already logged-on connection."""
    app = _scripting_engine(cfg["logon_lnk"])
    for i in range(app.Children.Count):
        conn = app.Children(i)
        try:
            desc = str(conn.Description).strip()
        except Exception:
            desc = ""
        if desc != cfg["system"]:
            continue
        for base in _sessions(conn):
            if _is_logged_on(base):
                session, is_extra = _create_extra_session(conn, base)
                close_popups(session)
                return session, conn, is_extra
    raise RuntimeError(
        "No logged-on session for '{}'. Log on to SAP manually and run again.".format(cfg["system"])
    )


def close_extra_session(session, conn, is_extra):
    if not is_extra:
        return
    try:
        sid = str(session.Id)
    except Exception:
        return
    try:
        conn.CloseSession(sid)
    except Exception:
        pass
    time.sleep(1)
    if sid in {str(s.Id) for s in _sessions(conn)}:
        try:
            session.findById("wnd[0]/tbar[0]/okcd").text = "/i"
            session.findById("wnd[0]").sendVKey(0)
        except Exception:
            pass


def statusbar(s):
    try:
        bar = s.findById("wnd[0]/sbar")
        return str(bar.MessageType).strip().upper(), str(bar.Text).strip()
    except Exception:
        return "", ""


def check_status(s, context):
    msg_type, text = statusbar(s)
    if msg_type in ("E", "A"):
        raise RuntimeError("SAP [{}]: {}".format(context, text))


def exists(s, control_id):
    try:
        return s.findById(control_id, False) is not None
    except Exception:
        return False
