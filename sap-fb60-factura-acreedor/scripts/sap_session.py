"""Conexion a SAP GUI Scripting sobre una sesion YA autenticada.

No abre conexiones nuevas ni maneja credenciales: si no hay una conexion
logueada al sistema configurado, falla con un mensaje claro.

Configuracion por variables de entorno (ver config/.env.example):
    SAP_SYSTEM                 descripcion exacta de la conexion en SAP Logon
    SAP_SYSTEM_IS_PRODUCTION   "true" si SAP_SYSTEM es productivo
    SAP_LOGON_LNK              (opcional) acceso directo a SAP Logon para lanzarlo
"""
import os
import time

TIMEOUT_SESION = 30
ESPERA_ARRANQUE_LOGON = 4
MAX_SESIONES = 6
TX_OCIOSAS = {"SESSION_MANAGER", "SMEN", "S000", ""}


class ConfigError(RuntimeError):
    pass


def env_bool(nombre, default=False):
    valor = os.environ.get(nombre)
    if valor is None or not valor.strip():
        return default
    return valor.strip().lower() in {"1", "true", "yes", "si", "y"}


def leer_config_sap():
    sistema = os.environ.get("SAP_SYSTEM", "").strip()
    if not sistema:
        raise ConfigError("Falta SAP_SYSTEM (descripcion exacta de la conexion en SAP Logon).")
    return {
        "sistema": sistema,
        "es_productivo": env_bool("SAP_SYSTEM_IS_PRODUCTION", False),
        "logon_lnk": os.environ.get("SAP_LOGON_LNK", "").strip(),
    }


def _scripting_engine(logon_lnk=""):
    import win32com.client  # pywin32, solo Windows

    lanzado = False
    for _ in range(15):
        try:
            app = win32com.client.GetObject("SAPGUI").GetScriptingEngine
            if app is not None:
                return app
        except Exception:
            pass
        if logon_lnk and not lanzado:
            os.startfile(logon_lnk)  # noqa: S606 - ruta configurada por el usuario
            lanzado = True
            time.sleep(ESPERA_ARRANQUE_LOGON)
            continue
        time.sleep(1)
    raise RuntimeError("SAP GUI no expone el scripting engine (abrir SAP Logon y habilitar scripting).")


def _sesion_logueada(s):
    try:
        return bool(str(s.Info.User).strip())
    except Exception:
        return False


def _transaccion(s):
    try:
        return str(s.Info.Transaction).strip().upper()
    except Exception:
        return "?"


def _ocupada(s):
    try:
        return bool(s.Busy)
    except Exception:
        return True


def _sesiones(con):
    out = []
    for i in range(con.Children.Count):
        try:
            out.append(con.Children(i))
        except Exception:
            pass
    return out


def cerrar_popups(s):
    for _ in range(5):
        if s.Children.Count <= 1:
            break
        try:
            s.findById("wnd[1]").close()
        except Exception:
            break


def _reusar_sesion(con):
    candidatas = [s for s in _sesiones(con) if _sesion_logueada(s) and not _ocupada(s)]
    if not candidatas:
        raise RuntimeError("La conexion tiene {} sesiones y todas estan ocupadas.".format(MAX_SESIONES))
    ociosas = [s for s in candidatas if _transaccion(s) in TX_OCIOSAS]
    elegida = ociosas[0] if ociosas else candidatas[-1]
    print("AVISO: maximo de sesiones; se reutiliza {}.".format(elegida.Id))
    return elegida


def _crear_sesion_extra(con, base):
    previas = {str(s.Id) for s in _sesiones(con)}
    if len(previas) >= MAX_SESIONES:
        return _reusar_sesion(con), False
    base.CreateSession()
    limite = time.time() + TIMEOUT_SESION
    while time.time() < limite:
        time.sleep(0.5)
        for s in _sesiones(con):
            try:
                if str(s.Id) not in previas and not s.Busy and _sesion_logueada(s):
                    return s, True
            except Exception:
                continue
    return _reusar_sesion(con), False


def obtener_sesion(cfg):
    """Devuelve (sesion, conexion, es_extra) sobre una conexion ya logueada."""
    app = _scripting_engine(cfg["logon_lnk"])
    for i in range(app.Children.Count):
        con = app.Children(i)
        try:
            desc = str(con.Description).strip()
        except Exception:
            desc = ""
        if desc != cfg["sistema"]:
            continue
        for base in _sesiones(con):
            if _sesion_logueada(base):
                sesion, es_extra = _crear_sesion_extra(con, base)
                cerrar_popups(sesion)
                return sesion, con, es_extra
    raise RuntimeError(
        "No hay una sesion logueada en '{}'. Inicia sesion en SAP a mano y volve a correr.".format(cfg["sistema"])
    )


def cerrar_sesion_extra(sesion, con, es_extra):
    if not es_extra:
        return
    try:
        sid = str(sesion.Id)
    except Exception:
        return
    try:
        con.CloseSession(sid)
    except Exception:
        pass
    time.sleep(1)
    if sid in {str(s.Id) for s in _sesiones(con)}:
        try:
            sesion.findById("wnd[0]/tbar[0]/okcd").text = "/i"
            sesion.findById("wnd[0]").sendVKey(0)
        except Exception:
            pass


def statusbar(s):
    try:
        b = s.findById("wnd[0]/sbar")
        return str(b.MessageType).strip().upper(), str(b.Text).strip()
    except Exception:
        return "", ""


def chequear_status(s, contexto):
    tipo, txt = statusbar(s)
    if tipo in ("E", "A"):
        raise RuntimeError("SAP [{}]: {}".format(contexto, txt))


def existe(s, control_id):
    try:
        return s.findById(control_id, False) is not None
    except Exception:
        return False
