"""FB60 - Registrar factura de acreedor con SAP GUI Scripting.

Uso:
    python fb60_post_invoice.py --invoice config/invoice.example.json            # completa sin grabar
    python fb60_post_invoice.py --invoice mi_factura.json --save                 # graba
    python fb60_post_invoice.py --discover                                       # vuelca campos de la pantalla

Opera sobre una sesion ya autenticada. Nunca maneja credenciales.
Grabar en un sistema marcado como productivo exige ademas --confirm-production.
"""
import argparse
import json
import os
import re
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import sap_session as sap  # noqa: E402

TX = "/nFB60"
PATRON_DOC = re.compile(r"(?:Doc\.|Documento|Document)\s*(\d+)", re.IGNORECASE)
CAMPOS_FACTURA = ("vendor", "reference", "doc_type", "amount", "lines")
CAMPOS_LINEA = ("gl_account", "amount")


def cargar_env(ruta=".env"):
    try:
        from dotenv import load_dotenv
    except ImportError:
        return
    load_dotenv(ruta)


def fecha_sap(valor):
    """Acepta 'today', YYYY-MM-DD o DD.MM.YYYY y devuelve DD.MM.YYYY."""
    if not valor or str(valor).lower() == "today":
        return time.strftime("%d.%m.%Y")
    valor = str(valor).strip()
    if re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", valor):
        return valor
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", valor):
        a, m, d = valor.split("-")
        return "{}.{}.{}".format(d, m, a)
    raise ValueError("Fecha invalida: {}".format(valor))


def importe_sap(valor, separador_decimal=","):
    texto = "{:.2f}".format(float(valor))
    return texto.replace(".", separador_decimal) if separador_decimal != "." else texto


def validar_factura(fac):
    faltan = [c for c in CAMPOS_FACTURA if fac.get(c) in (None, "", [])]
    if faltan:
        raise ValueError("Faltan campos en la factura: {}".format(", ".join(faltan)))
    for i, linea in enumerate(fac["lines"], 1):
        faltan = [c for c in CAMPOS_LINEA if linea.get(c) in (None, "")]
        if faltan:
            raise ValueError("Linea {}: faltan {}".format(i, ", ".join(faltan)))
    total = round(sum(float(l["amount"]) for l in fac["lines"]), 2)
    if total != round(float(fac["amount"]), 2):
        raise ValueError("Saldo distinto de 0: cabecera {} vs lineas {}".format(fac["amount"], total))
    return fac


def armar_campos(fac, sep):
    """Lista de (nombre tecnico, valor, ocurrencia). Validar ocurrencias con --discover."""
    campos = [
        ("LIFNR", str(fac["vendor"]), 0),
        ("BLDAT", fecha_sap(fac.get("invoice_date", "today")), 0),
        ("XBLNR", str(fac["reference"]), 0),
        ("BLART", str(fac["doc_type"]), 0),
        ("WRBTR", importe_sap(fac["amount"], sep), 0),
    ]
    if fac.get("posting_date"):
        campos.append(("BUDAT", fecha_sap(fac["posting_date"]), 0))
    if fac.get("currency"):
        campos.append(("WAERS", str(fac["currency"]), 0))
    for i, linea in enumerate(fac["lines"]):
        campos.append(("HKONT", str(linea["gl_account"]), i))
        campos.append(("WRBTR", importe_sap(linea["amount"], sep), i + 1))
        if linea.get("tax_code"):
            campos.append(("MWSKZ", str(linea["tax_code"]), i))
        if linea.get("cost_center"):
            campos.append(("KOSTL", str(linea["cost_center"]), i))
    return campos


def recorrer(ctrl):
    yield ctrl
    try:
        n = ctrl.Children.Count
    except Exception:
        return
    for i in range(n):
        yield from recorrer(ctrl.Children(i))


def nombre_de(c):
    try:
        return str(c.Name)
    except Exception:
        return ""


def campo(sesion, nombre, indice=0):
    hits = [c for c in recorrer(sesion.findById("wnd[0]/usr")) if nombre_de(c) == nombre]
    if len(hits) <= indice:
        raise RuntimeError("Campo no encontrado: {} (ocurrencia {})".format(nombre, indice))
    return hits[indice]


def discover_campos(sesion, salida):
    with open(salida, "w", encoding="utf-8") as f:
        for c in recorrer(sesion.findById("wnd[0]/usr")):
            n = nombre_de(c)
            if n:
                try:
                    t = str(c.Type)
                except Exception:
                    t = "?"
                f.write("{}\t{}\t{}\n".format(n, t, c.Id))
    print("Campos volcados en", salida)


def abrir_fb60(sesion):
    sesion.findById("wnd[0]/tbar[0]/okcd").text = TX
    sesion.findById("wnd[0]").sendVKey(0)
    sap.chequear_status(sesion, "abrir FB60")


def completar(sesion, campos):
    for nombre, valor, idx in campos:
        campo(sesion, nombre, idx).text = valor
    sesion.findById("wnd[0]").sendVKey(0)
    sap.chequear_status(sesion, "validar campos")
    if sap.existe(sesion, "wnd[1]"):
        raise RuntimeError("Popup SAP inesperado; revisar manualmente")


def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Registrar factura de acreedor en FB60")
    p.add_argument("--invoice", help="JSON con la factura (ver config/invoice.example.json)")
    p.add_argument("--save", action="store_true", help="Grabar el documento (default: solo completar)")
    p.add_argument("--confirm-production", action="store_true", help="Requerido para grabar en productivo")
    p.add_argument("--discover", action="store_true", help="Volcar campos de la pantalla FB60 y salir")
    p.add_argument("--discover-out", default="campos_fb60.txt")
    p.add_argument("--env-file", default=".env")
    return p.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    cargar_env(args.env_file)
    try:
        cfg = sap.leer_config_sap()
    except sap.ConfigError as exc:
        print("ERROR: {}".format(exc), file=sys.stderr)
        return 2
    if args.save and cfg["es_productivo"] and not args.confirm_production:
        print("ERROR: el sistema esta marcado como productivo; agregar --confirm-production", file=sys.stderr)
        return 2
    if not args.discover and not args.invoice:
        print("ERROR: indicar --invoice o --discover", file=sys.stderr)
        return 2

    campos = []
    if not args.discover:
        with open(args.invoice, encoding="utf-8") as f:
            fac = validar_factura(json.load(f))
        sep = os.environ.get("SAP_DECIMAL_SEPARATOR", ",") or ","
        campos = armar_campos(fac, sep)

    sesion = con = None
    es_extra = False
    try:
        sesion, con, es_extra = sap.obtener_sesion(cfg)
        abrir_fb60(sesion)
        if args.discover:
            discover_campos(sesion, args.discover_out)
            return 0
        completar(sesion, campos)
        if not args.save:
            print("Completado sin grabar (usar --save para grabar)")
            return 0
        sesion.findById("wnd[0]").sendVKey(11)  # Grabar (Ctrl+S)
        sap.chequear_status(sesion, "grabar")
        _, txt = sap.statusbar(sesion)
        m = PATRON_DOC.search(txt)
        if not m:
            raise RuntimeError("Grabado sin numero de documento: " + txt)
        print("OK documento", m.group(1))
        return 0
    except Exception as exc:
        print("ERROR: {}: {}".format(type(exc).__name__, exc), file=sys.stderr)
        return 1
    finally:
        if sesion is not None:
            sap.cerrar_sesion_extra(sesion, con, es_extra)


if __name__ == "__main__":
    sys.exit(main())
