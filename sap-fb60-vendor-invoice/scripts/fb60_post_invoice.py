"""FB60 - Post a vendor invoice with SAP GUI Scripting.

Usage:
    python fb60_post_invoice.py --invoice examples/invoice.example.json        # fill in, do not save
    python fb60_post_invoice.py --invoice my_invoice.json --save               # post the document
    python fb60_post_invoice.py --discover                                     # dump the screen's fields

Works on an already authenticated session. Never handles credentials.
Posting on a system flagged as production also requires --confirm-production.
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
DOC_PATTERN = re.compile(r"(?:Doc\.|Document|Documento|Beleg)\s*(\d+)", re.IGNORECASE)
INVOICE_FIELDS = ("vendor", "reference", "doc_type", "amount", "lines")
LINE_FIELDS = ("gl_account", "amount")


def load_env(path=".env"):
    try:
        from dotenv import load_dotenv
    except ImportError:
        return
    load_dotenv(path)


def sap_date(value):
    """Accept 'today', YYYY-MM-DD or DD.MM.YYYY and return DD.MM.YYYY."""
    if not value or str(value).lower() == "today":
        return time.strftime("%d.%m.%Y")
    value = str(value).strip()
    if re.fullmatch(r"\d{2}\.\d{2}\.\d{4}", value):
        return value
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
        y, m, d = value.split("-")
        return "{}.{}.{}".format(d, m, y)
    raise ValueError("Invalid date: {}".format(value))


def sap_amount(value, decimal_separator=","):
    text = "{:.2f}".format(float(value))
    return text.replace(".", decimal_separator) if decimal_separator != "." else text


def validate_invoice(inv):
    missing = [f for f in INVOICE_FIELDS if inv.get(f) in (None, "", [])]
    if missing:
        raise ValueError("Missing invoice fields: {}".format(", ".join(missing)))
    for i, line in enumerate(inv["lines"], 1):
        missing = [f for f in LINE_FIELDS if line.get(f) in (None, "")]
        if missing:
            raise ValueError("Line {}: missing {}".format(i, ", ".join(missing)))
    total = round(sum(float(l["amount"]) for l in inv["lines"]), 2)
    if total != round(float(inv["amount"]), 2):
        raise ValueError("Balance is not zero: header {} vs lines {}".format(inv["amount"], total))
    return inv


def build_fields(inv, sep):
    """List of (technical name, value, occurrence). Validate occurrences with --discover."""
    fields = [
        ("LIFNR", str(inv["vendor"]), 0),
        ("BLDAT", sap_date(inv.get("invoice_date", "today")), 0),
        ("XBLNR", str(inv["reference"]), 0),
        ("BLART", str(inv["doc_type"]), 0),
        ("WRBTR", sap_amount(inv["amount"], sep), 0),
    ]
    if inv.get("posting_date"):
        fields.append(("BUDAT", sap_date(inv["posting_date"]), 0))
    if inv.get("currency"):
        fields.append(("WAERS", str(inv["currency"]), 0))
    for i, line in enumerate(inv["lines"]):
        fields.append(("HKONT", str(line["gl_account"]), i))
        fields.append(("WRBTR", sap_amount(line["amount"], sep), i + 1))
        if line.get("tax_code"):
            fields.append(("MWSKZ", str(line["tax_code"]), i))
        if line.get("cost_center"):
            fields.append(("KOSTL", str(line["cost_center"]), i))
    return fields


def walk(ctrl):
    yield ctrl
    try:
        n = ctrl.Children.Count
    except Exception:
        return
    for i in range(n):
        yield from walk(ctrl.Children(i))


def name_of(c):
    try:
        return str(c.Name)
    except Exception:
        return ""


def field(session, name, index=0):
    hits = [c for c in walk(session.findById("wnd[0]/usr")) if name_of(c) == name]
    if len(hits) <= index:
        raise RuntimeError("Field not found: {} (occurrence {})".format(name, index))
    return hits[index]


def discover_fields(session, out_path):
    with open(out_path, "w", encoding="utf-8") as f:
        for c in walk(session.findById("wnd[0]/usr")):
            n = name_of(c)
            if n:
                try:
                    t = str(c.Type)
                except Exception:
                    t = "?"
                f.write("{}\t{}\t{}\n".format(n, t, c.Id))
    print("Fields written to", out_path)


def open_fb60(session):
    session.findById("wnd[0]/tbar[0]/okcd").text = TX
    session.findById("wnd[0]").sendVKey(0)
    sap.check_status(session, "open FB60")


def fill_in(session, fields):
    for name, value, idx in fields:
        field(session, name, idx).text = value
    session.findById("wnd[0]").sendVKey(0)
    sap.check_status(session, "validate fields")
    if sap.exists(session, "wnd[1]"):
        raise RuntimeError("Unexpected SAP popup; check it manually")


def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Post a vendor invoice in FB60")
    p.add_argument("--invoice", help="Invoice JSON (see examples/invoice.example.json)")
    p.add_argument("--save", action="store_true", help="Post the document (default: fill in only)")
    p.add_argument("--confirm-production", action="store_true", help="Required to post on production")
    p.add_argument("--discover", action="store_true", help="Dump the FB60 screen fields and exit")
    p.add_argument("--discover-out", default="fb60_fields.txt")
    p.add_argument("--env-file", default=".env")
    return p.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    load_env(args.env_file)
    try:
        cfg = sap.read_sap_config()
    except sap.ConfigError as exc:
        print("ERROR: {}".format(exc), file=sys.stderr)
        return 2
    if args.save and cfg["is_production"] and not args.confirm_production:
        print("ERROR: the system is flagged as production; add --confirm-production", file=sys.stderr)
        return 2
    if not args.discover and not args.invoice:
        print("ERROR: pass --invoice or --discover", file=sys.stderr)
        return 2

    fields = []
    if not args.discover:
        with open(args.invoice, encoding="utf-8") as f:
            inv = validate_invoice(json.load(f))
        sep = os.environ.get("SAP_DECIMAL_SEPARATOR", ",") or ","
        fields = build_fields(inv, sep)

    session = conn = None
    is_extra = False
    try:
        session, conn, is_extra = sap.get_session(cfg)
        open_fb60(session)
        if args.discover:
            discover_fields(session, args.discover_out)
            return 0
        fill_in(session, fields)
        if not args.save:
            print("Filled in without posting (use --save to post)")
            return 0
        session.findById("wnd[0]").sendVKey(11)  # Save / Post (Ctrl+S)
        sap.check_status(session, "post")
        _, text = sap.statusbar(session)
        m = DOC_PATTERN.search(text)
        if not m:
            raise RuntimeError("Posted without a document number: " + text)
        print("OK document", m.group(1))
        return 0
    except Exception as exc:
        print("ERROR: {}: {}".format(type(exc).__name__, exc), file=sys.stderr)
        return 1
    finally:
        if session is not None:
            sap.close_extra_session(session, conn, is_extra)


if __name__ == "__main__":
    sys.exit(main())
