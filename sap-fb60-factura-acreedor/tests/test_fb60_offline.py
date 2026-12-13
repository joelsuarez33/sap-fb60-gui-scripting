"""Pruebas sin SAP: validacion de factura y armado de campos."""
import json
import os
import sys

import pytest

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(AQUI, "..", "scripts"))

import fb60_post_invoice as fb  # noqa: E402

EJEMPLO = os.path.join(AQUI, "..", "config", "invoice.example.json")


def factura():
    with open(EJEMPLO, encoding="utf-8") as f:
        return json.load(f)


def test_ejemplo_valido():
    assert fb.validar_factura(factura())["vendor"]


def test_saldo_distinto_de_cero():
    fac = factura()
    fac["lines"][0]["amount"] = 100
    with pytest.raises(ValueError):
        fb.validar_factura(fac)


def test_campos_ocurrencias():
    campos = fb.armar_campos(factura(), ",")
    assert ("WRBTR", "121,00", 0) in campos
    assert ("WRBTR", "121,00", 1) in campos
    assert ("HKONT", "600000", 0) in campos


def test_fechas():
    assert fb.fecha_sap("2026-01-31") == "31.01.2026"
    assert fb.fecha_sap("31.01.2026") == "31.01.2026"


def test_sin_sistema_configurado(monkeypatch):
    monkeypatch.delenv("SAP_SYSTEM", raising=False)
    assert fb.main(["--invoice", EJEMPLO, "--env-file", "/nonexistent"]) == 2
