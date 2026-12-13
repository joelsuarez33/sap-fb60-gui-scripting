"""Offline tests (no SAP): invoice validation and field mapping."""
import json
import os
import sys

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.join(HERE, "..", "sap-fb60-vendor-invoice")
sys.path.insert(0, os.path.join(SKILL, "scripts"))

import fb60_post_invoice as fb  # noqa: E402

EXAMPLE = os.path.join(SKILL, "examples", "invoice.example.json")


def invoice():
    with open(EXAMPLE, encoding="utf-8") as f:
        return json.load(f)


def test_example_is_valid():
    assert fb.validate_invoice(invoice())["vendor"]


def test_non_zero_balance_is_rejected():
    inv = invoice()
    inv["lines"][0]["amount"] = 100
    with pytest.raises(ValueError):
        fb.validate_invoice(inv)


def test_field_occurrences():
    fields = fb.build_fields(invoice(), ",")
    assert ("WRBTR", "121,00", 0) in fields
    assert ("WRBTR", "121,00", 1) in fields
    assert ("HKONT", "600000", 0) in fields


def test_dates():
    assert fb.sap_date("2026-01-31") == "31.01.2026"
    assert fb.sap_date("31.01.2026") == "31.01.2026"


def test_missing_system_returns_config_error(monkeypatch):
    monkeypatch.delenv("SAP_SYSTEM", raising=False)
    assert fb.main(["--invoice", EXAMPLE, "--env-file", "/nonexistent"]) == 2


def test_production_requires_confirmation(monkeypatch):
    monkeypatch.setenv("SAP_SYSTEM", "TEST")
    monkeypatch.setenv("SAP_SYSTEM_IS_PRODUCTION", "true")
    assert fb.main(["--invoice", EXAMPLE, "--save", "--env-file", "/nonexistent"]) == 2
