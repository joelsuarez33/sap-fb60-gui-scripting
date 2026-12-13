# SAP FB60 vendor invoice posting (SAP GUI Scripting)

Agent skill and Python script to post non-PO vendor invoices in SAP transaction FB60 through SAP GUI Scripting, on a session the user has already logged on to.

- Fills in the screen without posting by default; `--save` posts.
- Checks a zero balance before touching SAP.
- Refuses to post on a system flagged as production unless `--confirm-production` is passed.
- Locates fields by technical name, with a `--discover` mode to adapt to each system's layout.
- No credentials, no logon scripting, no hardcoded system data. Example data is synthetic.

## Layout

- `sap-fb60-vendor-invoice/` — the skill: `SKILL.md`, `scripts/`, `references/`, `examples/`, `config/.env.example`.
- `tests/` — offline tests (no SAP needed): `pytest tests/`.

## Requirements

Windows, SAP GUI for Windows with scripting enabled, Python 3.9+, `pip install -r sap-fb60-vendor-invoice/requirements.txt`.

## Quick start

```bash
cp sap-fb60-vendor-invoice/config/.env.example .env   # set SAP_SYSTEM
python sap-fb60-vendor-invoice/scripts/fb60_post_invoice.py --discover
python sap-fb60-vendor-invoice/scripts/fb60_post_invoice.py --invoice sap-fb60-vendor-invoice/examples/invoice.example.json
```
