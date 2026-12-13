---
name: sap-fb60-vendor-invoice
description: Post vendor invoices (non-PO) in SAP transaction FB60 through SAP GUI Scripting with Python on Windows, on a session the user has already logged on to. Use when the user wants to automate, script, bulk-load or test FB60 / vendor invoice entry in SAP ECC or S/4HANA from SAP GUI, or convert an FB60 recording into a robust script. Fills in without posting by default, checks a zero balance before touching SAP, and refuses to post on production without an explicit flag.
---

# FB60 vendor invoice posting (SAP GUI Scripting)

Ready-to-run script: `scripts/fb60_post_invoice.py`, with the connection helpers in `scripts/sap_session.py`.
General scripting rules for any SAP GUI script: `references/sap-gui-scripting-rules.md`.

## Requirements

- Windows with SAP GUI for Windows, and scripting enabled on both the client and the server.
- Python 3.9+ and `pip install -r requirements.txt` (pywin32, python-dotenv).
- A user already logged on to the target system. The script never logs on and never handles credentials.

## Safety rules (do not relax)

- Never script the logon or store credentials. If there is no logged-on session, the script stops.
- Nothing hardcoded: the system comes from `.env` (`config/.env.example`), the invoice from a JSON file (`examples/invoice.example.json`, synthetic data).
- Default run fills in the screen and does not post. `--save` posts. If `SAP_SYSTEM_IS_PRODUCTION=true`, posting also requires `--confirm-production`.
- Before touching SAP, the sum of the lines must equal the header amount (zero balance).
- If the status bar returns an error (`E`/`A`), the script exits with code 1 and does not retry.
- Recommend a test or QA system for the first runs. Never suggest posting on production to "try it out".

## Workflow

1. Copy `config/.env.example` to `.env` and set `SAP_SYSTEM` to the exact connection description shown in SAP Logon. Prefer a test system.
2. Ask the user to log on to SAP manually.
3. Run `python scripts/fb60_post_invoice.py --discover` and review `fb60_fields.txt`. Confirm the technical names and occurrences in the table below; screen layouts differ between releases and systems.
4. Build the invoice JSON from the user's data (see `examples/invoice.example.json`). Ask for any missing required field instead of guessing it.
5. Run without `--save` and let the user check the screen.
6. Only after the user confirms, run with `--save`. Report the document number from `OK document <number>`.

Exit codes: 0 ok, 1 SAP error, 2 configuration error.

## Field mapping

| JSON field | SAP field | Technical name | Where |
|---|---|---|---|
| vendor | Vendor / supplier | LIFNR | Header |
| invoice_date | Invoice date | BLDAT | Header (`today`, YYYY-MM-DD or DD.MM.YYYY) |
| posting_date | Posting date | BUDAT | Header (optional; SAP proposes it) |
| doc_type | Document type | BLART | Header |
| reference | Reference | XBLNR | Header |
| amount | Amount | WRBTR | Header (occurrence 0) |
| currency | Currency | WAERS | Header (optional) |
| lines[].gl_account | G/L account | HKONT | Line i |
| lines[].amount | Amount in doc. currency | WRBTR | Line i (occurrence i+1) |
| lines[].tax_code | Tax code | MWSKZ | Line i (optional) |
| lines[].cost_center | Cost center | KOSTL | Line i (optional; required if the account needs it) |

Fields are located by technical name and occurrence in the control tree, not by hardcoded IDs, so the script survives most layout differences. Always confirm with `--discover` on a new system.

## Troubleshooting

- "Field not found": run `--discover` and adjust the occurrence index for that field.
- "Unexpected SAP popup": a warning or dialog appeared (duplicate invoice, tax, payment terms). Handle it manually; the script does not click through dialogs.
- "No logged-on session": the connection description in `SAP_SYSTEM` must match SAP Logon exactly, and the user must be logged on.
- Amounts: set `SAP_DECIMAL_SEPARATOR` to match the user's decimal notation in SAP (`,` or `.`).

## Limits

- Multiple lines assume all lines are visible in the item table. Validate with `--discover` before loading more than one line.
- Withholding tax, payment terms and fields on additional tabs are not covered.
- SAP GUI Scripting does not drive Fiori apps. If the system only allows the Fiori app for supplier invoices, this skill does not apply.
- The example values are synthetic: replace vendor, G/L account, tax code, cost center and document type with valid values from the target system.
