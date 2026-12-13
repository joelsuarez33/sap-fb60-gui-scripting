# SAP GUI Scripting — base rules

Apply these whenever you write a Python script that drives SAP GUI, or convert a `.vbs` recording into Python.

## Configuration

Nothing hardcoded. Read the system from environment variables (local `.env` with python-dotenv; `.env` stays out of version control):

```
SAP_SYSTEM=                     # exact connection description in SAP Logon
SAP_SYSTEM_IS_PRODUCTION=false  # true -> posting requires an explicit confirmation flag
SAP_LOGON_LNK=                  # optional: SAP Logon shortcut
```

Reference implementation of the connection: `scripts/sap_session.py`.

## Fixed rules

1. Language: Python + pywin32. Convert `.vbs` recordings to Python.
2. Deliver the complete script, not partial patches.
3. SAP connection:
   - If SAP Logon is not running and `SAP_LOGON_LNK` is set, start it and retry the scripting engine.
   - Work only on a connection already logged on to `SAP_SYSTEM`. **Never script the logon or handle credentials.** If there is no logged-on session, fail with a clear message.
   - Open a NEW session (`CreateSession`) and work in it. When done, close only that session and verify it closed (if `CloseSession` does not remove it, send `/i`).
   - If the connection already has 6 sessions (SAP's limit), reuse one: first an idle one on the initial menu (`SESSION_MANAGER`/`SMEN`/`S000`), otherwise the last one with `Busy=False`. Do not close a reused session.
4. Always start transactions with `/n`. Check the status bar (`E`/`A` -> error) after every critical step. Close popups before starting.
5. Fix recording fragility every time:
   - Hardcoded dates -> dynamic or parameters.
   - Variants or rows picked by index -> by name, with a configurable fallback to the index.
   - Scrolls, `setFocus`, `caretPosition`, `setColSize` -> remove.
   - Multiple selection: "delete all" button (`btn[16]`) + load values; never paste from the clipboard.
   - Fields in tabstrips that differ between systems -> locate by technical name walking the control tree.
6. Export to Excel (List > Export > Spreadsheet):
   - The format popup may not appear: if `wnd[1]/usr/ctxtDY_PATH` already exists, skip it.
   - Target path in `DY_PATH` (with a trailing `\`) and `btn[11]` (replace).
   - Wait until the file size is stable, then copy or read it before touching Excel.
   - Closing the workbook through COM is best-effort and must never abort the flow. Use `win32com.client.dynamic.Dispatch`, try/except and retries.
   - Before exporting, try to close the workbook and delete the previous file; if it is still locked, fail rather than process stale data.
7. Configuration at the top of the script or in `.env`; `sys.exit(1)` on error (works with Task Scheduler and RPA tools). Error messages include the exception type: `"{}: {}".format(type(exc).__name__, exc)`.
8. Security: no credentials in scripts or repositories. Public repositories with synthetic data only. Run a secret scanner (e.g. gitleaks) in pre-commit or CI.
9. Posting on a production system requires an explicit confirmation flag on each run, never by default.

## Excel export helpers

```python
import os
import time

import pythoncom
import win32com.client.dynamic


def _active_excel():
    """Running Excel with dynamic dispatch (no gencache), or None."""
    try:
        unk = pythoncom.GetActiveObject("Excel.Application")
        return win32com.client.dynamic.Dispatch(unk.QueryInterface(pythoncom.IID_IDispatch))
    except Exception:
        return None


def close_excel_workbook(path, wait_seconds=0):
    """Best-effort: never raises. True if the workbook was closed."""
    path = os.path.normcase(os.path.abspath(path))
    deadline = time.time() + wait_seconds
    pythoncom.CoInitialize()
    try:
        while True:
            try:
                xl = _active_excel()
                if xl is not None:
                    for k in range(xl.Workbooks.Count, 0, -1):
                        wb = xl.Workbooks.Item(k)
                        if os.path.normcase(os.path.abspath(str(wb.FullName))) == path:
                            wb.Close(False)
                            if xl.Workbooks.Count == 0:
                                xl.Quit()
                            return True
            except Exception:
                pass  # Excel busy or starting: retry
            if time.time() >= deadline:
                return False
            time.sleep(1)
    finally:
        pythoncom.CoUninitialize()


def wait_for_file(path, timeout):
    deadline = time.time() + timeout
    previous = -1
    while time.time() < deadline:
        if os.path.exists(path):
            size = os.path.getsize(path)
            if size > 0 and size == previous:
                return
            previous = size
        time.sleep(2)
    raise TimeoutError("{} was not created within {}s.".format(path, timeout))


def export_list(s, folder, filename):
    s.findById("wnd[0]/mbar/menu[0]/menu[3]/menu[1]").select()
    if s.findById("wnd[1]/usr/ctxtDY_PATH", False) is None:
        s.findById("wnd[1]/tbar[0]/btn[0]").press()
    s.findById("wnd[1]/usr/ctxtDY_PATH").text = folder.rstrip("\\") + "\\"
    s.findById("wnd[1]/usr/ctxtDY_FILENAME").text = filename
    s.findById("wnd[1]/tbar[0]/btn[11]").press()
```

Required order after exporting: `wait_for_file` -> copy/read -> `close_excel_workbook(path, wait_seconds=15)`.

## Main structure

```python
def main():
    cfg = sap.read_sap_config()
    session = conn = None
    is_extra = False
    try:
        session, conn, is_extra = sap.get_session(cfg)
        # ... transaction steps ...
        return 0
    except Exception as exc:
        print("ERROR: {}: {}".format(type(exc).__name__, exc), file=sys.stderr)
        return 1
    finally:
        if session is not None:
            sap.close_extra_session(session, conn, is_extra)


if __name__ == "__main__":
    sys.exit(main())
```
