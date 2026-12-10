# 43 - Python and External-Language Automation

## Purpose
Automate SOLIDWORKS from Python and other external languages through COM, including connecting to a running instance, calling the API, running existing `.swp` macros, and building batch scripts.

## When to Use
- A team prefers Python for scripting, data processing, or orchestration.
- Batch jobs driven by external systems (ERP, databases, schedulers).
- Integrating SOLIDWORKS with non-CAD tooling.

## Important Reality Check
- Python is **not an officially supported** SOLIDWORKS API language. Official examples are VBA/VB.NET/C#; Python calls the **same COM API**, so you translate manually.
- This file documents the COM approach; official API Help remains the authority for member names/signatures (see `01`).
- Confirm the target SOLIDWORKS version and verify every API member in that version's Help (see `16`).

## Prerequisites
- Windows with SOLIDWORKS installed (COM automation requires SOLIDWORKS).
- Python **64-bit** matching the SOLIDWORKS bitness (incompatible bitness fails at the COM boundary).
- `pip install pywin32`.
- Open SOLIDWORKS once manually to complete first-run registration if automation cannot find the ProgID.

## Connect to SOLIDWORKS
```python
import win32com.client

# Start SOLIDWORKS if not running (or attach if already running via GetActiveObject)
sw_app = win32com.client.Dispatch("SldWorks.Application")
sw_app.Visible = True      # False = run in the background
sw_app.UserControl = True  # allow user interaction

model = sw_app.ActiveDoc
if model is None:
    raise RuntimeError("No active document. Open a part/assembly/drawing first.")
```

To attach to an **already running** instance:
```python
import win32com.client
try:
    sw_app = win32com.client.GetActiveObject("SldWorks.Application")
except Exception:
    sw_app = win32com.client.Dispatch("SldWorks.Application")
```

## Constants and Enums
Use `gencache.EnsureDispatch` so COM constants are populated:
```python
import win32com.client
from win32com.client import gencache

sw_app = gencache.EnsureDispatch("SldWorks.Application")
sw_const = win32com.client.constants

print(sw_const.swDocDRAWING)   # document type constant
```
If constants are unavailable, use integer literals with a comment (`1=Part, 2=Assembly, 3=Drawing`) and record the mapping.

## Translate VBA to Python (quick reference)

| VBA / C# | Python (pywin32) |
|---|---|
| `Set swModel = swApp.ActiveDoc` | `sw_model = sw_app.ActiveDoc` |
| `Nothing` / `null` | `None` |
| `swDocDRAWING` | `sw_const.swDocDRAWING` (or `3`) |
| `swModel.GetType()` | `sw_model.GetType()` |
| `swModel.Extension.SaveAs(...)` | `sw_model.Extension.SaveAs(...)` |
| `Debug.Print x` | `print(x)` |

## Run an Existing `.swp` Macro
```python
import os, win32com.client

sw_app = win32com.client.Dispatch("SldWorks.Application")
macro_path = r"C:\SOLIDWORKS_Macros\Production\Export_Drawing_To_PDF.swp"
if not os.path.exists(macro_path):
    raise FileNotFoundError(macro_path)

errors = win32com.client.VARIANT(win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0)
# Signature: RunMacro2(filePath, moduleName, procedureName, options, errors)
ok = sw_app.RunMacro2(macro_path, "", "main", 0, errors)
print("macro ok:", ok)
```
> Confirm the exact `RunMacro2` signature for your version in the API Help.

## Example: Batch Export Drawings to PDF
```python
import os
import win32com.client
from win32com.client import gencache

def export_drawings_to_pdf(src_dir, out_dir):
    sw_app = gencache.EnsureDispatch("SldWorks.Application")
    sw_app.Visible = True
    c = win32com.client.constants

    os.makedirs(out_dir, exist_ok=True)
    for name in os.listdir(src_dir):
        if not name.lower().endswith(".slddrw"):
            continue

        full = os.path.join(src_dir, name)
        errors = win32com.client.VARIANT(win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0)
        warnings = win32com.client.VARIANT(win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0)

        model = sw_app.OpenDoc6(full, c.swDocDRAWING, c.swOpenDocOptions_Silent, "", errors, warnings)
        if model is None:
            print(f"[FAIL OPEN] {name} ({errors.value})")
            continue

        out_pdf = os.path.join(out_dir, os.path.splitext(name)[0] + ".pdf")
        errs = win32com.client.VARIANT(win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0)
        warns = win32com.client.VARIANT(win32com.client.pythoncom.VT_BYREF | win32com.client.pythoncom.VT_I4, 0)
        ok = model.Extension.SaveAs(out_pdf, 0, 0, None, errs, warns)
        print(f"[{'OK' if ok else 'FAIL'}] {name} errs={errs.value} warns={warns.value}")
        sw_app.CloseDoc(full)

if __name__ == "__main__":
    export_drawings_to_pdf(r"C:\Work\Drawings", r"C:\Work\PDF")
```

## COM Object Lifetime & Error Handling
- Initialize COM in worker threads: `import pythoncom; pythoncom.CoInitialize()` / `CoUninitialize()`.
- Release references (`del model`) and close documents to avoid file locks.
- Wrap risky calls in `try/except` and log file path + error.
- `VARIANT(...VT_BYREF | VT_I4, 0)` is required for out-parameters (`errors`, `warnings`).
- Handle `com_error` for COM failures (invalid member, wrong version, bitness).

## When to Prefer VBA/VSTA Instead
- Simple, one-file automation for a SOLIDWORKS user → VBA `.swp`.
- Structured, typed, long-lived logic inside SOLIDWORKS → VSTA (see `37`, `44`).
- Python shines for external orchestration, data pipelines, and CI-style batch jobs.

## Common Pitfalls
- 32/64-bit mismatch between Python and SOLIDWORKS.
- Forgetting `CoInitialize` in threads.
- Using `Dispatch` when you meant to attach to a running instance (`GetActiveObject`).
- Not passing out-parameters as `VARIANT` by reference → wrong error/warning values.
- Leaving documents open / files locked after a batch.
- Assuming Python is officially supported (it is not).

## Version Notes (2014-Now)
- COM ProgID and API members follow the SOLIDWORKS version; verify method signatures per version (see `16`).
- Compatibility follows the definitions in `16-macro-version-updates-2014-to-now.md`; newer-version-only APIs fail when the installed SOLIDWORKS is older.
- Ensure Python and the installed SOLIDWORKS match in bitness and that `pywin32` is current.

## Test Checklist
- [ ] Target SOLIDWORKS version/SP confirmed; API members verified
- [ ] Python bitness matches SOLIDWORKS
- [ ] Connects to a running instance and starts one when absent
- [ ] Constants resolve (or integer map documented)
- [ ] Ran an existing `.swp` via `RunMacro2`
- [ ] Batch export tested on sample folder
- [ ] Documents closed; no locked files; errors logged

## Sources (Official)
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/

## Sources (Community / Cross-check)
- The SOLIDWORKS API from Python (SwPy guide): https://muerus.github.io/SolidWorks-Python/guide/05-solidworks-api.html
- SOLIDWORKS macros: record/edit/run and Python notes: https://docs.solidise.com/blog/solidworks-macros
- Running a SOLIDWORKS macro from Python: https://codegive.com/blog/How_to_run_a_SolidWorks_macro_directly_using_Python.php

## Related Files
- `20-batch-processing-and-file-automation.md`
- `25-export-workflows-pdf-dxf-dwg-step-iges.md`
- `37-migration-vba-to-vsta-and-addins.md`
- `49-task-scheduler-cli-and-scheduled-automation.md`
- `16-macro-version-updates-2014-to-now.md`
