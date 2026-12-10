# 17 - Macro Project Architecture and Coding Standards (Professional)

## Purpose
Define a maintainable structure for SOLIDWORKS macros used in a company environment. This reduces bugs, makes reviews easier, and speeds up onboarding.

## When to Use
- Macro will be shared with other engineers.
- Macro will be reused across projects.
- Macro is growing beyond a quick recorded script.

## Recommended Project Structure (VBA `.swp`)
Use modules by responsibility:
- `modMain` - entry point (`Sub main()`), orchestration only.
- `modGuards` - validation (active doc, doc type, selection, saved state).
- `modSW` - SOLIDWORKS API operations (feature/export/property logic).
- `modUtil` - helpers (paths, strings, logging, date/time).
- `modConfig` - constants and configuration values.

> VBA macro files are simple, but logical separation still matters.

## Coding Standards
- **`Option Explicit`** in every module.
- One procedure = one responsibility.
- Use meaningful names: `swModel`, `swDraw`, `targetFolder`, `exportErrors`.
- Avoid magic numbers; use constants/enums (`swDocPART`, etc.).
- No hard-coded machine paths; use inputs/config/shared locations.
- Keep `main()` short: validate -> execute -> report.
- Return status from functions (`Boolean`) and handle failures.

## Standard Macro Template (VBA)

> **Reference required:** In the VBA editor, add the SOLIDWORKS Type Library via `Tools > References` before using `SldWorks.*` types or API constants such as `swDocDRAWING`.
>
> **Illustrative structure only:** The template calls `ExportActiveDrawingToPdf`, which is not defined in this file. Implement it before use, or replace the call.

```vb
Option Explicit

Public Const MACRO_NAME As String = "Export_Drawing_To_PDF"
Public Const MACRO_VERSION As String = "1.0.0"

Sub main()
    On Error GoTo ErrHandler

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If Not ValidateDrawing(swModel) Then Exit Sub
    If Not ExportActiveDrawingToPdf(swModel) Then Exit Sub

    MsgBox "Completed: " & MACRO_NAME, vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Error in " & MACRO_NAME & ": " & Err.Description, vbCritical
End Sub
```

## Missing Helper Stub (Illustrative)
> Replace this stub with a real implementation before using the template.

```vb
' Stub only - not a real export implementation.
Function ExportActiveDrawingToPdf(swModel As SldWorks.ModelDoc2) As Boolean
    ExportActiveDrawingToPdf = False
    MsgBox "ExportActiveDrawingToPdf is not implemented yet.", vbExclamation
End Function
```

## Guard Function Pattern
```vb
Function ValidateDrawing(swModel As SldWorks.ModelDoc2) As Boolean
    ValidateDrawing = False
    If swModel Is Nothing Then
        MsgBox "No active document.", vbExclamation: Exit Function
    End If
    If swModel.GetType() <> swDocDRAWING Then
        MsgBox "Open a drawing document.", vbExclamation: Exit Function
    End If
    If swModel.GetPathName() = "" Then
        MsgBox "Save the drawing first.", vbExclamation: Exit Function
    End If
    ValidateDrawing = True
End Function
```

## Company Rules (Recommended)
- Store source in version control (Git) even for `.swp`/exported `.bas` modules.
- Export VBA modules (`.bas/.frm`) for code review diffs.
- Use a macro header (target SW version, author, purpose, changelog).
- Keep a `README` next to production macros.
- Use code review before moving from `Testing` to `Production`.

## Common Mistakes
- Putting all logic in one huge `main()`.
- Recorder code left uncleaned (SelectByID2 everywhere).
- Hidden assumptions (active config, selection, file path).
- No version header / no owner.

## Version Notes (2014-Now)
- Confirm target SOLIDWORKS year/SP before using API calls (see `16-macro-version-updates-2014-to-now.md`).
- For SOLIDWORKS 2021+ VSTA workflows differ from older VSTA 1.0; keep architecture decisions version-aware.

## Checklist
- [ ] `Option Explicit` in all modules
- [ ] `main()` orchestrates only
- [ ] Guards separated and reusable
- [ ] No hard-coded paths/names where avoidable
- [ ] Header includes target/tested SW version
- [ ] Code reviewed and tested

## Sources
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/
- SolidPractices (SOLIDWORKS API): https://my.solidworks.com/support/solid-practices
- Codestack SOLIDWORKS API examples: https://www.codestack.net/solidworks-api/

## Related Files
- `10-vba-essentials-for-solidworks-macros.md`
- `14-debugging-testing-and-common-errors.md`
- `15-best-practices-templates-and-maintenance.md`
- `16-macro-version-updates-2014-to-now.md`