# 18 - Error Handling, Logging, and Diagnostics

## Purpose
Make macros safe and diagnosable in production. A good macro fails clearly, logs what happened, and does not silently damage data.

## Core Principles
- **Fail early:** validate inputs/context before making changes.
- **Fail clearly:** user sees what went wrong and what to do.
- **Fail safely:** no partial destructive actions without checks.
- **Log enough:** record what ran, on which file, and result.

## VBA Error Handling Pattern
```vb
Option Explicit

Sub main()
    On Error GoTo ErrHandler

    ' ... macro logic ...

    Exit Sub
ErrHandler:
    LogLine "ERROR", "main", Err.Number & " - " & Err.Description
    MsgBox "Macro failed: " & Err.Description, vbCritical
End Sub
```

Use `On Error GoTo` for unexpected runtime errors. Do **not** use it to hide predictable problems (missing document, wrong type, empty selection).

## Guard Clauses (Preferred)
```vb
If swModel Is Nothing Then
    MsgBox "No active document.", vbExclamation
    Exit Sub
End If
```

Guards are easier to understand than nested error traps.

## Logging Options

| Method | Good for | Notes |
|---|---|---|
| `Debug.Print` | Developer debugging | Immediate window only |
| `MsgBox` | User-facing status | Avoid too many popups in batch |
| Text log file (`.log/.txt`) | Batch runs / audits | Best for company workflows |
| CSV/Excel log | Reporting | Useful for managers/QA |

## Simple File Logger (VBA)
```vb
Sub LogLine(level As String, source As String, message As String)
    Dim f As Integer
    Dim logPath As String
    logPath = Environ$("TEMP") & "\solidworks_macro.log"
    f = FreeFile
    Open logPath For Append As #f
    Print #f, Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & level & " | " & source & " | " & message
    Close #f
End Sub
```

## What to Log
- Macro name/version
- SOLIDWORKS version (if available)
- File path/name
- Start/end time
- Action performed
- Errors/warnings and return codes
- User decisions (if any)

## Diagnostics Checklist for Failures
1. Exact error message and line number.
2. Target SOLIDWORKS year/SP.
3. Macro type (`.swp`/VSTA).
4. Active document type and state (saved/unsaved).
5. API call that failed and its return values (`errors`, `warnings`).
6. Reproducible on sample file?

## API Return Codes (Important)
Many SOLIDWORKS API methods return status codes instead of throwing errors. Always capture them:
```vb
Dim saveOK As Boolean
Dim errs As Long, warns As Long
saveOK = swModel.Extension.SaveAs(outPath, 0, 0, Nothing, errs, warns)
If (Not saveOK) Or (errs <> 0) Then
    LogLine "ERROR", "SaveAs", "Save failed. errs=" & errs & " warns=" & warns
End If
```

## Batch Macro Logging Pattern
- Create one log per run (timestamped filename).
- Log one row per file: `status`, `file`, `message`.
- Continue to next file on non-critical errors.
- Show final summary: processed / succeeded / failed.

## Common Mistakes
- Swallowing errors (`On Error Resume Next` everywhere).
- No context in messages ("Error occurred").
- Popups inside large loops (blocks automation).
- Not logging file path in batch operations.

## Version Notes (2014-Now)
- Error behavior and API return codes can vary by method/version. Check versioned API Help.
- VSTA macros may require different debugging/release behavior (see `16-macro-version-updates-2014-to-now.md`).

## Checklist
- [ ] Guards validate context before actions
- [ ] Unexpected errors handled
- [ ] API return codes checked
- [ ] Batch runs write logs
- [ ] Log includes file path and timestamp
- [ ] User gets clear final status

## Sources
- SOLIDWORKS API Help (method return/error docs, versioned): https://help.solidworks.com/
- Microsoft VBA error handling: https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/on-error-statement
- CAD Booster debugging/macro basics: https://cadbooster.com/macros-for-solidworks-the-absolute-basics/

## Related Files
- `14-debugging-testing-and-common-errors.md`
- `15-best-practices-templates-and-maintenance.md`
- `20-batch-processing-and-file-automation.md`
- `16-macro-version-updates-2014-to-now.md`