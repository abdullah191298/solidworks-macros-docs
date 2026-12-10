# 20 - Batch Processing and File Automation

## Purpose
Automate repetitive file operations across many SOLIDWORKS files (export, property updates, save, checks) with safe open/close/logging patterns.

## Common Company Use Cases
- Batch export drawings to PDF/DXF
- Batch export parts/assemblies to STEP
- Bulk custom property updates
- File audits (missing properties, wrong naming)
- Migration tasks across folders

## Batch Macro Design Pattern
1. **Collect inputs** (folder path, file type filter, options)
2. **Validate** (folder exists, target SW version, backup taken)
3. **Loop files**
4. **Open file silently/safely**
5. **Process**
6. **Save/close**
7. **Log result**
8. **Summary report**

## Core VBA Pattern (Folder Loop)
```vb
Option Explicit

Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim folderPath As String, fileName As String
    Set swApp = Application.SldWorks

    folderPath = "C:\Work\Batch\"
    fileName = Dir(folderPath & "*.slddrw")

    Do While fileName <> ""
        ' Pass True as the third argument if the batch must save changes.
        ProcessDrawing swApp, folderPath & fileName
        fileName = Dir()
    Loop

    MsgBox "Batch complete."
End Sub
```

## Safe Open/Process/Close Pattern
```vb
Sub ProcessDrawing(swApp As SldWorks.SldWorks, fullPath As String, _
                   Optional ByVal saveChanges As Boolean = False)
    On Error GoTo ErrHandler

    Dim swModel As SldWorks.ModelDoc2
    Dim errors As Long, warnings As Long
    Dim openedPath As String

    Set swModel = swApp.OpenDoc6(fullPath, swDocDRAWING, swOpenDocOptions_Silent, "", errors, warnings)
    If swModel Is Nothing Then
        LogLine "ERROR", "OpenDoc6", fullPath & " (errors=" & errors & ")"
        Exit Sub
    End If

    ' TODO: process (export/update/check)

    openedPath = swModel.GetPathName()

    ' Save only when the caller explicitly requests it.
    If saveChanges Then
        swModel.Save3 swSaveAsOptions_Silent, errors, warnings
        If errors <> 0 Then
            LogLine "ERROR", "Save3", openedPath & " (errors=" & errors & ")"
        End If
    End If

    swApp.CloseDoc openedPath
    LogLine "INFO", "ProcessDrawing", "OK: " & fullPath
    Exit Sub

ErrHandler:
    LogLine "ERROR", "ProcessDrawing", fullPath & " | " & Err.Number & " - " & Err.Description
    On Error Resume Next
    If Not swModel Is Nothing Then swApp.CloseDoc swModel.GetPathName()
    On Error GoTo 0
End Sub
```

> **Dependency:** `LogLine` is defined in `18-error-handling-logging-and-diagnostics.md`. Copy that helper into the same module before running this code, or it will not compile.

## Important Rules
- **Always log per file** (success/fail + reason).
- **Do not use `CloseAllDocuments` blindly** in batch scripts (can trigger save prompts / unintended behavior).
- **Back up files** before destructive batch edits.
- **Run on copies first**.
- **Handle mixed versions** carefully (newer SW may upgrade files when saved).

## Open/Save Options and Version Safety
- Use version-matched API docs for `OpenDoc*` / `SaveAs*` signatures and enums.
- Check return `errors` and `warnings`.
- Be aware that opening old files in newer SOLIDWORKS can mark them as modified due to version upgrade (avoid accidental save).

## Recommended Batch Logging Format (CSV)
`timestamp,file,status,message`
```text
2026-03-01 09:10:11,C:\Work\A.SLDDRW,OK,PDF exported
2026-03-01 09:10:15,C:\Work\B.SLDDRW,ERROR,OpenDoc failed code=...
```

## Performance Tips
- Disable unnecessary UI interactions.
- Avoid selecting entities unless required.
- Process only needed file types.
- For large runs, show progress in status/log (not many MsgBoxes).

## Common Errors
- `Nothing` model after open (bad path, missing refs, wrong type)
- Wrong extension logic (file contents/type mismatch)
- Silent overwrite of files
- Macro stops on first failure (no error handling per file)

## Checklist
- [ ] Target SW version confirmed (`16`)
- [ ] Folder/path validated
- [ ] Backup created
- [ ] Per-file try/guard logic added
- [ ] Errors/warnings logged
- [ ] Close behavior verified
- [ ] Tested on sample folder

## Sources
- SOLIDWORKS API Help (OpenDoc/Save/Close, versioned): https://help.solidworks.com/
- Codestack batch/macro examples: https://www.codestack.net/solidworks-api/
- SolidPractices (API practices): https://my.solidworks.com/support/solid-practices

## Related Files
- `08-running-editing-and-saving-macros.md`
- `12-practical-macro-examples.md`
- `18-error-handling-logging-and-diagnostics.md`
- `19-testing-qa-and-regression-for-macros.md`
- `25-export-workflows-pdf-dxf-dwg-step-iges.md`
- `16-macro-version-updates-2014-to-now.md`
- `42-document-manager-api-and-references.md`
- `43-python-and-external-language-automation.md`
- `49-task-scheduler-cli-and-scheduled-automation.md`