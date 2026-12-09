# 25 - Export Workflows (PDF, DXF, DWG, STEP, IGES)

## Purpose
Standardize file export automation for company workflows with correct naming, validation, logging, and version-safe API usage.

## Common Export Scenarios
| Source | Output | Typical use |
|---|---|---|
| Drawing | PDF | Release package |
| Drawing | DXF/DWG | Manufacturing/laser/CNC |
| Part | STEP/IGES | Supplier/customer exchange |
| Assembly | STEP | External collaboration |

## Export Principles
- Validate source doc type before export.
- Ensure file is saved (path exists).
- Build output path deterministically.
- Capture `errors` and `warnings` from Save/SaveAs calls.
- Log result per file.
- Do not overwrite silently in uncontrolled locations.

## Naming Convention (Recommended)
`<PartNumber>_<Revision>_<Config>_<Date>.pdf`
- Keep rules centralized in one helper function.
- Remove invalid filename characters.

## Generic VBA Export Pattern
```vb
Function ExportCurrentModel(swModel As SldWorks.ModelDoc2, ext As String) As Boolean
    Dim outPath As String, errs As Long, warns As Long
    ExportCurrentModel = False
    If swModel Is Nothing Then Exit Function
    If swModel.GetPathName() = "" Then Exit Function

    outPath = Left(swModel.GetPathName(), InStrRev(swModel.GetPathName(), ".")) & ext
    ExportCurrentModel = swModel.Extension.SaveAs(outPath, 0, 0, Nothing, errs, warns)
    If errs <> 0 Then Debug.Print "Export error: " & errs & " warnings: " & warns
End Function
```

## Drawing PDF Notes
- Confirm drawing type.
- Multi-sheet behavior depends on settings/options/API method used.
- Test on drawings with multiple sheets and different sheet sizes.

## DXF/DWG Notes
- Common for sheet metal flat patterns and drawing exports; workflows differ.
- Validate required options for your SOLIDWORKS version.
- Verify geometry/output scale in target system.

## STEP/IGES Notes
- Confirm part/assembly context.
- Consider configuration and appearance/export options per company standard.
- Validate in receiving CAD system.

## Batch Export Safety
- Backup before overwrite.
- Use timestamped log.
- Continue on error, summarize failures.
- Include source full path and output full path in log.

## Version Notes (2014-Now)
- Save/export methods and options objects differ across versions.
- Some APIs/method overloads are version-specific (check `16`).
- Always test on target SOLIDWORKS year/SP.

## Checklist
- [ ] Correct source document type
- [ ] Output folder exists and writable
- [ ] Naming rule applied
- [ ] Errors/warnings captured
- [ ] Output file opened/verified
- [ ] Batch log saved

## Sources
- SOLIDWORKS API Help: `ModelDocExtension::SaveAs` (versioned)
- SOLIDWORKS Help (export options): https://help.solidworks.com/

## Importing Neutral Formats (Counterpart to Export)
The same `SaveAs`/`LoadFile`/`OpenDoc` paths cover import, but quality and options matter:
- **STEP/IGES/Parasolid/ACIS:** choose the format and options that match the supplier; verify units and geometry fidelity after import.
- **3D Interconnect:** for native non-SOLIDWORKS files, confirm whether the target version supports direct insertion vs. conversion.
- **Batch import:** validate each imported file (bodies, units, errors/warnings) and log failures (`20`).
- Confirm import options and supported formats for the target version in the API Help.

## Related Files
- `12-practical-macro-examples.md`
- `20-batch-processing-and-file-automation.md`
- `24-drawing-automation-advanced.md`
- `16-macro-version-updates-2014-to-now.md`
- `43-python-and-external-language-automation.md`
- `46-sheet-metal-and-weldment-cutlist-automation.md`