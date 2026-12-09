# 32 - Excel, CSV, and External Data Integration

## Purpose
Integrate SOLIDWORKS macros with Excel/CSV and other external data sources for imports, exports, reports, and parameter-driven automation.

## Common Company Use Cases
- Export BOM/custom properties to Excel/CSV
- Read part numbers/revisions from Excel and write to SOLIDWORKS
- Batch update metadata from a spreadsheet
- Generate QA reports

## Integration Options

| Option | Pros | Cons |
|---|---|---|
| CSV (text) | Simple, robust, version-friendly | No formatting/multiple sheets |
| Excel via COM automation | Familiar format, rich output | Requires Excel, slower, COM pitfalls |
| Excel file via libraries (external tools) | Powerful in .NET add-ins | More setup than VBA macro |

## CSV Pattern (Recommended for Automation)
- Easy to log and diff in Git.
- Works well for batch outputs.

```vb
Sub WriteCsvLine(filePath As String, lineText As String)
    Dim f As Integer: f = FreeFile
    Open filePath For Append As #f
    Print #f, lineText
    Close #f
End Sub
```

## Excel COM (VBA) Pattern
```vb
Dim xlApp As Object, xlWb As Object, xlWs As Object
Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False
Set xlWb = xlApp.Workbooks.Open("C:\Data\props.xlsx")
Set xlWs = xlWb.Sheets(1)

Dim partNo As String
partNo = CStr(xlWs.Cells(2, 1).Value)

xlWb.Close False
xlApp.Quit
Set xlWs = Nothing: Set xlWb = Nothing: Set xlApp = Nothing
```

## Data Validation Rules
- Validate headers/columns before import.
- Trim strings and normalize case where needed.
- Handle empty rows/cells.
- Confirm file exists and is not locked.
- Log row number on failure.

## Mapping Strategy
Create an explicit mapping table:
- Excel column -> SOLIDWORKS property/config/target
- data type
- required/optional
- default value

This prevents silent bad imports.

## Common Errors
- Excel process left running (missing `Quit`/cleanup)
- Locale issues (decimal separator, date format)
- Wrong sheet/index
- Overwriting properties with blank cells
- File locked by another user

## Best Practices
- Prefer CSV for machine-to-machine batch jobs.
- For Excel COM, always close workbook and quit app in all exit paths.
- Backup SOLIDWORKS files before bulk writes.
- Use dry-run mode (report only) before apply mode.

## Version Notes (2014-Now)
- SOLIDWORKS API side: verify property/config methods for target version (`16`).
- Office/Excel versions can affect COM behavior; test on company environment.

## Checklist
- [ ] Input file format validated (CSV/Excel)
- [ ] Column mapping documented
- [ ] Dry-run tested
- [ ] Backup created before bulk update
- [ ] Errors logged with row/file context
- [ ] Excel COM objects cleaned up

## Sources
- Microsoft VBA Excel automation: https://learn.microsoft.com/en-us/office/vba/api/overview/excel
- SOLIDWORKS API Help (CustomPropertyManager, versioned): https://help.solidworks.com/
- Codestack data/property examples: https://www.codestack.net/solidworks-api/

## Related Files
- `20-batch-processing-and-file-automation.md`
- `21-custom-properties-configurations-cutlists.md`
- `31-userforms-and-user-input-validation.md`
- `33-bom-and-engineering-reports.md`
- `16-macro-version-updates-2014-to-now.md`