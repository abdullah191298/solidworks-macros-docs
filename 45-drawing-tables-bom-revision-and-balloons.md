# 45 - Drawing Tables: BOM, Revision, and Balloons

## Purpose
Automate drawing table content and annotation: Bill of Materials (BOM) tables, revision tables, balloons, and general/hole/weldment tables using the SOLIDWORKS API.

## When to Use
- Insert or update a BOM table and balloons on a drawing.
- Add/verify revision table rows.
- Read table data for reports/audits.
- Check that a drawing has a BOM before release.

## When Not to Use
- Model-side BOM rules that belong in assembly traversal (`26`, `33`).
- Pure metadata edits without tables (`21`).

## Mandatory Version Note
Confirm target SOLIDWORKS year/SP and verify `ITableAnnotation` family members, `InsertBOMTable*`, and `InsertBOMBalloon2` signatures in that version's API Help (see `16-macro-version-updates-2014-to-now.md`).

## Table Annotation Hierarchy
All table types share `ITableAnnotation`. Specific interfaces add behavior:

| Interface | Table type |
|---|---|
| `ITableAnnotation` | Base: cells, rows/columns, format |
| `IBomTableAnnotation` | Bill of Materials |
| `IGeneralTableAnnotation` | General table |
| `IRevisionTableAnnotation` | Revision table |
| `IHoleTableAnnotation` | Hole table |
| `IWeldmentCutListAnnotation` | Weldment cut list |

Access a table through a drawing view (`IView::GetTableAnnotations`), through a model-doc extension, or via its feature in the tree (`BomFeat`, etc.).

## Pre-flight Checks
```vb
If swModel Is Nothing Then MsgBox "No document.": Exit Sub
If swModel.GetType() <> swDocDRAWING Then MsgBox "Open a drawing.": Exit Sub
If swModel.GetPathName() = "" Then MsgBox "Save the drawing first.": Exit Sub
```

## Detect Existing BOM Tables
Two complementary checks:
1. **Table annotations:** scan the sheet/view for `BillOfMaterials` tables.
2. **Feature tree:** scan features for type `BomFeat`.
```vb
Dim swFeat As SldWorks.Feature
Set swFeat = swModel.FirstFeature
Do While Not swFeat Is Nothing
    If swFeat.GetTypeName2() = "BomFeat" Then
        Debug.Print "BOM feature: " & swFeat.Name
    End If
    Set swFeat = swFeat.GetNextFeature
Loop
```

## Insert a BOM Table
Use the view method to insert a BOM table, then capture the returned annotation.
```vb
' Simplifies the official example; verify all parameters for your version.
Dim swView As SldWorks.View
' Set swView = <target drawing view>

Dim anchorType As Long:  anchorType = swBOMConfigurationAnchor_TopLeft
Dim bomType As Long:     bomType = swBomType_Indented
Dim template As String:  template = "C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\lang\english\bom-standard.sldbomtbt"

Dim swBomAnn As SldWorks.BomTableAnnotation
' Set swBomAnn = swView.InsertBOMTable6(False, 0.4, 0.3, anchorType, bomType, "", template, False, swNumberingType_Detailed, True, True, True)
```
> `InsertBOMTable6` (and later variants) parameter lists change between versions — confirm in the target Help before use.

## Insert a BOM Balloon
```vb
Dim swExt As SldWorks.ModelDocExtension
Set swExt = swModel.Extension

Dim opts As SldWorks.BalloonOptions
Set opts = swExt.CreateBalloonOptions()
opts.Style = swBalloonStyle_e.swBS_Circular
opts.QuantityDenotationText = "PLACES"
opts.ItemNumberStart = 1
opts.ItemNumberIncrement = 1

Dim swNote As SldWorks.Note
Set swNote = swExt.InsertBOMBalloon2(opts)
If Not swNote Is Nothing Then Debug.Print "Balloon: " & swNote.GetName()
```
> Verify `CreateBalloonOptions` / `InsertBOMBalloon2` names and option properties for the target version.

## Revision Table
- Find the `IRevisionTableAnnotation` (via view/table traversal).
- Add rows and set revision text/date using the revision table methods available in your version.
- Keep revision data consistent with custom properties (`21`).

## Read / Update Cell Data
Tables expose row/column counts and cell text. Use counts to bound loops and read cell text safely.
```vb
' Conceptual: verify exact member names (e.g., GetText/Text/SetCellText) per version.
' Dim r As Long, c As Long
' For r = 0 To swTable.RowCount - 1
'     For c = 0 To swTable.ColumnCount - 1
'         Debug.Print swTable.Text(r, c)
'     Next c
' Next r
```

## Reporting
- Export BOM/table rows to CSV/Excel for QA (`32`, `33`).
- Log item number, part number, quantity, config, and status.
- Flag missing/blank cells as a "data gaps" report.

## Common Pitfalls
- Assuming one sheet/one BOM (multi-sheet drawings).
- Drifted anchors → tables off the sheet.
- Editing the wrong note/annotation instance.
- Using a newer `InsertBOMTable*` overload on an older version.
- Reading tables before the drawing is saved/updated (stale data).
- Hard-coding template paths that differ per install/language.

## Version Notes (2014-Now)
- `InsertBOMTable*`, `InsertBOMBalloon2`, and `IRevisionTableAnnotation` members evolve across releases.
- Number/formatting enums (`swBalloonStyle_e`, `swNumberingType_e`) can gain values; verify.
- VSTA/C# uses the same object model; confirm interop availability for the target year. See `16`.

## Test Checklist
- [ ] Target version/SP confirmed; table APIs verified
- [ ] BOM detection works on a drawing with/without a BOM
- [ ] Inserted BOM table + balloon correctly
- [ ] Revision row added/verified
- [ ] Cell read/update tested (if used)
- [ ] Multi-sheet drawing handled
- [ ] Errors/warnings and missing data logged

## Sources (Official)
- Insert and Show BOM Table and BOM Balloon Example (VBA): https://help.solidworks.com/2027/english/api/sldworksapi/Insert_and_Show_BOM_Table_and_BOM_Balloon_Example_VB.htm (مرجع مستقبلي - تحقق من توفره)
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/

## Sources (Community / Cross-check)
- Tables (BOM, General, Revision) automation (Codestack): https://www.codestack.net/solidworks-api/document/tables
- Check drawing BOM availability (VBA checks): https://thetechthinker.com/check-solidworks-drawing-bom-availability-vba

## Related Files
- `24-drawing-automation-advanced.md`
- `21-custom-properties-configurations-cutlists.md`
- `32-excel-csv-and-external-data-integration.md`
- `33-bom-and-engineering-reports.md`
- `16-macro-version-updates-2014-to-now.md`
