# 24 - Drawing Automation (Advanced)

## Purpose
Automate SOLIDWORKS drawing tasks professionally: sheet/view management, notes/title block data, rebuild/update, and export-ready workflows.

## Common Company Tasks
- Fill title blocks from model/custom properties
- Export drawing sheets to PDF/DXF
- Update notes/revision tables (where API-supported)
- Check drawing before release
- Batch process drawing folders

## Core Objects
- `DrawingDoc`, `Sheet` (`ISheet`), `View` (`IView`)
- `ModelDocExtension`, `CustomPropertyManager`
- `Note`, `TableAnnotation` (as needed)

## Pre-flight Checks
```vb
If swModel Is Nothing Then MsgBox "No document.": Exit Sub
If swModel.GetType() <> swDocDRAWING Then MsgBox "Open a drawing.": Exit Sub
If swModel.GetPathName() = "" Then MsgBox "Save drawing first.": Exit Sub
```

## Iterate Sheets
```vb
Dim sheetNames As Variant, i As Long
sheetNames = swDraw.GetSheetNames()
For i = LBound(sheetNames) To UBound(sheetNames)
    Debug.Print "Sheet: " & sheetNames(i)
Next i
```

## Activate Sheet and Access Views
```vb
Dim ok As Boolean
ok = swDraw.ActivateSheet(sheetNames(0))
Dim swView As SldWorks.View
Set swView = swDraw.GetFirstView ' sheet format view
Set swView = swView.GetNextView  ' first drawing view
Do While Not swView Is Nothing
    Debug.Print swView.Name, swView.Type
    Set swView = swView.GetNextView
Loop
```

## Update Title Block / Properties Strategy
- Prefer **custom properties** linked to notes/title blocks over hard-coded note text edits.
- Use model properties + drawing properties consistently.
- For batch changes, log each drawing and property result.

## Export Drawing
Use `ModelDocExtension.SaveAs` or version-appropriate save APIs; capture `errors` and `warnings`.
- PDF for release
- DXF/DWG for manufacturing (validate sheet/options)

## Common Pitfalls
- Assuming active sheet is target sheet
- Not handling multi-sheet drawings
- Editing wrong note instance
- Exporting unsaved drawing (no path)
- Version differences in save/export options

## Version Notes (2014-Now)
- Drawing/table/note APIs evolve across versions. Verify member availability/signature.
- Export option objects/method overloads may differ; use target version docs (`16`).

## Checklist
- [ ] Drawing doc validated
- [ ] Sheet/view loop tested on multi-sheet drawing
- [ ] Property-driven title block preferred
- [ ] Export errors/warnings captured
- [ ] Tested on production-like drawing

## Sources
- SOLIDWORKS API Help: `IDrawingDoc`, `ISheet`, `IView` (versioned)
- Codestack drawing examples: https://www.codestack.net/solidworks-api/

## Related Files
- `11-working-with-parts-assemblies-and-drawings.md`
- `12-practical-macro-examples.md`
- `21-custom-properties-configurations-cutlists.md`
- `25-export-workflows-pdf-dxf-dwg-step-iges.md`
- `45-drawing-tables-bom-revision-and-balloons.md`