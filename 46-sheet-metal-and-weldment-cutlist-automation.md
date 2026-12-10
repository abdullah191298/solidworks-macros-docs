# 46 - Sheet Metal and Weldment Cut-List Automation

## Purpose
Automate sheet metal and weldment workflows: sheet metal parameters, flat patterns, cut-list folders and properties, and DXF/DWG flat-pattern export.

## When to Use
- Export flat patterns to DXF/DWG (single or batch, multi-body).
- Read/write sheet metal parameters (thickness, bend radius, K-factor).
- Read or update weldment/sheet metal cut-list properties.
- Audit cut-list folders across parts.

## When Not to Use
- Generic drawing/export tasks (see `24`, `25`).
- Assembly-level BOM rules without cut lists (see `26`, `33`).

## Mandatory Version Note
Confirm target SOLIDWORKS year/SP and verify `ISheetMetalFeatureData`, `IFlatPatternFeatureData`, and `IBodyFolder` members in that version's Help (see `16-macro-version-updates-2014-to-now.md`).

## Key Objects
- `ISheetMetalFeatureData` — sheet metal definition (thickness, bend radius, bend allowance, K-factor, relief).
- `IFlatPatternFeatureData` — flat pattern feature data.
- `IBodyFolder` — bodies grouped under a folder (including cut-list folders).
- `IFeature` — features; use `GetTypeName2()` for type checks (`SheetMetal`, `FlatPattern`, `CutListFolder`).
- `ICustomPropertyManager` — cut-list properties on the cut-list feature.

## Sheet Metal Parameters
```vb
Dim swFeat As SldWorks.Feature
Set swFeat = swModel.FirstFeature
Do While Not swFeat Is Nothing
    If swFeat.GetTypeName2() = "SheetMetal" Then
        Dim smData As SldWorks.SheetMetalFeatureData
        Set smData = swFeat.GetDefinition()
        ' Read (verify member names on target version):
        ' Debug.Print "Thickness=" & smData.Thickness
        ' Debug.Print "BendRadius=" & smData.BendRadius
        ' Debug.Print "BendAllowanceType=" & smData.BendAllowanceType
        ' Debug.Print "KFactor=" & smData.GetKFactor  ' verify accessor
    End If
    Set swFeat = swFeat.GetNextFeature
Loop
```
> Accessors such as `GetKFactor`/`SetKFactor` and property names vary by version — verify in the target Help.

## Flat Pattern
- The flat pattern is a feature (`GetTypeName2() = "FlatPattern"`); sheet metal parts may have it suppressed/unsuppressed.
- Reading the flat pattern may leave the part flattened. **Always restore state** after a flat read (suppress the flat pattern again) and rebuild.
- Toggling suppression changes the model; operate on copies and verify folded state afterward.

```vb
' Conceptual: find the flat-pattern feature and toggle suppression state.
' Find feature with GetTypeName2() = "FlatPattern"
' feature.SetSuppression2 swThisConfiguration, swAllConfiguration, Nothing, Nothing
' swModel.EditRebuild3
```

## Cut-List Folder Traversal
Cut lists (weldments, sheet metal bodies) appear as `CutListFolder` features with nested `BodyFolder`.
```vb
Function GetCutListBodies(swModel As SldWorks.ModelDoc2) As Variant
    Dim swFeat As SldWorks.Feature
    Dim result() As Object
    Dim n As Long
    Set swFeat = swModel.FirstFeature
    Do While Not swFeat Is Nothing
        If swFeat.GetTypeName2() = "CutListFolder" Then
            Dim swBodyFolder As SldWorks.BodyFolder
            Set swBodyFolder = swFeat.GetSpecificFeature2()
            If Not swBodyFolder Is Nothing Then
                Dim bodies As Variant
                bodies = swBodyFolder.GetBodies()
                ' process bodies(bodies) and/or the cut-list feature properties
            End If
        End If
        Set swFeat = swFeat.GetNextFeature
    Loop
End Function
```
> Confirm `GetSpecificFeature2`/`GetBodies` names and return types for the target version.

## Cut-List Properties
Cut-list items are features; read/write their properties via `CustomPropertyManager` on the feature.
```vb
Dim swCutCust As SldWorks.CustomPropertyManager
Set swCutCust = swCutFeat.CustomPropertyManager
' swCutCust.Add3 "Description", swCustomInfoText, "Bracket", swCustomPropertyReplaceValue
```
See `21` for the property-scope differences (file/config/cut-list).

## Export Flat Pattern to DXF/DWG
1. Identify the body/configuration to export.
2. Ensure the flat pattern is available (unsuppressed as needed).
3. Export via `ModelDocExtension::SaveAs` to `.dxf`/`.dwg`.
4. Restore suppression state and log the result.
```vb
Dim errs As Long, warns As Long
' swModel.Extension.SaveAs outDxfPath, 0, 0, Nothing, errs, warns
```
For multi-body parts, export each body to its own file and include body name/material in the filename.

## Multi-Body & Configurations
- Process each body/config explicitly; do not assume one body.
- Include material/thickness in output naming for manufacturing.
- Restore the original configuration and flat state after the run.

## Common Pitfalls
- Leaving the part flattened after a flat read (later features land after the flat pattern).
- Assuming a single body (multi-body sheet metal/weldments).
- Editing cut-list properties on the wrong scope (file vs cut-list).
- Suppressing/unsuppressing without a rebuild or state restore.
- Hard-coded feature names; prefer `GetTypeName2()`.

## Version Notes (2014-Now)
- Sheet metal/flat pattern interfaces and cut-list behaviors differ across versions.
- Body folder / cut-list traversal patterns can vary by feature type and release.
- Verify on the target version/SP before production. See `16`.

## Test Checklist
- [ ] Target version/SP confirmed; sheet metal/flat APIs verified
- [ ] Read sheet metal parameters correctly
- [ ] Flat pattern read restores folded state
- [ ] Cut-list folders traversed (multi-body)
- [ ] Cut-list properties read/written
- [ ] DXF/DWG export verified in a receiving system
- [ ] Original config/flat state restored

## Sources (Official)
- SOLIDWORKS API Help (`ISheetMetalFeatureData`, `IFlatPatternFeatureData`, versioned): https://help.solidworks.com/

## Sources (Community / Cross-check)
- Find cut-list item from the sheet metal flat pattern (Codestack): https://www.codestack.net/solidworks-api/document/sheet-metal/get-body-flat-pattern
- Colorize cut-list items (Codestack): https://www.codestack.net/solidworks-api/document/cut-lists/colorize-cut-lists

## Related Files
- `21-custom-properties-configurations-cutlists.md`
- `25-export-workflows-pdf-dxf-dwg-step-iges.md`
- `28-feature-tree-and-feature-data-automation.md`
- `34-performance-large-assemblies-and-reliability.md`
- `16-macro-version-updates-2014-to-now.md`
