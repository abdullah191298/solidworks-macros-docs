# 11 - Working with Parts, Assemblies, and Drawings

## Purpose
Explain key differences when automating Parts, Assemblies, and Drawings with SOLIDWORKS macros, including safe checks, common APIs, and practical workflows.

## Mandatory Context Check
Before any document-specific operation:
1. Confirm target SOLIDWORKS version (see `16`).
2. Confirm an active document exists.
3. Confirm document type (`Part`, `Assembly`, or `Drawing`).

## Document Type Identification
Use `ModelDoc2.GetType()`:
- `1` = Part (`swDocPART`)
- `2` = Assembly (`swDocASSEMBLY`)
- `3` = Drawing (`swDocDRAWING`)

```vb
Dim docType As Long
docType = swModel.GetType()
```

Always check type before calling type-specific APIs.

## Parts (`PartDoc`)
**Typical automation tasks:**
- Read/write custom properties
- Traverse features and sketches
- Export to STEP/IGES/STL/PDF (as applicable)
- Change dimensions/parameters (carefully)
- Create geometry/features (when robustly designed)

**Common objects:** `PartDoc`, `Feature`, `FeatureManager`, `SketchManager`, `ModelDocExtension`, `CustomPropertyManager`, `Body2`

**Example guard:**
```vb
If swModel.GetType() <> swDocPART Then
    MsgBox "Open a part document."
    Exit Sub
End If
Set swPart = swModel
```

**Common pitfalls:**
- Assuming a feature name exists in every part
- Running drawing-only export logic on a part
- Modifying dimensions without checking units/configuration

## Assemblies (`AssemblyDoc`)
**Typical automation tasks:**
- Traverse components (including sub-assemblies)
- Read component configurations and properties
- Suppress/unsuppress or show/hide components
- Collect BOM-related data
- Export assembly formats (STEP/parasolid etc.)

**Common objects:** `AssemblyDoc`, `Component2`, `Configuration`, `FeatureManager`, `ModelDocExtension`

**Example: get top-level components**
```vb
Dim swAssy As SldWorks.AssemblyDoc
Dim comps As Variant
Set swAssy = swModel
comps = swAssy.GetComponents(False) ' False = top-level only
```

**Common pitfalls:**
- Not handling empty component arrays (`IsEmpty`)
- Forgetting sub-assemblies when traversing recursively
- Assuming a component is resolved
- Performance issues on large assemblies

## Drawings (`DrawingDoc`)
**Typical automation tasks:**
- Export PDF/DWG/DXF
- Iterate sheets and views
- Read/write title block or custom properties
- Add notes/annotations
- Check drawing sheet/view consistency

**Common objects:** `DrawingDoc`, `Sheet`, `View`, `ModelDocExtension`, `Note`

**Example guard:**
```vb
If swModel.GetType() <> swDocDRAWING Then
    MsgBox "Open a drawing document."
    Exit Sub
End If
Set swDraw = swModel
```

**Common pitfalls:**
- Assuming there is only one sheet
- Using model-only APIs without getting referenced model
- Exporting before save (no path)
- Wrong active sheet/view assumptions

## Safe Pattern: Branch by Document Type

```vb
Select Case swModel.GetType()
    Case swDocPART      ' 1
        ' Part logic
    Case swDocASSEMBLY  ' 2
        ' Assembly logic
    Case swDocDRAWING   ' 3
        ' Drawing logic
    Case Else
        MsgBox "Unsupported document type."
End Select
```

## Choosing the Right API by Document Type

| Need | Part | Assembly | Drawing |
|---|---|---|---|
| Custom properties | Yes | Yes | Yes |
| Traverse features | Yes | Sometimes (assembly features) | Limited relevance |
| Traverse components | No | Yes | No (but views reference models) |
| Sheets/views | No | No | Yes |
| Export PDF | Possible (drawing-dependent workflows) | Possible | Common |
| Geometry/body traversal | Common | Sometimes | Rare |

## Version Compatibility Notes
- Some methods have versioned names/signatures (e.g., methods ending in numbers).
- Always verify the selected method exists in the target SOLIDWORKS version (2014-now).
- Use the versioned API Help for the same year as the target install (`16`, `01`).

## Testing Checklist by Document Type
- [ ] Part macro tested on a simple part and a feature-rich part
- [ ] Assembly macro tested on small and larger assembly
- [ ] Drawing macro tested on multi-sheet drawing
- [ ] Wrong-document-type case shows friendly message
- [ ] No-document-open case handled

## Related Files
- `08-running-editing-and-saving-macros.md`
- `09-solidworks-api-object-model-overview.md`
- `12-practical-macro-examples.md`
- `14-debugging-testing-and-common-errors.md`
- `16-macro-version-updates-2014-to-now.md`