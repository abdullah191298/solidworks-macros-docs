# 21 - Custom Properties, Configurations, and Cut-List Metadata

## Purpose
Automate metadata in SOLIDWORKS files (part/assembly/drawing): custom properties at document level, configuration level, and cut-list level.

## Why This Is Critical in Companies
- BOM accuracy
- drawing title blocks
- ERP/PDM synchronization
- revision/material/weight automation
- batch reporting

## Property Scopes (Know the Difference)

| Scope | Typical use | API entry point |
|---|---|---|
| General/File (document) | Part number, description (global) | `swModel.Extension.CustomPropertyManager("")` |
| Configuration-specific | Revision/weight/variant data per config | `swModel.Extension.CustomPropertyManager(configName)` or `swConfig.CustomPropertyManager` |
| Cut-list item (weldment/sheet metal) | Length, thickness, quantity, cut-list metadata | `swFeature.CustomPropertyManager` on cut-list feature |

## Read/Write General Properties
```vb
Dim swCust As SldWorks.CustomPropertyManager
Set swCust = swModel.Extension.CustomPropertyManager("")

Dim val As String, resolved As String
swCust.Get2 "PartNo", val, resolved
swCust.Add3 "PartNo", swCustomInfoText, "P-001", swCustomPropertyReplaceValue
```

## Read/Write Configuration-Specific Properties
```vb
Dim cfgName As String
cfgName = swModel.GetActiveConfiguration().Name

Dim swCfgCust As SldWorks.CustomPropertyManager
Set swCfgCust = swModel.Extension.CustomPropertyManager(cfgName)
swCfgCust.Add3 "Revision", swCustomInfoText, "A", swCustomPropertyReplaceValue
```

## Traverse Configurations
```vb
Dim names As Variant, i As Long
names = swModel.GetConfigurationNames()
For i = LBound(names) To UBound(names)
    Debug.Print "Config: " & names(i)
Next i
```

## Cut-List Properties (Weldment/Sheet Metal)
Cut-list items are features (e.g., cut list folder). Access each cut-list feature and read its `CustomPropertyManager`.

Key points:
- Iterate features/subfeatures and find cut-list folder features.
- Use the referenced configuration context when needed.
- Cut-list APIs/behavior can vary by version; verify on target SW (`16`).

## Practical Pattern
1. Identify scope (file/config/cut-list)
2. Get correct `CustomPropertyManager`
3. Read existing values (`Get2`/`GetAll*` depending on version)
4. Write/update (`Add3`/`Set2` depending on version/API)
5. Rebuild/save if required
6. Verify in UI

## Common Mistakes
- Writing to file properties when drawing/title block expects configuration properties
- Using wrong configuration name (or active config assumption)
- Not handling missing properties
- Ignoring cut-list folders (sheet metal/weldment data)
- Using newer API methods unavailable on target version

## Version Notes (2014-Now)
- `GetAll`, `GetAll2`, `GetAll3` style API evolution exists; use version-compatible method.
- Some cut-list access patterns differ by version and by feature type.
- Always verify method signatures in versioned API Help (see `16`).

## Checklist
- [ ] Correct property scope selected
- [ ] Configuration name resolved explicitly
- [ ] Cut-list features traversed safely
- [ ] Missing properties handled
- [ ] Changes verified in SOLIDWORKS UI
- [ ] API methods verified for target version

## Sources
- SOLIDWORKS API Help (CustomPropertyManager, versioned): https://help.solidworks.com/
- Codestack - read/write custom properties: https://www.codestack.net/solidworks-api/data-storage/custom-properties/
- Codestack - cut-list properties: https://www.codestack.net/solidworks-api/data-storage/custom-properties/read-component-cutlist/
- CAD Booster - custom properties in SOLIDWORKS API: https://cadbooster.com/how-to-use-custom-properties-in-the-solidworks-api/

## Related Files
- `09-solidworks-api-object-model-overview.md`
- `11-working-with-parts-assemblies-and-drawings.md`
- `22-configuration-driven-automation.md`
- `33-bom-and-engineering-reports.md`
- `16-macro-version-updates-2014-to-now.md`
- `41-equations-global-variables-and-design-tables.md`
- `46-sheet-metal-and-weldment-cutlist-automation.md`