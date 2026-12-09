# 33 - BOM and Engineering Reports

## Purpose
Extract and report engineering data (BOM, properties, metadata, file checks) from parts/assemblies/drawings using macros.

## Typical Reports
- Assembly BOM (part number, description, qty, config)
- Missing custom properties report
- Drawing-to-model property consistency report
- Export success/failure report for batch jobs
- Cut-list summary (sheet metal/weldments)

## Data Sources
- `AssemblyDoc` components (`Component2`)
- Custom properties (file/config/cut-list)
- Drawing tables/views (when needed)
- File system metadata (paths, timestamps)

## BOM Extraction Strategy
1. Validate assembly/drawing context.
2. Traverse components (top-level or recursive, decide intentionally).
3. Resolve quantity (count instances; handle patterns/subassemblies per rule).
4. Read required properties from each component/config.
5. Output to CSV/Excel.
6. Log missing data.

## Simple Report Row Pattern
`Level,ComponentName,Config,PartNumber,Description,Qty,Path,Status`

## Example: Component Loop Skeleton
```vb
Dim comps As Variant
comps = swAssy.GetComponents(True) ' flatten/top-level behavior depends on choice
If IsEmpty(comps) Then Exit Sub

For i = LBound(comps) To UBound(comps)
    Dim c As SldWorks.Component2
    Set c = comps(i)
    ' read config, properties, path, quantity logic
Next i
```

## Quantity and Structure Rules (Define Before Coding)
- Include/exclude suppressed components?
- Include/exclude envelopes?
- Top-level only vs flattened BOM?
- Count sub-assembly as item or its children?
- Which configuration drives part number?

These rules must be documented by the company; code should match them.

## Common Pitfalls
- Double-counting components
- Using wrong configuration properties
- Missing unresolved component models (`GetModelDoc2()` = Nothing)
- Inconsistent property names across templates
- Slow performance on large assemblies

## Best Practices
- Start with read-only reports before write actions.
- Produce a "missing data" report.
- Include source file/config in every row.
- Use CSV for automation and easy review.

## Version Notes (2014-Now)
- Property and BOM-related API behavior may vary by version.
- If using BOM table APIs, verify exact interface/method availability in target version (`16`).

## Checklist
- [ ] BOM/report rules defined
- [ ] Component traversal mode chosen
- [ ] Missing model/property cases handled
- [ ] Output includes path/config/status
- [ ] Tested on small and large assemblies

## Sources
- SOLIDWORKS API Help (Assembly/BOM/CustomPropertyManager, versioned): https://help.solidworks.com/
- Codestack SOLIDWORKS API examples: https://www.codestack.net/solidworks-api/

## Related Files
- `21-custom-properties-configurations-cutlists.md`
- `26-assemblies-components-traversal.md`
- `32-excel-csv-and-external-data-integration.md`
- `34-performance-large-assemblies-and-reliability.md`
- `42-document-manager-api-and-references.md`
- `45-drawing-tables-bom-revision-and-balloons.md`
- `46-sheet-metal-and-weldment-cutlist-automation.md`