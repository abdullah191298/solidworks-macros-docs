# 28 - Feature Tree Traversal and Feature Data Automation

## Purpose
Safely read and modify features by traversing the FeatureManager tree, with version-aware and context-aware checks.

## Core Objects
- `ModelDoc2` (`FirstFeature`)
- `Feature` (`GetNextFeature`, `GetFirstSubFeature`, `GetTypeName2`, `Name`)
- Feature data interfaces (e.g., extrude, fillet, cut-list related) depending on task

## Basic Traversal
```vb
Dim swFeat As SldWorks.Feature
Set swFeat = swModel.FirstFeature
Do While Not swFeat Is Nothing
    Debug.Print swFeat.Name & " [" & swFeat.GetTypeName2() & "]"
    Set swFeat = swFeat.GetNextFeature
Loop
```

## Traversing Subfeatures
Some features contain subfeatures (folders, cut lists, mates/groups). Use `GetFirstSubFeature()` / `GetNextSubFeature()`.

## Typical Use Cases
- Audit model structure
- Find features by type/name pattern
- Suppress/unsuppress selected feature classes (carefully)
- Read custom properties from cut-list folder features
- Locate sketch/feature ownership

## Read vs Modify
- **Read-only traversal** is low risk and great for audits.
- **Modify feature data** requires understanding feature-specific interfaces and version differences.

## Common Pitfalls
- Assuming feature names are stable across models/languages/templates
- Ignoring subfeatures
- Modifying features without checking suppression/state
- Using wrong feature data type for feature

## Safer Matching Strategy
- Match by `GetTypeName2()` + additional checks
- Avoid hard-coded display names when possible
- Log what was matched and changed

## Version Notes (2014-Now)
- Feature type names/data interfaces can vary by version and feature type.
- Some feature APIs are added in newer versions only (check Availability in `16`).

## Checklist
- [ ] Traversal covers subfeatures if needed
- [ ] Feature type checks used
- [ ] No blind name-based assumptions
- [ ] Changes logged
- [ ] Tested on multiple models

## Sources
- SOLIDWORKS API Help: `IFeature`, `FeatureManager` (versioned)
- Codestack feature traversal examples: https://www.codestack.net/solidworks-api/

## Related Files
- `09-solidworks-api-object-model-overview.md`
- `21-custom-properties-configurations-cutlists.md`
- `29-sketch-geometry-and-dimensions-automation.md`
- `16-macro-version-updates-2014-to-now.md`