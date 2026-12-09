# 27 - Assembly Mates and Constraints Automation

## Purpose
Guide safe automation of mates in assemblies (inspection, creation support, modification planning) for company workflows.

## Warning (Read First)
Mate automation can break assemblies quickly. Use on copies, validate selections/references, and log every change.

## Core Objects
- `AssemblyDoc`
- `Mate2` / mate feature interfaces
- `Feature` (mates are features in the tree)
- `Component2` selections/entities

## Typical Use Cases
- Audit existing mates
- Report mate types and errors
- Auto-create simple standard mates in controlled templates
- Replace/suppress problematic mates in batch (advanced, high risk)

## Read-Only Audit Pattern (Recommended Starting Point)
1. Traverse FeatureManager features
2. Identify mate/mate group features
3. Extract mate type/name/suppression state
4. Export report (CSV)

This gives value with low risk.

## Create Mates (High-Level)
- Prefer selecting clear, stable references.
- Use version-appropriate mate APIs (SOLIDWORKS mate API evolved significantly across versions).
- Check return objects for `Nothing` and verify mate status.

## Common Failures
- Wrong selections (face/edge/component ambiguity)
- Hidden component state issues
- Mates created but over-defined/suppressed
- Geometry reference changes after rebuild

## Best Practices
- Start with audit macros before creation macros.
- Use named/reference-stable geometry where possible.
- Rebuild and check mate errors after creation.
- Avoid bulk mate creation on uncontrolled legacy assemblies.

## Version Notes (2014-Now)
- Mate APIs changed a lot (newer mate APIs offer better control in newer versions).
- Older versions may require legacy methods with different signatures.
- Always use version-matched documentation (`16`).

## Checklist
- [ ] Assembly backup created
- [ ] References/selections validated
- [ ] API verified for target SW version
- [ ] Mate creation result checked (`Nothing`/status)
- [ ] Rebuild and mate-error check performed

## Sources
- SOLIDWORKS API Help: mate interfaces (`IMate2`, mate feature data, versioned)
- SOLIDWORKS forums / CADSharp for practical mate automation patterns

## Related Files
- `26-assemblies-components-traversal.md`
- `28-feature-tree-and-feature-data-automation.md`
- `34-performance-large-assemblies-and-reliability.md`
- `16-macro-version-updates-2014-to-now.md`