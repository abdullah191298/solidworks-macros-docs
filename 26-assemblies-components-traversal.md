# 26 - Assemblies: Components Traversal and Management

## Purpose
Automate assembly workflows: traverse components, read properties/configs, detect states, and perform safe bulk actions.

## Core Objects
- `AssemblyDoc`
- `Component2`
- `Configuration`
- `ModelDoc2` (component model)

## Basic Component Traversal
```vb
Dim swAssy As SldWorks.AssemblyDoc
Set swAssy = swModel
Dim comps As Variant
comps = swAssy.GetComponents(False) ' top-level

Dim i As Long
If Not IsEmpty(comps) Then
    For i = LBound(comps) To UBound(comps)
        Dim c As SldWorks.Component2
        Set c = comps(i)
        Debug.Print c.Name2 & " | " & c.ReferencedConfiguration
    Next i
End If
```

## Recursive Traversal (Sub-assemblies)
Use `GetChildren()` recursively to walk full assembly tree.

```vb
Sub WalkComp(comp As SldWorks.Component2)
    Dim kids As Variant, i As Long
    kids = comp.GetChildren()
    If IsEmpty(kids) Then Exit Sub
    For i = LBound(kids) To UBound(kids)
        Dim c As SldWorks.Component2
        Set c = kids(i)
        Debug.Print c.Name2
        WalkComp c
    Next i
End Sub
```

## Common Tasks
- Export BOM-like component lists
- Check unresolved/suppressed components
- Read custom properties from component models
- Bulk hide/show or suppress/unsuppress (with caution)
- Find components by name/path/config

## Component State Checks
Check states before acting:
- suppressed?
- resolved/lightweight?
- excluded from BOM?
- envelope?

API members vary by version; verify in target SW help.

## Risks
- Large assemblies are slow; avoid repeated model loading when possible.
- `GetModelDoc2()` may return `Nothing` for lightweight/unresolved components.
- Name parsing is fragile (`Name2` includes instance/config patterns).

## Best Practices
- Log full component path.
- Handle `Nothing` and empty arrays.
- Skip problematic components but continue batch (with log).
- Test on assemblies with sub-assemblies and patterns.

## Version Notes (2014-Now)
- Component APIs have method versioning and behavior differences.
- Lightweight/resolved behavior changed over years; test on target version.

## Checklist
- [ ] Assembly doc validated
- [ ] Top-level/recursive traversal chosen intentionally
- [ ] `Nothing`/`IsEmpty` handled
- [ ] Component state checks included
- [ ] Performance tested on large assembly

## Sources
- SOLIDWORKS API Help: `IAssemblyDoc`, `IComponent2` (versioned)
- Codestack assembly traversal examples: https://www.codestack.net/solidworks-api/

## Advanced Assembly Operations (Brief)
Beyond traversal, these assembly operations are commonly automated but need care:
- **Patterns (linear/circular/feature-driven):** create/read component patterns; validate instance counts.
- **Replace Components:** swap a component while preserving mates where possible; test on a copy.
- **Mirror Components:** mirror about a plane; watch orientation and new files.
- **SpeedPak:** reduce loaded geometry for performance; confirm what stays accessible.
- **Large Design Review / Selective Loading:** faster open modes; some API operations are unavailable while in these modes — verify for the target version.
- **Reference management:** use `42` (Document Manager) for rename/replace audits without opening the assembly.

Always operate on copies for destructive assembly operations and re-verify mates/positions afterward.

## Related Files
- `11-working-with-parts-assemblies-and-drawings.md`
- `27-assembly-mates-automation.md`
- `33-bom-and-engineering-reports.md`
- `34-performance-large-assemblies-and-reliability.md`
- `42-document-manager-api-and-references.md`