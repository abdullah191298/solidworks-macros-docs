# 30 - Selection, Geometry, Topology, and Persistent References

## Purpose
Work reliably with selected entities and geometric topology (faces, edges, bodies, features) and use persistent references when macros must locate the same entity across sessions.

## Why This Matters
Recorder macros often depend on unstable selections (`SelectByID2` names/coordinates). Professional macros need robust entity identification.

## Core Objects
- `SelectionMgr` (`ISelectionMgr`)
- `Entity`, `Face2`, `Edge`, `Body2`, `Feature`, `Component2`
- `ModelDocExtension` (selection APIs, persistent IDs)

## Selection Basics
```vb
Dim swSelMgr As SldWorks.SelectionMgr
Set swSelMgr = swModel.SelectionManager
Dim count As Long
count = swSelMgr.GetSelectedObjectCount2(-1)
If count < 1 Then
    MsgBox "Select required entity."
    Exit Sub
End If
```

## Identify Selection Type
- Use `GetSelectedObjectType3(mark, -1)` to inspect type.
- Validate type before casting/using.
- Handle multi-selections explicitly.

## Topology Traversal (Preferred for Robustness)
Instead of selecting by name, traverse model topology:
- Part: bodies -> faces/edges
- Assembly: components -> bodies/faces
- Drawing: views -> referenced model/entities (context-specific)

This is more stable for automation across similar models.

## Persistent References (Recommended for Repeatable Workflows)
Persistent reference IDs (PIDs) can be used to re-locate an entity across SOLIDWORKS sessions in many cases.

### Typical Workflow
1. User selects entity.
2. Macro gets object and its persistent reference ID.
3. Save PID (text/file/property).
4. Later, convert PID back to object/selection.

### Conceptual VBA Pattern
```vb
Dim swSelMgr As SldWorks.SelectionMgr
Set swSelMgr = swModel.SelectionManager
Dim swObj As Object
Set swObj = swSelMgr.GetSelectedObject6(1, -1)

Dim pid As Variant
pid = swModel.Extension.GetPersistReference3(swObj)

' Later:
Dim swObj2 As Object
Set swObj2 = swModel.Extension.GetPersistReference3(pid) ' (check exact API/name/signature by version)
```

> **Important:** Persistent-reference API names/signatures vary by version. Verify exact members in your target SOLIDWORKS API Help (e.g., `GetPersistReference3`, `GetObjectByPersistReference3` / related methods).

## When PIDs Are Useful
- Macros that must reselect the same face/edge after reopen
- Templates where geometry identity must persist
- Inspection/annotation automation

## Limitations / Risks
- Not every entity/reference scenario is equally stable.
- Geometry rebuild/model changes can invalidate references.
- References across configurations/components can be complex.
- Version differences and document type constraints apply.

## Best Practices
- Validate selected object type/count before reading PID.
- Store PID with metadata (document name, config, entity type).
- Handle `Nothing`/empty returns gracefully.
- Prefer topology + rules when possible; use PID when identity persistence is required.

## Common Errors
- No selection
- Wrong selected type
- PID retrieved but not saved/restored correctly
- Assuming PID works after major geometry changes
- Using wrong method signature for target SW version

## Version Notes (2014-Now)
- Persistent reference APIs exist across many versions but method names/signatures and behavior details can differ.
- Use versioned API Help pages and test on target SW year/SP (`16`).

## Checklist
- [ ] Selection count/type validated
- [ ] Topology traversal considered before hard-coded selects
- [ ] PID method names verified for target version
- [ ] PID restore failure handled
- [ ] Tested after reopen/rebuild

## Sources
- SOLIDWORKS API Help (SelectionMgr, ModelDocExtension persistent reference members, versioned): https://help.solidworks.com/
- SOLIDWORKS Example (Use Persistent Reference, VBA): https://help.solidworks.com/2024/english/api/sldworksapi/use_persistent_reference_example_vb.htm
- Codestack SOLIDWORKS API: https://www.codestack.net/solidworks-api/

## Related Files
- `09-solidworks-api-object-model-overview.md`
- `11-working-with-parts-assemblies-and-drawings.md`
- `28-feature-tree-and-feature-data-automation.md`
- `29-sketch-geometry-and-dimensions-automation.md`
- `16-macro-version-updates-2014-to-now.md`
- `47-localization-units-and-naming-robustness.md`