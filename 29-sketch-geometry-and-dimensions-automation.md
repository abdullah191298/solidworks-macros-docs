# 29 - Sketch, Geometry, and Dimensions Automation

## Purpose
Automate sketch creation/editing and dimension-driven model changes safely, with less dependence on recorded `SelectByID2` calls.

## When to Use
- Create parametric geometry programmatically
- Update dimensions from inputs (form/Excel/config)
- Build repeatable feature-creation macros

## Core Objects
- `SketchManager` (`ISketchManager`)
- `ModelDoc2` / `PartDoc`
- `FeatureManager`
- `Sketch`, `SketchSegment`, `SketchPoint`
- `Dimension` / `DisplayDimension` (case-dependent)

## Basic Pattern
1. Validate document type (usually Part)
2. Select or create plane/face reference
3. `InsertSketch` / open sketch
4. Create geometry (lines, circles, rectangles)
5. Add relations/dimensions (when needed)
6. Exit sketch
7. Create feature (Boss/Cut/etc.)
8. Rebuild and verify

## Example: Create Simple Sketch Circle
```vb
Option Explicit
Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swSketchMgr As SldWorks.SketchManager
    Dim swFeatMgr As SldWorks.FeatureManager
    Dim swFeat As SldWorks.Feature

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then MsgBox "Open a part.": Exit Sub
    If swModel.GetType() <> swDocPART Then MsgBox "Part only.": Exit Sub

    Set swSketchMgr = swModel.SketchManager
    Set swFeatMgr = swModel.FeatureManager

    swModel.Extension.SelectByID2 "Front Plane", "PLANE", 0, 0, 0, False, 0, Nothing, 0
    swSketchMgr.InsertSketch True
    swSketchMgr.CreateCircleByRadius 0, 0, 0, 0.05 ' meters (SI)
    swSketchMgr.InsertSketch True

    ' Example feature (verify method/signature for your target SW version)
    Set swFeat = swFeatMgr.FeatureExtrusion2(True, False, False, 0, 0, 0.02, 0, False, False, False, False, 0, 0, False, False, False, False, True, True, True, 0, 0, False)
    swModel.ClearSelection2 True
    swModel.ViewZoomtofit2
End Sub
```

## Units Warning (Critical)
SOLIDWORKS API uses **system units (meters, radians)** by default in many geometry APIs. Do not assume millimeters.
- Convert user inputs explicitly.
- Show units in UI/messages.

## Dimensions: Safer Approach
- Prefer named dimensions/features where stable.
- Resolve dimension objects carefully (selection/context matters).
- After changing dimensions, rebuild and verify.
- Record config-specific behavior.

## Avoid Recorder Fragility
Recorder often creates selection-heavy code. Improve by:
- using explicit references where possible
- checking selection success
- separating geometry creation from feature creation
- validating model state

## Common Errors
- Wrong plane/face selected
- Sketch not active when creating entities
- Units mismatch (mm vs m)
- Feature creation fails due to open contour/profile
- Version-specific signature mismatch in feature methods

## Version Notes (2014-Now)
- `FeatureExtrusion*` and many feature methods are versioned; signatures differ.
- Always check target SW API Help (`16`).
- Test rebuild on target version/SP.

## Checklist
- [ ] Correct part/document active
- [ ] Units converted (meters/radians)
- [ ] Sketch created and closed properly
- [ ] Feature return object checked (`Not Nothing`)
- [ ] Rebuild result verified
- [ ] API signature checked for target version

## Sources
- SOLIDWORKS API Help: `ISketchManager`, `IFeatureManager` (versioned) - https://help.solidworks.com/
- Codestack sketch/feature examples: https://www.codestack.net/solidworks-api/

## Related Files
- `09-solidworks-api-object-model-overview.md`
- `12-practical-macro-examples.md`
- `28-feature-tree-and-feature-data-automation.md`
- `30-selection-geometry-topology-and-persistent-references.md`
- `16-macro-version-updates-2014-to-now.md`