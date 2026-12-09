# 09 - SOLIDWORKS API Object Model Overview

## Purpose
Explain the main SOLIDWORKS API objects used in macros and how they relate to each other, so you can navigate the API confidently and avoid "wrong object/context" errors.

## Core Object Hierarchy
A common macro flow looks like this:

`SldWorks` (application) -> `ModelDoc2` (active document) -> managers/objects (features, selections, sketches, etc.)

This is the mental model to keep while reading code or API Help.

## Key Objects

### `SldWorks` (Application)
- Entry point to SOLIDWORKS.
- Used to access the active document, open files, create new documents, and control application-level behavior.
- In VBA macros, typically: `Set swApp = Application.SldWorks`

### `ModelDoc2` (Document)
- Represents the active model document (part, assembly, or drawing).
- Provides common document operations (save, title/path, parameter access, extension/manager access).
- Common check: `If swModel Is Nothing Then ...`

### Document-Specific Interfaces
- `PartDoc` for parts
- `AssemblyDoc` for assemblies
- `DrawingDoc` for drawings

Use these when you need document-type-specific functionality. Always cast/use them only after checking `GetType()`.

### Common Managers and Objects
- **`ModelDocExtension` (`Extension`)**: extension APIs (save/export options, selections, custom properties access, etc.)
- **`SelectionMgr`**: inspect current selections and selected objects.
- **`FeatureManager`**: create and manage features.
- **`SketchManager`**: create and edit sketches.
- **`Feature`**: represents a feature in the FeatureManager tree.
- **`ConfigurationManager` / `Configuration`**: access configuration-specific data.
- **`CustomPropertyManager`**: read/write custom properties.
- **`View` / `Sheet` (Drawings)**: drawing views and sheets.
- **`Component2` (Assemblies)**: assembly components.

## Document Type Checks
Always confirm document type before using type-specific APIs.

```vb
Dim docType As Long
docType = swModel.GetType() ' 1 = Part, 2 = Assembly, 3 = Drawing
```

Typical constants:
- `swDocPART = 1`
- `swDocASSEMBLY = 2`
- `swDocDRAWING = 3`

## Example: Accessing Common Objects

```vb
Option Explicit

Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swSelMgr As SldWorks.SelectionMgr
    Dim swFeatMgr As SldWorks.FeatureManager
    Dim swExt As SldWorks.ModelDocExtension

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "No active document."
        Exit Sub
    End If

    Set swSelMgr = swModel.SelectionManager
    Set swFeatMgr = swModel.FeatureManager
    Set swExt = swModel.Extension

    MsgBox "Selection count: " & swSelMgr.GetSelectedObjectCount2(-1)
End Sub
```

## Access Rules (Direct vs Indirect)
- Some objects are obtained directly from `SldWorks` or `ModelDoc2`.
- Many objects are obtained indirectly (from another object) and only make sense in context.
- In API Help, use the object/member page and access diagram/model map to see how to reach an interface.

## Practical Navigation Patterns

### Pattern A: App -> Active Doc -> FeatureManager
Use for feature creation/traversal.

### Pattern B: App -> Active Doc -> SelectionMgr
Use for macros that operate on preselected entities.

### Pattern C: App -> Active Doc -> Extension -> CustomPropertyManager
Use for metadata/property automation.

### Pattern D: App -> Active Doc -> DrawingDoc -> Sheet/View
Use for drawing exports and drawing automation.

## Common Mistakes
- Calling drawing-only members on a part/assembly.
- Using `SelectionMgr` without validating selection count/type.
- Assuming `ActiveDoc` exists.
- Forgetting to get `ModelDocExtension` when needed.
- Using an API member not available in the target SOLIDWORKS version.

## Tips
- Use early binding (SOLIDWORKS type library reference) to get IntelliSense and compile-time checks.
- Read the API Help page for the exact interface before using a method.
- Check API availability for your target SOLIDWORKS version (2014-now) before using any member.
- Keep document type and context in mind (active config, active sheet, selected entity, etc.).
- Use the API Access Diagram / object model pages in SOLIDWORKS Help to discover valid paths.

## Sources (Official / Trusted)
- SOLIDWORKS API Object Model Overview: `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_API_Object_Model_Overview.htm`
- SOLIDWORKS API Namespace (sldworks): `https://help.solidworks.com/<year>/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks_namespace.html`
- SOLIDWORKS Help portal: https://help.solidworks.com/

## Related Files
- `03-programming-fundamentals-and-solidworks-interaction.md`
- `10-vba-essentials-for-solidworks-macros.md`
- `11-working-with-parts-assemblies-and-drawings.md`
- `12-practical-macro-examples.md`
- `16-macro-version-updates-2014-to-now.md`