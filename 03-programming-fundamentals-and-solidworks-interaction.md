# 03 - Programming Fundamentals and How Macros Interact with SOLIDWORKS

## Purpose
Explain the basic programming concepts needed to understand and write SOLIDWORKS macros, and how VBA/VSTA code interacts with the SOLIDWORKS API.

## Programming Fundamentals (VBA)

### 1. Variables and Types
Variables store data (objects, numbers, text, etc.). In SOLIDWORKS macros, you commonly store API objects.

> **Reference required:** Before using `SldWorks.*` types or constants such as `swDocPART`, add the version-matched SOLIDWORKS Type Library in the VBA editor (`Tools > References`).

```vb
Option Explicit

Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim filePath As String
Dim errors As Long
Dim warnings As Long
```

Use `Option Explicit` at the top of modules to force variable declaration and reduce bugs.

### 2. Object Assignment (`Set`)
Use `Set` when assigning object references.

```vb
Set swApp = Application.SldWorks
Set swModel = swApp.ActiveDoc
```

If you forget `Set` for objects, VBA may throw errors or behave unexpectedly.

### 3. Control Flow
- `If...Then...Else` for decisions
- `For...Next` / `For Each...Next` for repetition
- `Do While...Loop` for conditional loops
- `Select Case` for multiple conditions

### 4. Procedures
- `Sub` performs an action (most macros start with `Sub main()`).
- `Function` returns a value (useful for reusable checks/helpers).

```vb
Function HasActiveDoc(swModel As SldWorks.ModelDoc2) As Boolean
    HasActiveDoc = Not swModel Is Nothing
End Function
```

### 5. Error Handling
Basic pattern:

```vb
Sub main()
    On Error GoTo ErrHandler
    ' Macro logic here
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub
```

For production macros, combine runtime error handling with guard clauses (pre-checks).

### 6. Early Binding vs Late Binding (VBA)
- **Early binding** (recommended for development): set references to SOLIDWORKS type libraries in VBA (`Tools > References`). Gives IntelliSense and compile checks.
- **Late binding**: uses `Object` and `CreateObject/GetObject` patterns in some cases. More flexible but less compile-time safety.

In SOLIDWORKS VBA macros, early binding is usually preferred.

## How Macros Interact with SOLIDWORKS
SOLIDWORKS exposes a COM-based API. A macro connects to SOLIDWORKS, gets the active document, then calls API methods/properties.

### Core Interaction Pattern
1. **Connect to SOLIDWORKS**
   - `Set swApp = Application.SldWorks`
2. **Get the active document**
   - `Set swModel = swApp.ActiveDoc`
3. **Validate context**
   - Document exists? Correct type? Required selection exists?
4. **Get managers/objects**
   - `SelectionManager`, `FeatureManager`, `SketchManager`, `Extension`, etc.
5. **Perform actions**
   - Read/modify features, properties, views, components, etc.
6. **Handle errors and finish safely**
   - Show clear messages and restore settings if changed.

## Minimal Example (Safe Start)

```vb
Option Explicit

Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active document. Please open a part, assembly, or drawing.", vbExclamation
        Exit Sub
    End If

    MsgBox "Active document: " & swModel.GetTitle(), vbInformation
End Sub
```

## Practical Example: Check Document Type Before Action

```vb
Dim docType As Long
docType = swModel.GetType() ' 1 = Part, 2 = Assembly, 3 = Drawing

Select Case docType
    Case swDocPART
        ' Part code
    Case swDocASSEMBLY
        ' Assembly code
    Case swDocDRAWING
        ' Drawing code
    Case Else
        MsgBox "Unsupported document type."
End Select
```

## How This Changes for VSTA (.NET Macros)
The same SOLIDWORKS object model is used, but syntax differs (C# or VB.NET):
- You work with .NET projects (`.csproj`/`.vbproj`) and build outputs (`.dll`).
- You still obtain the SOLIDWORKS app/document objects and call the same API families.
- Version/tooling setup matters more (see `05` and `16`).

## Key Concepts
- **Macro = automation script** using SOLIDWORKS API objects.
- **Object model matters:** You usually navigate from `SldWorks` -> `ModelDoc2` -> specific managers/objects.
- **Context matters:** The same code may behave differently in parts, assemblies, and drawings.
- **Version matters:** Confirm the target SOLIDWORKS year/SP before using API calls. See the compatibility definitions in `16-macro-version-updates-2014-to-now.md`.

## Common Beginner Mistakes
- Forgetting `Option Explicit`
- Not using `Set` for object assignments
- Not checking for `Nothing`
- Assuming an active document/selection exists
- Using APIs not available in the target SOLIDWORKS version

## Checklist
- [ ] `Option Explicit` used
- [ ] Objects declared and assigned with `Set`
- [ ] Active document validated
- [ ] Document type validated (if needed)
- [ ] Errors handled clearly
- [ ] API calls verified for target SOLIDWORKS version

## Related Files
- `05-macro-types-and-file-formats.md`
- `09-solidworks-api-object-model-overview.md`
- `10-vba-essentials-for-solidworks-macros.md`
- `14-debugging-testing-and-common-errors.md`
- `16-macro-version-updates-2014-to-now.md`