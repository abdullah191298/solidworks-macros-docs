# 10 - VBA Essentials for SOLIDWORKS Macros

## Purpose
Provide the VBA basics most commonly used when writing and maintaining SOLIDWORKS macros, with patterns that reduce errors and version-compatibility issues.

## Recommended Module Setup
```vb
Option Explicit
```
This forces variable declaration and helps catch typos early.

## Variables and Object Assignment
- Use `Dim` to declare variables.
- Use `Set` for object assignments.
- Use explicit SOLIDWORKS types for better IntelliSense (early binding).

```vb
Dim swApp As SldWorks.SldWorks
Dim swModel As SldWorks.ModelDoc2
Dim swExt As SldWorks.ModelDocExtension

Set swApp = Application.SldWorks
Set swModel = swApp.ActiveDoc
```

## Conditions and Loops

### Condition
```vb
If swModel Is Nothing Then
    MsgBox "No active document.", vbExclamation
    Exit Sub
End If
```

### Loop (example pattern)
```vb
Dim i As Long
For i = 1 To swSelMgr.GetSelectedObjectCount2(-1)
    ' Process selected object i
Next i
```

### `For Each` (when working with collections/arrays)
Use when iterating arrays of objects returned by API calls (after validating the array).

## Common VBA Patterns for SOLIDWORKS

### 1. Guard Clauses (Recommended)
Check preconditions early:
- Active document exists
- Correct document type
- Required selection exists
- File is saved (if path/export is needed)

```vb
If swModel.GetPathName() = "" Then
    MsgBox "Save the document first.", vbExclamation
    Exit Sub
End If
```

### 2. User Messages
```vb
MsgBox "Operation completed.", vbInformation
```
Use clear messages that tell the user what to do next.

### 3. Simple Input
```vb
Dim prefix As String
prefix = InputBox("Enter a prefix:", "Macro Input")
If prefix = "" Then Exit Sub
```

### 4. Debug Output
```vb
Debug.Print "Doc type: " & swModel.GetType()
```
Use the VBA Immediate Window for troubleshooting.

## Error Handling Pattern
```vb
Sub main()
    On Error GoTo ErrHandler

    ' ... code ...

    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub
```

Use `On Error GoTo` for unexpected runtime errors, but still validate known conditions manually.

## Working with Arrays and Collections
Macros often process multiple items (features, components, sheet names, bodies, etc.).
- Validate returned values (`IsEmpty`, `Nothing`, counts)
- Check array bounds before looping
- Handle empty selections/features gracefully

## Working with SOLIDWORKS Constants and Enums
- Use SOLIDWORKS enums/constants when available (improves readability).
- If a constant is missing in an older version, confirm the enum/member availability in that version's API Help.

## Code Style Guidelines
- Use meaningful names: `swModel`, `swDraw`, `swCustPropMgr`
- Keep procedures small and focused
- Comment intent, not obvious syntax
- Avoid hard-coded paths/names when possible
- Add a version note (target/tested SOLIDWORKS year) in macro headers

## Version Compatibility Reminder
- Before using an API call, verify it exists in the target SOLIDWORKS version (2014-now).
- If back-porting a macro, replace newer-only methods with older supported equivalents and matching signatures.
- Do not only change the method number (`OpenDoc6` -> `OpenDoc5`) without checking parameter differences.

## Reusable Helper Example

```vb
Function EnsureDocType(swModel As SldWorks.ModelDoc2, expectedType As Long, typeName As String) As Boolean
    If swModel Is Nothing Then
        MsgBox "No active document.", vbExclamation
        EnsureDocType = False
        Exit Function
    End If

    If swModel.GetType() <> expectedType Then
        MsgBox "This macro works on " & typeName & " documents only.", vbExclamation
        EnsureDocType = False
        Exit Function
    End If

    EnsureDocType = True
End Function
```

## Common VBA Mistakes in SOLIDWORKS Macros
- Missing `Set` on object assignment
- No `Nothing` checks
- Using `Select`/`Activate` too much (fragile and slow)
- No document type validation
- Hard-coded IDs/names from recorder output
- Ignoring version compatibility

## Checklist
- [ ] `Option Explicit` present
- [ ] Variables typed clearly
- [ ] Object assignments use `Set`
- [ ] Guard clauses added
- [ ] Errors handled
- [ ] Version compatibility checked (`16`)

## Sources (Official / Trusted)
- SOLIDWORKS Macros Help (versioned): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- SOLIDWORKS API Help portal: https://help.solidworks.com/
- VBA language basics (Microsoft): https://learn.microsoft.com/en-us/office/vba/api/overview/

## Related Files
- `03-programming-fundamentals-and-solidworks-interaction.md`
- `09-solidworks-api-object-model-overview.md`
- `12-practical-macro-examples.md`
- `14-debugging-testing-and-common-errors.md`
- `16-macro-version-updates-2014-to-now.md`