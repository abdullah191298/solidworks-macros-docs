# 12 - Practical Macro Examples

## Purpose
Provide practical SOLIDWORKS macro examples that can be adapted for real tasks. Each example includes goal, prerequisites, and safety checks.

> **Safety note:** Test all macros on copies of files. Confirm the active document type before running.
> **Version note (mandatory):** Confirm the target SOLIDWORKS version (2014-now) and verify each API call in that version's API Help before use. See `16-macro-version-updates-2014-to-now.md`.

## Example 1: Show Active Document Name
**Use case:** Quick sanity check that the macro is connected to SOLIDWORKS.

```vb
Option Explicit
Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active document.", vbExclamation
        Exit Sub
    End If

    MsgBox "Active document: " & swModel.GetPathName(), vbInformation
End Sub
```

## Example 2: Export Active Drawing to PDF
**Goal:** Save the active drawing as a PDF next to the drawing file.
**Prerequisites:** Active document is a drawing and has been saved.

```vb
Option Explicit
Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim pdfPath As String
    Dim errors As Long, warnings As Long

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Open a drawing first.", vbExclamation: Exit Sub
    End If
    If swModel.GetType() <> swDocDRAWING Then
        MsgBox "This macro works on drawings only.", vbExclamation: Exit Sub
    End If
    If swModel.GetPathName() = "" Then
        MsgBox "Save the drawing first.", vbExclamation: Exit Sub
    End If

    pdfPath = Left(swModel.GetPathName(), InStrRev(swModel.GetPathName(), ".")) & "pdf"
    swModel.Extension.SaveAs pdfPath, 0, 0, Nothing, errors, warnings

    If errors = 0 Then
        MsgBox "PDF exported: " & pdfPath, vbInformation
    Else
        MsgBox "Export failed. Error code: " & errors, vbCritical
    End If
End Sub
```

## Example 3: Read/Write a Custom Property (Part/Assembly/Drawing)
**Goal:** Set a custom property named `Project` on the active document.

```vb
Option Explicit
Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swCustPropMgr As SldWorks.CustomPropertyManager
    Dim val As String, resolved As String

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then MsgBox "No active document.": Exit Sub

    Set swCustPropMgr = swModel.Extension.CustomPropertyManager("")
    swCustPropMgr.Add3 "Project", swCustomInfoText, "Sample Project", swCustomPropertyReplaceValue
    swCustPropMgr.Get2 "Project", val, resolved
    MsgBox "Project = " & resolved, vbInformation
End Sub
```

## Example 4: List Assembly Components (Top Level)
**Goal:** Print top-level component names to the VBA Immediate window.
**Prerequisites:** Active document is an assembly.

```vb
Option Explicit
Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swAssy As SldWorks.AssemblyDoc
    Dim comps As Variant
    Dim i As Long

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then MsgBox "No active document.": Exit Sub
    If swModel.GetType() <> swDocASSEMBLY Then MsgBox "Open an assembly.": Exit Sub

    Set swAssy = swModel
    comps = swAssy.GetComponents(False) ' top-level only
    If IsEmpty(comps) Then MsgBox "No components found.": Exit Sub

    For i = 0 To UBound(comps)
        Debug.Print comps(i).Name2
    Next i
    MsgBox "Components listed in Immediate window.", vbInformation
End Sub
```

## Example 5: Export Active Part to STEP
**Goal:** Save active part as STEP.
**Prerequisites:** Active document is a saved part.

```vb
Option Explicit
Sub main()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim stepPath As String
    Dim errs As Long, warns As Long

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then MsgBox "No active document.": Exit Sub
    If swModel.GetType() <> swDocPART Then MsgBox "Open a part.": Exit Sub
    If swModel.GetPathName() = "" Then MsgBox "Save the part first.": Exit Sub

    stepPath = Left(swModel.GetPathName(), InStrRev(swModel.GetPathName(), ".")) & "step"
    swModel.Extension.SaveAs stepPath, 0, 0, Nothing, errs, warns
    If errs = 0 Then MsgBox "STEP exported: " & stepPath Else MsgBox "Export failed: " & errs
End Sub
```

## Example 6: Traverse Features in Active Part
**Goal:** List feature names in Immediate window.
**Prerequisites:** Active part.

```vb
Option Explicit
Sub main()
    Dim swApp As SldWorks.SldWorks, swModel As SldWorks.ModelDoc2, swFeat As SldWorks.Feature
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then MsgBox "No active document.": Exit Sub
    If swModel.GetType() <> swDocPART Then MsgBox "Open a part.": Exit Sub

    Set swFeat = swModel.FirstFeature
    Do While Not swFeat Is Nothing
        Debug.Print swFeat.Name & " [" & swFeat.GetTypeName2 & "]"
        Set swFeat = swFeat.GetNextFeature
    Loop
    MsgBox "Feature list printed to Immediate window."
End Sub
```

## Example 7: Export Active Drawing to DXF
**Goal:** Export drawing to DXF (same folder/name).
**Prerequisites:** Saved drawing.

```vb
Option Explicit
Sub main()
    Dim swApp As SldWorks.SldWorks, swModel As SldWorks.ModelDoc2
    Dim dxfPath As String, errs As Long, warns As Long
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then MsgBox "No active document.": Exit Sub
    If swModel.GetType() <> swDocDRAWING Then MsgBox "Open a drawing.": Exit Sub
    If swModel.GetPathName() = "" Then MsgBox "Save the drawing first.": Exit Sub

    dxfPath = Left(swModel.GetPathName(), InStrRev(swModel.GetPathName(), ".")) & "dxf"
    swModel.Extension.SaveAs dxfPath, 0, 0, Nothing, errs, warns
    If errs = 0 Then MsgBox "DXF exported: " & dxfPath Else MsgBox "DXF export failed: " & errs
End Sub
```

## Example 8: Safe Template - Guard + Main Action
**Goal:** Reusable structure for any macro.

```vb
Option Explicit
Sub main()
    On Error GoTo ErrHandler
    Dim swApp As SldWorks.SldWorks, swModel As SldWorks.ModelDoc2
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Err.Raise vbObjectError + 1, , "No active document."
    ' TODO: Add document type check and action

    MsgBox "Done."
    Exit Sub
ErrHandler:
    MsgBox "Error: " & Err.Description, vbCritical
End Sub
```

## How to Adapt Examples
- Replace hard-coded values (property names, paths) with inputs or configuration.
- Add error handling and logging for production use.
- Confirm API calls against your SOLIDWORKS version (see `01-official-documentation-and-trusted-links.md`).
- If targeting older SOLIDWORKS versions, replace newer-only APIs with compatible alternatives (see `16-macro-version-updates-2014-to-now.md`).

## Validation Checklist for Every Example
- [ ] Target SW version confirmed
- [ ] Active document checked
- [ ] Document type checked
- [ ] Save/path checked (for exports)
- [ ] Errors/warnings handled
- [ ] Tested on sample copy

## Related Files
- `10-vba-essentials-for-solidworks-macros.md`
- `11-working-with-parts-assemblies-and-drawings.md`
- `14-debugging-testing-and-common-errors.md`
- `16-macro-version-updates-2014-to-now.md`