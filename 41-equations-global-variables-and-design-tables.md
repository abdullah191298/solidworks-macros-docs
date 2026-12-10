# 41 - Equations, Global Variables, and Design Tables

## Purpose
Automate SOLIDWORKS equations, global variables, and Excel-based design tables to drive parametric models and generate/update configurations from a single source of truth.

## When to Use
- Change a driving value (size, factor) and rebuild the model.
- Read/verify equations and global variables for audits.
- Generate or update configurations from an Excel/ERP list.
- Build rule-based configurators on top of a master model.

## When Not to Use
- One-off manual dimension edits (the UI is faster).
- Freeform logic that cannot be expressed as equations (use API geometry + configs, see `29`, `22`).

## Mandatory Version Note
Confirm target SOLIDWORKS year/SP and verify `IEquationMgr` / `IDesignTable` members in that version's API Help (see `16-macro-version-updates-2014-to-now.md`). Some methods (e.g., `Add2` vs `Add3`) differ by configuration count and version.

## Equations and Global Variables

### Access the equation manager
```vb
Dim swEqMgr As SldWorks.EquationMgr
Set swEqMgr = swModel.GetEquationMgr
```

### Read equations
```vb
Dim i As Long
For i = 0 To swEqMgr.GetCount - 1
    Debug.Print i & ": " & swEqMgr.Equation(i) & _
                "  value=" & swEqMgr.Value(i) & _
                "  isGlobal=" & swEqMgr.GlobalVariable(i)
Next i
```

### Add an equation / global variable
```vb
' Add2: works for single-configuration parts (returns index; -1 on failure)
Dim idx As Long
idx = swEqMgr.Add2(-1, """Height"" = 120", True)
If idx < 0 Then MsgBox "Failed to add equation."
```
> **Important:** `Add3` only works on parts with multiple configurations in some versions and returns `-1` on a single-configuration part. Use `Add2` there, and always check the return value.

### Change a global variable and rebuild
```vb
Function SetGlobalVariable(swEqMgr As SldWorks.EquationMgr, name As String, value As Double) As Boolean
    Dim i As Long
    Dim eqText As String
    Dim eqName As String
    Dim p As Long

    SetGlobalVariable = False
    For i = 0 To swEqMgr.GetCount - 1
        If swEqMgr.GlobalVariable(i) Then
            eqText = swEqMgr.Equation(i)
            p = InStr(1, eqText, "=", vbTextCompare)
            If p > 0 Then
                ' Left side of "=" is the variable name; strip surrounding quotes.
                eqName = Trim$(Left$(eqText, p - 1))
                If Len(eqName) >= 2 Then
                    If Left$(eqName, 1) = """" And Right$(eqName, 1) = """" Then
                        eqName = Mid$(eqName, 2, Len(eqName) - 2)
                    End If
                End If

                ' Compare the full name, not a substring.
                If StrComp(eqName, name, vbTextCompare) = 0 Then
                    swEqMgr.Equation(i) = """" & name & """=" & CStr(value)
                    SetGlobalVariable = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

' Usage:
If SetGlobalVariable(swEqMgr, "Height", 150) Then
    swModel.ForceRebuild3 True
End If
```

> **Note:** The match depends on the equation text format (spacing/quotes). If the equation is written differently, adjust the parsing; inspect the actual `Equation(i)` text before relying on it.

### Units warning
A global variable is a bare number evaluated in **document units** (for example mm in an MMGS part). Do not assume SI meters here — that rule applies to geometry APIs (see `29`). Confirm document units before setting values.

## Design Tables (Excel-driven configurations)

A design table is an embedded Excel sheet where each row is a configuration and each column is a parameter. Typical API needs: read, edit cells, add rows, and push changes to the model.

### Common members (verify names/signatures for your version)
- `SetEntryText(row, col, text)` / `GetEntryText(row, col)` — cell text.
- `AddRow` — add a configuration row.
- `UpdateModel` — apply table changes to the model.
- `SaveAsExcelFile` — export the table back to Excel.
- Row/column counts to bound loops.

### Conceptual edit-and-apply pattern
```vb
Dim swDT As SldWorks.DesignTable
' Obtain the design table from the model (method name varies by version).
' Set swDT = swModel.GetDesignTable   ' verify exact accessor in target Help

If Not swDT Is Nothing Then
    ' Example: update a cell, then push to model.
    ' swDT.SetEntryText row, col, "120"
    ' swDT.UpdateModel
    ' swDT.SaveAsExcelFile "C:\Data\design_table.xlsx"
End If
```
> The exact accessor (`GetDesignTable`) and member names/signatures are version-sensitive. Confirm in the target version's API Help before production use.

### Design table cell syntax reminders
- Equations in a table must start with `'=` (apostrophe + equals) so Excel treats them as text/equation correctly.
- Feature state uses `$STATE@FeatureName` with `S` (suppressed) / `U` (unsuppressed).
- Configuration names cannot contain `/` or `@`.

### Excel-driven configurator (recipe)
1. Read the spec list from Excel/CSV (see `32`).
2. Ensure the model has a design table (or create configurations directly via API).
3. For each spec: write cells (or configs), `UpdateModel`, rebuild.
4. Export/save per configuration (see `22`, `25`).
5. Log each row/configuration result.

## Safety & Sync Notes
- Decide the source of truth: "Allow model edits to update design table" changes sync direction.
- Back up the model before bulk table edits.
- Restore the original active configuration after a batch run.
- Validate configuration names and parameter columns before writing.

## Common Pitfalls
- Using `Add3` on a single-configuration part (returns `-1`).
- Forgetting `ForceRebuild3` / `EvaluateAll` after changing an equation.
- Wrong units (document units vs API SI units).
- Writing cells with locale-dependent decimal separators.
- Editing a linked external design table while it is locked/open elsewhere.
- Assuming the active configuration is the target configuration.

## Version Notes (2014-Now)
- `EquationMgr` add methods (`Add2`/`Add3`) and behaviors differ by version/configuration count.
- `IDesignTable` accessors and cell methods can vary; verify signatures.
- VSTA/.NET automation uses the same object model; check interop availability for the target version. See `16`.

## Test Checklist
- [ ] Target version/SP confirmed; `EquationMgr`/`DesignTable` members verified
- [ ] Read equations on a real part
- [ ] Added equation on single- and multi-config parts
- [ ] Changed a global variable and rebuilt successfully
- [ ] Design table edit applied via `UpdateModel`
- [ ] Units and locale separators checked
- [ ] Original configuration restored after batch

## Sources (Official)
- Design tables and equations (SOLIDWORKS Help): https://help.solidworks.com/2020/english/SolidWorks/sldworks/c_equations_and_design_tables.htm
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/

## Sources (Community / Cross-check)
- Change value of global variable (Codestack): https://www.codestack.net/solidworks-api/document/change-global-variable-value
- Using Excel with the SOLIDWORKS API (CADSharp): https://www.cadsharp.com/blog/using-microsoft-excel-with-the-solidworks-api
- Equations from code (reference notes): https://github.com/MoZ200701/SW-Macro-Database/blob/main/entries/equations/01-global-variables-from-code.md

## Related Files
- `21-custom-properties-configurations-cutlists.md`
- `22-configuration-driven-automation.md`
- `29-sketch-geometry-and-dimensions-automation.md`
- `32-excel-csv-and-external-data-integration.md`
- `16-macro-version-updates-2014-to-now.md`
