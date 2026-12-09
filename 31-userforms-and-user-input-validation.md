# 31 - UserForms and User Input Validation (VBA)

## Purpose
Build safer, easier-to-use macro interfaces with VBA UserForms for company users, while validating inputs before any SOLIDWORKS action.

## Why UserForms Matter
Professional macros often need user input (folder, prefix, config, revision, options). A UserForm reduces mistakes compared to editing code.

## Typical Use Cases
- Export options (PDF/DXF/STEP, folder, naming rule)
- Property editor (part number, revision, description)
- Batch tool filters (file type, include subfolders)
- Config selection and action mode

## Basic Design (VBA Editor)
1. In VBA editor: `Insert > UserForm`
2. Add controls: `Label`, `TextBox`, `ComboBox`, `CheckBox`, `CommandButton`
3. Set `Name` properties clearly (`txtPrefix`, `cmbConfig`, `btnRun`, `btnCancel`)
4. Show form from `main()`:
```vb
Sub main()
    UserForm1.Show
End Sub
```

## Validate Inputs Before Running
```vb
Private Sub btnRun_Click()
    If Trim(txtPrefix.Text) = "" Then
        MsgBox "Prefix is required.", vbExclamation
        txtPrefix.SetFocus
        Exit Sub
    End If

    If Len(txtRevision.Text) > 10 Then
        MsgBox "Revision is too long.", vbExclamation
        Exit Sub
    End If

    Me.Hide
    RunExport Trim(txtPrefix.Text), Trim(txtRevision.Text)
End Sub
```

## Best Practices
- Validate **all** required fields (empty, numeric range, path exists).
- Prevent destructive defaults (e.g., overwrite unchecked).
- Provide clear labels and examples.
- Disable/enable controls based on selections.
- Keep business logic outside the form (form collects input; module runs logic).
- Show progress/status for long operations.

## UX for Company Macros
- Preload active document name/config.
- Remember last-used values (optional: registry/text file) if appropriate.
- Use Cancel button that exits cleanly.
- Avoid technical jargon in error messages.

## Common Errors
- Running macro with invalid path/text
- Assuming ComboBox has a selected item
- UI freezes during long batch (no progress feedback)
- Business logic embedded in button click handlers (hard to test)

## Version / Environment Notes
- UserForms are VBA feature (best for `.swp` macros).
- For VSTA/.NET macros, use WinForms/WPF instead (different implementation).
- Macro security/trust settings still apply (`06`, `35`).

## Checklist
- [ ] Required fields validated
- [ ] Cancel path works safely
- [ ] Form collects input only; logic separated
- [ ] Defaults are safe
- [ ] Tested with invalid/empty inputs
- [ ] Works on target SOLIDWORKS version

## Sources
- Microsoft VBA UserForm docs: https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/userform-object
- SOLIDWORKS macro help (versioned): https://help.solidworks.com/

## Related Files
- `10-vba-essentials-for-solidworks-macros.md`
- `12-practical-macro-examples.md`
- `20-batch-processing-and-file-automation.md`
- `32-excel-csv-and-external-data-integration.md`
- `16-macro-version-updates-2014-to-now.md`