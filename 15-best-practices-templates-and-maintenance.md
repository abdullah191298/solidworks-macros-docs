# 15 - Best Practices, Templates, and Maintenance

## Purpose
Define best practices for writing, documenting, testing, and maintaining SOLIDWORKS macros so they remain reliable across users, files, and SOLIDWORKS versions (2014-now).

## Best Practices

### 1. Code Quality
- Use `Option Explicit`.
- Validate context early (active document, document type, selections).
- Use meaningful variable names (`swApp`, `swModel`, `swDraw`).
- Keep procedures small and focused.
- Prefer direct API traversal over fragile selection-based recorded code.
- Add comments for intent and version-specific workarounds.

### 2. Safety
- Test on file copies before production use.
- Confirm the target document before making changes.
- Add clear messages for errors and unsupported conditions.
- Avoid destructive actions without confirmation.
- Fail safely (exit cleanly when prerequisites are missing).

### 3. Performance (especially large assemblies)
- Minimize unnecessary selections and UI interactions.
- Avoid repeated rebuild-triggering operations.
- Use efficient loops and batch processing.
- Disable/restore UI-heavy behaviors only when appropriate and safely.

### 4. Version Discipline (Mandatory)
- Confirm target SOLIDWORKS version/SP before coding/running.
- Check API Availability in version-matched Help.
- Record target/tested version in macro header.
- Keep version-specific notes when using versioned APIs.

## Macro Header Template (VBA)
```vb
' ==========================================================
' Macro Name: <MacroName>.swp
' Purpose: <What this macro does>
' Author: <Name>
' Created: <YYYY-MM-DD>
' Updated: <YYYY-MM-DD>
' Target SOLIDWORKS Version: <e.g., 2020>
' Tested SOLIDWORKS Version/SP: <e.g., 2020 SP5>
' Document Type: <Part / Assembly / Drawing / Any>
' Prerequisites: <Open document, saved file, selection, etc.>
' Output: <What changes/exports are produced>
' Notes: <Limitations or safety notes / version-specific APIs>
' ==========================================================
```

## Documentation Checklist (Before Sharing)
- [ ] Purpose is clearly stated.
- [ ] Prerequisites are listed.
- [ ] Steps to run are included.
- [ ] Supported document type is specified.
- [ ] Inputs/outputs are documented.
- [ ] Known limitations are documented.
- [ ] Safety/backup note is included.
- [ ] Target/tested SOLIDWORKS version is documented.
- [ ] API compatibility was checked for the target version (see `16`).

## Maintenance Guidelines
- **Versioning:** Keep a change log (date, author, change summary).
- **Storage:** Use `Production`, `Testing`, and `Archive` folders.
- **Review after upgrades:** Test macros after SOLIDWORKS version changes.
- **Version gate (mandatory):** Before using a macro on a different SOLIDWORKS year, verify API availability and macro tooling compatibility first.
- **Refactor when needed:** Clean up recorded macros into maintainable code.
- **Reuse:** Extract common checks (document type, active doc) into helper functions.

## Suggested Folder + Release Process
1. Develop in `Testing/`
2. Validate on sample and real-file copies
3. Record version test results
4. Promote to `Production/`
5. Archive previous stable version

## Minimal Change Log Template
```text
YYYY-MM-DD | v1.2 | Author | SW 2022 SP5 | Fixed drawing export path validation
YYYY-MM-DD | v1.1 | Author | SW 2020 SP5 | Added document type guard
```

## Production-Ready Checklist
- [ ] No hard-coded machine-specific paths (unless documented)
- [ ] Handles no-document and wrong-document cases
- [ ] User messages are clear
- [ ] Tested in target SOLIDWORKS version
- [ ] Header + changelog updated
- [ ] Backup/rollback copy stored

## Recommended Project Structure
```text
solidworks-macros-docs/
  AGENT.md
  01-official-documentation-and-trusted-links.md
  ...
  16-macro-version-updates-2014-to-now.md
```

## Sources (Official / Trusted)
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/
- SOLIDWORKS Macros / VSTA help: `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- Codestack (macro practices): https://www.codestack.net/solidworks-api/

## Related Files
- `AGENT.md`
- `08-running-editing-and-saving-macros.md`
- `12-practical-macro-examples.md`
- `14-debugging-testing-and-common-errors.md`
- `16-macro-version-updates-2014-to-now.md`