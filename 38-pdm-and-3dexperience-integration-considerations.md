# 38 - PDM / 3DEXPERIENCE Integration Considerations

## Purpose
Explain what changes when macros run in managed environments (SOLIDWORKS PDM / 3DEXPERIENCE) and how to avoid common integration failures.

## Why This Matters
In managed environments, files are not just local paths. State, permissions, check-out/check-in, revisions, and vault behavior affect macro success.

## SOLIDWORKS PDM (Professional) - Macro Considerations

### Common Use Cases
- Check out file before update
- Update properties/file data
- Save and check in
- Read vault metadata
- Batch operations on vault-managed files

### Key Realities
- Local cache path vs vault path are different concepts.
- Permissions and workflow state can block edits.
- File may be read-only if not checked out.
- PDM automation may use PDM Professional API (separate from SOLIDWORKS API).

### PDM API from VBA/VSTA Macro
You can use SOLIDWORKS PDM API from a SOLIDWORKS macro, but setup is required:
- add PDM type library/reference (early binding recommended)
- login/connect to vault (`IEdmVault5`)
- handle vault errors and permissions

### Safe Pattern
1. Confirm file is in vault/local cache
2. Check if checked out by current user
3. Check out if needed (and allowed)
4. Run SOLIDWORKS macro operation
5. Save
6. Check in with comment
7. Log result

## 3DEXPERIENCE / SOLIDWORKS Connected Considerations
- Environment, storage, and save lifecycle differ from classic local files.
- APIs/workflows may differ depending on platform role/connectors/version.
- Validate macro assumptions (path, save, replace, export) in the exact target environment.

## Common Failures
- File is read-only (not checked out)
- Macro updates local file but not vault metadata
- Path assumptions fail in managed storage
- User lacks permission/workflow transition rights
- Batch macro conflicts with PDM version upgrade prompts

## Best Practices
- Detect managed environment early and branch logic.
- Never assume writable file.
- Log vault/file status and operation outcomes.
- Test with non-admin and admin PDM roles.
- Coordinate with PDM admin for workflow/permissions.

## Version Notes (2014-Now)
- PDM API and SOLIDWORKS API are versioned separately.
- Use version-matched SOLIDWORKS and PDM documentation.
- 3DEXPERIENCE behavior depends on platform version and connector setup.

## Checklist
- [ ] Environment identified (local / PDM / 3DEXPERIENCE)
- [ ] File writable/check-out state verified
- [ ] Permissions/workflow constraints considered
- [ ] PDM/SOLIDWORKS API references verified
- [ ] Test performed in real managed environment

## Sources
- SOLIDWORKS PDM API in VBA/VSTA macros (Codestack): https://www.codestack.net/solidworks-pdm-api/getting-started/macros
- SOLIDWORKS PDM API Help (versioned): https://help.solidworks.com/
- SolidPractices: Getting Started with SOLIDWORKS PDM API: https://my.solidworks.com/support/solid-practices
- SOLIDWORKS Help (versioned): https://help.solidworks.com/

## Related Files
- `20-batch-processing-and-file-automation.md`
- `21-custom-properties-configurations-cutlists.md`
- `23-version-compatibility-strategy-and-governance.md`
- `35-security-governance-and-safe-deployment.md`
- `16-macro-version-updates-2014-to-now.md`
- `42-document-manager-api-and-references.md`
- `49-task-scheduler-cli-and-scheduled-automation.md`