# 35 - Security, Governance, and Safe Deployment (Company)

## Purpose
Define company-safe practices for macro security, trust, distribution, and risk control.

## Security Risks
- Malicious or unreviewed macro code
- Macros downloaded from internet/email (MOTW blocked or unsafe)
- Destructive file operations (batch overwrite/delete/export mistakes)
- Unauthorized data access or leakage

## Governance Model (Recommended)
- **Source of truth:** controlled repository/folder
- **Roles:** author, reviewer, approver, publisher
- **Environments:** Testing -> Pilot -> Production
- **Policy:** no unreviewed macro in production

## SOLIDWORKS / Windows Controls
- Configure SOLIDWORKS macro settings appropriately (do not disable protections blindly).
- Use trusted macro locations.
- Unblock files only after source review (`Properties > Unblock`).
- Limit write access to production macro folders.

## Macro Review Checklist (Security/Impact)
- [ ] No hidden destructive actions
- [ ] File paths and overwrite behavior explicit
- [ ] No hard-coded credentials/secrets
- [ ] External calls (network, shell, COM) justified
- [ ] Inputs validated
- [ ] Logging present for batch actions
- [ ] Tested on copies

## Deployment Controls
- Digitally sign or checksum packages when possible (process-level control).
- Publish versioned releases (e.g., `v1.2.0`).
- Keep read-only production copy.
- Maintain rollback copy in `Archive`.

## Incident Response
If a macro causes bad output:
1. Stop using macro (disable button/path)
2. Preserve logs and sample files
3. Identify affected files/range
4. Restore from backup/PDM versions
5. Patch, test, re-release

## Version Notes (2014-Now)
- Macro UI/security behavior can vary slightly by SW version.
- VSTA setup differs (2018-2020 transition, 2021+ VSTA 2015/3.0).
- Verify on target version (`16`).

## Checklist
- [ ] Trusted location configured
- [ ] Review/approval process defined
- [ ] Production folder access controlled
- [ ] Rollback version available
- [ ] Logs retained for batch macros

## Sources
- SOLIDWORKS Help (macros/security settings, versioned): https://help.solidworks.com/
- Microsoft guidance on blocked files/MOTW and macro security context: https://learn.microsoft.com/

## Related Files
- `06-environment-setup-and-macro-security.md`
- `15-best-practices-templates-and-maintenance.md`
- `19-testing-qa-and-regression-for-macros.md`
- `36-team-deployment-source-control-and-release-process.md`
- `16-macro-version-updates-2014-to-now.md`
- `48-digital-signatures-and-enterprise-macro-policy.md`