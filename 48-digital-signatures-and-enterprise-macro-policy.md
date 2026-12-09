# 48 - Digital Signatures and Enterprise Macro Policy

## Purpose
Protect and govern macro distribution in a company: digitally sign macro projects, manage Trusted Publishers and trusted locations, and apply Group Policy/registry controls so approved macros run and untrusted ones do not.

## When to Use
- Distributing macros to many users and hitting "macro blocked" warnings.
- Requiring only signed/approved macros to run.
- Centralizing security policy (IT/Group Policy/Intune).
- Auditing which macros are trusted.

## When Not to Use
- Personal, single-machine scripts where no distribution/security is needed (still review before running).

## Mandatory Version Note
Confirm target SOLIDWORKS year/SP and Windows/Office policy environment before designing a signing scheme (see `16-macro-version-updates-2014-to-now.md`). Digital-signature behavior (e.g., V3 signatures) depends on Office/Windows policy versions.

## Baseline Risks (see also `06`, `35`)
- Unreviewed or downloaded macro code (MOTW / internet-origin).
- Destructive batch operations run on production data.
- Unauthorized data access or exfiltration via macros.
- Unsigned macros failing or being blocked inconsistently across users.

## Windows Mark of the Web (MOTW)
Files from the internet/email are marked. To unblock:
1. Right-click the file → **Properties**.
2. On **General**, check **Unblock** (if shown).
3. **Apply** → **OK**. (Unblock a ZIP before extracting.)

## Digital Signing (VBA project)
Sign **after** the macro is tested and finalized:
1. Open the macro in the VBA editor (`Tools > Macro > Edit`).
2. `Tools > Digital Signature`.
3. Choose a certificate (**Choose**), then **OK**.
4. Save the macro project.

Notes:
- Any code change **removes** the signature; re-sign after edits.
- Locking the VBA project for viewing prevents casual tampering (but does not replace signing).
- Signing proves integrity (not authorship by itself); protect the private key.

## Certificates
- **Self-signed** — acceptable for internal testing/small managed fleets; not ideal for broad distribution.
- **Commercial/CA (code-signing)** — recommended for wide distribution; the certificate must be trusted on client machines.
- **Trusted Publishers store** — clients must have the signer's certificate in **Trusted Publishers** for signed macros to run without prompting.

## V3 Signatures (Important)
- Newer Office/Windows policies may require **V3 signatures**.
- If your organization enables "Only trust VBA macros that use V3 signatures", older-format signatures are ignored.
- Upgrade signed VBA projects to V3 (re-sign with a V3-capable toolchain) and consider the `V1HashEnhanced` registry setting for hash algorithm choice.
- Confirm the exact policy names/keys for the Office/Windows version in use.

## Microsoft Evaluation Order (how a blocked file is decided)
For a file with MOTW, Office/Windows typically evaluates:
1. Trusted Location
2. Signed by a **trusted publisher**
3. Policy (allow/block)
4. Previously trusted document
5. Otherwise → block

So signing only helps if the signer is already trusted, or the file is otherwise unblocked/trusted.

## Group Policy / Registry (conceptual)
Common control points (names/keys vary by Office version — verify before deploying):
- **VBA Macro Notification Settings** (`VBAWarnings`) per Office application.
- **Trusted Locations** (add controlled macro folders).
- **Trusted Publishers** (deploy signer certificate).
- **Block macros from internet files** / Trusted Documents settings.

Coordinate with IT; do not disable protections globally to "make a macro run".

## Signing in a Release Pipeline
1. Freeze code; run QA (`19`).
2. Sign the VBA project (or sign the built add-in `.dll`) with the org certificate.
3. Record certificate thumbprint, macro version, and target SOLIDWORKS version.
4. Publish to the controlled/trusted location.
5. Verify on a clean client (with Trusted Publisher installed).

## SOLIDWORKS-Side Controls
- Configure macro security/settings appropriately (do not globally disable protections).
- Keep approved macros in trusted, access-controlled folders (`06`, `35`).
- Limit write access to production macro paths.

## Incident Response
If a macro produces bad/unsafe results:
1. Disable the button/path and stop distribution.
2. Preserve logs/sample files.
3. Identify affected files/range.
4. Restore from backup/PDM versions.
5. Patch, re-test, re-sign, and re-release.

## Common Pitfalls
- Signing before final edits (signature lost on save).
- Certificate not installed in clients' Trusted Publishers.
- Assuming a signature bypasses MOTW without a trusted publisher.
- Older-format signatures ignored under a V3-only policy.
- Disabling macro security globally instead of trusting specific locations.
- Shipping unsigned macros to users under a "signed-only" policy.

## Version Notes (2014-Now)
- Office/Windows macro-policy behavior evolves (MOTW, V3 signatures, hash settings); verify against the deployed Office/Windows versions.
- SOLIDWORKS macro security UI/labels vary slightly by version. See `16`.

## Test Checklist
- [ ] Target SOLIDWORKS version/SP and Office/Windows policy confirmed
- [ ] Macro reviewed, tested, then signed
- [ ] Signer certificate in Trusted Publishers on a test client
- [ ] Signed macro runs from a trusted location without prompts
- [ ] Unsigned/downloaded macro is blocked as intended
- [ ] V3 signature requirement satisfied (if policy enabled)
- [ ] Rollback/incident plan documented

## Sources (Official / Trusted)
- Digitally sign your VBA macro project (Microsoft): https://support.microsoft.com/office/digitally-sign-your-vba-macro-project-956e9cc8-bbf6-4365-8bfa-98505ecd1c01
- Upgrade signed VBA projects to V3 signature (Microsoft 365 Dev Blog): https://devblogs.microsoft.com/microsoft365dev/upgrade-signed-office-vba-macro-projects-to-v3-signature
- How to sign a VBA macro (practical notes): https://my-ssl.com/learn/how-to-sign-a-vba-macro
- SOLIDWORKS Help (macros/security settings, versioned): https://help.solidworks.com/

## Related Files
- `06-environment-setup-and-macro-security.md`
- `16-macro-version-updates-2014-to-now.md`
- `35-security-governance-and-safe-deployment.md`
- `36-team-deployment-source-control-and-release-process.md`
- `19-testing-qa-and-regression-for-macros.md`
