# 06 - Environment Setup and Macro Security

## Purpose
Prepare SOLIDWORKS and Windows for safe, reliable macro usage. This includes UI setup, macro security, trusted locations, file locations, and VSTA prerequisites.

## Prerequisites
- SOLIDWORKS installed (confirm version/year and SP).
- Local permissions to change SOLIDWORKS options and Windows file properties.
- If using VSTA macros, required VSTA/Visual Studio components installed for your SOLIDWORKS version (see `16`).

## 1. Show Macro Tools in SOLIDWORKS
1. Open SOLIDWORKS.
2. Go to `Tools > Customize`.
3. Open the `Commands` tab and find the `Macro` category.
4. Drag macro commands to a toolbar or CommandManager area.

Common macro commands:
- **Run Macro** (`Tools > Macro > Run`)
- **Edit Macro** (`Tools > Macro > Edit`)
- **Record/Pause Macro** (`Tools > Macro > Record`)
- **Stop Macro** (`Tools > Macro > Stop`)
- **New Macro** (`Tools > Macro > New`)
- **Assign Macro to Button** (via Customize/Macro button)

> UI names can vary slightly by SOLIDWORKS version. Confirm your version first (`16-macro-version-updates-2014-to-now.md`).

## 2. Configure Macro File Locations
Set a default macro folder so SOLIDWORKS opens the right location when you run/edit macros.

1. Go to `Tools > Options`.
2. On the **System Options** tab, select **File Locations**.
3. In `Show folders for:`, choose **Macros**.
4. Add your macro folder(s) (for example `C:\SOLIDWORKS_Macros\Production`).
5. Use `Move Up` to set the preferred default folder.

**Recommended structure:**
- `C:\SOLIDWORKS_Macros\Production\`
- `C:\SOLIDWORKS_Macros\Testing\`
- `C:\SOLIDWORKS_Macros\Archive\`

## 3. Configure Macro Security (Safe Defaults)
Macro settings affect whether macros run and how they are blocked.

Recommended practices:
- Use SOLIDWORKS macro security/settings to control macro execution behavior.
- Keep approved macros in trusted, controlled locations.
- Do not disable security protections globally just to run unknown macros.
- Prefer digitally/organizationally trusted macros when available.

> Menu names and locations may vary slightly by SOLIDWORKS version. Also verify macro tooling (VBA/VSTA) is installed for your specific version.

## 4. Unblock Downloaded Files (Windows MOTW)
If a macro was downloaded or copied from email/internet, Windows may mark it as blocked.

1. Right-click the file in Windows Explorer.
2. Select **Properties**.
3. In **General**, check **Unblock** (if shown).
4. Click **Apply** / **OK**.

If the file is inside a blocked ZIP, unblock the ZIP first, then extract.

## 5. VBA Editor Setup (For VBA Macros)
When editing `.swp` macros:
1. Open macro with `Tools > Macro > Edit`.
2. In VBA editor, open `Tools > References`.
3. Ensure SOLIDWORKS type libraries are available (and resolve any `MISSING` references).
4. Use `Option Explicit` in modules.

This gives better IntelliSense and compile-time checks (early binding).

## 6. VSTA Setup (For .NET Macros)
VSTA requirements depend on SOLIDWORKS version:
- **SW 2018-2020:** VSTA 1.0 / VSTA 2015 (3.0) transition period.
- **SW 2021+:** VSTA 2015 (3.0) is the default model; legacy VSTA 1.0 macros may be converted.

Practical checks:
- Confirm VSTA components are installed.
- For SW 2021+, install required Visual Studio components if needed for VSTA macro editing.
- Back up legacy VSTA projects before opening/converting.

See `16-macro-version-updates-2014-to-now.md` for version-specific details.

## 7. Backup and Versioning
- Keep backups of production macros.
- Store a read-only copy of approved macros.
- Track changes (date, author, purpose, SOLIDWORKS version/SP).
- Test after SOLIDWORKS upgrades.

## 8. Safety Rules
- Never run unknown macros without reviewing the code.
- Test new macros on sample files first.
- Avoid running destructive macros on the only copy of a file.
- Confirm document type and active file before execution.

## Common Setup Problems
- **Macro not listed in Run dialog:** wrong File Locations path or file extension.
- **Macro blocked after download:** Windows MOTW not unblocked.
- **VSTA macro cannot edit/open:** VSTA/VS components missing or version mismatch.
- **Compile errors after copy:** missing references or wrong SOLIDWORKS version.

## Setup Checklist (Ready-to-Run)
- [ ] Target SOLIDWORKS version/SP confirmed
- [ ] Macro toolbar/commands available
- [ ] Macro file location configured
- [ ] Security/trust settings reviewed
- [ ] Downloaded files unblocked (if needed)
- [ ] VBA references healthy / VSTA installed (as needed)
- [ ] Test macro runs on sample file

## Sources (Official / Trusted)
- SOLIDWORKS Help (Macros): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- SOLIDWORKS Help (VSTA 2015): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/vsta_2015.htm`
- SOLIDWORKS Help portal (version selector): https://help.solidworks.com/
- Microsoft Q&A (macro blocked / MOTW / Trust Center context): https://learn.microsoft.com/en-us/answers/

## Related Files
- `05-macro-types-and-file-formats.md`
- `07-recording-macros-step-by-step.md`
- `08-running-editing-and-saving-macros.md`
- `14-debugging-testing-and-common-errors.md`
- `16-macro-version-updates-2014-to-now.md`
- `48-digital-signatures-and-enterprise-macro-policy.md`