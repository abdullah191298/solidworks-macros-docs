# 16 - Macro Version Updates (2014 to Now)

## Purpose
This file is the **version-compatibility reference** for SOLIDWORKS macros (2014 to now). Use it before creating, editing, running, migrating, or troubleshooting any macro to prevent version-related errors.

## Mandatory Rule (Read Before Running or Editing Any Macro)
**Always confirm the target SOLIDWORKS version first (year + Service Pack if possible).**  
Do not run, edit, or create a macro until this is known.

Why this matters:
- SOLIDWORKS API is generally **backward compatible** (older APIs often work in newer versions).
- SOLIDWORKS API is **not forward compatible** (newer APIs/method signatures may fail in older versions).
- Macro tooling changed across versions (especially VBA/VSTA behavior), so a macro that works in one version may fail to load, edit, or run in another.

## Required Version-Check Workflow (No-Error Gate)
1. **Identify target environment**
   - SOLIDWORKS year (e.g., 2018, 2023, 2025)
   - Service Pack (SP)
   - SOLIDWORKS Desktop or SOLIDWORKS Connected (if applicable)
   - 32/64-bit context (legacy) and OS constraints
2. **Identify macro type and supported file format**
   - VBA: `.swp` (standard), `.swb` (legacy; auto-converts to `.swp` when run/edited)
   - VSTA/.NET: `.vbproj` / `.csproj` (source projects), `.dll` (built macro output to run)
   - Macro features using VBA must be stored as `.swp`
3. **Open matching API Help for that exact version**
   - Use SOLIDWORKS Help version selector or versioned URL.
4. **Check every API call's Availability**
   - On each API member page, confirm the member exists for the target version.
   - If added after target version, replace it.
5. **Check method signatures**
   - Numbered methods (`OpenDoc6`, `SaveAs4`, etc.) may have different parameters across versions.
6. **Test in target version**
   - Test on a copy: no document, wrong doc type, normal case, edge case.

## Supported Macro Formats by Action (Quick Reference)
| Format | Type | Run | Edit | New/Record | Notes |
|---|---|---|---|---|---|
| `.swp` | VBA macro | Yes | Yes | Yes | Standard VBA format. |
| `.swb` | Legacy VBA/SWBasic macro | Yes | Yes (auto-converts to `.swp`) | No | Older-style macro format. |
| `.dll` | VSTA macro output | Yes | No (edit source) | Build output | Run compiled VSTA macro. |
| `.vbproj` | VSTA VB.NET source project | No | Yes | Yes (VSTA installed) | Build to `.dll` to run. |
| `.csproj` | VSTA C# source project | No | Yes | Yes (VSTA installed) | Build to `.dll` to run. |

> If VSTA is not installed, SOLIDWORKS macro dialogs may show only `SW VBA Macros (*.swp)`. Always confirm format support in the target version's UI/Help.

## Version-by-Version Notes (2014-Now)

> Use this as a practical compatibility guide. Always verify exact member availability in the target version's API Help / Release Notes.

| Version (Year) | Macro/API/Tooling Notes (What to Watch) | Compatibility Impact / Action |
|---|---|---|
| 2014 | VBA macros (`.swp`) are the common format; VSTA macros (VB.NET/C#) exist via VSTA 1.0. Macro recorder generates VBA/VSTA macros. | Verify all APIs exist in 2014 Help. Do not paste code using newer members. |
| 2015 | VBA7 is used in SOLIDWORKS 2015+ (older releases used VBA6). VBA/VSTA 1.0 workflows continue. | Syntax is mostly the same, but environment/tooling differs from very old installs. Check API availability before reuse. |
| 2016 | SOLIDWORKS 2016 API Release Notes include many new interfaces/methods (e.g., MBD/3D PDF APIs, `MirrorComponents3`, selection/annotation/table/mass-property additions). | 2016+ APIs may fail on 2014/2015. Back-port by using older equivalent methods. |
| 2017 | VBA and VSTA 1.0 macro projects still common. VSTA 1.0 macros created in 2017 or earlier become important for later upgrade paths (2021+). | Keep source projects (`.vbproj/.csproj`) and document dependencies. |
| 2018 | **Major change:** VSTA 2015 (VSTA 3.0) introduced alongside VSTA 1.0. Option to enable VSTA version appears in system options (transition period). .NET macros can be edited/debugged with Visual Studio (better workflow). | VSTA setup can break macro edit/run if components are missing. Confirm VSTA version setting and installed prerequisites. |
| 2019 | Continued VSTA 1.0 / VSTA 3.0 transition period. SOLIDWORKS announced VSTA 1.0 end-of-life path (2020 last supported). | Stop creating new VSTA 1.0 macros; plan migration. |
| 2020 | **Last version supporting VSTA 1.0** (per deprecation timeline). VSTA 3.0 is the forward path. | Migrate legacy VSTA 1.0 macros before upgrading to 2021+. |
| 2021 | **Major change:** VSTA 2015 (VSTA 3.0) is active by default. VSTA 1.0 macros from previous releases are converted/upgraded when opened (upgrade flow). If VSTA is not installed, macro dialogs may show only VBA macros (`.swp`). | Opening old VSTA macros triggers conversion; test converted project/DLL on target machines. Keep backup of original. |
| 2022 | Ongoing API additions (see 2022 API Release Notes). Macro model remains VBA + VSTA 2015 (3.0). | New API calls from 2022+ are not backward compatible with older versions. |
| 2023 | Ongoing API additions and platform/workflow evolution (including SOLIDWORKS Connected considerations in some environments). | Validate in the exact target environment (Desktop/Connected) and version. |
| 2024 | API additions continue. Examples from SOLIDWORKS/CADSharp ecosystem include custom property manager access improvements for cut-list/components and save-as-previous-version options in API. | Macros using 2024-only members will fail on 2023 and earlier. |
| 2025 | VSTA 2015 remains the supported VSTA model; macro editing/running behavior continues under VSTA 2015 setup. 2025 API release notes include SP-specific additions (e.g., MBD STEP 242 data members in SP3 notes). | Confirm SP-level behavior when using newly added APIs. |
| 2026 | Current online API Help/Release Notes available by version. Continue using version-matched docs and "Availability" checks. | Do not assume 2026 examples run on older installs. Pin docs to 2026 when targeting 2026. |
| 2027 (Help available online) | API Help pages exist for 2027; use them only when targeting 2027. | Future-version docs are reference-only for older deployments. Never copy 2027-only APIs into 2014-2026 macros without checks. |

## High-Impact Changes to Remember

### 1. VBA vs VSTA macro tooling timeline (critical)
- **2014-2017:** VBA macros common; VSTA 1.0 common for .NET macros.
- **2018:** VSTA 3.0 (VSTA 2015) introduced; transition period begins.
- **2019-2020:** Migration window; **2020 is last VSTA 1.0 support**.
- **2021+:** VSTA 2015 (3.0) is default; legacy VSTA 1.0 macros are upgraded/converted when opened.

### 2. API compatibility rule (critical)
- **Backward compatible:** usually yes (older API calls often still work in newer SOLIDWORKS).
- **Forward compatible:** no (newer API calls do not work in older SOLIDWORKS).
- If a macro fails on an older version with "method/property not found", "compile error", or missing member behavior, check whether the API was added in a newer version.

### 3. Versioned method names (common pattern)
SOLIDWORKS often adds numbered versions of methods (for example `OpenDoc4/5/6`, `AddComponent4/5`, etc.).
- Use the newest method **supported by the target version**.
- When back-porting, you may need an older method name **and** matching parameter list.
- Do not just change the number blindly; verify the signature in that version's API Help.

### 4. Macro record/run/edit behavior differences
- `Tools > Macro > Record/Run/Edit/New` is the standard entry point (UI labels may vary slightly by year).
- VSTA macros may produce/build `.dll` outputs; VBA macros are commonly saved as `.swp`.
- When debugging VSTA macros with UI/event handlers, SOLIDWORKS has options related to stopping debugger on macro exit (version-specific setting).

## How to Check API Compatibility (Practical)
1. Open the API member page in SOLIDWORKS API Help.
2. Confirm the page/version selector matches the target SOLIDWORKS year.
3. Check the **Availability** / release information on the page.
4. If unavailable on target version:
   - Search for an older version of the same method/interface.
   - Or rewrite using alternative APIs supported by the target version.
5. Record the final target version in the macro header.

### Versioned Documentation URL Pattern
Use the year in the SOLIDWORKS Help URL when possible, for example:
- `https://help.solidworks.com/2018/english/api/sldworksapi/releasenotes-sldworksapi.html`
- `https://help.solidworks.com/2024/english/api/sldworksapiprogguide/GettingStarted/SOLIDWORKS_Macros.htm`
- `https://help.solidworks.com/2025/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`

(Replace the year with the target SOLIDWORKS version. Some paths/casing may differ slightly by year.)

## "If You Are On Version X but Copied Code From Version Y"

| Situation | Risk | Safe Fix |
|---|---|---|
| Target is older (e.g., 2016), code from newer (e.g., 2024) | Compile/runtime failure due to missing API | Replace with older supported API; check Availability in 2016 help |
| Target is newer (e.g., 2025), code from older (e.g., 2014) | Usually works, but may use obsolete patterns | Test and optionally modernize to newer supported APIs |
| VSTA macro from 2017 opened in 2021+ | Upgrade/conversion required | Back up source, open/upgrade in target version, rebuild and test |
| VSTA macro built for newer .NET/toolchain than installed | Won't load/build | Match VSTA/Visual Studio/.NET prerequisites for target SW version |

## Macro Header Version Fields (Recommended)
Add these fields to every macro/script:

```vb
' ==========================================================
' Macro Name: <MacroName>.swp
' Purpose: <What this macro does>
' Target SOLIDWORKS Version: <year, e.g. 2022>
' Tested SOLIDWORKS Version/SP: <year SPx>
' Macro Type: <VBA .swp / VSTA VB.NET / VSTA C#>
' API Compatibility Notes: <any version-specific calls>
' ==========================================================
```

## Pre-Run Compatibility Checklist (No-Error Focus)
- [ ] Target SOLIDWORKS year/SP is confirmed
- [ ] Macro type is confirmed (`.swp`, `.swb`, VSTA project, `.dll`)
- [ ] All API calls exist in the target version API Help
- [ ] No newer-version-only APIs are used
- [ ] Method versions/signatures match the target version
- [ ] Document type checks are present (Part/Assembly/Drawing)
- [ ] Null/selection/path validations are present
- [ ] Macro tested on a sample file in the target version

## Common Version-Related Errors and Fixes
- **Compile error: Sub or Function not defined / method not found**
  - Cause: API member does not exist in the target version.
  - Fix: Use an older supported method or alternate API.
- **Wrong number of arguments / type mismatch after back-porting**
  - Cause: Different method signature between versions.
  - Fix: Check the exact signature in the target version API Help.
- **VSTA macro will not open/edit as expected**
  - Cause: VSTA version/tooling mismatch (1.0 vs VSTA 2015/3.0) or missing components.
  - Fix: Match macro to target SW version; use VSTA 2015 workflow for SW 2021+.
- **Macro works in newer SOLIDWORKS but fails in older one**
  - Cause: Forward-compatibility issue.
  - Fix: Back-port APIs and retest on the older target version.

## Trusted References (Version-Aware)
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/
- SOLIDWORKS API Release Notes (select year): `https://help.solidworks.com/<year>/english/api/sldworksapi/releasenotes-sldworksapi.html`
- SOLIDWORKS Macros help page (select year): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- VSTA (VSTA 2015) help page (select year): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/vsta_2015.htm`
- SOLIDWORKS API Object Model Overview (select year): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_API_Object_Model_Overview.htm`
- CADSharp API change summaries: https://www.cadsharp.com/blog/
- Codestack macro/API guidance: https://www.codestack.net/solidworks-api/
- SolidWorks macro basics (record/debug concepts): https://cadbooster.com/macros-for-solidworks-the-absolute-basics/

## Advanced Topics — Version Impact (Cross-References)
When the task moves beyond a single-file macro, confirm these version-sensitive areas too:
- **Equations / design tables (`41`):** `IEquationMgr::Add2` vs `Add3` behavior differs by configuration count and release.
- **Document Manager API (`42`):** requires a license key; backward compatible (reads older files) but **not forward compatible** (cannot read files newer than the key).
- **Add-ins / PropertyManager / macro features (`44`):** PropertyManager handler interface versions and the C# Add-in Wizard template track the installed SOLIDWORKS year.
- **Newer API additions:** confirm new interfaces (for example the 2026 `IDSPBRMaterial` and 2026 selective-loading/import enhancements) exist in the **target** version before using them.

## Related Files
- `AGENT.md` (mandatory version-first workflow)
- `01-official-documentation-and-trusted-links.md`
- `05-macro-types-and-file-formats.md`
- `08-running-editing-and-saving-macros.md`
- `14-debugging-testing-and-common-errors.md`
- `15-best-practices-templates-and-maintenance.md`
- `40-events-and-event-driven-automation.md`
- `41-equations-global-variables-and-design-tables.md`
- `42-document-manager-api-and-references.md`
- `44-addins-propertymanager-pages-and-macro-features.md`