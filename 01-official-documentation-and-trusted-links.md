# 01 - Official Documentation and Trusted Links

## Purpose
Centralize trusted, version-correct references for SOLIDWORKS macros, VBA, VSTA, and the SOLIDWORKS API. This file prevents using outdated or wrong-version documentation.

## Mandatory Version Note (Do This First)
Before using any API example or page, confirm the **target SOLIDWORKS version/year** (and SP if possible).  
Use the matching version of the Help/API docs to avoid forward-compatibility errors. See `16-macro-version-updates-2014-to-now.md` for the compatibility definitions and version notes.

## Official SOLIDWORKS Resources (Primary)

| Resource | URL / Pattern | Use it for |
|---|---|---|
| SOLIDWORKS Help Portal | https://help.solidworks.com/ | Entry point; select exact year/version |
| API Help (Programming Guide) | `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/Welcome.htm` | Concepts, setup, macro/VSTA guides |
| API Object Reference (sldworks) | `https://help.solidworks.com/<year>/english/api/sldworksapi/SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks_namespace.html` | Interfaces, methods, properties |
| API Release Notes (per year) | `https://help.solidworks.com/<year>/english/api/sldworksapi/releasenotes-sldworksapi.html` | What changed in that version |
| SOLIDWORKS Macros page | `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm` | Macro workflow, VBA/VSTA basics |
| Run SOLIDWORKS Macro | `https://help.solidworks.com/<year>/English/api/sldworksapiprogguide/GettingStarted/Run_Solidworks_Macro.htm` | Run dialog behavior, supported run file types |
| Edit or Debug SOLIDWORKS Macro | `https://help.solidworks.com/<year>/English/api/sldworksapiprogguide/GettingStarted/Edit_or_Debug_SolidWorks_Macro.htm` | Edit/debug workflow, `.swb` auto-conversion |
| Recording and Playing Macros | `https://help.solidworks.com/<year>/English/SolidWorks/sldworks/c_recording_playing_macros.htm` | Record/run/edit UI behavior and file filters |
| VSTA (2015) page | `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/vsta_2015.htm` | VSTA setup/conversion details, project filters |
| VBA Macro Files (Macro Features) | `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/Macro_Features/VBA_Macro_Files.htm` | Macro feature VBA file requirement (`*.swp`) |
| API Object Model Overview | `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_API_Object_Model_Overview.htm` | Object hierarchy and access patterns |
| SOLIDWORKS Support | https://www.solidworks.com/support/home | KB, support resources |
| MySolidWorks | https://my.solidworks.com/ | Training, forums, docs |

> Replace `<year>` with the target version (for example `2014`, `2018`, `2022`, `2025`, `2026`).

## Versioned Link Examples (Ready to Use)
- 2014 API Release Notes: `https://help.solidworks.com/2014/english/api/sldworksapi/releasenotes-sldworksapi.html`
- 2018 API Release Notes: `https://help.solidworks.com/2018/english/api/sldworksapi/releasenotes-sldworksapi.html`
- 2021 Macros Help: `https://help.solidworks.com/2021/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- 2025 VSTA Help: `https://help.solidworks.com/2025/english/api/sldworksapiprogguide/GettingStarted/vsta_2015.htm`
- 2026 Run Macro Help: `https://help.solidworks.com/2026/English/api/sldworksapiprogguide/GettingStarted/Run_Solidworks_Macro.htm`
- 2026 Edit Macro Help: `https://help.solidworks.com/2026/English/api/sldworksapiprogguide/GettingStarted/Edit_or_Debug_SolidWorks_Macro.htm`
- 2026 Recording/Playing Macros: `https://help.solidworks.com/2026/English/SolidWorks/sldworks/c_recording_playing_macros.htm`
- 2026 VBA Macro Files (Macro Features): `https://help.solidworks.com/2026/english/api/sldworksapiprogguide/Macro_Features/VBA_Macro_Files.htm`
- 2026 API Object Model: `https://help.solidworks.com/2026/English/api/sldworksapiprogguide/GettingStarted/SolidWorks_API_Object_Model_Overview.htm`

## Local Resources (Installed with SOLIDWORKS)
- **API SDK examples (typical path):** `C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\` (path can vary by install)
- **Local API Help:** Available if installed with SOLIDWORKS (useful offline; may match installed SP)
- **Macro recorder output:** Good starting point, but usually needs cleanup/generalization
- **Tools > Macro menu:** Run/Edit/New/Record entry points

## How to Use These References (Correct Workflow)
1. Start with the **Programming Guide** to understand the workflow/concept.
2. Open the **API Object Reference** page for the exact interface/method/property.
3. Match the documentation to your **SOLIDWORKS version** (use the version selector/URL year).
4. Check the member's **Availability** / release notes for version compatibility before using it in a macro.
5. Confirm method signature (parameters/order/types) in the same version docs.
6. Check local SDK examples for working sample code.
7. Test in the target SOLIDWORKS version on a sample file.

## Community Reference Hubs (Cross-check only)
These are independent community sources, not official SOLIDWORKS documentation.
- SOLIDWORKS Community/Forums: https://community.solidworks.com/
- CADSharp (API articles/summaries): https://www.cadsharp.com/blog/
- Codestack (SOLIDWORKS API examples/guides): https://www.codestack.net/solidworks-api/
- CAD Booster (macro fundamentals/debugging): https://cadbooster.com/macros-for-solidworks-the-absolute-basics/
- Stack Overflow (`solidworks` tag): https://stackoverflow.com/questions/tagged/solidworks

> Community code is helpful, but always verify against official version-matched API Help before production use.

## What to Capture When Saving a Reference
- SOLIDWORKS year/SP
- API interface + member name
- Help URL (versioned)
- Whether tested in target version
- Any replacement API for older versions

## Common Link Mistakes to Avoid
- Using "latest" docs while targeting an older SOLIDWORKS version.
- Copying a method name without checking its parameter list in the target version.
- Assuming VSTA instructions are identical across 2014-2020 vs 2021+.
- Using community snippets without checking API Availability.

## Quick Checklist
- [ ] Target SOLIDWORKS version/SP confirmed
- [ ] Versioned Help URL opened
- [ ] API member Availability checked
- [ ] Signature checked
- [ ] Example tested on target version

## Related Files
- `02-community-problems-and-solutions.md`
- `09-solidworks-api-object-model-overview.md`
- `12-practical-macro-examples.md`
- `16-macro-version-updates-2014-to-now.md`