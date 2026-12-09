# 05 - Macro Types and File Formats

## Purpose
Explain the common SOLIDWORKS macro types and file formats, how they differ, and how to choose the right one for the target SOLIDWORKS version (2014-now).

## Common Macro Types

### 1. VBA Macros (`.swp`)
- **Most common** macro format in SOLIDWORKS.
- Editable in the built-in VBA editor (`Tools > Macro > Edit`).
- Good for quick automation, recorded macros, and many admin/productivity tasks.
- Usually starts from a `Sub main()` entry point.

**Best for:** Simple to medium automation tasks, rapid prototyping, personal/team scripts.

### 2. Legacy VBA Macro Files (`.swb`)
- Older VBA-style macro format seen in legacy environments.
- In practice, `.swp` is the standard format used by most modern workflows.
- If you receive `.swb` macros, validate and migrate/re-save into your supported workflow as needed.

**Best for:** Maintaining legacy macro assets.

### 3. VSTA / .NET Macros (VB.NET / C# projects and DLLs)
- Based on .NET (project files such as `.vbproj` / `.csproj`).
- Can provide better structure for larger tools (classes, projects, debugging workflows).
- Built output is commonly a `.dll` macro that SOLIDWORKS can run.
- Requires correct VSTA/tooling setup for the SOLIDWORKS version.

**Best for:** Larger or more structured automation, teams familiar with .NET, advanced projects.

## Supported Macro File Formats (Official)

| Format | Type | Run | Edit | New / Record | Notes |
|---|---|---|---|---|---|
| `.swp` | VBA macro (SOLIDWORKS macro project) | Yes | Yes | Yes (VBA new/record) | Standard/current VBA macro format. |
| `.swb` | Legacy VBA/SWBasic macro | Yes (legacy workflow) | Yes | No (legacy format) | Older-style macro file. When run or edited, SOLIDWORKS automatically converts it to `.swp`. |
| `.dll` | Built VSTA macro (VB.NET/C# output) | Yes | No (edit source project) | Build/debug output only | Built from a VSTA project; can be run like a `.swp` macro. |
| `.vbproj` | VSTA VB.NET macro project (source) | No (build to `.dll` first) | Yes | Yes (when VSTA installed/configured) | Source project for VSTA VB.NET macro. |
| `.csproj` | VSTA C# macro project (source) | No (build to `.dll` first) | Yes | Yes (when VSTA installed/configured) | Source project for VSTA C# macro. |

**Official dialog/filter behavior (important):**
- `Tools > Macro > Run`: SOLIDWORKS API Help shows `.swp` or `.dll`; SOLIDWORKS UI Help (Recording/Playing Macros) shows `*.swp, *.swb`.
- `Tools > Macro > Edit`: VBA macros default to `*.swp`; `.swb` can be edited but is auto-converted to `.swp` when run/edited.
- `Tools > Macro > New` (VSTA installed): save types include `SW VBA Macros (*.swp)`, `SW VSTA VB Macro (*.vbproj)`, `SW VSTA C# Macro (*.csproj)`.
- `Tools > Macro > Edit` (VSTA installed): open filters can include `SW VBA Macros (*.swp)`, `SW VSTA VB Macro (*.vbproj)`, `SW VSTA C# Macro (*.csproj)`, and `SW Macros (*.swp, *.swb, *.csproj, *.vbproj)`.
- If VSTA is not installed, SOLIDWORKS macro dialogs may show only `SW VBA Macros (*.swp)`.
- **Macro features that use VBA macros must be stored in `*.swp`** (SOLIDWORKS API Help).

## Quick Comparison

| Feature | VBA (`.swp`) | VSTA / .NET (`.vbproj`/`.csproj` + `.dll`) |
|---|---|---|
| Ease of starting | High | Medium/Low |
| Built-in editor support | Yes (VBA editor) | VSTA/Visual Studio workflow (version-dependent) |
| Best for small tasks | Yes | Possible, but heavier |
| Best for complex tools | Limited | Better |
| Sharing | Easy single macro file | Project + build outputs |
| Setup sensitivity | Low | Higher (VSTA components/prereqs) |

## How to Choose
- Choose **SWP (VBA)** when you need a quick solution for a repetitive task.
- Choose **VSTA/.NET** when the tool is complex, needs better structure, or will grow over time.
- Consider a **SOLIDWORKS add-in** when you need deep UI integration, lifecycle management, and robust deployment.

## Version Notes (Important, 2014-Now)
- **2014-2017:** VBA macros common; VSTA 1.0 common for .NET macros.
- **2018:** VSTA 3.0 (VSTA 2015) introduced alongside VSTA 1.0 (transition period).
- **2020:** Last SOLIDWORKS version supporting VSTA 1.0.
- **2021+:** VSTA 2015 (3.0) is active by default; older VSTA 1.0 macros may be upgraded/converted when opened.
- **VBA language level:** SOLIDWORKS 2015+ uses VBA7 (older versions used VBA6) — syntax is largely compatible, but always test on target version.

> Always confirm the target SOLIDWORKS version before choosing macro format and tooling. See `16-macro-version-updates-2014-to-now.md`.

## File/Project Artifacts You May See
- `.swp` : VBA macro file (standard)
- `.swb` : legacy VBA macro format (older-style; auto-converts to `.swp` when run/edited)
- `.vbproj` / `.csproj` : VSTA source project files
- `.dll` : built VSTA macro output (runnable macro binary)
- `bin/` / project folders : VSTA build outputs (version/workflow dependent)

## Practical Recommendations
- For most admins/users: start with **VBA `.swp`**.
- For shared team macros: use source control and a standard folder structure.
- For VSTA macros: store source, document build steps, and record target SW version.
- Keep a "works on version X" note in every macro.

## File Organization Tips
- Store macros in a dedicated folder, for example: `C:\SOLIDWORKS_Macros\`
- Separate folders by purpose:
  - `Production`
  - `Testing`
  - `Archive`
- Use clear names: `Export_ActiveDrawing_To_PDF.swp`

## Common Mistakes
- Assuming a `.dll` VSTA macro built for one environment works everywhere.
- Opening old VSTA 1.0 macros in 2021+ without backing up first.
- Sharing only a DLL with no source/project notes.
- Trying to run a VSTA source project (`.vbproj/.csproj`) instead of the built `.dll`.
- Editing a `.dll` instead of the VSTA source project.
- Using macro format without checking target SOLIDWORKS version/tooling.

## Checklist
- [ ] Target SOLIDWORKS version confirmed
- [ ] Macro format chosen (VBA or VSTA)
- [ ] Correct file format selected for the workflow (run/edit/new)
- [ ] Required tooling installed
- [ ] Source and runnable artifact stored
- [ ] Version notes documented

## Sources (Official)
- SOLIDWORKS Macros (API Help): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- Run SOLIDWORKS Macro (API Help): `https://help.solidworks.com/<year>/English/api/sldworksapiprogguide/GettingStarted/Run_Solidworks_Macro.htm`
- Edit or Debug SOLIDWORKS Macro (API Help): `https://help.solidworks.com/<year>/English/api/sldworksapiprogguide/GettingStarted/Edit_or_Debug_SolidWorks_Macro.htm`
- Recording and Playing Macros (SOLIDWORKS Help): `https://help.solidworks.com/<year>/English/SolidWorks/sldworks/c_recording_playing_macros.htm`
- VSTA (API Help): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/vsta_2015.htm`
- VBA Macro Files (Macro Features, API Help): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/Macro_Features/VBA_Macro_Files.htm`

## Related Files
- `04-introduction-to-solidworks-macros.md`
- `06-environment-setup-and-macro-security.md`
- `08-running-editing-and-saving-macros.md`
- `16-macro-version-updates-2014-to-now.md`
- `40-events-and-event-driven-automation.md`
- `43-python-and-external-language-automation.md`
- `44-addins-propertymanager-pages-and-macro-features.md`