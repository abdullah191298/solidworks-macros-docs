# 44 - Add-ins, PropertyManager Pages, and Macro Features

## Purpose
Explain the practical step from a macro to deeper SOLIDWORKS integration: add-ins (`ISwAddin`), PropertyManager pages, task pane/command UI, and macro features (`IMacroFeatureData`). This is the hands-on companion to the migration guidance in `37`.

## When to Use
- You need persistent toolbar/CommandManager buttons every session.
- You need a native-looking PropertyManager page for user input.
- You need event-driven behavior across the whole session (see `40`).
- You need a custom feature stored in the model tree (a "macro feature").

## When Not to Use
- A one-off task on the open document → a `.swp` macro is faster.
- Light user input → a VBA UserForm may be enough (see `31`).
- You only need to run periodically → Task Scheduler (see `49`).

## Macro vs Add-in (decision view)

| Capability | VBA Macro | Add-in (`ISwAddin`) |
|---|---|---|
| Time to first result | Minutes | Hours (project, registration) |
| Persistent UI/buttons every session | Limited | Yes (CommandManager/TaskPane) |
| PropertyManager page | Limited | Yes |
| Event subscriptions across session | Possible but fragile | Natural |
| Deployment | Copy a file | Installer/registry, versioning |
| Best for | Quick tools | Productized internal tools |

## Add-in Basics (`ISwAddin`)
An add-in is a compiled COM library (.dll) that implements `ISwAddin` and is registered with Windows; SOLIDWORKS loads it in-process. Entry points:

```csharp
public class SwAddin : ISwAddin
{
    public bool ConnectToSW(object ThisSW, int Cookie)
    {
        // cache ISldWorks, register UI (CommandManager, TaskPane), subscribe events
        return true;
    }

    public bool DisconnectFromSW()
    {
        // remove UI, unsubscribe events, release COM objects
        return true;
    }
}
```
- Requires references: `SolidWorks.Interop.sldworks`, `SolidWorks.Interop.swpublished`, `SolidWorks.Interop.swconst`.
- Registration: per-user or per-machine (regasm/installer); document your choice.
- Always unsubscribe and release COM objects in `DisconnectFromSW` to avoid crashes on unload.

## CommandManager / Toolbar / Task Pane
- Add a tab/group with commands via `ICommandManager` (`CreateCommandGroup2`, `AddCommandItem2`).
- Handle `ICommandGroup` callbacks (enable/disable, click).
- Task pane views use `ITaskpaneView` for docked panels.
- Keep icon/callback IDs centralized; version your command IDs.

## PropertyManager Page (`IPropertyManagerPage2`)
A PropertyManager page makes input look native. Steps:
1. Implement a handler class that implements `IPropertyManagerPage2Handler9` (version-specific).
2. Create the page: `ISldWorks::CreatePropertyManagerPage`.
3. Add controls in `OnAfterActivation` (textbox, combo, checkbox, selection box).
4. Read/write values in the handler events; validate before applying.
5. Close with OK/Cancel and clean up the handler.

```csharp
// PSEUDOCODE ONLY - illustrative, not compilable.
// options, handler, and errors are intentionally undefined here;
// define them for the target SOLIDWORKS version before use.
IPropertyManagerPage2 page = swApp.CreatePropertyManagerPage(
    "My Tool", options, handler, ref errors);
page.AddGroupBox(groupId, "Options");
page.AddTextBox(textId, "Prefix:", 20);
```
> Exact option flags, control IDs, and handler interface version vary by SOLIDWORKS release. Verify in the target version's Help and the C# Add-in Wizard template (see Sources).

## Macro Features (`IMacroFeatureData`)
A macro feature is an application-defined feature stored in the model tree. Its behavior is defined by:
- functions in a **VBA macro (`*.swp`)**, or
- a **COM/.NET add-in** (DLL).

Key ideas:
- VBA-based macro features **must be stored in `*.swp`** (see `05`).
- Implement `IMacroFeatureData` to define/edit/regenerate; callbacks fire on rebuild.
- Macro features can run code automatically on **rebuild/load** — a common way to "auto-run" logic per model (compare `40`).
- Security: treat macro features as executable content; review before distribution (see `35`, `48`).

## Project Setup Checklist (C# Add-in)
- [ ] Visual Studio project + SOLIDWORKS add-in template (or Add-in Wizard).
- [ ] References to `sldworks`, `swpublished`, `swconst` (Copy Local as appropriate).
- [ ] `ComVisible(true)` and registration attributes set.
- [ ] CommandManager/TaskPane UI wired with icons and callbacks.
- [ ] Event subscriptions added and removed symmetrically.
- [ ] Build, register, and test on the target SOLIDWORKS version.

## Common Pitfalls
- Not releasing COM objects → SOLIDWORKS crashes on unload.
- Duplicate event handlers / duplicate command groups after reload.
- Assuming one handler interface version works across all SOLIDWORKS years.
- Registering per-machine without admin rights (or per-user when a machine-wide install is required).
- Macro feature built/registered for a different bitness or version.
- Shipping a DLL without source/version notes (`36`).

## Version Notes (2014-Now)
- PropertyManager page handler interfaces and option flags evolve; the C# Add-in Wizard template matches the installed version.
- VSTA 2015 (3.0) is the default for 2021+; legacy VSTA 1.0 macros may convert (see `16`).
- Macro features that use VBA still require `*.swp` regardless of version. Verify all members on the target version.

## Test Checklist
- [ ] Target version/SP confirmed; interfaces verified
- [ ] Add-in loads and unloads cleanly (no orphan process/crash)
- [ ] CommandManager/TaskPane appears and commands work
- [ ] PropertyManager page validates input and applies correctly
- [ ] Macro feature regenerates on rebuild/load
- [ ] Deployment/registration tested per-user and per-machine as intended
- [ ] Source and version notes stored

## Sources (Official)
- Create PropertyManager Page Example (C#): https://help.solidworks.com/2025/English/api/sldworksapi/Create_PropertyManager_Page_Example_CSharp.htm
- Inspecting the C# Add-in Template: https://help.solidworks.com/2026/english/api/sldworksapiprogguide/Overview/Using_SolidWorks_C__Add-In_Wizard_to_Create_C__Add-In.htm
- Overview of Macro Features: https://help.solidworks.com/2027/english/api/sldworksapiprogguide/Macro_Features/Overview_of_Macro_Features.htm (مرجع مستقبلي - تحقق من توفره)

## Sources (Community / Cross-check)
- SolidWorksAddinFramework (open-source helpers): https://github.com/Weingartner/SolidworksAddinFramework
- Macro vs add-in vs app (decision guide): https://swmacroflow.in/guides/do-you-need-a-solidworks-add-in

## Related Files
- `05-macro-types-and-file-formats.md`
- `37-migration-vba-to-vsta-and-addins.md`
- `40-events-and-event-driven-automation.md`
- `36-team-deployment-source-control-and-release-process.md`
- `16-macro-version-updates-2014-to-now.md`
