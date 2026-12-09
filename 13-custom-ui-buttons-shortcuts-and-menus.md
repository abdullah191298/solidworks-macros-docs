# 13 - Custom UI: Buttons, Shortcuts, and Menus

## Purpose
Explain how to make macros easy to access through SOLIDWORKS toolbar buttons, keyboard shortcuts, and command locations, and how to maintain them safely.

## Prerequisites
- Macro file exists and is tested (`.swp` or supported VSTA macro output).
- Macro stored in a stable folder (prefer trusted location).
- Target SOLIDWORKS version confirmed (UI labels may vary by version).

## 1. Add a Macro Button (Command)
You can assign a macro to a toolbar/command button for one-click execution.

### Typical Steps
1. Go to `Tools > Customize`.
2. Open the **Commands** tab.
3. Select the **Macro** category.
4. Drag the **New Macro Button** to a toolbar or CommandManager area.
5. In the Customize Macro Button dialog, set:
   - **Macro path** (full path to `.swp` or macro `.dll`)
   - **Method/Subroutine** (e.g., module `main` / method `main`)
   - **Tooltip / Prompt**
   - **Icon** (optional)
6. Click OK and test the button.

> In VBA macros, the entry point is often `Sub main()`. In .NET macros, the method name/casing can matter.

## 2. Assign a Keyboard Shortcut
For frequently used macros:
1. Go to `Tools > Customize > Keyboard`.
2. Search for the macro command/button entry.
3. Assign an available shortcut.
4. Test for conflicts with existing shortcuts.

Tips:
- Use shortcuts for high-frequency macros only.
- Document team shortcuts to avoid conflicts.

## 3. Place Macros Where Users Work
Good placement options:
- CommandManager tab/group
- Frequently used toolbar
- Quick Access/shortcut workflows (depending on setup)
- Mouse gestures (if assigned in your SOLIDWORKS version/workflow)

Choose locations based on user workflow (part modeling, drawing, assembly).

## 4. Team Sharing Best Practices
- Store shared macros in a trusted standard path (local or controlled network path).
- Use consistent names and tooltips.
- Document what each macro does and which document type it supports.
- Keep a "Production" folder separate from "Testing".
- Keep read-only copies of approved macros.

## 5. Maintenance
- If a macro file is moved or renamed, update the button path.
- Re-test buttons after SOLIDWORKS upgrades (and confirm macro version compatibility).
- Keep an icon/tooltip convention so users can recognize trusted macros.
- Remove old/broken buttons to prevent wrong macro launches.

## Common Problems
- **Button does nothing:** wrong path/method name, macro blocked, or macro error.
- **Button worked before, now fails:** macro file moved/renamed or SOLIDWORKS upgraded.
- **Wrong macro runs:** duplicate names/icons; standardize naming.
- **VSTA macro fails from button:** build output/path changed or VSTA runtime mismatch.

## Checklist
- [ ] Macro tested manually before assigning button
- [ ] Stable macro path used
- [ ] Correct method selected
- [ ] Tooltip/icon set
- [ ] Button tested on target SW version
- [ ] Team location documented

## Sources (Official / Trusted)
- SOLIDWORKS Help (Customize / macros UI varies by version): https://help.solidworks.com/
- SOLIDWORKS Macros Help (versioned): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`

## Related Files
- `06-environment-setup-and-macro-security.md`
- `08-running-editing-and-saving-macros.md`
- `15-best-practices-templates-and-maintenance.md`
- `16-macro-version-updates-2014-to-now.md`