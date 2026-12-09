# 08 - Running, Editing, and Saving Macros

## Purpose
Describe the day-to-day workflow for running, editing, testing, and saving SOLIDWORKS macros (VBA and VSTA) safely.

## Running a Macro
1. Confirm the **target SOLIDWORKS version/year** matches the macro's tested version (see `16-macro-version-updates-2014-to-now.md`).
2. Open the document you want the macro to act on (if required).
3. Go to `Tools > Macro > Run`.
4. Browse to the macro file.
   - VBA macro: `.swp` (common) or `.swb` (legacy VBA/SWBasic)
   - VSTA macro: built `.dll` (run the compiled output, not the `.vbproj/.csproj` source)
5. Select the macro and the procedure/method (often `main` for VBA).
6. Click **Open/Run**.

### Supported Formats for Run (Official)
- SOLIDWORKS API Help (Run Macro): locate macro file (`.swp` or `.dll`).
- SOLIDWORKS UI Help (Recording/Playing Macros): run macro file (`*.swp`, `*.swb`).
- If VSTA is not installed, macro dialogs may show only `SW VBA Macros (*.swp)`.

### Before Running
- Confirm the active document is the correct one.
- Confirm the document type (Part/Assembly/Drawing) matches the macro.
- Confirm the macro was validated for this SOLIDWORKS version (API compatibility check).
- Use a test copy for unfamiliar or destructive macros.

## Editing a Macro
1. Go to `Tools > Macro > Edit`.
2. Open the macro file.
3. For VBA macros (`.swp`), review in the VBA editor:
   - Modules
   - `Sub main()` entry point
   - References (`Tools > References`)
4. You can also open legacy `.swb` files, but when a `.swb` file is run or edited it is automatically converted to `.swp`.
5. For VSTA macros, edit the source project (`.vbproj` / `.csproj`), not the built `.dll`. The project opens in the configured VSTA/Visual Studio workflow for your SOLIDWORKS version.

### Supported Formats for Edit/New (Official, VSTA-installed environments)
- **Edit filters (common):** `SW VBA Macros (*.swp)`, `SW VSTA VB Macro (*.vbproj)`, `SW VSTA C# Macro (*.csproj)`, `SW Macros (*.swp, *.swb, *.csproj, *.vbproj)`
- **New/Save as type (VSTA installed):** `SW VBA Macros (*.swp)`, `SW VSTA VB Macro (*.vbproj)`, `SW VSTA C# Macro (*.csproj)`
- **If VSTA is not installed:** macro dialogs may contain only `SW VBA Macros (*.swp)`

### Recommended Edits After Recording
- Add `Option Explicit`
- Add null checks (`If swModel Is Nothing Then ...`)
- Add document type validation
- Add comments and meaningful variable names
- Replace hard-coded selections/paths when possible
- Add version notes and compatibility comments

## Running VSTA Macros (.NET)
- VSTA macros are authored as source projects (`.vbproj` / `.csproj`) and run as built `.dll` outputs.
- In SOLIDWORKS 2021+, VSTA 2015 (3.0) is the default model.
- Legacy VSTA 1.0 macros may need conversion/upgrade when opened in newer SOLIDWORKS versions.
- When running VSTA DLL macros from `ISldWorks::RunMacro2`, use the DLL path and the method name (for C# macros the method is commonly `Main`, case-sensitive).

Always back up VSTA source before opening in a newer SOLIDWORKS version.

## Saving a Macro
- Use descriptive file names:
  - `Export_Drawing_To_PDF.swp`
  - `Update_CustomProperties.swp`
- Keep a version note in the header (see template below).
- Save backups before major edits.
- Store in a stable trusted folder (so macro buttons/shortcuts do not break).

### Suggested Header Template
```vb
' Macro Name: Export_Drawing_To_PDF.swp
' Purpose: Export the active drawing as PDF
' Author: <Name>
' Date: <YYYY-MM-DD>
' Target SOLIDWORKS Version: <e.g., 2022>
' Tested SOLIDWORKS Version/SP: <e.g., 2022 SP5>
' Notes: Run on an active drawing document. Verify API availability for target version.
```

## Version-Safe Run/Save Practices
- Save a copy before porting macro code between SOLIDWORKS years.
- Record target/tested version in the header and changelog.
- When reusing examples from the web, check API Availability for your target version (`16`).
- Keep one "known-good" version per SOLIDWORKS major release if your team uses multiple versions.

## Testing Workflow
1. Test on a sample file.
2. Test edge cases (no active document, wrong document type, missing selection).
3. Run on production copy after confirmation.
4. Re-test after SOLIDWORKS upgrade or SP change.

## Common Run/Edit/Save Issues
- **Run dialog opens in wrong folder:** configure Macro file location (`06`).
- **Macro not visible:** wrong extension/filter or wrong folder.
- **Edit opens wrong project / conversion prompt (VSTA):** version migration path; back up first.
- **Macro button broken:** file moved/renamed; update button path (`13`).
- **Works on one PC but not another:** version mismatch, missing references, blocked file.

## Checklist
- [ ] Target SW version confirmed
- [ ] Correct file format selected for action (Run: `.swp/.swb/.dll`, Edit: `.swp/.swb/.vbproj/.csproj`)
- [ ] Correct file selected (`.swp` / VSTA `.dll` output / VSTA project source)
- [ ] Correct document context
- [ ] Backup taken before edits
- [ ] Header/version notes updated
- [ ] Tested on sample and edge cases

## Sources (Official / Trusted)
- SOLIDWORKS Help (Macros): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- SOLIDWORKS Help (Run Macro): `https://help.solidworks.com/<year>/English/api/sldworksapiprogguide/GettingStarted/Run_Solidworks_Macro.htm`
- SOLIDWORKS Help (Edit or Debug Macro): `https://help.solidworks.com/<year>/English/api/sldworksapiprogguide/GettingStarted/Edit_or_Debug_SolidWorks_Macro.htm`
- SOLIDWORKS Help (Recording and Playing Macros): `https://help.solidworks.com/<year>/English/SolidWorks/sldworks/c_recording_playing_macros.htm`
- SOLIDWORKS Help (VSTA 2015): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/vsta_2015.htm`
- SOLIDWORKS Help portal: https://help.solidworks.com/

## Related Files
- `05-macro-types-and-file-formats.md`
- `06-environment-setup-and-macro-security.md`
- `07-recording-macros-step-by-step.md`
- `12-practical-macro-examples.md`
- `13-custom-ui-buttons-shortcuts-and-menus.md`
- `14-debugging-testing-and-common-errors.md`
- `16-macro-version-updates-2014-to-now.md`
- `40-events-and-event-driven-automation.md`
- `43-python-and-external-language-automation.md`