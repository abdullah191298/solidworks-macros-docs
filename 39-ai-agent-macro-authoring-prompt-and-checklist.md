# 39 - AI Agent Macro Authoring Prompt and Checklist

## Purpose
Use this file when asking an AI agent to create or fix a SOLIDWORKS macro using this documentation set. It forces version-safe, testable, production-ready output.

## Mandatory Inputs (Collect Before Writing Code)
Ask the user for these first:

1. **Target SOLIDWORKS version/year + Service Pack** (example: `SOLIDWORKS 2021 SP5`)
2. **Macro type / format**: `VBA (.swp)` (or legacy `.swb` source) / `VSTA VB.NET (.vbproj + .dll)` / `VSTA C# (.csproj + .dll)`
3. **Document type**: Part / Assembly / Drawing / multiple
4. **Task goal** (exact result expected)
5. **Run scope**: active document only / batch folder / selected items
6. **Inputs/outputs**: properties, folder paths, file names, export formats, overwrite rules
7. **Constraints**: PDM/3DEXPERIENCE, read-only files, no UI, must log, company standards

If the version is unknown, the agent must stop short of "final verified code" and provide a draft + version verification steps.

## Required Reading Order (for the AI Agent)
1. `AGENT.md` (workflow + quality gate)
2. `16-macro-version-updates-2014-to-now.md` (**mandatory version gate**)
3. `01-official-documentation-and-trusted-links.md` (version-matched Help links)
4. Task-specific files:
   - Setup/run: `05`, `06`, `08`
   - VBA/API basics: `03`, `09`, `10`, `11`
   - Examples/debug: `12`, `14`, `02`
   - Batch/export: `20`, `25`
   - Properties/config/BOM: `21`, `22`, `33`
   - Drawings: `24`
   - Selection/geometry/features: `28`, `29`, `30`
   - UI/UserForm: `31`, `13`
   - Excel/CSV: `32`
   - Performance/security/deployment: `17`, `18`, `19`, `23`, `34`, `35`, `36`, `38`
   - Events/auto-run: `40`
   - Equations/design tables: `41`
   - Read/write without SOLIDWORKS (Document Manager): `42`
   - Python/external automation: `43`
   - Add-ins/PropertyManager/macro features: `44`
   - Drawing tables (BOM/revision/balloons): `45`
   - Sheet metal/weldment cut-lists: `46`
   - Localization/units/naming: `47`
   - Signing/enterprise policy: `48`
   - Task Scheduler/scheduled automation: `49`

## Copy-Paste Prompt (for ChatGPT / Copilot / other AI agent)
```text
You are a SOLIDWORKS macro engineering assistant.
Your job is to produce a correct, safe, version-compatible macro.

MANDATORY RULES (do not skip):
1) Before writing final code, confirm these inputs:
   - Target SOLIDWORKS version/year and Service Pack
   - Macro type (VBA .swp / VSTA VB.NET / VSTA C#)
   - Document type (Part/Assembly/Drawing)
   - Task scope (active document or batch)
   - Inputs/outputs (paths, names, export format, properties)
   - Environment constraints (PDM/3DEXPERIENCE, read-only, no dialogs, etc.)
2) Read and follow:
   - solidworks-macros-docs/AGENT.md
   - solidworks-macros-docs/16-macro-version-updates-2014-to-now.md
   - solidworks-macros-docs/01-official-documentation-and-trusted-links.md
   Then use the relevant task files in solidworks-macros-docs/.
3) Version gate:
   - Check every SOLIDWORKS API call against the target version Help (Availability + signature).
   - Do NOT use newer APIs for an older target SOLIDWORKS version.
   - Confirm supported macro file format for the workflow (Run/Edit/New): `.swp/.swb/.dll/.vbproj/.csproj` as applicable.
   - If version is unknown, output a DRAFT and list exact items to verify.
4) Coding requirements:
   - Use safe guards (no active doc, wrong doc type, unsaved file/path issues, missing selection).
   - Use Option Explicit (VBA) and clear names.
   - Add error handling and user-friendly messages.
   - Avoid fragile SelectByID2 when traversal is practical.
   - For batch macros: log per-file success/failure and do not silently overwrite.
5) Output format (required):
   A. Assumptions and confirmed inputs
   B. Target SOLIDWORKS version and compatibility notes
   C. Full macro code (ready to paste)
   D. How to install/run (and how to save as .swp if VBA)
   E. Test checklist (happy path + edge cases)
   F. APIs used + what to verify in target-version Help
   G. Risks/limitations

If you cannot verify an API for the target version, say so explicitly.
```

## Required Output Contract (Reject if Missing)
The AI result should include:

- [ ] Target SOLIDWORKS year/SP stated
- [ ] Macro type stated (`.swp` VBA or VSTA)
- [ ] Correct macro file format stated for the workflow (`.swp/.swb/.dll/.vbproj/.csproj`)
- [ ] Document scope stated
- [ ] API compatibility checked against target version (or clearly marked "needs verification")
- [ ] Full code (no pseudocode-only)
- [ ] Preconditions/guards in code
- [ ] Error handling in code
- [ ] Run/save steps
- [ ] Test cases (including failure cases)
- [ ] Version-sensitive notes

## Macro Header Template (VBA)
```vb
' ==========================================================
' Macro Name: <MacroName>.swp
' Purpose: <What this macro does>
' Target SOLIDWORKS Version: <year, e.g. 2020>
' Tested SOLIDWORKS Version/SP: <year SPx or "not tested">
' Macro Type: VBA (.swp)
' Document Type: <Part/Assembly/Drawing/Any>
' Preconditions: <open doc, saved, selection, etc.>
' Outputs: <files/properties/messages/logs>
' API Compatibility Notes: <version-sensitive APIs or "verified for target version">
' ==========================================================
Option Explicit
```

## "Correct Macro" Minimum Code Pattern (VBA)
```vb
Option Explicit

Sub main()
    On Error GoTo ErrHandler

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    ' 1) Guard: active document
    If swModel Is Nothing Then
        MsgBox "No active document. Open a file and try again.", vbExclamation
        Exit Sub
    End If

    ' 2) Guard: document type (example: drawing)
    If swModel.GetType() <> swDocDRAWING Then
        MsgBox "This macro works on Drawing documents only.", vbExclamation
        Exit Sub
    End If

    ' 3) Guard: saved/path when needed
    If swModel.GetPathName() = "" Then
        MsgBox "Save the document first.", vbExclamation
        Exit Sub
    End If

    ' TODO: task logic here (version-checked APIs only)

    MsgBox "Done.", vbInformation
    Exit Sub

ErrHandler:
    MsgBox "Macro error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub
```

## Pre-Delivery Verification Checklist (Agent Self-Check)
- [ ] Confirmed target SW version/year/SP
- [ ] Read `AGENT.md` and `16`
- [ ] Used version-matched Help links from `01`
- [ ] No API assumed from newer version
- [ ] Checked method signatures (not only method names)
- [ ] Added guards for null/type/path/selection
- [ ] Added error handling
- [ ] Included run/save instructions
- [ ] Included tests for success + failure cases
- [ ] Included limitations and rollback/safety note

## How to Save as `.swp` (VBA)
1. Open SOLIDWORKS (target version).
2. `Tools > Macro > New...` (or Edit existing macro).
3. Paste the VBA code into a module.
4. Save as `.swp` with a clear name.
5. Run on a **copy** of a test file first.

## Macro File Format Quick Reference (Official)
- `.swp` = VBA macro (run/edit/new/record)
- `.swb` = legacy VBA macro (can run/edit; auto-converts to `.swp` when run/edited)
- `.dll` = VSTA macro binary (run)
- `.vbproj/.csproj` = VSTA macro source projects (new/edit; build to `.dll` to run)
- If VSTA is not installed, SOLIDWORKS may show only `SW VBA Macros (*.swp)`.

## Notes for VSTA Requests
- Ask for SW version first (VSTA 1.0 vs VSTA 2015/3.0 matters; see `05` and `16`).
- Include project type (VB.NET/C#), Visual Studio/VSTA prerequisites, and build output (`.dll`) steps.
- State file usage clearly: edit `.vbproj/.csproj`, run `.dll` (not the project file).
- Do not claim a VSTA macro is "ready" without target-version tooling verification.
