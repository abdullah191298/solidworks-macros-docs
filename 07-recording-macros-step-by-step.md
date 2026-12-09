# 07 - Recording Macros Step by Step

## Purpose
Show how to create a SOLIDWORKS macro by recording actions, then clean it into a safer, reusable script.

## Prerequisites
- SOLIDWORKS installed and macro tools available (see `06-environment-setup-and-macro-security.md`).
- Confirm the target SOLIDWORKS version/year (recorded macro behavior/API calls can differ by version; see `16-macro-version-updates-2014-to-now.md`).
- A sample part, assembly, or drawing to test on (use a copy).

## Before You Record (Important)
- Plan the exact steps you want to automate.
- Start from a known clean state (correct document open, correct units/view/selection state).
- Avoid unnecessary clicks (the recorder captures them).
- Decide where to save the macro (trusted folder).

## Steps to Record a Macro
1. **Open a sample document** (part/assembly/drawing copy).
2. **Start recording**
   - `Tools > Macro > Record`, or click **Record/Pause Macro** on the Macro toolbar.
3. **Perform the actions** you want to automate.
   - Keep the sequence short and deliberate.
4. **Pause if needed** (optional)
   - Use Pause when you must do actions that should not be recorded.
5. **Stop recording**
   - `Tools > Macro > Stop`.
6. **Save the macro**
   - Choose a clear name and save as `.swp` (e.g., `Export_ActiveDrawing_To_PDF.swp`).
7. **Test the macro**
   - Run it on another sample file to confirm it works.

## What Recording Captures Well
- Simple menu commands
- Straightforward feature/tool actions
- Basic workflows with minimal branching
- A starting sequence of API calls you can learn from

## What Recording Often Handles Poorly
- Logic (if/else decisions)
- Loops (batch processing multiple items)
- Dynamic selections across different models
- Error handling
- Robust behavior across document types
- Version compatibility decisions

## Common Recorder Output Problems
- Hard-coded selections (`SelectByID2` with specific names/coordinates)
- Hard-coded file paths
- Assumes active document exists and is correct type
- Assumes specific feature names/configurations exist
- No validation or user messages

## After Recording: Clean-Up Checklist (Mandatory)
1. Open in VBA editor (`Tools > Macro > Edit`).
2. Add `Option Explicit`.
3. Add active-document check (`If swModel Is Nothing Then ...`).
4. Add document type check (`GetType()` / `swDocPART/ASSEMBLY/DRAWING`).
5. Replace fragile selections with API traversal where possible.
6. Remove unnecessary lines and duplicate selections.
7. Add error handling and clear messages.
8. Add macro header with target/tested SOLIDWORKS version.
9. Test on a different sample file.

## Example: Recorded-to-Usable Mindset
Recorded code is often a **prototype**. Treat it as:
- Good for discovering API calls
- Not automatically production-ready

Refactor before sharing or relying on it.

## Good Recording Practices
- Record one task per macro.
- Use simple names and small scope.
- Save immediately after recording.
- Record in the same SOLIDWORKS major version used by the target users when possible.
- Keep a "raw recorded" copy and a "cleaned" copy during learning.

## Testing After Recording
Test at least these cases:
- Correct document type (happy path)
- No document open
- Wrong document type
- Unsaved file (if macro uses path/save/export)
- A second model with different names

## Sources (Official / Trusted)
- SOLIDWORKS Help (Macros): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- SOLIDWORKS Help portal: https://help.solidworks.com/
- CAD Booster (record/edit/debug macro basics): https://cadbooster.com/macros-for-solidworks-the-absolute-basics/

## Related Files
- `06-environment-setup-and-macro-security.md`
- `08-running-editing-and-saving-macros.md`
- `10-vba-essentials-for-solidworks-macros.md`
- `12-practical-macro-examples.md`
- `14-debugging-testing-and-common-errors.md`
- `16-macro-version-updates-2014-to-now.md`