# 14 - Debugging, Testing, and Common Errors

## Purpose
Provide a practical guide for debugging SOLIDWORKS macros, testing them safely, and fixing common errors (including version-compatibility failures).

## Debugging Tools (VBA Editor)
- **Breakpoints (F9):** Pause execution on a specific line.
- **Step Into (F8):** Run line by line.
- **Step Over (Shift+F8):** Run called procedures without stepping inside.
- **Locals Window:** Inspect variable values.
- **Watch Window:** Monitor specific expressions.
- **Immediate Window:** Print debug output (`Debug.Print`).

### Useful Debug Pattern
```vb
Debug.Print "Type=" & swModel.GetType()
Debug.Print "Path=" & swModel.GetPathName()
```

## Testing Strategy
Always test in layers:
1. **Sample file** (safe copy)
2. **Edge cases** (no document open, wrong doc type, missing selection)
3. **Real-world file copy** before production use
4. **Target SOLIDWORKS version/SP** (mandatory for compatibility)

### Recommended Test Cases
- No active document
- Wrong document type (part vs assembly vs drawing)
- Unsaved document (when path is required)
- Missing custom property / missing feature / empty selection
- Large assembly or complex drawing (performance)
- Different SOLIDWORKS version than where macro was written (if applicable)

## Common Errors and Fixes

### "Object variable or With block variable not set" (Run-time error 91)
- **Cause:** Object not initialized (e.g., `swModel` is `Nothing`).
- **Fix:** Add guard checks and confirm active document/selection.

### Type mismatch / wrong API call context
- **Cause:** Using a drawing-only API on a part/assembly.
- **Fix:** Check `swModel.GetType()` before calling type-specific methods.

### Macro runs but nothing happens
- **Cause:** Silent failure, wrong selection, or condition not met.
- **Fix:** Step through code, add `MsgBox`/`Debug.Print`, verify assumptions.

### File path/export failures
- **Cause:** Document not saved, invalid path, permissions.
- **Fix:** Validate `GetPathName()` and target folder before export.

### Missing VBA references
- **Cause:** Broken library references.
- **Fix:** VBA editor > `Tools > References` and resolve missing items.

### API not available in this SOLIDWORKS version / compile error on method
- **Cause:** Macro uses a newer API than the target SOLIDWORKS version supports (forward-compatibility issue).
- **Fix:** Confirm target version first, check API Help "Availability" for that version, then replace with an older supported method/signature or alternate logic (see `16-macro-version-updates-2014-to-now.md`).

### Wrong number of arguments / signature mismatch
- **Cause:** Method version differs by SOLIDWORKS release.
- **Fix:** Use the method signature from the target version's API Help (not just a different method number guess).

### VSTA macro cannot run/edit/build
- **Cause:** VSTA version/tooling mismatch or missing components.
- **Fix:** Match VSTA setup to SOLIDWORKS version (2021+ uses VSTA 2015/3.0 model). Back up and upgrade legacy projects carefully.

## Debugging Checklist
1. Reproduce the issue consistently.
2. Confirm SOLIDWORKS version/SP and macro type.
3. Confirm the API calls are supported in that SOLIDWORKS version (see `16`).
4. Check active document type.
5. Step to the failing line.
6. Inspect object values (`Nothing`, empty arrays, wrong type).
7. Add validation and user-friendly error messages.
8. Retest on sample and edge cases.

## Version-Triage Quick Table

| Symptom | Likely cause | First fix |
|---|---|---|
| Compile error on known API name | API too new for target SW | Check Availability in target-year Help |
| Works in SW 2024, fails in SW 2018 | Forward compatibility issue | Back-port API calls/signatures |
| VSTA macro fails to open in SW 2022 | Legacy VSTA project/tooling mismatch | Upgrade project using SW 2021+ VSTA 2015 flow |
| Run/Edit blocked | Security/MOTW/install issue | Unblock file, check macro settings, test known-good macro |

## Logging / User Feedback Best Practices
- Show start/end messages for manual macros.
- Show clear failure reason ("No active drawing", "Save file first").
- Include error number/description in unexpected failures.
- For batch macros, log file name + result to Immediate Window or a text file.

## Sources (Official / Trusted)
- SOLIDWORKS Macros Help (versioned): `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/SolidWorks_Macros.htm`
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/
- CAD Booster macro debugging basics: https://cadbooster.com/macros-for-solidworks-the-absolute-basics/

## Related Files
- `02-community-problems-and-solutions.md`
- `10-vba-essentials-for-solidworks-macros.md`
- `12-practical-macro-examples.md`
- `16-macro-version-updates-2014-to-now.md`