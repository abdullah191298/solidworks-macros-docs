# 02 - Community Problems and Solutions

## Purpose
Collect common SOLIDWORKS macro issues and practical fixes, plus guidance on where to get help. This file is for fast troubleshooting and for avoiding repeated mistakes.

## Recommended Communities (Use for Cross-Checking)
- **SOLIDWORKS Community/Forums (official):** https://community.solidworks.com/
- **MySolidWorks forums/training:** https://my.solidworks.com/
- **Stack Overflow (`solidworks` tag):** https://stackoverflow.com/questions/tagged/solidworks
- **CADSharp blog/articles:** https://www.cadsharp.com/blog/
- **Codestack SOLIDWORKS API:** https://www.codestack.net/solidworks-api/
- **Reddit r/SolidWorks:** https://www.reddit.com/r/SolidWorks/ (useful for real cases; verify against official docs)

> Always verify community solutions against version-matched SOLIDWORKS API Help (see `01` and `16`).

## Fast Triage (Do This First)
1. Confirm **SOLIDWORKS version/SP** and macro type (`.swp`, `.swb`, VSTA `.dll`).
2. Confirm document state (open document? correct type? saved?).
3. Reproduce on a sample file copy.
4. Note the exact error message and the failing line.
5. Check version compatibility (`16-macro-version-updates-2014-to-now.md`).

## Common Problems and Solutions

### 1. Macro does not run or is blocked
**Symptoms:** Nothing happens, macro blocked warning, or run/edit disabled.
**Causes:** Macro security settings, blocked file (MOTW), wrong file location/trust setup, corrupted macro.
**Fixes:**
- Check macro security/settings in SOLIDWORKS (`Tools > Options > System Options`).
- Store macros in a trusted folder and configure SOLIDWORKS File Locations for Macros if needed.
- On Windows, right-click the downloaded macro file > Properties > **Unblock** (if present), then Apply.
- Confirm the file is a valid macro (`.swp`/supported type) and not corrupted.
- Confirm the macro type matches the SOLIDWORKS setup (VBA vs VSTA) and target version.

### 2. "Run" or "Edit" macro does nothing / cannot open macro
**Symptoms:** `Tools > Macro > Run/Edit` appears to fail silently.
**Causes:** Broken SOLIDWORKS/VBA install, missing VSTA components (for .NET macros), damaged macro, wrong Office/VBA components in older environments.
**Fixes:**
- Test with a simple known-good `.swp` macro.
- For VSTA macros, verify VSTA is installed/configured for your SOLIDWORKS version (see `16`).
- Repair SOLIDWORKS installation (include VBA/VSTA components as required).
- Try running as admin only for diagnosis (not as a permanent workaround).

### 3. "Object variable or With block variable not set" (VBA runtime error 91)
**Cause:** Code is using an object that was not assigned (often no active document or no selection).
**Fixes:**
- Verify `Set swModel = swApp.ActiveDoc` returns a valid object.
- Check `If swModel Is Nothing Then` and exit with a clear message.
- Confirm selections exist before using `SelectionManager` results.
- Check feature/component lookups for `Nothing`.

### 4. Macro works in a Part but fails in an Assembly or Drawing
**Cause:** The code assumes one document type.
**Fixes:**
- Use `swModel.GetType()`:
  - `1` = Part
  - `2` = Assembly
  - `3` = Drawing
- Branch logic or show a message when the wrong document type is active.
- Use document-specific interfaces only after type validation.

### 5. Recorded macro fails on another model
**Cause:** Recorder often hard-codes selections, names, faces, or coordinates.
**Fixes:**
- Replace `SelectByID2` dependencies with traversal (features, components, bodies).
- Use names/metadata carefully; verify they exist.
- Add validation and fallback logic.
- Generalize paths and configuration names.

### 6. Macro is slow on large assemblies/drawings
**Fixes:**
- Avoid repeated selections and `Activate/Select` patterns.
- Minimize screen updates/rebuilds where appropriate.
- Use efficient traversal and batch operations.
- Process only required components/features.
- Test on a representative large dataset.

### 7. Missing references in VBA editor
**Symptoms:** Compile errors, missing types/libraries, red-highlighted declarations.
**Fixes:**
- Open VBA editor: `Tools > References`.
- Resolve "MISSING" references.
- Prefer SOLIDWORKS type libraries and avoid unnecessary external references.
- If using late binding, remove unused library references.

### 8. Macro works in one SOLIDWORKS version but fails in another
**Cause:** API/version mismatch (see the compatibility definitions in `16-macro-version-updates-2014-to-now.md`), VSTA tooling differences, or changed behavior.
**Fixes:**
- Confirm the target SOLIDWORKS year/SP first (see `16-macro-version-updates-2014-to-now.md`).
- Check each failing API call in the target version's API Help (Availability).
- Replace newer-only APIs with older supported methods/signatures.
- For VSTA macros, confirm the correct VSTA generation (1.0 vs VSTA 2015/3.0) for the target SOLIDWORKS version.

### 9. Compile error: method/property not found or wrong number of arguments
**Cause:** API member unavailable in target version, or different signature between versions.
**Fixes:**
- Check versioned API Help page and member Availability.
- Use older/newer equivalent method supported by target version.
- Match the exact parameter list for that version (do not only rename method number).

### 10. VSTA macro opens but won't build/run
**Causes:** Missing VSTA/Visual Studio components, wrong .NET target/toolchain, migration issue from VSTA 1.0.
**Fixes:**
- For SOLIDWORKS 2021+, use VSTA 2015 (3.0) workflow.
- Install required Visual Studio/VSTA components for your SW version.
- Back up and re-open/upgrade old VSTA 1.0 macros in the target SW version.
- Check macro project references to SOLIDWORKS interop DLLs.

### 11. Macro button stopped working after moving files
**Cause:** Toolbar button stores macro path/method; path changed.
**Fixes:**
- Edit the macro button and re-point to the new `.swp`/macro path.
- Keep production macros in a stable shared folder.
- Use consistent naming and folder structure.

### 12. Macro affects wrong document
**Cause:** User assumed active document; macro lacks validation.
**Fixes:**
- Display active document name/path before action.
- Require confirmation for destructive operations.
- Validate document type and expected title/path.

## How to Ask for Help Effectively
Include the following when posting in a community:
- SOLIDWORKS version and service pack (if known)
- Macro type (`.swp`, VBA, VSTA VB.NET/C#, DLL)
- Minimal reproducible code snippet
- What you expected vs. what happened
- Exact error message and the line that fails
- Document type used for testing (Part/Assembly/Drawing)
- Whether the macro was recorded, migrated, or copied from another version

## Safe Escalation Path
1. Simplify macro to smallest failing example.
2. Test in SOLIDWORKS sample file.
3. Check official API Help for target version.
4. Search known issues in communities.
5. Document fix in `14` (debugging) and `16` (version notes) if version-related.

## Related Files
- `01-official-documentation-and-trusted-links.md`
- `06-environment-setup-and-macro-security.md`
- `14-debugging-testing-and-common-errors.md`
- `15-best-practices-templates-and-maintenance.md`
- `16-macro-version-updates-2014-to-now.md`