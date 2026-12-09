# 04 - Introduction to SOLIDWORKS Macros

## Purpose
Provide a practical introduction to SOLIDWORKS macros for beginners and for engineers who want to automate repetitive SOLIDWORKS tasks safely.

## What Is a Macro?
A macro is a saved set of instructions that automates repetitive tasks in SOLIDWORKS. Instead of repeating the same clicks and commands manually, you can run a macro to perform them consistently.

In SOLIDWORKS, macros are commonly:
- **VBA macros** (`.swp`)
- **VSTA macros** (VB.NET/C# project, built to `.dll`)

## What Macros Are Good At
Macros are useful when you need to:
- Repeat the same task many times
- Apply consistent settings or properties
- Export files in a standard format (PDF, STEP, DXF, etc.)
- Inspect or update model/drawing data
- Reduce manual errors in routine operations
- Speed up documentation or model-preparation tasks

## When Not to Use Macros
A macro may not be the best choice when:
- The task is a one-time simple action
- You need a complex user interface or long-running background workflow (consider an add-in)
- The process depends heavily on manual judgment
- Team-wide deployment, permissions, and lifecycle management are required

## Macro vs Add-in vs Standalone (Quick View)

| Option | Best for | Typical complexity |
|---|---|---|
| Macro (`.swp` / VSTA macro) | Task automation, quick tools | Low to medium |
| Add-in | Persistent UI/commands/events inside SOLIDWORKS | Medium to high |
| Standalone app | External automation/tooling, batch systems | Medium to high |

## Benefits
- **Time savings:** Automates repetitive work.
- **Consistency:** Same steps every time.
- **Repeatability:** Easy to rerun on similar files.
- **Knowledge capture:** Encodes a process into a reusable tool.
- **Lower barrier:** Recorder + VBA editor makes it approachable.

## Limitations
- Recorded macros may be fragile (hard-coded selections/names).
- API behavior can vary by SOLIDWORKS version.
- Some actions require good understanding of the API object model.
- Macros can make unwanted changes if run in the wrong context.
- Macros written for newer SOLIDWORKS versions may fail on older versions (APIs are not forward compatible). Always confirm the target version first (see `16-macro-version-updates-2014-to-now.md`).

## Basic Workflow (Recommended)
1. Identify a repetitive task.
2. Confirm target SOLIDWORKS version/year (and SP).
3. Record or write a macro.
4. Save it with a clear name (e.g., `ExportDrawingToPDF.swp`).
5. Test on a sample file copy.
6. Refine code for safety and reuse (checks, errors, version notes).
7. Run on real data after validation.

## Recorder vs Hand-Written Macro
- **Recorded macro:** Fast to create; good for learning API calls. Often needs cleanup.
- **Hand-written macro:** More robust and reusable; better for logic, loops, validation, and version compatibility.

Best practice: record first (if helpful), then refactor manually.

## Beginner Learning Path
1. Learn macro UI (Run/Record/Edit) (`07`, `08`)
2. Learn macro types and setup (`05`, `06`)
3. Learn VBA + API object model basics (`03`, `09`, `10`)
4. Practice on real examples (`12`)
5. Learn debugging and version compatibility (`14`, `16`)

## Safety Rules (From Day 1)
- Test on copies, never on the only production file.
- Confirm active document and document type.
- Add clear messages before/after actions.
- Keep version notes in the macro header.

## Related Files
- `05-macro-types-and-file-formats.md`
- `06-environment-setup-and-macro-security.md`
- `07-recording-macros-step-by-step.md`
- `08-running-editing-and-saving-macros.md`
- `15-best-practices-templates-and-maintenance.md`
- `16-macro-version-updates-2014-to-now.md`