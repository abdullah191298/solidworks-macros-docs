# 49 - Task Scheduler, CLI, and Scheduled Automation

## Purpose
Run SOLIDWORKS automation unattended or on a schedule using SOLIDWORKS Task Scheduler, the Task Host command line, and Windows Task Scheduler — with logging and failure handling.

## When to Use
- Nightly/off-hours batch convert, export, update, or print jobs.
- Recurring tasks over folders or vaults.
- Running a custom standalone executable that uses the SOLIDWORKS API.

## When Not to Use
- Interactive one-off tasks → a macro is simpler (`08`).
- Logic that needs rich user input → macro/UserForm (`31`) or add-in (`44`).

## Mandatory Version Note
Confirm target SOLIDWORKS year/SP and the Task Scheduler/Task Host capabilities and licensing for that version before scheduling (see `16-macro-version-updates-2014-to-now.md`).

## Choose the Right Tool

| Approach | Runs unattended | Best for | Notes |
|---|---|---|---|
| VBA macro (`.swp`) | No (needs a session/interaction) | Quick interactive jobs | See `08`, `20` |
| Standalone `.exe` (COM) | Yes | Complex custom logic | Uses SOLIDWORKS API; see `43` |
| SOLIDWORKS Task Scheduler | Yes | Built-in convert/export/update/print | License-tier dependent |
| Task Host (`SWBoost.exe`) | Yes | Scripted/CLI batch with an XML task | Same engine as Task Scheduler |
| Windows Task Scheduler | Yes | Scheduling any of the above | Wrap a `.exe`/runner |

## SOLIDWORKS Task Scheduler (`SWTaskScheduler.exe`)
Installed alongside SOLIDWORKS (Tools). Typical tasks:
- **Convert Files** — convert to the latest release.
- **Export Files** — PDF/DXF/DWG/STEP/STL/eDrawings (SaveAs under the hood).
- **Update Files / Update Associate Files** — rebuild specified files.
- **Print Files** — to a Windows printer.
- **Run Custom Task** — calls a pre-built **executable** (not arbitrary inline code).

Start it from the Start menu ("SOLIDWORKS Task Scheduler") or `SWTaskScheduler.exe`. Set input folders/files, output folder/naming, schedule (once/daily/weekly/monthly), and options.

### Licensing caveat
Some tasks require SOLIDWORKS Professional/Premium seats; others are available on Standard. Converting files and Workgroup PDM operations are commonly available on Standard, but confirm for your version/license.

## Task Host / Command Line (`SWBoost.exe`)
The same infrastructure as Task Scheduler, invokable from the command line with an XML task definition. Typical shape:
```text
SWBoost.exe Export C:\PDM_Working\Products\Assemblies .slddrw PDF C:\ReleasePacket $FILENAME_$PRP:Revision All
```
> Exact executable name/flags/XML schema vary by version — verify in the installed help before relying on it in scripts.

## Run a Custom Executable
- Build a standalone `.exe` (C#/Python) that talks to SOLIDWORKS via COM and implements your filtering/logic (see `43`).
- Register it as a **Run Custom Task** in Task Scheduler, or schedule it directly with Windows Task Scheduler.
- Pass parameters via arguments/config file; read a log path and write per-file results.

## Windows Task Scheduler Wrapping
1. Create a Basic Task.
2. Action = start a program (your `.exe` or a `.cmd` that runs a macro runner).
3. Set schedule and "run whether user is logged on or not" as appropriate (SOLIDWORKS/COM may require an interactive desktop — test).
4. Redirect output to a log file for unattended auditing.

## Logging and Failure Handling (unattended)
- One log per run (timestamped); one row per file: `timestamp, file, status, message`.
- Continue on non-critical errors; summarize successes/failures at the end.
- Capture `errors`/`warnings` from open/save/export calls.
- Avoid modal dialogs (they hang unattended runs).

## PDM / Managed Environments
- Point tasks at a mapped/local working folder for PDM; vault state and check-out rules still apply (`38`).
- Ensure the running account has permissions and the file is writable/checked out.
- Coordinate scheduled jobs to avoid conflicts with PDM workflow/upgrades.

## Common Pitfalls
- Expecting a `.swp` macro to run headless without a session.
- Missing license tier for the chosen task.
- Modal prompts blocking an unattended run.
- File locks/permissions (especially PDM/read-only files).
- Assuming the task runs in an interactive desktop session when it does not.
- No logging → impossible to diagnose partial failures.
- Running against production without backups.

## Version Notes (2014-Now)
- Task Scheduler/Task Host task types, flags, and licensing vary by version and edition.
- SOLIDWORKS Connected / 3DEXPERIENCE storage may not be schedulable the same way as local files; verify (`38`).
- Use version-matched Help for exact CLI/XML details. See `16`.

## Test Checklist
- [ ] Target version/SP confirmed; task types/flags verified
- [ ] Correct tool chosen (macro vs exe vs Task Scheduler vs Task Host)
- [ ] License tier supports the task
- [ ] Tested on a small folder/few files first
- [ ] Logs written (per file + summary)
- [ ] Runs unattended without modal prompts
- [ ] Permissions/check-out (PDM) verified
- [ ] Backup/rollback in place

## Sources (Official / Trusted)
- SOLIDWORKS workflow automation (macro → Task Scheduler → API): https://cadshift.com/blog/solidworks-workflow-automation-guide
- Using SOLIDWORKS Task Scheduler for batch export: https://faq.mecad.co.za/knowledge/using-solidworks-task-scheduler
- Batch convert SOLIDWORKS files (Task Scheduler limits): https://pdmpublisher.com/feature/batch-convert-solidworks-files-to-step
- SOLIDWORKS Help (Task Scheduler, versioned): https://help.solidworks.com/

## Related Files
- `20-batch-processing-and-file-automation.md`
- `38-pdm-and-3dexperience-integration-considerations.md`
- `43-python-and-external-language-automation.md`
- `18-error-handling-logging-and-diagnostics.md`
- `16-macro-version-updates-2014-to-now.md`
