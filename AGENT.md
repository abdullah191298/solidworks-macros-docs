# AGENT.md - SOLIDWORKS Macro Documentation Guide

## Purpose
This file explains how to work with the documentation files in this folder. It is the starting point for anyone (human or AI agent) who needs to create, maintain, or use SOLIDWORKS macro documentation.

**Important:** Do not run, edit, or create macros for a specific SOLIDWORKS install until you confirm the target SOLIDWORKS year/SP and check `16-macro-version-updates-2014-to-now.md` for version compatibility.

## Documentation Set (49 Files)

### Core (01-16)
| # | File | Purpose | Use When |
|---|------|---------|----------|
| 01 | `01-official-documentation-and-trusted-links.md` | Official SOLIDWORKS API/VBA/VSTA references and trusted links | You need authoritative sources and version-matched help pages |
| 02 | `02-community-problems-and-solutions.md` | Common macro problems and practical solutions from real usage | You are troubleshooting or looking for known fixes |
| 03 | `03-programming-fundamentals-and-solidworks-interaction.md` | Programming basics and how macros interact with SOLIDWORKS | You are new to coding or need to explain fundamentals |
| 04 | `04-introduction-to-solidworks-macros.md` | What macros are, benefits, limitations, and use cases | You need a beginner-friendly overview |
| 05 | `05-macro-types-and-file-formats.md` | Macro types (`.swp`, VBA, VSTA, etc.) and when to use each | You need to choose the right macro format |
| 06 | `06-environment-setup-and-macro-security.md` | SOLIDWORKS and Windows setup, trust, and security settings | Macros do not run, are blocked, or the environment is new |
| 07 | `07-recording-macros-step-by-step.md` | Step-by-step macro recording workflow | You want to create a macro quickly from user actions |
| 08 | `08-running-editing-and-saving-macros.md` | How to run, edit, and save macros safely | You need daily macro operation instructions |
| 09 | `09-solidworks-api-object-model-overview.md` | Core SOLIDWORKS API objects and hierarchy | You need to understand how the API is structured |
| 10 | `10-vba-essentials-for-solidworks-macros.md` | VBA syntax and patterns commonly used in SOLIDWORKS macros | You are writing or reviewing macro code |
| 11 | `11-working-with-parts-assemblies-and-drawings.md` | Differences and common tasks across document types | The macro targets Part, Assembly, or Drawing files |
| 12 | `12-practical-macro-examples.md` | Ready-to-adapt examples for common tasks | You need working examples or templates |
| 13 | `13-custom-ui-buttons-shortcuts-and-menus.md` | Add macro buttons, shortcuts, and command access | You want easier macro access for users |
| 14 | `14-debugging-testing-and-common-errors.md` | Debugging methods, testing checklist, and common failures | A macro fails, behaves unexpectedly, or needs validation |
| 15 | `15-best-practices-templates-and-maintenance.md` | Standards, reusable templates, and maintenance process | You want consistent, maintainable macro documentation/code |
| 16 | `16-macro-version-updates-2014-to-now.md` | Version-by-version SOLIDWORKS macro/API changes (2014-now) and compatibility checks | You must avoid version-related macro errors before creating, editing, or running macros |

### Professional / Company (17-39)
| # | File | Purpose | Use When |
|---|------|---------|----------|
| 17 | `17-macro-project-architecture-and-coding-standards.md` | Modular macro structure and coding standards | Building maintainable team macros |
| 18 | `18-error-handling-logging-and-diagnostics.md` | Error handling, logging, and diagnostics patterns | Production macros need traceability |
| 19 | `19-testing-qa-and-regression-for-macros.md` | QA/regression process and test matrix | Validating macro changes or SW upgrades |
| 20 | `20-batch-processing-and-file-automation.md` | Batch open/process/save/close workflows | Automating folders of files |
| 21 | `21-custom-properties-configurations-cutlists.md` | Metadata automation (file/config/cut-list properties) | BOM/title block/property sync tasks |
| 22 | `22-configuration-driven-automation.md` | Configuration-aware automation patterns | Variants/config-specific outputs |
| 23 | `23-version-compatibility-strategy-and-governance.md` | Company policy for multi-version macro support | Managing macros across SW 2014-now |
| 24 | `24-drawing-automation-advanced.md` | Advanced drawing automation (sheets/views/notes/title blocks) | Drawing production workflows |
| 25 | `25-export-workflows-pdf-dxf-dwg-step-iges.md` | Standardized export workflows and naming/logging | PDF/DXF/DWG/STEP/IGES automation |
| 26 | `26-assemblies-components-traversal.md` | Assembly traversal and component-state handling | Assembly audits/bulk operations |
| 27 | `27-assembly-mates-automation.md` | Mate audit/automation guidance and risks | Assembly constraint automation |
| 28 | `28-feature-tree-and-feature-data-automation.md` | Feature traversal and feature-data access patterns | Model audits or feature-driven automation |
| 29 | `29-sketch-geometry-and-dimensions-automation.md` | Sketch/geometry/dimension automation basics | Programmatic geometry creation |
| 30 | `30-selection-geometry-topology-and-persistent-references.md` | Robust selection/topology and persistent IDs | Replacing fragile SelectByID2 logic |
| 31 | `31-userforms-and-user-input-validation.md` | VBA UserForms and input validation | Building user-friendly macro UIs |
| 32 | `32-excel-csv-and-external-data-integration.md` | Excel/CSV integration patterns | Import/export/report workflows |
| 33 | `33-bom-and-engineering-reports.md` | BOM and engineering report extraction | Reporting and audits |
| 34 | `34-performance-large-assemblies-and-reliability.md` | Performance and reliability for large datasets | Large assembly/batch performance issues |
| 35 | `35-security-governance-and-safe-deployment.md` | Security/governance for company macro usage | Controlled rollout and risk reduction |
| 36 | `36-team-deployment-source-control-and-release-process.md` | Git/release/deployment process for macro teams | Team collaboration and releases |
| 37 | `37-migration-vba-to-vsta-and-addins.md` | Migration path from VBA to VSTA/add-ins | Scaling beyond VBA macros |
| 38 | `38-pdm-and-3dexperience-integration-considerations.md` | PDM/3DEXPERIENCE constraints and integration notes | Managed-environment automation |
| 39 | `39-ai-agent-macro-authoring-prompt-and-checklist.md` | Copy-paste AI prompt + acceptance checklist for generating correct macros | You want an AI agent to create/fix a macro using this docs set |

### Advanced API & Tooling (40-49)
| # | File | Purpose | Use When |
|---|------|---------|----------|
| 40 | `40-events-and-event-driven-automation.md` | SOLIDWORKS API events and event-driven automation | Code must react to open/save/new/rebuild/selection or run at startup |
| 41 | `41-equations-global-variables-and-design-tables.md` | Equations, global variables, and Excel design tables | Driving parametric models or generating configurations from a data source |
| 42 | `42-document-manager-api-and-references.md` | Read/write file data without SOLIDWORKS; reference management | Fast batch audits, metadata edits, rename/replace references |
| 43 | `43-python-and-external-language-automation.md` | Python (`pywin32`) and other external-language COM automation | Teams scripting in Python or integrating SOLIDWORKS with external systems |
| 44 | `44-addins-propertymanager-pages-and-macro-features.md` | Add-ins, PropertyManager pages, task pane, macro features | Persistent UI/buttons, native input dialogs, stored custom features |
| 45 | `45-drawing-tables-bom-revision-and-balloons.md` | Drawing tables: BOM, revision, balloons, general/hole tables | Inserting/updating/reading drawing tables via API |
| 46 | `46-sheet-metal-and-weldment-cutlist-automation.md` | Sheet metal, flat patterns, weldment cut-lists, DXF export | Flat-pattern export, bend parameters, cut-list properties |
| 47 | `47-localization-units-and-naming-robustness.md` | Localized installs, units, culture, and fragile naming | Macros must run across languages/locales and avoid name-based selection |
| 48 | `48-digital-signatures-and-enterprise-macro-policy.md` | VBA digital signatures, Trusted Publishers, Group Policy | Distributing macros in a company and controlling trust/policy |
| 49 | `49-task-scheduler-cli-and-scheduled-automation.md` | Task Scheduler, Task Host/CLI, Windows Task Scheduler | Unattended/scheduled batch convert/export/update jobs |

## How to Work with This Documentation

### 1. Start with the Right File
- **Learning basics:** `04` -> `03` -> `07` -> `08`
- **Setting up environment:** `06` -> `05` -> `16`
- **Writing code:** `09` -> `10` -> `11` -> `12` -> `16`
- **Solving problems:** `02` -> `14` -> `01` -> `16`
- **Improving quality:** `14` -> `15` -> `13` -> `16`
- **Version-safe macro work (required):** `16` -> `01` -> `05` -> `08` -> target task file (`10`/`11`/`12`/`14`)
- **AI agent macro generation (required prompt/checklist):** `39` -> `AGENT.md` -> `16` -> `01` -> task files
- **Professional/company automation:** `17` -> `18` -> `19` -> `20` (+ task-specific files)
- **Metadata/properties/BOM:** `21` -> `22` -> `32` -> `33`
- **Drawings/export pipelines:** `24` -> `25` -> `20`
- **Assemblies/large models:** `26` -> `27` -> `28` -> `34`
- **Robust geometry/selection:** `28` -> `29` -> `30`
- **User tools/UI:** `31` -> `13` -> `36`
- **Managed environments (PDM/3DEXPERIENCE):** `38` -> `20` -> `21` -> `35`
- **Event-driven / auto-run:** `40` -> `09` -> `18` -> `44`
- **Parametric/Excel-driven configs:** `41` -> `22` -> `32`
- **Read/write without SOLIDWORKS:** `42` -> `20` -> `33`
- **Python/external automation:** `43` -> `20` -> `25` -> `49`
- **Add-ins/PropertyManager/macro features:** `44` -> `37` -> `36`
- **Drawing tables (BOM/revision/balloons):** `45` -> `24` -> `33`
- **Sheet metal/weldment cut-lists:** `46` -> `21` -> `25`
- **Localization/units/naming robustness:** `47` -> `30` -> `28`
- **Signing/enterprise macro policy:** `48` -> `06` -> `35`
- **Scheduled/unattended automation:** `49` -> `20` -> `38` -> `43`

### 2. Mandatory Version Gate (Before Any Macro Work)
**Never skip version confirmation.** This prevents API errors and macro failures.

1. **Confirm target SOLIDWORKS version/year and Service Pack** (and whether it is SOLIDWORKS Desktop or SOLIDWORKS Connected).
2. **Open `16-macro-version-updates-2014-to-now.md`** and review the version notes for that target version.
3. **Check the matching official API Help for that same version** (use versioned links in `01` and `16`).
4. **Verify every API call's "Availability" / method signature** in the target version docs before running, editing, or writing code.
5. **Record the target/tested version** in the macro header and in any example/test notes.
6. **If code came from a newer version, back-port it** (newer APIs may fail on older SOLIDWORKS versions).

### 3. Maintenance Rules
- Keep file names and numbering stable (`01` to `49`).
- Update this `AGENT.md` whenever a file is added, renamed, or removed.
- If API behavior changes in a new SOLIDWORKS version, update:
  - `01` (links/references)
  - `05` (macro types/formats/tooling notes, if affected)
  - `08` (run/edit/save behavior, if affected)
  - `12` (examples)
  - `14` (errors/fixes)
  - `16` (version-by-version changes and compatibility rules)
  - `23` (company version-governance/support matrix guidance, if affected)
- Prefer English for technical terms (API names, VBA keywords, SOLIDWORKS UI labels).

### 4. Writing Style Rules
- Use clear headings and short sections.
- Include practical steps, not only theory.
- Add "When to use" and "Common pitfalls" where helpful.
- Add code blocks for VBA/API examples.
- Add a "Test checklist" for procedures and examples.
- Add version notes when an example uses version-sensitive APIs (and link to `16`).

## Recommended Workflow for New Macro Documentation
1. **Confirm target SOLIDWORKS version (year + SP) and macro type** (`.swp` VBA, `.swb`, VSTA) before anything else.
2. **Check version compatibility in `16`** and review the matching-year API Help/Release Notes links in `01`.
3. Identify the goal (task to automate).
4. Check official references (`01`) and existing solutions (`02`) for the same version.
5. Choose macro type (`05`) and confirm setup (`06`).
6. Record or write the macro (`07`, `08`, `10`).
7. Validate object model usage (`09`, `11`) and API availability for the target version.
8. Add examples and tests (`12`, `14`) on the target SOLIDWORKS version.
9. Finalize with standards and maintenance notes (`15`), including tested version metadata.
10. For company rollout: apply `17-19`, `23`, `35-36` (architecture, QA, governance, deployment).

## Recommended Workflow for AI-Generated Macros (Use File 39)
1. Use the prompt/checklist in `39-ai-agent-macro-authoring-prompt-and-checklist.md`.
2. Require the AI to confirm version/SP, macro type, document type, scope, and I/O before coding.
3. Require the AI to follow `AGENT.md` + `16` + `01` first, then task-specific files.
4. Require full output (code + save/run steps + tests + API version notes), not pseudocode.
5. Reject output if version checks or guards are missing.

## Recommended Workflow for Running or Editing an Existing Macro
1. Confirm the target SOLIDWORKS version/year and SP.
2. Read the macro header/notes (target version, document type, prerequisites).
3. Check `16` for version differences (VBA/VSTA changes, API availability, method signature changes).
4. Back up the macro and test files.
5. Run/edit in a safe test copy and validate on the target version.

## Quality Checklist (Before Finalizing)
- [ ] Target SOLIDWORKS version/year (and SP if known) is explicitly stated
- [ ] `16-macro-version-updates-2014-to-now.md` was checked for version-specific risks
- [ ] API calls were verified against the target version's SOLIDWORKS Help/Release Notes
- [ ] No newer-version-only APIs are used for an older target version
- [ ] Macro file format is correct for workflow (`.swp/.swb/.dll/.vbproj/.csproj`)
- [ ] Goal is clearly stated
- [ ] Steps are reproducible
- [ ] Code samples include comments
- [ ] File names and references are correct
- [ ] Risks/limitations are documented
- [ ] Linked to related files in this set
- [ ] Tested on the target SOLIDWORKS version (or version constraints are clearly documented)
- [ ] For company macros: logging, QA matrix, and release notes are prepared (`18`, `19`, `36`)

## Suggested Folder Structure
```text
solidworks-macros-docs/
  AGENT.md
  01-official-documentation-and-trusted-links.md
  02-community-problems-and-solutions.md
  03-programming-fundamentals-and-solidworks-interaction.md
  04-introduction-to-solidworks-macros.md
  05-macro-types-and-file-formats.md
  06-environment-setup-and-macro-security.md
  07-recording-macros-step-by-step.md
  08-running-editing-and-saving-macros.md
  09-solidworks-api-object-model-overview.md
  10-vba-essentials-for-solidworks-macros.md
  11-working-with-parts-assemblies-and-drawings.md
  12-practical-macro-examples.md
  13-custom-ui-buttons-shortcuts-and-menus.md
  14-debugging-testing-and-common-errors.md
  15-best-practices-templates-and-maintenance.md
  16-macro-version-updates-2014-to-now.md
  17-39 (professional/company topics)
  39-ai-agent-macro-authoring-prompt-and-checklist.md
  40-events-and-event-driven-automation.md
  41-equations-global-variables-and-design-tables.md
  42-document-manager-api-and-references.md
  43-python-and-external-language-automation.md
  44-addins-propertymanager-pages-and-macro-features.md
  45-drawing-tables-bom-revision-and-balloons.md
  46-sheet-metal-and-weldment-cutlist-automation.md
  47-localization-units-and-naming-robustness.md
  48-digital-signatures-and-enterprise-macro-policy.md
  49-task-scheduler-cli-and-scheduled-automation.md
```

## Quick "I Need Help" Map
- "Macro is blocked" -> `06`
- "I do not know where to start" -> `04`
- "I need a code example" -> `12`
- "I got an error" -> `14` -> `02` -> `16`
- "I want a macro button in the UI" -> `13`
- "What API object should I use?" -> `09` -> `01`
- "Will this macro work on my SOLIDWORKS version?" -> `16` -> `23` -> `01` -> `05`
- "I need batch export/update" -> `20` -> `25` -> `18`
- "I need Excel/CSV integration" -> `32` -> `21` -> `33`
- "I need robust selection (no fragile recorder selects)" -> `30` -> `28` -> `29`
- "I need company deployment/process" -> `36` -> `35` -> `19`
- "I need PDM/3DEXPERIENCE-safe macro" -> `38` -> `35` -> `20`
- "I want an AI agent to generate a correct macro" -> `39` -> `AGENT.md` -> `16` -> `01`
- "I need code to run automatically on open/save/startup" -> `40` -> `44` -> `18`
- "I need to change equations/global variables or drive design tables" -> `41` -> `22` -> `32`
- "I need to read properties/references without opening SOLIDWORKS" -> `42` -> `20` -> `33`
- "I want to automate with Python" -> `43` -> `20` -> `49`
- "I need a toolbar/PropertyManager page or a stored custom feature" -> `44` -> `37` -> `36`
- "I need BOM/revision/balloon tables in a drawing" -> `45` -> `24` -> `33`
- "I need flat-pattern DXF export or cut-list properties" -> `46` -> `21` -> `25`
- "My macro breaks on a non-English install or with units" -> `47` -> `30` -> `29`
- "I need to sign macros / enforce macro policy" -> `48` -> `06` -> `35`
- "I need a scheduled/unattended batch job" -> `49` -> `20` -> `38`
