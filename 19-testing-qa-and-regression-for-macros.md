# 19 - Testing, QA, and Regression for Macros

## Purpose
Provide a practical QA process for SOLIDWORKS macros so company workflows do not break after code changes or SOLIDWORKS upgrades.

## Why This Matters
A macro can "work on my machine" but fail for others because of:
- different SOLIDWORKS version/SP
- different document types/configurations
- missing references or blocked files
- different language/local settings

## Test Levels

### 1. Smoke Test (Quick)
- Macro runs
- Correct document type case works
- No crash on empty/wrong context

### 2. Functional Test
- Expected output is correct (file exported, property updated, feature created)
- Warnings/errors are meaningful
- No unintended model changes

### 3. Regression Test (After Changes/Upgrade)
- Re-run old test cases after macro edits
- Re-run after SOLIDWORKS version/SP upgrade
- Compare outputs with previous known-good results

## Minimum Test Matrix (Company)

| Dimension | Cases to test |
|---|---|
| Document type | Part, Assembly, Drawing (as applicable) |
| Context | No doc, wrong doc, correct doc |
| File state | Unsaved, saved, read-only |
| Data state | Empty selection, valid selection, missing property/feature |
| Version | Target SW version; next/previous if supported |
| Size | Small file, real production-like file |

## Standard Test Case Template
```text
Test ID: MAC-EXP-PDF-001
Macro: Export_Drawing_To_PDF.swp v1.2.0
Target SW: 2024 SP5
Preconditions: Drawing open, saved
Steps: Run macro from Tools > Macro > Run
Expected: PDF created next to drawing, success message shown
Actual: ...
Pass/Fail: ...
Notes: ...
```

## Edge Cases You Should Always Test
- No active document
- Wrong document type
- Missing selection
- File never saved (path is empty)
- Feature/property name not found
- Large assembly performance
- User cancels dialog/input

## Regression Triggers
Run regression tests when:
- macro code changes
- SOLIDWORKS major version/SP changes
- Windows/Office/VBA environment changes
- template or custom property standards change

## Version Compatibility QA (Mandatory)
- Check `16-macro-version-updates-2014-to-now.md` before testing on another version.
- Verify all API calls against target version Help (Availability/signature).
- If API replaced (e.g., method version number), test old and new supported targets.

## Acceptance Criteria (Production Ready)
- [ ] All smoke tests pass
- [ ] Functional tests pass on target SW version/SP
- [ ] Edge cases handled with clear messages
- [ ] No unintended side effects on files
- [ ] Logging/diagnostics work (for batch macros)
- [ ] Header/version/changelog updated

## Simple Evidence to Keep
- Test case sheet (CSV/Excel)
- Sample input files (sanitized copies)
- Output files/screenshots
- Log files from batch runs

## Common QA Mistakes
- Testing only the happy path
- Testing only on one model
- No version recorded in test results
- No regression after SW upgrade

## Sources
- SOLIDWORKS Help (versioned API behavior): https://help.solidworks.com/
- SOLIDWORKS API Release Notes (per version): `https://help.solidworks.com/<year>/english/api/sldworksapi/releasenotes-sldworksapi.html`
- Microsoft VBA testing/debugging references: https://learn.microsoft.com/en-us/office/vba/

## Related Files
- `14-debugging-testing-and-common-errors.md`
- `15-best-practices-templates-and-maintenance.md`
- `16-macro-version-updates-2014-to-now.md`
- `20-batch-processing-and-file-automation.md`