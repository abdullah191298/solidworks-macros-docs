# 36 - Team Deployment, Source Control, and Release Process

## Purpose
Manage SOLIDWORKS macros as team assets (not personal scripts): versioning, reviews, deployment, and rollback.

## Recommended Folder Structure
```text
solidworks-macros/
  docs/
  src/
    macro-name/
      README.md
      MacroName.swp
      modules/        # exported .bas/.frm/.cls for review
  testing/
  production/
  archive/
  changelog.md
```

## Source Control (Git)
Even for VBA macros, use Git:
- store `.swp` and exported modules (`.bas`, `.frm`)
- review code via exported text modules
- tag releases (`v1.0.0`)
- track issues/bugs

### Suggested Workflow
1. Create branch/working copy
2. Implement change
3. Export VBA modules for diff/review
4. Test (QA checklist)
5. Update changelog/version header
6. Approve and publish to `production/`
7. Archive previous release

## Release Metadata
Every production macro should include:
- name
- version
- author/owner
- target/tested SOLIDWORKS versions
- changelog
- usage instructions

## Team Deployment Options
- Shared network folder (controlled permissions)
- Copied local folder synced by IT/script
- SOLIDWORKS macro file locations pointed to controlled path

## Macro Buttons / UI Rollout
- Standardize button names, icons, tooltips
- Document where to place them
- After path changes, update macro button references (`13`)

## Change Management
- Bug report template (SW version, macro version, file type, repro)
- Hotfix process for production issues
- Deprecation notice before removing old macros

## Version Notes (2014-Now)
- Maintain compatibility matrix per macro (`23`).
- When company upgrades SW, run regression before re-publishing.

## Checklist
- [ ] Macro versioned
- [ ] Source/modules tracked
- [ ] Changelog updated
- [ ] Tests passed on target SW
- [ ] Production copy published
- [ ] Previous version archived

## Sources
- Git documentation: https://git-scm.com/doc
- SOLIDWORKS Help (macro file locations/customization): https://help.solidworks.com/

## Related Files
- `13-custom-ui-buttons-shortcuts-and-menus.md`
- `15-best-practices-templates-and-maintenance.md`
- `19-testing-qa-and-regression-for-macros.md`
- `23-version-compatibility-strategy-and-governance.md`
- `35-security-governance-and-safe-deployment.md`