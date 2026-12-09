# 37 - Migration: VBA to VSTA, .NET Macros, and Add-ins

## Purpose
Help teams decide when and how to migrate from VBA macros to VSTA/.NET macros or full SOLIDWORKS add-ins.

## When to Stay with VBA (`.swp`)
- Small/medium automation
- Fast edits by engineers
- Low deployment complexity
- No complex UI/lifecycle needs

## When to Move to VSTA (.NET Macro)
- Need stronger structure (classes/namespaces)
- Better debugging/tooling
- Larger codebase than VBA comfortably supports
- Team has C#/VB.NET skills

## When to Move to Add-in
- Need persistent commands/UI integration
- Event-driven behavior across sessions
- Better packaging/deployment for productized internal tools
- Need more control than macro execution model

## Migration Path (Practical)
1. **Stabilize VBA macro** (tests, guards, logging)
2. **Document behavior** (inputs/outputs/edge cases)
3. **Extract logic** into functions/modules
4. **Port to VSTA macro** (VB.NET or C#)
5. **Validate parity** (same results on same test cases)
6. **Consider add-in** only if macro model is limiting

## VSTA Version Reality (Important)
- SOLIDWORKS 2018 introduced VSTA 2015 (3.0) alongside VSTA 1.0 transition period.
- SOLIDWORKS 2021+ uses VSTA 2015 (3.0) by default; legacy VSTA 1.0 macros may be converted.
- Tooling setup (Visual Studio components) matters.

## Technical Differences to Expect
- Language/runtime differences (VBA vs .NET)
- Project structure/build outputs (`.dll`)
- Error handling and deployment model
- UI frameworks (UserForms vs WinForms/WPF)
- API interop details

## Migration Risks
- Behavior differences not covered by tests
- Missing references/interops on target machines
- Version-specific VSTA setup issues
- Over-engineering a simple macro into a complex add-in

## Checklist
- [ ] Migration reason is clear
- [ ] Existing VBA macro behavior documented
- [ ] Regression test cases prepared
- [ ] Target SW version/VSTA tooling confirmed
- [ ] Pilot release completed before full rollout

## Sources
- SOLIDWORKS Help - Macros/VSTA (versioned): https://help.solidworks.com/
- SOLIDWORKS Help - VSTA 2015: `https://help.solidworks.com/<year>/english/api/sldworksapiprogguide/GettingStarted/vsta_2015.htm`
- Codestack .NET/VSTA/add-in guides: https://www.codestack.net/solidworks-api/

## Related Files
- `05-macro-types-and-file-formats.md`
- `16-macro-version-updates-2014-to-now.md`
- `19-testing-qa-and-regression-for-macros.md`
- `23-version-compatibility-strategy-and-governance.md`
- `36-team-deployment-source-control-and-release-process.md`
- `44-addins-propertymanager-pages-and-macro-features.md`