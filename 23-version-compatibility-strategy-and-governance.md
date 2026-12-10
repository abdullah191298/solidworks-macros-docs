# 23 - Version Compatibility Strategy and Governance (2014-Now)

## Purpose
Define a company strategy for writing and maintaining SOLIDWORKS macros across multiple SOLIDWORKS versions (2014 to now) with minimal breakage.

## Why This Matters
In companies, different teams/sites may run different SOLIDWORKS versions/SPs. A macro that works in 2024 may fail in 2018 due to missing APIs or different signatures.

## Core Rules
- **Version-first:** Always identify target SOLIDWORKS year/SP before coding/running.
- **Compatibility direction:** See the definitions in `16-macro-version-updates-2014-to-now.md` (older→newer vs newer→older).
- **Check Availability:** Verify every API member in version-matched Help.
- **Check signatures:** Versioned methods (`OpenDoc6`, etc.) can have different parameters.
- **Document support matrix:** Record which macro version supports which SOLIDWORKS versions.

## Company Compatibility Matrix (Template)
| Macro | Version | Target SW | Tested SW/SP | Status | Notes |
|---|---|---|---|---|---|
| Export_PDF.swp | 1.2.0 | 2020-2025 | 2022 SP5 | Approved | Uses SaveAs3 |

## API Selection Policy
1. Use the newest API available in the **minimum supported** SOLIDWORKS version.
2. If supporting multiple versions, pick common denominator APIs.
3. If needed, branch by version (`swApp.Version`/major year) and call version-specific APIs.
4. Avoid undocumented APIs.

## Version Branching Pattern (VBA)
```vb
Dim swYear As Integer
swYear = CInt(Left(swApp.RevisionNumber(), 2)) + 2000 ' e.g. 30 -> 2022 style mapping varies; verify
' Prefer explicit feature checks / documented approach for your environment
```

> Revision/major mapping can be confusing across releases; prefer tested feature detection or a documented support table.

## Upgrade Governance
- Maintain an inventory of production macros.
- When SOLIDWORKS upgrades: run smoke tests + regression tests (`19`).
- Update `16-macro-version-updates-2014-to-now.md` and macro headers.
- Block rollout until critical macros pass.

## VSTA/VBA Tooling Governance
- SW 2014-2017: VBA/VSTA 1.0 era (legacy).
- SW 2018-2020: VSTA 3.0 transition.
- SW 2021+: VSTA 2015 (3.0) default; legacy VSTA 1.0 macros may convert.
- Standardize machine setup for macro developers.

## Release Policy
- `Testing` -> pilot users -> `Production`
- Keep previous stable version in `Archive`
- Changelog required for every release

## Checklist
- [ ] Minimum supported SW version defined
- [ ] APIs checked in that version's Help
- [ ] Macro header includes target/tested versions
- [ ] Support matrix updated
- [ ] Regression tests passed after upgrade

## Sources
- SOLIDWORKS API Release Notes (versioned): `https://help.solidworks.com/<year>/english/api/sldworksapi/releasenotes-sldworksapi.html`
- SOLIDWORKS Macros/VSTA Help (versioned): https://help.solidworks.com/
- Codestack - future version APIs issue: https://www.codestack.net/solidworks-api/troubleshooting/macros/future-version-apis/

## Related Files
- `01-official-documentation-and-trusted-links.md`
- `16-macro-version-updates-2014-to-now.md`
- `19-testing-qa-and-regression-for-macros.md`
- `36-team-deployment-source-control-and-release-process.md`