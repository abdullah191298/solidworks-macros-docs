# 47 - Localization, Units, and Naming Robustness

## Purpose
Make macros resilient to localized SOLIDWORKS installs, units differences, and fragile name/string assumptions so the same macro works across regions and machines.

## When to Use
- The macro must run on non-English or mixed-language SOLIDWORKS installs.
- Users report failures after switching UI language, regional settings, or units.
- Selection or feature lookup depends on names/strings and needs hardening.
- Building reusable helpers for teams that span regions.

## Why This Matters
A macro that works on an English install can fail on a localized (e.g., French/German/Chinese) install because:
- UI/feature names are translated; `SelectByID2` expects English identifiers like `"Front Plane"`.
- Decimal separators and date formats differ by locale.
- API geometry uses system units, while models use document units.
- Component/feature names are not stable identifiers.

## Mandatory Version Note
Confirm target SOLIDWORKS year/SP and verify type-name strings and selection behavior in that version's Help (see `16-macro-version-updates-2014-to-now.md`).

## Rule 1 — Do Not Select by Display Name
`SelectByID2` matches English identifiers, not the localized display text. On non-English installs this breaks.
- Prefer **traversal** (features, components, bodies) and object references over name-based selection.
- When you must select by name, use **stable English identifiers** (e.g., `"Front Plane"`), not the localized label.
- For assembly components, use `GetSelectByIDString` to get the full selection string, or select via the object reference.

See `30` for selection/topology strategies.

## Rule 2 — Match Features by Type, Not Name
Use `IFeature::GetTypeName2()` (language-independent type string) instead of `feature.Name`.
```vb
Dim swFeat As SldWorks.Feature
Set swFeat = swModel.FirstFeature
Do While Not swFeat Is Nothing
    If swFeat.GetTypeName2() = "Extrusion" Then
        ' type-based match, independent of language/renames
    End If
    Set swFeat = swFeat.GetNextFeature
Loop
```

### `GetTypeName2` vs `GetTypeName`
- `GetTypeName2` returns a newer, more specific type string; some features return `"ICE"` (Instant3D). Use `GetTypeName` when you need the specific feature type in those cases.
- Prefer enums/known type strings over display names. Example type strings: `Extrusion`, `Cut`, `Fillet`, `SheetMetal`, `FlatPattern`, `CutListFolder`, `BomFeat`, `MateInPlace`, `MacroFeature`.

## Rule 3 — Units: API vs Document
- Many geometry APIs use **system units** (meters, radians).
- Equations/global variables use **document units** (e.g., mm in an MMGS part).
- Always convert explicitly and document the expected unit in the UI/message.
```vb
Function MmToM(mm As Double) As Double
    MmToM = mm / 1000#
End Function
```

## Rule 4 — Culture and Number Formatting
- Do not build numbers with a hard-coded `.` decimal separator for display/parsing across locales; use `Format$(value, "0.000")` carefully or `Str()` for invariant-style.
- When reading/writing CSV/Excel, normalize the decimal separator and date format, or use a documented invariant format.
- Compare strings with care: `StrComp(a, b, vbTextCompare)` for case-insensitive, but avoid locale-sensitive ordering for identifiers.

## Rule 5 — Paths and Encoding
- Support Unicode/non-ASCII paths; test with spaces and accented characters.
- Avoid very long paths; validate folder existence and write permission.
- Do not assume a specific install path or language folder (e.g., `lang\english`); resolve templates by configuration or ask the user.

## Rule 6 — Component/Instance Names
- `Component2.Name2` includes instance/configuration patterns; parsing it is fragile.
- Use `GetPathName`/`GetModelDoc2`/referenced configuration where possible instead of string splitting.

## Helper: Guard on Document Type (language-safe)
```vb
Function IsDrawing(swModel As SldWorks.ModelDoc2) As Boolean
    IsDrawing = (Not swModel Is Nothing) And (swModel.GetType() = swDocDRAWING)
End Function
```

## Common Pitfalls
- Hard-coded localized feature/dimension names.
- Assuming `"Front Plane"` equals the localized display name (it does not in `SelectByID2`; use the English ID).
- Decimal-comma locales breaking numeric parsing.
- Assuming SI millimeters in geometry APIs (they are meters).
- Relying on `feature.Name` for identity.
- Assuming the English language pack/template folder path.

## Version Notes (2014-Now)
- Type-name strings and event/selection behaviors can change across versions; verify on the target version.
- Localization behavior of selection and prompts should be tested on an actual localized install, not guessed. See `16`.

## Test Checklist
- [ ] Target version/SP confirmed
- [ ] Macro tested on a non-English (localized) install
- [ ] No selection depends on localized display names
- [ ] Features matched by `GetTypeName2` (not `Name`)
- [ ] Units converted correctly (API meters vs document units)
- [ ] Decimal separators/dates handled for the locale
- [ ] Paths with spaces/non-ASCII work

## Sources (Official)
- None listed in this file yet. Use the version-matched SOLIDWORKS API Help linked from `01-official-documentation-and-trusted-links.md`, and verify type-name strings there.

## Sources (Community / Cross-check)
- SOLIDWORKS feature types reference (`GetTypeName2`): https://samernoufal.com/resources/solidworks-feature-types-reference
- Get feature type names (Codestack): https://www.codestack.net/solidworks-api/document/features-manager/get-feature-type-name
- `GetTypeName2` vs `GetTypeName` discussion (SOLIDWORKS forum): https://3dswym.3dexperience.3ds.com/question/solidworks-user-forum/feature-gettypename2-vs-gettypename_HpLtqiWwT26VPG5eArUUdA
- Selecting by name and coordinates (Codestack): https://www.codestack.net/solidworks-api/document/selection/select-by-id

## Related Files
- `09-solidworks-api-object-model-overview.md`
- `28-feature-tree-and-feature-data-automation.md`
- `30-selection-geometry-topology-and-persistent-references.md`
- `32-excel-csv-and-external-data-integration.md`
- `16-macro-version-updates-2014-to-now.md`
