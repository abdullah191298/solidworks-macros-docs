# 22 - Configuration-Driven Automation

## Purpose
Automate SOLIDWORKS configurations safely (read/switch/create/update/config-specific properties and exports) for variant-driven company workflows.

## Why It Matters
Configurations are used for:
- product variants
- dimensions/suppression states
- drawing views and BOM variants
- configuration-specific metadata

A macro that ignores configurations often produces wrong data.

## Core Objects
- `IConfigurationManager`
- `IConfiguration`
- `CustomPropertyManager` (configuration scope)
- `ModelDoc2.ShowConfiguration2` / config APIs (version-dependent)

## Common Tasks
- List all configuration names
- Read active configuration
- Switch configuration
- Read/write config-specific custom properties
- Export outputs per configuration
- Validate config exists before action

## Example: List Configurations
```vb
Dim names As Variant, i As Long
names = swModel.GetConfigurationNames
For i = LBound(names) To UBound(names)
    Debug.Print names(i)
Next i
```

## Example: Activate a Configuration
```vb
Dim ok As Boolean
ok = swModel.ShowConfiguration2("Default")
If Not ok Then
    MsgBox "Configuration not found or could not be activated.", vbExclamation
End If
```

## Example: Config-Specific Property
```vb
Dim cfgName As String
cfgName = "Default"
Dim mgr As SldWorks.CustomPropertyManager
Set mgr = swModel.Extension.CustomPropertyManager(cfgName)
mgr.Add3 "Revision", swCustomInfoText, "B", swCustomPropertyReplaceValue
```

## Per-Configuration Export Pattern
1. Get configuration names
2. Loop configs
3. Activate config
4. Rebuild if needed
5. Export (name includes config)
6. Log result
7. Restore original config

## Risks / Common Mistakes
- Assuming active configuration is the target one
- Writing global properties when config-specific were required
- Not restoring original configuration after batch run
- Not checking whether config activation succeeded
- Version differences in config-related APIs

## Version Notes (2014-Now)
- Configuration API members and signatures can vary by version.
- Always verify methods like `ShowConfiguration2`, config traversal, and cut-list/config interactions in versioned Help (`16`).

## Checklist
- [ ] Target config identified explicitly
- [ ] Config exists (validated)
- [ ] Activation success checked
- [ ] Correct property scope used
- [ ] Original config restored (if needed)
- [ ] Tested with multiple configurations

## Sources
- SOLIDWORKS API Help (IConfiguration / IConfigurationManager, versioned): https://help.solidworks.com/
- Codestack custom properties/config examples: https://www.codestack.net/solidworks-api/data-storage/custom-properties/

## Related Files
- `11-working-with-parts-assemblies-and-drawings.md`
- `21-custom-properties-configurations-cutlists.md`
- `25-export-workflows-pdf-dxf-dwg-step-iges.md`
- `16-macro-version-updates-2014-to-now.md`
- `41-equations-global-variables-and-design-tables.md`