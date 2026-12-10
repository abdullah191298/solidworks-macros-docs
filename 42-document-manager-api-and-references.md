# 42 - Document Manager API and Reference Management

## Purpose
Read and write SOLIDWORKS file data **without starting SOLIDWORKS** using the SOLIDWORKS Document Manager API: custom properties, configurations, references, tables, and previews. Also covers reference management (rename/replace) for batch and audit workflows.

## When to Use
- Audit thousands of files quickly (properties, configurations, references).
- Update metadata without the overhead of opening each document in SOLIDWORKS.
- Rename/replace references or inspect assembly/drawing relationships.
- Build standalone tools/servers that must not require a running SOLIDWORKS session.

## When Not to Use
- Operations that need geometry/rebuild/feature creation (use the SOLIDWORKS API; see `09`, `12`).
- Cases where a license key cannot be obtained (see Licensing below).

## Mandatory Version Note
Confirm target SOLIDWORKS year/SP and verify Document Manager interfaces in that version's Help (see `16`). Document Manager follows the compatibility direction defined in `16-macro-version-updates-2014-to-now.md`: it can read older files, but a key/file for a newer release cannot be read by an older key.

## The SOLIDWORKS Automation Triad
Three related capabilities are often confused (see `40` and `37` as well):
1. **SOLIDWORKS API** — requires SOLIDWORKS running; full model access.
2. **Document Manager API** — standalone; reads/writes file data without SOLIDWORKS.
3. **Events / interoperability** — react and integrate; see `40`.

## Licensing and Registration
- Document Manager **requires a developer license key** (request via the SOLIDWORKS customer portal → API Support → Document Manager Key Request).
- The component is usually registered with SOLIDWORKS, eDrawings, SOLIDWORKS Files Explorer, PDM, and the Document Manager SDK.
- Error `Class is not licensed for use (0x80040112)` indicates a missing/invalid key or registration.

## Capabilities
- Read/write **custom properties** (including configuration-specific) and **summary information**.
- Read **configurations** and their properties.
- Read **file relationships** (assembly BOM, drawing view references, components).
- **Replace** file references (components, drawing views).
- Read **tables** data and **previews**.

## Connect (conceptual, language-agnostic)
```vb
' COM ProgID for the Document Manager application (verify in target Help)
Dim swDmApp As Object
Set swDmApp = CreateObject("SwDocumentMgr.SwDMApplication")
```

```vb
' Open a document from its file stream (no SOLIDWORKS session)
' Document type constants are provided by the Document Manager type library.
Dim swDmDoc As Object
' Set swDmDoc = swDmApp.GetDocument(filePath, docType, True)  ' True = read-only
```

> Exact interface names (`SwDMApplication`, `SwDMDocument`, `SwDMConfiguration`, `SwDMComponent`) and method signatures are version-specific — confirm in the Document Manager API Help before production use.

## Read / Write Custom Properties
```vb
' Illustrative pattern; confirm member names/signatures in target Help.
If Not swDmDoc Is Nothing Then
    Dim partNo As String
    ' partNo = swDmDoc.GetCustomProperty("PartNo", "")   ' "" = file (document) scope
    ' swDmDoc.SetCustomProperty "PartNo", "", "P-001"    ' write
    ' Dim names As Variant
    ' names = swDmDoc.GetCustomPropertyNames("")
End If
```
Configuration-specific properties use the configuration name instead of `""`.

## Read References (audit / BOM-like)
```vb
' Illustrative: list component/drawing references without loading the model.
' Dim refs As Variant
' refs = swDmDoc.GetAllReferences()
' If Not IsEmpty(refs) Then
'     Dim i As Long
'     For i = LBound(refs) To UBound(refs)
'         Debug.Print refs(i)
'     Next i
' End If
```
This is ideal for missing-reference audits and building fast BOM/metadata reports (see `33`).

## Replace References (rename / move)
- Use Document Manager to replace component and drawing-view references when files are renamed or moved outside SOLIDWORKS.
- Always operate on copies first and keep a backup; validate that breakages are resolved.
- Never run bulk replace on the only copy of production data.

## Use From Macros vs Standalone
- **VBA macro (`.swp`)**: possible but the organization-scoped key limits redistribution; confirm policy with your administrator.
- **VSTA macro / standalone `.exe`**: preferred for internal tools and servers; the key is not exposed if source is not redistributed.
- No SOLIDWORKS process is needed, so it is much faster for large metadata jobs than opening each file.

## Common Pitfalls
- Missing/invalid license key → `Class is not licensed` / `0x80040112`.
- Trying to read files created in a newer release than the key supports.
- Assuming Document Manager can do geometry operations (it cannot).
- Not backing up before bulk rename/replace.
- Redistributing a key in shared VBA macros.
- Ignoring configuration-specific scope when reading/writing properties.

## Version Notes (2014-Now)
- Document Manager requires a license key at or above the file version; it is backward compatible from SOLIDWORKS 2015+ but not forward compatible.
- PDM API and Document Manager are versioned separately from the SOLIDWORKS API. Use version-matched docs.
- For SOLIDWORKS Connected / 3DEXPERIENCE storage, confirm whether Document Manager access applies (see `38`).

## Test Checklist
- [ ] Target version/SP confirmed; Document Manager interfaces verified
- [ ] Valid license key obtained and component registered
- [ ] Read properties from a representative file
- [ ] Read configuration-specific properties
- [ ] Listed references correctly
- [ ] Bulk rename/replace tested on copies
- [ ] Backups and rollback available

## Sources (Official)
- Document Manager API Help (versioned): https://help.solidworks.com/2020/english/api/swdocmgrapi/Welcome-swdocmgrapi.html
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/

## Sources (Community / Cross-check)
- Introduction to SOLIDWORKS Document Manager API (Codestack): https://www.codestack.net/solidworks-document-manager-api
- Connect to Document Manager application (Codestack): https://www.codestack.net/solidworks-document-manager-api/getting-started/create-connection
- What is the Document Manager API (overview): https://mechanitec.ca/solidworks-document-management-api

## Related Files
- `20-batch-processing-and-file-automation.md`
- `33-bom-and-engineering-reports.md`
- `38-pdm-and-3dexperience-integration-considerations.md`
- `43-python-and-external-language-automation.md`
- `16-macro-version-updates-2014-to-now.md`
