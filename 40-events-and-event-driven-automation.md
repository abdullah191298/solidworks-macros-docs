# 40 - Events and Event-Driven Automation

## Purpose
Explain how to handle SOLIDWORKS API events and run macro code automatically in response to application/document activity (open, close, save, new document, rebuild, application start), with safe patterns that avoid re-entrancy and performance problems.

## When to Use
- React when a document is opened, loaded, created, saved, or closed.
- Validate data before/after save ("no save without required properties").
- Run a helper automatically when SOLIDWORKS starts or a model loads.
- Monitor user selections for a custom workflow.

## When Not to Use
- One-shot tasks (just run a normal macro).
- Long-running background services (use an add-in; see `44`).
- Heavy UI loops inside events (they freeze SOLIDWORKS).

## Mandatory Version Note
Confirm the target SOLIDWORKS year/SP first and verify each event delegate exists in that version's API Help before relying on it (see `16-macro-version-updates-2014-to-now.md`). Event delegate names/signatures can differ between releases.

## Event Model Overview
SOLIDWORKS exposes events through delegates grouped by area:

| Area | Delegate / interface | Examples |
|---|---|---|
| Application | `DSldWorksEvents` | `FileOpenNotify2`, `DocumentLoadNotify2`, `FileNewNotify2`, `FileSaveNotify`, `ActiveDocChangeNotify` |
| Part | `DPartDocEvents` | feature/configuration changes, rebuild |
| Assembly | `DAssemblyDocEvents` | component add/remove, selection |
| Drawing | `DDrawingDocEvents` | sheet/view/annotation changes |
| FeatureManager view | `DFeatMgrViewEvents` | tree interactions |
| Model view | `DModelViewEvents` | graphics-area interactions |
| Mouse | `DMouseEvents` | button/move notifications |
| Property sheet | `DSWPropertySheetEvents` | property page events |
| Task pane | `DTaskpaneViewEvents` | task pane interactions |

## VBA Pattern: `WithEvents` in a Class Module
`WithEvents` works **only in class modules**, not in standard modules.

**Class module (`clsEvents`):**
```vb
Option Explicit

Dim WithEvents swApp As SldWorks.SldWorks

Private Sub Class_Initialize()
    Set swApp = Application.SldWorks
End Sub

Private Function swApp_FileOpenNotify2(ByVal FileName As String) As Long
    ' Return 0 to allow the open to continue; non-zero can block it.
    If InStr(1, FileName, "PRODUCTION", vbTextCompare) > 0 Then
        swApp.SendMsgToUser2 "Opened production file: " & FileName, _
                             swMessageBoxIcon_e.swMbInformation, _
                             swMessageBoxBtn_e.swMbOk
    End If
    swApp_FileOpenNotify2 = 0
End Function
```

**Standard module (`main`)** starts the listener:
```vb
Option Explicit

Dim gEvents As clsEvents

Sub main()
    Set gEvents = New clsEvents
    ' Keep the macro alive so events keep firing.
    Do While True
        DoEvents
    Loop
End Sub
```

> The handler class instance must stay referenced (`gEvents`); if it goes out of scope, events stop.

## Document-Level Events
Attach to the document-type interface that matches the current document. Re-attach when the active document changes.

```vb
Option Explicit

Dim WithEvents swPart As SldWorks.PartDoc
Dim WithEvents swAssy As SldWorks.AssemblyDoc
Dim WithEvents swDraw As SldWorks.DrawingDoc
Private swApp As SldWorks.SldWorks

Private Sub Class_Initialize()
    Set swApp = Application.SldWorks
    AttachToActiveDoc
End Sub

Private Sub AttachToActiveDoc()
    Dim swModel As SldWorks.ModelDoc2
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub

    Select Case swModel.GetType()
        Case swDocPART:      Set swPart = swModel
        Case swDocASSEMBLY:  Set swAssy = swModel
        Case swDocDRAWING:   Set swDraw = swModel
    End Select
End Sub
```

Use `swApp_ActiveDocChangeNotify` to call `AttachToActiveDoc` again when the user switches documents.

## C# / VSTA Subscription
```csharp
// In a class that lives for the session (VSTA macro / add-in)
swApp.FileOpenNotify2 += OnFileOpen;
swApp.ActiveDocChangeNotify += OnActiveDocChange;

private int OnFileOpen(string fileName)
{
    return 0; // allow the open
}

private int OnActiveDocChange()
{
    // re-subscribe document events here
    return 0;
}
```
Unsubscribe (`-=`) on teardown to avoid duplicate handlers and leaks.

## Auto-Run on Startup / Load
- **Within a session:** run the listener macro once; it stays active via the `DoEvents` loop.
- **On script/library open:** handle `FileOpenNotify2` / `DocumentLoadNotify2` / `FileNewNotify2`.
- **At SOLIDWORKS start:** not a native macro feature on all versions; common approaches are a registered startup task, a Windows startup shortcut that connects to the running instance, or an add-in (recommended for production, see `44`). Confirm supported behavior for the target version.

## Common Pitfalls
- Declaring `WithEvents` in a standard module (compile error).
- Letting the handler object go out of scope (events silently stop).
- Running heavy/UI-blocking work inside a handler → SOLIDWORKS appears frozen.
- Re-entrancy: a save handler that saves again → recursion. Guard with a module-level `Boolean`.
- Duplicate subscriptions after re-attaching to the same document.
- Using document events from the wrong doc-type interface (part event handler on a drawing).
- Blocking `FileOpenNotify2` unintentionally (returning non-zero).

## Performance & Safety Rules
- Do minimal work in the event; queue/flag and finish later.
- Never show modal dialogs inside high-frequency events (selection/mouse).
- Always provide a way to stop the listener.
- Log event actions (`18`) instead of popups.
- Test with the document type(s) the macro should react to.

## Version Notes (2014-Now)
- Event delegate names and available events vary by version and by document type. Verify on the target version.
- VSTA/add-in event subscription uses the .NET tooling of the target version (2021+ = VSTA 2015/3.0). See `16`.
- Startup/auto-run behavior is version- and environment-dependent; test on the target install.

## Test Checklist
- [ ] Target SOLIDWORKS version/SP confirmed; events exist in that version Help
- [ ] Listener starts (macro run) and stays active
- [ ] Fires for the intended document type only
- [ ] Re-attaches after switching documents
- [ ] Save/re-open handled without recursion
- [ ] Listener stops cleanly; no duplicate handlers
- [ ] No UI freeze during normal use

## Sources (Official)
- SOLIDWORKS Automation Triad (events, interoperability, Document Manager): https://blogs.solidworks.com/products/solidworks/the-solidworks-automation-triad
- SOLIDWORKS API Help (versioned): https://help.solidworks.com/

## Sources (Community / Cross-check)
- Handling SOLIDWORKS events (Codestack): https://blog.codestack.net/handling-solidworks-events
- Run VBA macro on document load (Codestack): https://www.codestack.net/solidworks-api/application/documents/handle-document-load
- Handle document save events (Codestack): https://www.codestack.net/solidworks-api/application/documents/handle-document-save
- Run macro on new document creation (Codestack): https://www.codestack.net/solidworks-api/application/documents/handle-new-document

## Related Files
- `09-solidworks-api-object-model-overview.md`
- `18-error-handling-logging-and-diagnostics.md`
- `34-performance-large-assemblies-and-reliability.md`
- `44-addins-propertymanager-pages-and-macro-features.md`
- `16-macro-version-updates-2014-to-now.md`
