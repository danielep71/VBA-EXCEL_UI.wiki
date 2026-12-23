# 🍳 Recipes

> Applies to v1.3.0.

Complete code for common cases. Each recipe assumes that the four production
modules are imported into the workbook ([Getting started](Getting-Started#-b-import-the-modules)).
Pass arguments by name, as the recipes do.

---

## 📊 A lighter shell for analysts

Remove the chrome but keep what helps with the data: headings, sheet tabs,
gridlines and the formula bar.

```vb
Public Sub AnalystView()
    UI_SetExcelUI _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Show, _
        ScrollBars:=UI_Show, _
        FormulaBar:=UI_Show, _
        Headings:=UI_Show, _
        WorkbookTabs:=UI_Show, _
        Gridlines:=UI_Show, _
        TitleBar:=UI_LeaveUnchanged
End Sub
```

To get the full Excel interface back, run `UI_ShowExcelUI`.

---

## 🧹 Clean up the sheet only

Hide the worksheet aids of the window in front of the user and leave
everything else as it is. Omitted arguments are `UI_LeaveUnchanged`.

```vb
Public Sub CleanSheetView()
    UI_SetExcelUI _
        Headings:=UI_Hide, _
        WorkbookTabs:=UI_Hide, _
        Gridlines:=UI_Hide, _
        TargetScope:=UI_TargetActiveWindow
End Sub
```

Other windows keep their headings, tabs and gridlines.

---

## 🔁 Hide on open, restore on close

The pattern most application-style workbooks want: the workbook takes over the
interface while it is open and gives the user's own layout back when it
closes. Put this in `ThisWorkbook`:

```vb
Private Sub Workbook_Open()
    UI_CaptureExcelUIState

    UI_SetExcelUI _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Hide, _
        Headings:=UI_Hide, _
        WorkbookTabs:=UI_Hide, _
        Gridlines:=UI_Hide
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    UI_ResetExcelUIToSnapshot RibbonPolicy:=UI_RibbonActivateCapturedWindow
    UI_ClearExcelUIStateSnapshot
End Sub
```

- `UI_RibbonActivateCapturedWindow` restores the Ribbon even when the user
  closes the workbook from another window. It runs your window activation
  events twice; use the default policy if that is a problem
  ([Snapshots and the Ribbon policy](Snapshots-and-Ribbon-Policy)).
- Clearing the snapshot releases the windows it holds.
- If the user cancels the close at Excel's save prompt, the workbook stays open
  with the interface already restored. Run `Workbook_Open` again, or a macro
  that does the same, to take the interface over again.
- The status bar is Excel-wide, and with the default scope the headings, sheet
  tabs and gridlines of every open window are hidden too, in the user's other
  workbooks as well. Add `TargetScope:=UI_TargetActiveWindow` to the call to
  limit them to the window of your workbook.

---

## 📺 A kiosk or dashboard workbook

A workbook that shows one screen and nothing else. It hides the interface only
when it is sure it can give it back, and it offers its own way out.

In `ThisWorkbook`:

```vb
Private Sub Workbook_Open()
    Dim FailureCount As Long
    Dim FailureList As Variant

    'Hide the interface only after a complete capture
    If UI_CaptureExcelUIState_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList) Then
        UI_HideExcelUI
    Else
        MsgBox "The Excel interface could not be recorded completely, " & _
            "so it is left as it is.", vbExclamation, "Dashboard"
        UI_ClearExcelUIStateSnapshot
    End If
End Sub
```

In a standard module, a macro for an **Exit** button on the dashboard sheet:

```vb
Public Sub ExitDashboard()
    UI_ResetExcelUIToSnapshot RibbonPolicy:=UI_RibbonActivateCapturedWindow
    UI_ClearExcelUIStateSnapshot
    ThisWorkbook.Close SaveChanges:=False
End Sub
```

- `UI_HideExcelUI` also hides the title bar of the active window. Leave it out
  with `UI_SetExcelUI ... TitleBar:=UI_LeaveUnchanged` if the user must still
  move or resize the window.
- A capture can return `False` and still leave a partial snapshot; the recipe
  clears it, because it does not use it.
- Hiding the interface is not a security boundary: a user who knows Excel can
  bring it back. Protect the workbook structure and sheets separately if that
  matters.

---

## 🪟 Apply a shell to several windows

The Ribbon and the title bar act on the active window only, so a shell for
every window has to visit each one. The window-level elements reach every
window in one call.

```vb
Public Sub ApplyKioskShellToAllWindows()
    Dim Original As Window
    Dim W As Window

    Set Original = ActiveWindow

    'Headings, sheet tabs and gridlines reach every window in one call
    UI_SetExcelUI _
        Headings:=UI_Hide, _
        WorkbookTabs:=UI_Hide, _
        Gridlines:=UI_Hide, _
        TargetScope:=UI_TargetAllExcelWindows

    'The Ribbon and the title bar do not, so visit each window
    For Each W In Application.Windows
        W.Activate
        UI_SetExcelUI Ribbon:=UI_Hide, TitleBar:=UI_Hide
    Next W

    Original.Activate
End Sub
```

A snapshot records the Ribbon and the title bar of the window that was active
at the capture only. So a restore puts back the headings, sheet tabs and
gridlines of every window, but the Ribbon and the title bar of that one window:
for the other windows, run the same loop with `UI_Show`.

---

## 💬 Tell the user what failed

A plain call writes its failures to the Immediate Window, which a user never
sees. When the outcome matters to them, take the failures as data:

```vb
Public Sub RestoreAndReport()
    Dim FailureCount As Long
    Dim FailureList As Variant
    Dim Message As String
    Dim i As Long

    If UI_ResetExcelUIToSnapshot_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList) Then Exit Sub

    Message = FailureCount & " element(s) could not be restored:"
    If IsArray(FailureList) Then
        For i = LBound(FailureList) To UBound(FailureList)
            Message = Message & vbLf & FailureList(i)
        Next i
    End If
    MsgBox Message, vbExclamation, "Excel interface"
End Sub
```

`FailureCount` is always right; the list can be shorter under memory pressure,
so loop over its own bounds. [Using the API](Using-the-API#-structured-results-the-_withresult-calls)
explains why.

---

## 🆘 Keep a way back during development

Put a macro that shows everything on the Quick Access Toolbar while you
develop. It needs no snapshot, so it also works after a VBA reset.

```vb
Public Sub RestoreExcelUI()
    UI_ShowExcelUI
End Sub
```

With the [add-in](Excel-Add-in) loaded, **Ctrl+Shift+U** does the same.

## 📚 Repository documents

- [docs/EXAMPLES.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXAMPLES.md):
  twelve examples, from a lighter shell to verifying a restore
- [docs/EXAMPLES.md: Production workbook lifecycle](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXAMPLES.md#8-production-workbook-lifecycle)
- [README: Ribbon restore policies](https://github.com/danielep71/VBA-EXCEL_UI#ribbon-restore-policies)
