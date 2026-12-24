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
interface of its own windows while it is open, checks each result, and gives
the user's layout back when it really closes. Put this in `ThisWorkbook`:

```vb
Private Sub Workbook_Open()
    Dim OK As Boolean
    Dim FailureCount As Long
    Dim FailureList As Variant

    'Record the state to return to; a partial capture is still usable
    OK = UI_CaptureExcelUIState_WithResult(FailureCount, FailureList)
    If Not UI_HasExcelUIStateSnapshot Then Exit Sub

    'Change only this workbook's windows: it is the active workbook here
    OK = UI_SetExcelUI_WithResult( _
            Ribbon:=UI_Hide, _
            StatusBar:=UI_Hide, _
            Headings:=UI_Hide, _
            WorkbookTabs:=UI_Hide, _
            Gridlines:=UI_Hide, _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            TargetScope:=UI_TargetActiveWorkbookWindows)

    'Undo a partial change rather than leave a half-configured shell
    If Not OK Then OK = UI_ResetExcelUIToSnapshot_WithResult(FailureCount, FailureList)
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Dim OK As Boolean
    Dim FailureCount As Long
    Dim FailureList As Variant

    'Ask about unsaved changes here, so Excel's own prompt cannot cancel the close
    If Not Me.Saved Then
        Select Case MsgBox("Save changes to " & Me.Name & "?", vbYesNoCancel + vbQuestion)
            Case vbYes
                'A cancelled save, or Save As, leaves the workbook unsaved
                Me.Save
                If Not Me.Saved Then
                    Cancel = True
                    Exit Sub
                End If
            Case vbNo
                Me.Saved = True
            Case Else
                Cancel = True
                Exit Sub
        End Select
    End If

    'Give the shell back, the Ribbon too if another window is active,
    'then release the retained window references
    OK = UI_ResetExcelUIToSnapshot_WithResult( _
            FailureCount:=FailureCount, _
            FailureList:=FailureList, _
            RibbonPolicy:=UI_RibbonActivateCapturedWindow)
    If Not OK Then Debug.Print "Restore reported " & CStr(FailureCount) & " failure(s)."
    UI_ClearExcelUIStateSnapshot
End Sub
```

- `UI_TargetActiveWorkbookWindows` leaves the headings, sheet tabs and
  gridlines of the user's other workbooks alone. The status bar, formula bar
  and scroll bars are Excel-wide whatever the scope.
- Restore writes back every window that was open at capture, so a change made
  to another of those workbooks while this one is open is undone when it closes.
- The workbook asks about unsaved changes itself, so a close cancelled at that
  prompt, or a save that does not complete, keeps the interface and the
  snapshot.
- `UI_RibbonActivateCapturedWindow` restores the Ribbon even when the workbook
  is closed from another window. It runs your window activation events twice;
  use the default policy if that is a problem
  ([Snapshots and the Ribbon policy](Snapshots-and-Ribbon-Policy)).
- Clearing the snapshot releases the windows it holds.

The same recipe, with these notes, is section 8 of
[EXAMPLES](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXAMPLES.md#8-production-workbook-lifecycle).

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
