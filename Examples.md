# 💡 Examples

[![Level](https://img.shields.io/badge/from-basic_to_production-217346?style=flat-square)](#-1-lighter-shell)

Practical patterns, roughly in order of increasing sophistication.

---

## 1️⃣ Lighter shell

Reduce chrome but keep the worksheet aids.

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Hide, _
    ScrollBars:=UI_Show, _
    FormulaBar:=UI_Show, _
    Headings:=UI_Show, _
    WorkbookTabs:=UI_Show, _
    Gridlines:=UI_Show, _
    TitleBar:=UI_LeaveUnchanged
```

---

## 2️⃣ Worksheet aids only

Omitted arguments are `UI_LeaveUnchanged`, so this touches nothing else.

```vb
UI_SetExcelUI _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide
```

---

## 3️⃣ Full constrained shell

```vb
UI_HideExcelUI
```

> [!WARNING]
> `UI_ShowExcelUI` later means *show everything*, not *restore what was there*. If the user's original layout matters, use a snapshot — example 5.

---

## 4️⃣ Target the active window only 🆕

```vb
UI_SetExcelUI _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TargetScope:=UI_TargetActiveWindow
```

Other open windows keep their current appearance. See [Target Scopes](Target-Scopes).

---

## 5️⃣ Capture, constrain, restore

The core workflow.

```vb
UI_CaptureExcelUIState

UI_HideExcelUI

'   ... guided workflow ...

UI_ResetExcelUIToSnapshot
UI_ClearExcelUIStateSnapshot
```

> [!TIP]
> The final clear releases the retained `Window` references. Restoring alone does not — the snapshot is deliberately kept so it can be replayed.

---

## 6️⃣ Structured diagnostics

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = UI_SetExcelUI_WithResult( _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Show, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

If Not OK Then
    For i = 1 To FailureCount
        Debug.Print FailureList(i)
    Next i
End If
```

---

## 7️⃣ Confirmed capture 🆕

When you must know the baseline was actually recorded before constraining the shell.

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant

OK = UI_CaptureExcelUIState_WithResult(FailureCount, FailureList)

If Not OK Then
    Debug.Print "Capture incomplete: " & FailureCount & " element(s) unreadable"
End If

If UI_HasExcelUIStateSnapshot Then
    UI_HideExcelUI
End If
```

> [!NOTE]
> `False` does not mean *no snapshot*. A partial capture is still usable — the failure list names what was missed, and restore simply leaves those elements alone.

---

## 8️⃣ Production workbook lifecycle

The pattern most application-style workbooks want.

```vb
'--- ThisWorkbook -------------------------------------------------------------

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
    UI_ResetExcelUIToSnapshot
    UI_ClearExcelUIStateSnapshot
End Sub
```

> [!IMPORTANT]
> Clearing on close releases the retained window references. Without it, a long-running session holds them until the project resets.

---

## 9️⃣ Emergency recovery macro

Keep this reachable from the Quick Access Toolbar during development.

```vb
Public Sub RestoreExcelUI()
    UI_ShowExcelUI
End Sub
```

Works from any state and needs no snapshot — including after a VBA project reset, when the snapshot is gone.

---

## 🔟 Demo quick start

```vb
Demo_CreateDemoSheet
```

Then, on the generated `DEMO_UI` sheet:

1. Check the elements to affect
2. **HIDE SELECTED UI** or **SHOW SELECTED UI**
3. **SYNC CHECKBOXES** to read the live state back
4. **CAPTURE STATE** / **RESET STATE** for the snapshot workflow

See [Demo Workbook](Demo-Workbook).
