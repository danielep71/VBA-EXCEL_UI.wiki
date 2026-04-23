# Examples

This page shows practical usage examples for `VBA-EXCEL_UI`.

## Example 1: Hide only major application chrome

Use when you want a lighter shell but still want worksheet aids available.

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

## Example 2: Aggressive minimal shell

Use when you want the shortest hide-all call.

```vb
UI_HideExcelUI
```

This is the most direct minimal-shell action, but remember that `UI_ShowExcelUI` later means show all managed UI, not restore a prior custom state.

## Example 3: Restore visible baseline

Useful before a demo or after troubleshooting.

```vb
UI_ShowExcelUI
```

## Example 4: Hide worksheet aids only

```vb
UI_SetExcelUI _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide
```

## Example 5: Capture, constrain, restore

```vb
UI_CaptureExcelUIState

UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Hide, _
    ScrollBars:=UI_Hide, _
    FormulaBar:=UI_Hide, _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TitleBar:=UI_Hide

UI_ResetExcelUIToSnapshot
```

## Example 6: Structured diagnostics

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

## Example 7: Demo quick start

```vb
Demo_CreateDemoSheet
```

## Example 8: Demo-driven selective hide

In the generated `DEMO_UI` sheet:

1. check the elements you want to affect
2. click **HIDE SELECTED UI**
3. use **SYNC CHECKBOXES** to read current state back into the controls
4. use **CAPTURE STATE** and **RESET STATE** for explicit baseline restoration
