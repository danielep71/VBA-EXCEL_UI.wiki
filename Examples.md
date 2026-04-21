# Examples

This page shows practical usage examples for `EXCEL_UI`.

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

Use when the focus is on a cleaner worksheet presentation.

```vb
UI_SetExcelUI _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide
```

## Example 5: Hide title bar only

Use when experimenting specifically with frame control.

```vb
UI_SetExcelUI TitleBar:=UI_Hide
```

Because title-bar behavior is WinAPI-based and best effort, this is a good candidate for focused testing.

## Example 6: Mixed tri-state call

This example shows how omitted elements remain unchanged.

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Show, _
    FormulaBar:=UI_LeaveUnchanged, _
    Gridlines:=UI_Hide
```

## Example 7: Structured diagnostics with `UI_SetExcelUI_WithResult`

Use when the caller needs to inspect the outcome programmatically.

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = UI_SetExcelUI_WithResult( _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Show, _
        Gridlines:=UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

If OK Then
    Debug.Print "UI update completed cleanly"
Else
    For i = 1 To FailureCount
        Debug.Print FailureList(i)
    Next i
End If
```

## Example 8: Structured diagnostics without `FailureList`

Use when you only need a success flag and failure count.

```vb
Dim OK As Boolean
Dim FailureCount As Long

OK = UI_SetExcelUI_WithResult( _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Hide, _
        FailureCount:=FailureCount)
```

## Example 9: Build the demo sheet

```vb
Demo_CreateDemoSheet
```

This rebuilds the worksheet-based demo interface.

## Example 10: Sync the demo from the current UI state

```vb
Demo_SyncCheckBoxesToUI
```

This marks currently visible elements as checked on the demo sheet.

## Example 11: Use a preset selection in the demo

```vb
Demo_PresetAnalyst
```

This updates the demo check boxes to an analyst-oriented selection profile.

It does **not** apply SHOW or HIDE by itself.

## Example 12: Run core regression tests

```vb
Test_EXCEL_UI_RunCore
```

Use this after changes to the main API when you want a less intrusive validation pass.

## Example 13: Run title-bar-only regression tests

```vb
Test_EXCEL_UI_RunTitleBarOnly
```

Use this when specifically iterating on title-bar or WinAPI behavior.

## Example 14: Simple kiosk workflow

One practical sequence is:

```vb
Demo_PresetKiosk
Demo_HideSelectedUI
```

That gives a worksheet-driven demo of a kiosk-oriented shell reduction.

## Example 15: Worksheet-analysis-oriented setup

A practical analyst-style configuration could be:

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Show, _
    ScrollBars:=UI_Show, _
    FormulaBar:=UI_Show, _
    Headings:=UI_Show, _
    WorkbookTabs:=UI_Show, _
    Gridlines:=UI_Show, _
    TitleBar:=UI_LeaveUnchanged
```

## Example 16: Explicit no-op

```vb
UI_SetExcelUI
```

This is useful when validating that omitted arguments do not mutate state.

## Example 17: Explicit capture / mutate / reset

```vb
UI_CaptureExcelUIState
UI_HideExcelUI
UI_ResetExcelUIToSnapshot
```

Use when you want to experiment with a constrained shell and then return to a captured baseline.

## Example 18: Demo snapshot flow

```vb
Demo_CaptureUIState
Demo_PresetKiosk
Demo_HideSelectedUI
Demo_ResetUIToCapturedState
```

This is the most user-friendly state lifecycle in the demo workbook.

## Related wiki pages

- `Core API`
- `Demo Workbook`
- `Regression Tests`
- `Troubleshooting`
