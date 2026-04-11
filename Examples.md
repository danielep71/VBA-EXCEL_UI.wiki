# Examples

This page shows practical usage examples for `EXCEL_UI`.

## Example 1: Hide only major application chrome

Use when you want a lighter shell but still want worksheet aids available.

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Hide, _
    ScrollBars:=K_UI_Show, _
    FormulaBar:=K_UI_Show, _
    Headings:=K_UI_Show, _
    WorkbookTabs:=K_UI_Show, _
    Gridlines:=K_UI_Show, _
    TitleBar:=K_UI_LeaveUnchanged
```

## Example 2: Aggressive minimal shell

Use when you want the shortest hide-all call.

```vb
K_HideExcelUI
```

This is the most direct “minimal shell” action, but remember that `K_ShowExcelUI` later means “show all managed UI,” not “restore a prior custom state.”

## Example 3: Restore visible baseline

Useful before a demo or after troubleshooting.

```vb
K_ShowExcelUI
```

## Example 4: Hide worksheet aids only

Use when the focus is on a cleaner worksheet presentation.

```vb
K_SetExcelUI _
    Headings:=K_UI_Hide, _
    WorkbookTabs:=K_UI_Hide, _
    Gridlines:=K_UI_Hide
```

## Example 5: Hide title bar only

Use when experimenting specifically with frame control.

```vb
K_SetExcelUI TitleBar:=K_UI_Hide
```

Because title-bar behavior is WinAPI-based and best effort, this is a good candidate for focused testing.

## Example 6: Mixed tri-state call

This example shows how omitted elements remain unchanged.

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Show, _
    FormulaBar:=K_UI_LeaveUnchanged, _
    Gridlines:=K_UI_Hide
```

## Example 7: Structured diagnostics with `K_SetExcelUI_WithResult`

Use when the caller needs to inspect the outcome programmatically.

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = K_SetExcelUI_WithResult( _
        Ribbon:=K_UI_Hide, _
        StatusBar:=K_UI_Show, _
        Gridlines:=K_UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

If OK Then
    Debug.Print "UI update completed cleanly."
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

OK = K_SetExcelUI_WithResult( _
        Ribbon:=K_UI_Hide, _
        StatusBar:=K_UI_Hide, _
        FailureCount:=FailureCount)
```

## Example 9: Build the demo sheet

```vb
Demo_CreateExcelUISheet
```

This rebuilds the worksheet-based demo interface.

## Example 10: Sync the demo from the current UI state

```vb
Demo_SyncCheckBoxesToCurrentUI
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

Use this when specifically iterating on title-bar / WinAPI behavior.

## Example 14: Simple kiosk workflow

One practical sequence is:

```vb
Demo_PresetKiosk
Demo_HideSelectedExcelUI
```

That gives a worksheet-driven demo of a kiosk-oriented shell reduction.

## Example 15: Worksheet-analysis-oriented setup

A practical analyst-style configuration could be:

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Show, _
    ScrollBars:=K_UI_Show, _
    FormulaBar:=K_UI_Show, _
    Headings:=K_UI_Show, _
    WorkbookTabs:=K_UI_Show, _
    Gridlines:=K_UI_Show, _
    TitleBar:=K_UI_LeaveUnchanged
```

## Example 16: Explicit no-op

```vb
K_SetExcelUI
```

This is useful when validating that omitted arguments do not mutate state.

## Example 17: Explicit capture / mutate / reset

```vb
K_CaptureExcelUIState
K_HideExcelUI
K_ResetExcelUIToSnapshot
```

Use when you want to experiment with a constrained shell and then return to a captured baseline.

## Example 18: Demo snapshot flow

```vb
Demo_CaptureCurrentExcelUIState
Demo_PresetKiosk
Demo_HideSelectedExcelUI
Demo_ResetExcelUIToCapturedState
```

This is the most user-friendly state lifecycle in the demo workbook.

## Related wiki pages

- `Core API`
- `Demo Workbook`
- `Regression Tests`
- `Troubleshooting`
