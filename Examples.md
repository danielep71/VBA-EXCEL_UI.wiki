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

Effect:

- Ribbon hidden
- Status Bar shown
- Formula Bar untouched
- Gridlines hidden
- all omitted elements untouched

## Example 7: Structured diagnostics with `K_SetExcelUI_WithResult`

Use when the caller needs to inspect the outcome programmatically.

```vb
Dim R As C_UIResult

Set R = K_SetExcelUI_WithResult( _
            Ribbon:=K_UI_Hide, _
            StatusBar:=K_UI_Show, _
            Gridlines:=K_UI_Hide)

If R.Succeeded Then
    Debug.Print "UI update completed cleanly."
Else
    Debug.Print "Failure count: " & R.FailureCount
    Debug.Print R.Failure(1)
End If
```

## Example 8: Iterate all recorded failures

Use when you want to inspect every recorded element-level failure.

```vb
Dim R As C_UIResult
Dim i As Long

Set R = K_SetExcelUI_WithResult( _
            Ribbon:=K_UI_Hide, _
            StatusBar:=K_UI_Hide, _
            ScrollBars:=K_UI_Hide, _
            FormulaBar:=K_UI_Hide)

If Not R.Succeeded Then
    For i = 1 To R.FailureCount
        Debug.Print R.Failure(i)
    Next i
End If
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
You still need to press or run the action you want afterward.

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
```

then:

```vb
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

## Example 17: Visible baseline before regression testing

A common validation sequence is:

```vb
K_ShowExcelUI
Test_EXCEL_UI_RunCore
```

Use this when you want to start from a fully visible managed shell before a regression pass.

## Example 18: Structured-result no-op validation

Use when you want to verify that the structured-result path also respects leave-unchanged semantics.

```vb
Dim R As C_UIResult

Set R = K_SetExcelUI_WithResult

Debug.Print R.Succeeded
Debug.Print R.FailureCount
```

Expected intent:

- no managed UI element is changed
- `Succeeded` should remain `True`
- `FailureCount` should remain `0`

## Related wiki pages

- `Core API`
- `Demo Workbook`
- `Regression Tests`
- `Troubleshooting`
