# EXCEL UI Wiki

Welcome to the wiki for **EXCEL UI**, a VBA toolkit for controlling the Excel UI shell on Windows.

This repository provides:

- a **core module** for applying Excel UI visibility changes through a safe tri-state API
- a **structured-result path** for callers that want diagnostics as data rather than only Immediate Window logging
- an **explicit snapshot / reset path** for capturing and restoring a managed UI baseline
- a **demo module** for building and driving a worksheet-based showcase
- a **regression test module** for validating the public behavior of the toolkit
- a **shared test helper module** for reusable assertions, logging, and small test utilities

## What the repository does

`EXCEL_UI` centralizes visibility control for the Excel UI elements managed by the project, combining:

- Excel object-model UI elements
- WinAPI-based title-bar control for the Excel window represented by `Application.Hwnd`

The toolkit is intended for workbook-driven solutions that need a more controlled Excel shell, such as:

- kiosk-like workbooks
- guided demos and training workbooks
- client-facing presentation environments
- solutions that need to reduce visible Excel chrome
- workflows that need a temporary constrained shell and later reset to a captured baseline
- regression validation after refactoring UI or WinAPI code

## Repository structure

Typical repository layout:

```text
/README.md
/src/M_EXCEL_UI.bas
/demo/M_EXCEL_UI_DEMO.bas
/demo/EXCEL_UI_DEMO.xlsm
/test/M_EXCEL_UI_REGRESSION_TESTS.bas
/test/M_TEST_HELPERS.bas
```

## Component map

### `M_EXCEL_UI.bas`
Core Excel UI control module.

Public surface:

- `UIVisibility`
- `UI_SetExcelUI`
- `UI_SetExcelUI_WithResult`
- `UI_HideExcelUI`
- `UI_ShowExcelUI`
- `UI_CaptureExcelUIState`
- `UI_ResetExcelUIToSnapshot`
- `UI_HasExcelUIStateSnapshot`
- `UI_ClearExcelUIStateSnapshot`

### `M_EXCEL_UI_DEMO.bas`
Worksheet-based demo and demo-sheet builder.

Main public procedures:

- `Demo_CreateDemoSheet`
- `Demo_ShowSelectedUI`
- `Demo_HideSelectedUI`
- `Demo_SyncCheckBoxesToUI`
- `Demo_SelectAllUI`
- `Demo_ClearAllUI`
- `Demo_PresetKiosk`
- `Demo_PresetAnalyst`
- `Demo_PresetMinimal`
- `Demo_CaptureUIState`
- `Demo_ResetUIToCapturedState`

### `M_EXCEL_UI_REGRESSION_TESTS.bas`
Regression-test harness.

Public runners:

- `Test_EXCEL_UI_RunAll`
- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`

### `M_TEST_HELPERS.bas`
Shared test support module.

This module provides reusable helpers for:

- assertion support
- runtime error formatting
- logging
- wait and timer plumbing
- generic test utilities used by regression modules

## Managed UI elements

### Application-level
These are applied at the Excel application level:

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar

### Window-level
These are applied across the open Excel windows in the current instance:

- Headings
- Workbook Tabs
- Gridlines

### Window-frame
This is controlled through WinAPI rather than through the Excel object model:

- Title Bar

## Core design

### Tri-state API

The core module uses a tri-state enum instead of Boolean optional arguments:

```vb
Public Enum UIVisibility
    UI_LeaveUnchanged = -1
    UI_Hide = 0
    UI_Show = 1
End Enum
```

This avoids the ambiguity of omitted Boolean arguments and makes the caller's intent explicit.

### Best-effort processing

`UI_SetExcelUI` and `UI_SetExcelUI_WithResult` are designed so that one failed UI element does not prevent the rest of the requested changes from being attempted.

### Fire-and-forget vs structured diagnostics

The toolkit provides two complementary entry points:

- `UI_SetExcelUI`  
  Best-effort, fail-soft application with diagnostics written to the Immediate Window

- `UI_SetExcelUI_WithResult`  
  Best-effort, fail-soft application that returns:
  - a Boolean success flag
  - `FailureCount`
  - optional `FailureList` as a 1-based string array

### Explicit snapshot / reset

The toolkit also provides an explicit state lifecycle that is separate from `UI_ShowExcelUI`:

- `UI_CaptureExcelUIState`
- `UI_ResetExcelUIToSnapshot`
- `UI_HasExcelUIStateSnapshot`
- `UI_ClearExcelUIStateSnapshot`

This is intended for workflows where callers want to:

1. capture the current managed UI baseline
2. apply a constrained shell
3. restore the captured baseline later

### Reduced redraw where possible

The current apply path tries to reduce unnecessary UI churn by:

- temporarily suppressing `Application.ScreenUpdating` where possible
- skipping no-op writes when the current state already matches the requested target

This improves smoothness for object-model UI elements, though it does not fully eliminate Ribbon or WinAPI non-client refresh flicker.

## Quick start

### Core only
Import:

- `M_EXCEL_UI.bas`

Example:

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Show, _
    ScrollBars:=UI_Hide, _
    FormulaBar:=UI_LeaveUnchanged, _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TitleBar:=UI_Hide
```

Structured-result variant:

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = UI_SetExcelUI_WithResult( _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Show, _
        ScrollBars:=UI_Hide, _
        FormulaBar:=UI_LeaveUnchanged, _
        Headings:=UI_Hide, _
        WorkbookTabs:=UI_Hide, _
        Gridlines:=UI_Hide, _
        TitleBar:=UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

If Not OK Then
    For i = 1 To FailureCount
        Debug.Print FailureList(i)
    Next i
End If
```

Snapshot / reset flow:

```vb
UI_CaptureExcelUIState
UI_HideExcelUI
UI_ResetExcelUIToSnapshot
```

### Demo workbook
Import:

- `M_EXCEL_UI.bas`
- `M_EXCEL_UI_DEMO.bas`

Then run:

```vb
Demo_CreateDemoSheet
```

The demo sheet includes:

- checkbox-driven selective UI control
- show / hide actions
- sync-from-current-state support
- selection presets
- Capture State / Reset State buttons
- explanatory notes

### Regression tests
Import:

- `M_EXCEL_UI.bas`
- `M_EXCEL_UI_REGRESSION_TESTS.bas`
- `M_TEST_HELPERS.bas`

Run:

```vb
Test_EXCEL_UI_RunCore
```

Then, when appropriate:

```vb
Test_EXCEL_UI_RunTitleBarOnly
Test_EXCEL_UI_RunAll
```

## Known limitations

- Windows only
- `UI_ShowExcelUI` means **show all managed UI**, not **restore previous custom state**
- Title-bar control is WinAPI-based, not object-model-based
- Title-bar behavior is best effort and may remain somewhat sensitive to:
  - Excel version
  - window state
  - Windows desktop composition behavior
- explicit snapshot / reset is best effort, especially for per-window restore when the open-window set or order changes
- the demo module's window-level synchronization reads from `ActiveWindow`
- the demo-sheet builder performs a destructive rebuild of the `DEMO_UI` sheet
- reduced redraw does not fully eliminate Ribbon or non-client frame refresh flicker

## Suggested reading order

Use the wiki in this order:

1. **Core API**
2. **Managed UI Elements**
3. **Demo Workbook**
4. **Regression Tests**
5. **Title Bar / WinAPI Notes**
6. **Troubleshooting**
7. **Examples**

## Notes

- Ribbon control relies on `Application.ExecuteExcel4Macro`
- Title-bar control targets the Excel window represented by `Application.Hwnd`
- the structured-result path does not require a class module
- the toolkit is designed for practical workbook UI control, demos, and regression validation rather than for persistent per-user shell personalization
