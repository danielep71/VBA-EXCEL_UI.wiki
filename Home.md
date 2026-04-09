# EXCEL_UI Wiki

Welcome to the wiki for **EXCEL_UI**, a VBA toolkit for controlling the Excel UI shell on Windows.

This project provides:

- a **core module** for applying Excel UI visibility changes through a safe tri-state API
- a **structured result class** for callers that want diagnostics as data rather than only Immediate Window logging
- a **demo module** for building and driving a worksheet-based showcase
- a **regression test module** for validating the public behavior of the toolkit

## What the repository does

`EXCEL_UI` centralizes visibility control for the Excel UI elements managed by the project, combining:

- Excel object-model UI elements
- WinAPI-based title-bar control for the Excel window represented by `Application.Hwnd`

The toolkit is intended for workbook-driven solutions that need a more controlled Excel shell, such as:

- kiosk-like workbooks
- guided demos and training workbooks
- client-facing presentation environments
- solutions that need to reduce visible Excel chrome
- regression validation after refactoring UI / WinAPI code

## Repository structure

Typical repository layout:

```text
/README.md
/src/M_EXCEL_UI.bas
/src/C_UIResult.cls
/demo/M_EXCEL_UI_DEMO.bas
/demo/EXCEL_UI_DEMO.xlsm
/test/M_EXCEL_UI_REGRESSION_TESTS.bas
```

## Component map

### `M_EXCEL_UI.bas`
Core Excel UI control module.

Public surface:

- `K_UIVisibility`
- `K_SetExcelUI`
- `K_SetExcelUI_WithResult`
- `K_HideExcelUI`
- `K_ShowExcelUI`

### `C_UIResult.cls`
Lightweight structured result object used by `K_SetExcelUI_WithResult`.

Public surface:

- `Succeeded`
- `FailureCount`
- `Failure(Index)`
- `AddFailure`

### `M_EXCEL_UI_DEMO.bas`
Worksheet-based demo and demo-sheet builder.

Main public procedures:

- `Demo_ShowSelectedExcelUI`
- `Demo_HideSelectedExcelUI`
- `Demo_SyncCheckBoxesToCurrentUI`
- `Demo_SelectAllUI`
- `Demo_ClearAllUI`
- `Demo_PresetKiosk`
- `Demo_PresetAnalyst`
- `Demo_PresetMinimal`
- `Demo_CreateExcelUISheet`

### `M_EXCEL_UI_REGRESSION_TESTS.bas`
Regression-test harness.

Public runners:

- `Test_EXCEL_UI_RunAll`
- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`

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
Public Enum K_UIVisibility
    K_UI_LeaveUnchanged = -1
    K_UI_Hide = 0
    K_UI_Show = 1
End Enum
```

This avoids the ambiguity of omitted Boolean arguments and makes the caller's intent explicit.

### Best-effort processing

`K_SetExcelUI` and `K_SetExcelUI_WithResult` are designed so that one failed UI element does not prevent the rest of the requested changes from being attempted.

### Fire-and-forget vs structured diagnostics

The toolkit provides two complementary entry points:

- `K_SetExcelUI`  
  Best-effort, fail-soft application with diagnostics written to the Immediate Window.

- `K_SetExcelUI_WithResult`  
  Best-effort, fail-soft application that returns a `C_UIResult` object containing any recorded failures.

### Title-bar control

Excel does not expose title-bar visibility directly through the object model, so the project uses WinAPI to update the style of the Excel window represented by `Application.Hwnd`.

## Quick start

### Core only
Import:

- `M_EXCEL_UI.bas`
- `C_UIResult.cls`

Example:

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Show, _
    ScrollBars:=K_UI_Hide, _
    FormulaBar:=K_UI_LeaveUnchanged, _
    Headings:=K_UI_Hide, _
    WorkbookTabs:=K_UI_Hide, _
    Gridlines:=K_UI_Hide, _
    TitleBar:=K_UI_Hide
```

Structured-result variant:

```vb
Dim R As C_UIResult

Set R = K_SetExcelUI_WithResult( _
            Ribbon:=K_UI_Hide, _
            StatusBar:=K_UI_Show, _
            ScrollBars:=K_UI_Hide, _
            FormulaBar:=K_UI_LeaveUnchanged, _
            Headings:=K_UI_Hide, _
            WorkbookTabs:=K_UI_Hide, _
            Gridlines:=K_UI_Hide, _
            TitleBar:=K_UI_Hide)

If Not R.Succeeded Then
    Debug.Print "Failure count: " & R.FailureCount
    Debug.Print R.Failure(1)
End If
```

Convenience wrappers:

```vb
K_HideExcelUI
K_ShowExcelUI
```

### Demo workbook
Import:

- `M_EXCEL_UI.bas`
- `C_UIResult.cls`
- `M_EXCEL_UI_DEMO.bas`

Then run:

```vb
Demo_CreateExcelUISheet
```

This creates or rebuilds a `Demo` worksheet with:

- checkbox-driven selective UI control
- show / hide actions
- sync-from-current-state support
- selection presets
- explanatory notes

### Regression tests
Import:

- `M_EXCEL_UI.bas`
- `C_UIResult.cls`
- `M_EXCEL_UI_REGRESSION_TESTS.bas`

Run:

```vb
Test_EXCEL_UI_RunCore
```

Then, when appropriate:

```vb
Test_EXCEL_UI_RunTitleBarOnly
Test_EXCEL_UI_RunAll
```

The regression harness validates:

- show-all baseline behavior
- selective hide
- selective show
- leave-unchanged / no-op semantics
- convenience wrappers
- title-bar hide / show round-trip
- structured-result clean success path
- structured-result no-op / leave-unchanged success path

## Known limitations

- Windows only
- The core module does **not** snapshot and restore prior user-specific UI state
- `K_ShowExcelUI` means **show all managed UI**, not **restore previous custom state**
- Title-bar control is WinAPI-based, not object-model-based
- Title-bar behavior is best effort and may remain somewhat sensitive to:
  - Excel version
  - window state
  - Windows desktop composition behavior
- The demo module’s window-level synchronization reads from `ActiveWindow`
- The demo-sheet builder performs a destructive rebuild of the `Demo` sheet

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
- `K_SetExcelUI_WithResult` depends on `C_UIResult.cls`
- The toolkit is designed for practical workbook UI control, demos, and regression validation rather than for persistent per-user shell personalization
