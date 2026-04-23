# VBA-EXCEL_UI Wiki

Welcome to the wiki for **VBA-EXCEL_UI**, a Windows-oriented VBA toolkit for controlling the Excel UI shell through a structured tri-state API.

The repository currently includes:

- a **core module** for Excel UI control
- an optional **structured-result path**
- an explicit **snapshot / reset lifecycle**
- a worksheet-based **demo workbook module**
- a **regression test harness**

## What this repository does

`VBA-EXCEL_UI` centralizes visibility control for these managed UI surfaces:

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar
- Headings
- Workbook Tabs
- Gridlines
- Title Bar

It is intended for workbook-driven solutions that need a cleaner, more guided, more application-like Excel shell.

Typical use cases include:

- guided workbook workflows
- kiosk-like or presentation-oriented shells
- demo environments
- controlled client-facing workbooks
- repeatable UI setup and restoration during automation

## Repository structure

```text
/README.md
/src/M_EXCEL_UI.bas
/demo/M_EXCEL_UI_DEMO.bas
/demo/M_DEMO_BUILDER.bas
/demo/EXCEL_UI_DEMO.xlsm
/test/M_EXCEL_UI_REGRESSION_TESTS.bas
```

## Main modules

### `M_EXCEL_UI.bas`

Core public surface:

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

Public demo surface:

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

Public runners:

- `Test_EXCEL_UI_RunAll`
- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`

## Design summary

The repository is built around a few key ideas:

- **tri-state control** through `UI_Show`, `UI_Hide`, and `UI_LeaveUnchanged`
- **best-effort processing** so one failed element does not stop later UI changes
- **structured diagnostics** through `UI_SetExcelUI_WithResult`
- **explicit snapshot lifecycle** separate from `UI_ShowExcelUI`
- **WinAPI title-bar control** wrapped behind the same API family as the object-model UI

## Where to start

If you are new to the repository, this is the most useful reading order:

1. [Core API](Core-API)
2. [Managed UI Elements](Managed-UI-Elements)
3. [Demo Workbook](Demo-Workbook)
4. [Regression Tests](Regression-Tests)
5. [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)

## Important behavior reminders

- `UI_ShowExcelUI` means **show all managed UI**
- it does **not** mean restore a previously captured custom state
- explicit restore belongs to:
  - `UI_CaptureExcelUIState`
  - `UI_ResetExcelUIToSnapshot`

## Framework context

This repository is also part of the broader **Excel VBA Runtime Framework**:

`https://github.com/danielep71/excel-vba-runtime-framework`
