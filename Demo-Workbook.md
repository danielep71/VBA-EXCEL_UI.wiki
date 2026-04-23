# Demo Workbook

This page explains the worksheet-based demo provided by `M_EXCEL_UI_DEMO.bas`.

## Overview

The demo module turns the core API into a clickable workbook showcase.

It provides:

- a builder that creates or rebuilds the demo sheet
- check-box-driven selective show and hide control
- sync-from-current-state support
- selection helpers
- preset selection profiles
- explicit snapshot workflow buttons
- worksheet notes explaining scope and restore semantics

The generated worksheet name is:

- `DEMO_UI`

## Main public procedures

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

## Expected check box names

Application-level:

- `chkRibbon`
- `chkStatusBar`
- `chkScrollBars`
- `chkFormulaBar`

Window-level:

- `chkHeadings`
- `chkWorkbookTabs`
- `chkGridlines`
- `chkTitleBar`

## Quick start

Import:

- `M_EXCEL_UI.bas`
- `M_EXCEL_UI_DEMO.bas`
- `M_DEMO_BUILDER.bas`

Then run:

```vb
Demo_CreateDemoSheet
```

After the builder runs, use the generated sheet to:

- select target UI elements with check boxes
- apply **SHOW SELECTED UI**
- apply **HIDE SELECTED UI**
- synchronize the check boxes from the current UI state
- apply preset selections
- capture the current managed UI state
- reset the UI back to the captured state

## Demo semantics

Check box meaning:

- checked = selected for the next **SHOW** or **HIDE**
- unchecked = leave unchanged

That means the check boxes do **not** mean “currently hidden” or “currently shown” by default.

The sync action is the feature that reads the current UI state and pushes it back into the check boxes.

## Internal builder dependencies

The demo builder depends heavily on helper routines in `M_DEMO_BUILDER.bas`.

The current demo module uses helper families such as:

- `DEMO_FastMode_Begin`
- `DEMO_FastMode_End`
- `DEMO_Sheet_BuildTemplate`
- `DEMO_Prepare_LabeledInputSection`
- `DEMO_Write_NamedInputRow`
- `DEMO_Write_BandHeader`
- `DEMO_Btn_AddGrid`
- `DEMO_Btn_Add`
- `DEMO_CB_AddForms`

## Important behavior reminders

- the builder performs a destructive rebuild of the `DEMO_UI` sheet
- window-level sync reads from `ActiveWindow`
- the demo is for interactive validation and presentation, not for production orchestration logic
