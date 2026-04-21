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

The demo is intended for interactive validation and visual demonstration of the toolkit rather than for production UI orchestration.

<img width="1472" height="1300" alt="demo sheet" src="https://github.com/user-attachments/assets/4449a75c-42c3-4d70-b01f-81a8a382d420" />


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

## Quick start

Import:

- `M_EXCEL_UI.bas`
- `M_EXCEL_UI_DEMO.bas`

Then run:

```vb
Demo_CreateDemoSheet
```

This creates or rebuilds a worksheet named:

```text
DEMO_UI
```

Repository note:

- the repository also includes a sample workbook asset: `EXCEL_UI_DEMO.xlsm`

## What the builder creates

The builder creates:

- title and subtitle area
- application-level section
- window-level section
- Forms check boxes
- action buttons
- preset buttons
- state buttons
- explanatory note blocks

## Check-box semantics

The demo sheet uses the following meaning:

- **checked** = selected for the next SHOW or HIDE action
- **unchecked** = leave unchanged

This is important.

The check boxes do **not** mean currently hidden or currently shown in the abstract. They represent the **selection set** for the next action.

This mirrors the tri-state contract of the core API:

- selected + SHOW action => apply `UI_Show`
- selected + HIDE action => apply `UI_Hide`
- not selected => effectively leave unchanged

## Demo controls

### Main action buttons

#### `SHOW SELECTED UI`
Applies `UI_Show` to the checked items only.

Unchecked items are left unchanged.

#### `HIDE SELECTED UI`
Applies `UI_Hide` to the checked items only.

Unchecked items are left unchanged.

### State and selection helpers

#### `SYNC CHECKBOXES`
Reads current UI state and marks currently visible elements as checked.

Behavior by scope:

- application-level: read directly from Excel
- window-level: read from `ActiveWindow`
- title bar: read from WinAPI on `Application.Hwnd`

This is a convenience synchronization feature for the demo surface. It is not a persistent user-state restore mechanism.

#### `SELECT ALL`
Checks all check boxes.

#### `CLEAR ALL`
Clears all check boxes.

### Presets

#### `KIOSK`
Broad selection profile covering all managed UI elements.

#### `ANALYST`
Selection profile oriented toward worksheet navigation and analysis aids.

#### `MINIMAL`
Selection profile oriented toward major application chrome rather than worksheet aids.

Important:

- the preset buttons only change selections
- they do **not** apply SHOW or HIDE by themselves

### Explicit state buttons

#### `CAPTURE STATE`
Delegates to `UI_CaptureExcelUIState` and stores the current managed UI baseline explicitly.

#### `RESET STATE`
Delegates to `UI_ResetExcelUIToSnapshot` and then resynchronizes the check boxes to the current visible state.

Important:

- `RESET STATE` only makes sense after a successful explicit capture
- it is separate from `UI_ShowExcelUI`

## Expected check-box names

Application-level:

- `chkRibbon`
- `chkStatusBar`
- `chkScrollBars`
- `chkFormulaBar`

Window-level:

- `chkHeadings`
- `chkWorkbookTabs`
- `chkGridlines`

Window-frame:

- `chkTitleBar`

## Notes rendered on the sheet

The builder writes explanatory note areas directly on the sheet.

### Scope / semantics note
Explains:

- checked means selected for the next action
- application-level vs window-level scope
- title-bar WinAPI scope
- preset buttons set selections only

### Restore note
Explains that:

- `UI_ShowExcelUI` shows all managed UI
- it does **not** restore a previously captured user-specific UI state
- `CAPTURE STATE` and `RESET STATE` exist for explicit snapshot and restore

## Rebuilding behavior

`Demo_CreateDemoSheet` performs a destructive rebuild of the `DEMO_UI` sheet.

That means it clears or recreates demo-related content such as:

- cell contents
- formatting
- shapes
- Forms controls
- OLEObjects, when present

Do not store unrelated information on the `DEMO_UI` sheet.

## Forms vs ActiveX controls

The builder creates **Forms** check boxes.

The demo read and write helpers can also work with **ActiveX** check boxes when present, but the builder itself creates Forms controls.

## Scope notes

The demo intentionally spans multiple UI scopes.

### Application-level scope
These affect the current Excel application instance:

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar

### Window-level scope
These are applied across the open Excel windows in the current instance by the core API, while demo synchronization reads from `ActiveWindow`:

- Headings
- Workbook Tabs
- Gridlines

### Title-bar scope
Title-bar control is WinAPI-based and targets the Excel window represented by `Application.Hwnd`.

This is narrower and more implementation-specific than the object-model surfaces.

## Dependencies

The demo module depends on:

- `M_EXCEL_UI.bas`
- selected helpers from the demo-builder layer used by the broader framework

## Best use cases

The demo workbook is useful for:

- showcasing the repository visually
- validating UI behavior interactively
- explaining tri-state semantics to non-technical users
- demonstrating scope differences between application-level and window-level elements
- checking practical title-bar behavior in a real Excel session
- capturing a baseline before experimenting with shell changes
- supporting release validation before publishing repository changes

## Limitations relevant to the demo

- Windows only
- window-level synchronization reads from `ActiveWindow`
- title-bar synchronization is WinAPI-based
- the demo-sheet builder performs a destructive rebuild of the `DEMO_UI` sheet
- the demo is intended for interactive validation, not for preserving user-specific shell preferences automatically

## Related wiki pages

- `Home`
- `Core API`
- `Managed UI Elements`
- `Regression Tests`
- `Examples`
