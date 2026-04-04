# Demo Workbook

This page explains the worksheet-based demo provided by `M_EXCEL_UI_DEMO.bas`.

## Overview

The demo module turns the core API into a clickable workbook showcase.

It provides:

- a builder that creates or rebuilds the demo sheet
- check-box-driven selective show / hide control
- sync-from-current-state support
- selection helpers
- preset selection profiles
- worksheet notes explaining scope and restore semantics

## Main public procedures

- `Demo_ShowSelectedExcelUI`
- `Demo_HideSelectedExcelUI`
- `Demo_SyncCheckBoxesToCurrentUI`
- `Demo_SelectAllUI`
- `Demo_ClearAllUI`
- `Demo_PresetKiosk`
- `Demo_PresetAnalyst`
- `Demo_PresetMinimal`
- `Demo_CreateExcelUISheet`

## Quick start

Import:

- `M_EXCEL_UI.bas`
- `M_EXCEL_UI_DEMO.bas`

Then run:

```vb
Demo_CreateExcelUISheet
```

This creates or rebuilds a worksheet named:

```text
Demo
```

## What the builder creates

The builder creates:

- title / subtitle area
- application-level section
- window-level section
- Forms check boxes
- action buttons
- preset buttons
- explanatory note blocks

## Check-box semantics

The demo sheet uses the following meaning:

- **checked** = selected for the next SHOW or HIDE action
- **unchecked** = leave unchanged

This is important.

The check boxes do **not** mean “currently hidden” or “currently shown” in the abstract.  
They represent the **selection set** for the next action.

## Demo controls

### Main action buttons

#### `SHOW SELECTED UI`
Applies `K_UI_Show` to the checked items only.

Unchecked items are left unchanged.

#### `HIDE SELECTED UI`
Applies `K_UI_Hide` to the checked items only.

Unchecked items are left unchanged.

### State / selection helpers

#### `SYNC CHECKBOXES`
Reads current UI state and marks currently visible elements as checked.

Behavior by scope:

- application-level: read directly from Excel
- window-level: read from `ActiveWindow`
- title bar: read from WinAPI on `Application.Hwnd`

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
- `chkTitleBar`

## Notes rendered on the sheet

The builder writes two explanatory note areas.

### Scope / semantics note
Explains:

- checked means selected for the next action
- application-level vs window-level scope
- title-bar WinAPI scope
- preset buttons set selections only

### Restore note
Explains that:

- `K_ShowExcelUI` shows all managed UI
- it does **not** restore a previously captured user-specific UI state

## Rebuilding behavior

`Demo_CreateExcelUISheet` performs a destructive rebuild of the `Demo` sheet.

That means it clears:

- cell contents
- formatting
- shapes
- OLEObjects

Do not store unrelated information on the `Demo` sheet.

## Forms vs ActiveX controls

The builder creates **Forms** check boxes.

The demo read/write helpers can also work with **ActiveX** check boxes when present, but the builder itself creates Forms controls.

## Best use cases

The demo workbook is useful for:

- showcasing the repository visually
- validating UI behavior interactively
- explaining tri-state semantics to non-technical users
- demonstrating scope differences between application-level and window-level elements

## Related wiki pages

- `Home`
- `Core API`
- `Managed UI Elements`
- `Regression Tests`
- `Examples`
