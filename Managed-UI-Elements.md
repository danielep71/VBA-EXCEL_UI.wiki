# Managed UI Elements

This page explains the UI surfaces managed by `EXCEL_UI` and how each one behaves.

## Overview

The toolkit manages three categories of UI surface:

- **application-level**
- **window-level**
- **window-frame**

This distinction matters because not all Excel UI elements behave at the same scope.

The same managed surfaces are used by:

- the core API in `M_EXCEL_UI.bas`
- the worksheet-based demo in `M_EXCEL_UI_DEMO.bas`
- the regression harness in `M_EXCEL_UI_REGRESSION_TESTS.bas`

## Application-level elements

These are controlled at the Excel application level.

Managed elements:

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar

### Typical characteristics

- they affect the current Excel application instance
- they are not tied to just one workbook
- they are generally simpler and more stable to control than title-bar behavior

### Ribbon

Controlled through:

- `Application.ExecuteExcel4Macro("Show.TOOLBAR(...)")`

Notes:

- Ribbon control is not exposed through a simple dedicated Boolean property
- behavior may vary somewhat depending on host configuration
- the module uses best-effort readers and writers for Ribbon state
- reduced redraw cannot fully suppress Ribbon refresh effects

### Status Bar

Controlled through:

- `Application.DisplayStatusBar`

### Scroll Bars

Controlled through:

- `Application.DisplayScrollBars`

### Formula Bar

Controlled through:

- `Application.DisplayFormulaBar`

## Window-level elements

These are applied across the open Excel windows in the current instance.

Managed elements:

- Headings
- Workbook Tabs
- Gridlines

### Typical characteristics

- these are `Window` properties rather than `Application` properties
- the core module applies them to each open Excel window in `Application.Windows`
- the demo module's sync behavior reads window-level state from `ActiveWindow`

That last point is important: **apply** and **sync** are not the same operation.

### Headings

Controlled through:

- `Window.DisplayHeadings`

This affects row and column headings.

### Workbook Tabs

Controlled through:

- `Window.DisplayWorkbookTabs`

This affects the sheet-tab strip.

### Gridlines

Controlled through:

- `Window.DisplayGridlines`

This affects worksheet gridline visibility.

## Window-frame element

This category contains one element:

- Title Bar

### Why it is different

Excel does not expose direct title-bar visibility control through the object model.

So the toolkit uses WinAPI to update the style of the Excel window represented by:

- `Application.Hwnd`

### Implications

Title-bar control is therefore:

- Windows only
- more environment-sensitive than the object-model elements
- best effort rather than perfectly uniform across all Excel and Windows combinations

## Scope summary

### Application-level
- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar

### Window-level
- Headings
- Workbook Tabs
- Gridlines

### Window-frame
- Title Bar

## Why scope matters in practice

### Selective control

If you call:

```vb
UI_SetExcelUI Gridlines:=UI_Hide
```

the module applies that request to each open Excel window.

If you call:

```vb
UI_SetExcelUI StatusBar:=UI_Hide
```

the request applies at the application level.

The same scope rules also apply when using:

```vb
UI_SetExcelUI_WithResult
```

The structured-result variant changes how diagnostics are returned, but it does not change the scope of the managed UI elements.

### Explicit snapshot / reset

The explicit snapshot / reset path stores:

- application-level state
- per-window state by index
- title-bar state best effort

That means restore is best effort when the open-window set or order changes between capture and reset.

### Demo synchronization

The demo sheet's **Sync Checkboxes** feature uses:

- direct application reads for application-level elements
- `ActiveWindow` for window-level elements
- WinAPI state read for Title Bar

So the sync button is a useful convenience, but it is not a full per-window matrix of state.

### Regression testing

The regression harness validates these surfaces according to their scope:

- application-level assertions read from Excel application state
- window-level assertions iterate `Application.Windows`
- title-bar assertions use WinAPI against `Application.Hwnd`

## Recommended mental model

Use this model when reasoning about the toolkit:

- **Application-level** = the Excel instance
- **Window-level** = each open Excel window
- **Title Bar** = the WinAPI frame on the Excel window represented by `Application.Hwnd`

## Practical notes by surface

### Most stable surfaces for everyday use

In typical workbook-driven solutions, the most straightforward surfaces are:

- Status Bar
- Scroll Bars
- Formula Bar
- Headings
- Workbook Tabs
- Gridlines

These are all controlled through the Excel object model.

### Most environment-sensitive surface

The most environment-sensitive surface is:

- Title Bar

This is because it is controlled through WinAPI rather than through Excel's object model.

### Ribbon as a hybrid case

Ribbon control sits between the two extremes:

- it is not WinAPI-based
- but it also is not exposed through a simple dedicated Boolean property
- the toolkit therefore uses Excel4 macro calls and best-effort read and write helpers

## Related wiki pages

- `Core API`
- `Demo Workbook`
- `Title Bar / WinAPI Notes`
- `Troubleshooting`
