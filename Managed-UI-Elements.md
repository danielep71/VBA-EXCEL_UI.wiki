# Managed UI Elements

This page explains the UI surfaces managed by `VBA-EXCEL_UI` and how each one behaves.

## Overview

The toolkit manages three categories of UI surface:

- application-level
- window-level
- window-frame

This distinction matters because not all Excel UI elements behave at the same scope.

## Application-level elements

These are controlled at the Excel application instance level.

Managed elements:

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar

Typical characteristics:

- they affect the current Excel instance
- they are not tied to just one workbook
- they are generally simpler to control than title-bar behavior

### Ribbon

Ribbon control is handled through best-effort helper logic rather than a plain Boolean property.

Internally, the project uses Excel4 macro calls for write operations and best-effort read logic for assertions and sync flows.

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

These are applied to each open Excel window.

Managed elements:

- Headings
- Workbook Tabs
- Gridlines

Typical characteristics:

- they are window-scoped, not workbook-scoped in the narrow sense
- the core apply path iterates `Application.Windows`
- restore behavior is best effort when the set or order of windows changes

### Headings

Controlled through:

- `Window.DisplayHeadings`

### Workbook Tabs

Controlled through:

- `Window.DisplayWorkbookTabs`

### Gridlines

Controlled through:

- `Window.DisplayGridlines`

## Window-frame element

### Title Bar

Title-bar control is different from the other managed surfaces.

Excel does not expose a direct object-model switch for title-bar visibility, so the project uses WinAPI against:

- `Application.Hwnd`

Behavior summary:

- reads current main-window style
- snapshots original style for the current handle
- removes relevant frame bits when hiding
- restores original captured style when showing
- refreshes the non-client frame after style change

This is the most environment-sensitive area of the repository.

See also:

- [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)

## Practical reminder

`UI_SetExcelUI` lets you mix these scopes in one call, but it still helps to think in scope categories when diagnosing behavior:

- application-level issues usually affect the whole Excel instance
- window-level issues usually involve `Application.Windows`
- title-bar issues usually involve WinAPI behavior and window state
