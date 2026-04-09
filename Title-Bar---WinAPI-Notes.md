# Title Bar / WinAPI Notes

This page explains the WinAPI-specific aspects of title-bar control in `EXCEL_UI`.

## Why title-bar control is special

Most of the toolkit uses the Excel object model:

- `Application.DisplayStatusBar`
- `Application.DisplayScrollBars`
- `Application.DisplayFormulaBar`
- `Window.DisplayHeadings`
- `Window.DisplayWorkbookTabs`
- `Window.DisplayGridlines`

Title-bar visibility is different because Excel does not expose a direct object-model switch for it.

So the module uses WinAPI to update the style of the Excel window represented by:

- `Application.Hwnd`

## What the module does

At a high level, the title-bar helper:

1. reads the current window style
2. snapshots the original style when needed
3. changes specific frame-related style bits
4. writes the updated style back
5. asks Windows to recalculate / repaint the non-client frame

Typical style bits involved include:

- `WS_CAPTION`
- `WS_SYSMENU`
- `WS_MAXIMIZEBOX`
- `WS_MINIMIZEBOX`
- `WS_THICKFRAME`

The current implementation removes the sizing frame as part of the hide path and restores the original captured style on the show path.

## What “represented by `Application.Hwnd`” means

This phrase matters.

The title-bar logic does **not** operate through workbook windows in the same way that `DisplayHeadings` or `DisplayGridlines` do.

Instead, it targets the specific Excel window handle returned by:

```vb
Application.Hwnd
```

That is why title-bar behavior is narrower, more OS-sensitive, and less purely object-model-driven than the rest of the toolkit.

## Original-style snapshot and restore

The title-bar helper captures the original main-window style once, on first use.

That matters because the show path is designed to restore the original captured style exactly rather than just reconstructing a generic “visible frame” combination each time.

Practical implications:

- the hide path removes the relevant frame-related style bits
- the show path prefers exact restoration of the original style
- this reduces the risk of drifting away from the Excel window’s prior style composition across repeated hide / show cycles

## Why results can be imperfect

Title-bar hiding is best effort.

Even when the API calls succeed, the visible result can still vary depending on:

- Excel version
- restored vs maximized window state
- Windows theme / desktop composition
- DWM-managed non-client rendering behavior

Possible outcomes include:

- nearly perfect title-bar suppression
- a thin residual frame strip
- slightly different appearance when restored again

This is a limitation of the environment, not just of the VBA wrapper.

## Why the module uses `SetWindowPos`

Updating frame-related style bits alone is not always enough to make the change visible immediately.

That is why the helper uses the canonical refresh pattern:

- no move
- no size
- no z-order change
- frame changed

This tells Windows to recalculate and repaint the non-client frame.

## Reading title-bar state

The demo module and regression harness use WinAPI style reads to infer title-bar visibility from the relevant style bits.

That is a practical solution, but it is still part of the same best-effort model.

The regression harness specifically checks the caption-style bit through WinAPI state reads against the window represented by `Application.Hwnd`.

## Practical guidance

### Treat title-bar behavior differently from other UI elements
The application-level and window-level elements are generally simpler and more stable.

The title bar is the most environment-sensitive managed surface.

### Test title-bar changes separately
Use:

```vb
Test_EXCEL_UI_RunTitleBarOnly
```

This is the best focused runner when iterating on title-bar / WinAPI behavior.

### Expect some environment sensitivity
A correct API sequence does not guarantee pixel-identical visual results across every Excel and Windows combination.

## What the title-bar helpers are responsible for

In the current implementation, the title-bar path is mainly supported by helpers such as:

- `K_TrySetTitleBarVisible`
- `K_TryGetWindowStyle`
- `K_TrySetWindowStyle`
- `K_TryRefreshWindowFrame`

These helpers are internal implementation details rather than part of the public API, but they explain the structure of the WinAPI path.

## Troubleshooting themes

When title-bar behavior looks imperfect, common causes include:

- residual non-client frame rendering
- window-state differences
- Excel-version differences
- environment-specific DWM behavior

See also:

- `Troubleshooting`

## Related wiki pages

- `Core API`
- `Managed UI Elements`
- `Regression Tests`
- `Troubleshooting`
