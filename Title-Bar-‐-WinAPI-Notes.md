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
2. changes specific frame-related style bits
3. writes the updated style back
4. asks Windows to recalculate / repaint the non-client frame

Typical style bits involved include:

- `WS_CAPTION`
- `WS_SYSMENU`
- `WS_MAXIMIZEBOX`
- `WS_MINIMIZEBOX`

Depending on implementation version, frame-related behavior may also involve additional style considerations.

## What “represented by `Application.Hwnd`” means

This phrase matters.

The title-bar logic does **not** operate through workbook windows in the same way that `DisplayHeadings` or `DisplayGridlines` do.

Instead, it targets the specific Excel window handle returned by:

```vb
Application.Hwnd
```

That is why title-bar behavior is narrower, more OS-sensitive, and less purely object-model-driven than the rest of the toolkit.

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

## Practical guidance

### Treat title-bar behavior differently from other UI elements
The application-level and window-level elements are generally simpler and more stable.

The title bar is the most environment-sensitive managed surface.

### Test title-bar changes separately
Use:

```vb
Test_EXCEL_UI_RunTitleBarOnly
```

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
