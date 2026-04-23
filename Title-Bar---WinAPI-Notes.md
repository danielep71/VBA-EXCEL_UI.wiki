# Title Bar / WinAPI Notes

This page explains the WinAPI-specific aspects of title-bar control in `VBA-EXCEL_UI`.

## Why title-bar control is special

Most of the toolkit uses the Excel object model:

- `Application.DisplayStatusBar`
- `Application.DisplayScrollBars`
- `Application.DisplayFormulaBar`
- `Window.DisplayHeadings`
- `Window.DisplayWorkbookTabs`
- `Window.DisplayGridlines`

Title-bar visibility is different because Excel does not expose a direct object-model switch for it.

So the module uses WinAPI against:

- `Application.Hwnd`

## What the module does

At a high level, the title-bar helper:

1. reads the current window style
2. snapshots the original style when needed
3. changes specific frame-related style bits
4. writes the updated style back
5. asks Windows to recalculate and repaint the non-client frame

Typical style bits involved include:

- `WS_CAPTION`
- `WS_SYSMENU`
- `WS_MAXIMIZEBOX`
- `WS_MINIMIZEBOX`
- `WS_THICKFRAME`

The current implementation removes the sizing frame as part of the hide path and restores the original captured style on the show path.

## Why best effort matters here

Title-bar behavior is more environment-sensitive than the object-model-based surfaces.

It can vary with:

- Excel version
- window state
- desktop composition behavior
- host rendering quirks
- timing of non-client repaint

That is why the repository consistently documents Title Bar control as **best effort**.

## Reading title-bar state

The project also includes best-effort WinAPI readers for title-bar visibility so that:

- the demo can synchronize check boxes
- the regression harness can assert current state
- snapshot / restore can capture and restore title-bar state when readable

## Practical guidance

When validating Title Bar behavior:

- test in restored and maximized states
- use the demo to observe visible behavior
- run `Test_EXCEL_UI_RunTitleBarOnly`
- treat tiny visual differences as environment-specific until proven otherwise

## What not to assume

Do not assume that Title Bar control behaves exactly like:

- Status Bar
- Scroll Bars
- Gridlines
- other pure object-model surfaces

It is the most OS-sensitive part of the repository.
