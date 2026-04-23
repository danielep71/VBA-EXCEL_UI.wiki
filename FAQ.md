# VBA-EXCEL_UI FAQ

## What is VBA-EXCEL_UI in one sentence

It is a VBA toolkit that centralizes control of the Excel UI shell so a workbook can behave more like a guided application.

## What problem does it solve

Without a central UI layer, VBA projects often scatter `Application.Display...`, `Window.Display...`, and WinAPI calls across many procedures.

`VBA-EXCEL_UI` gives you one consistent API for UI policy.

## Which UI elements can it control

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar
- Headings
- Workbook Tabs
- Gridlines
- Title Bar

## What does tri-state API mean

For each managed element you can choose:

- `UI_Show`
- `UI_Hide`
- `UI_LeaveUnchanged`

That lets you modify only what you care about without disturbing the rest.

## How do I avoid leaving Excel in a strange state

Use the explicit snapshot lifecycle:

- `UI_CaptureExcelUIState`
- `UI_ResetExcelUIToSnapshot`

## Is `UI_ShowExcelUI` the same as restore

No.

`UI_ShowExcelUI` means show all managed UI elements.

It does **not** mean restore a previously captured custom baseline.

## Is Title Bar control fully reliable

It is best effort.

It works through WinAPI and is more environment-sensitive than the object-model surfaces.

## Does the demo module represent production orchestration logic

No.

The demo is for interactive showcase and validation. Production orchestration should usually call the core API directly.

## Do I need the demo builder helper module

If you want the demo workbook builder, yes.

The demo module depends on `M_DEMO_BUILDER.bas`.

## Do I need any extra helper module for tests

No separate public test helper module is required in the current repository layout.

Import:

- `M_EXCEL_UI.bas`
- `M_EXCEL_UI_REGRESSION_TESTS.bas`

## Does the repository support Mac

No.

The project is Windows-oriented and Title Bar control is WinAPI-based.
