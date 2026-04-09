# Regression Tests

This page explains the regression-test harness provided by `M_EXCEL_UI_REGRESSION_TESTS.bas`.

## Overview

The regression test module validates the public behavior of the core UI toolkit.

It provides three public runners:

- `Test_EXCEL_UI_RunAll`
- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`

The harness is intended for:

- post-refactor validation
- release confidence
- verifying tri-state behavior
- validating convenience wrappers
- validating the structured-result path
- testing title-bar round-trips independently

## Quick start

Import:

- `M_EXCEL_UI.bas`
- `C_UIResult.cls`
- `M_EXCEL_UI_REGRESSION_TESTS.bas`

Then run:

```vb
Test_EXCEL_UI_RunCore
```

After that, if desired:

```vb
Test_EXCEL_UI_RunTitleBarOnly
Test_EXCEL_UI_RunAll
```

## Recommended execution order

Suggested manual order:

1. `Test_EXCEL_UI_RunCore`
2. `Test_EXCEL_UI_RunTitleBarOnly`
3. `Test_EXCEL_UI_RunAll`

This order is practical because title-bar behavior is the most environment-sensitive part of the toolkit.

## Public runners

### `Test_EXCEL_UI_RunCore`
Runs the core regression pack, excluding the dedicated title-bar round-trip case.

Use this when you want faster, less intrusive validation of:

- show-all baseline
- selective hide
- selective show
- no-op / leave-unchanged
- convenience wrappers
- structured-result clean success path
- structured-result no-op / leave-unchanged success path

### `Test_EXCEL_UI_RunTitleBarOnly`
Runs only the dedicated title-bar round-trip case.

Use this when you are specifically working on WinAPI title-bar behavior.

### `Test_EXCEL_UI_RunAll`
Runs the full regression pack, including the dedicated title-bar round-trip case.

## What the harness validates

### Show-all baseline
Checks that the requested elements can be driven to visible state.

### Selective hide
Checks that hiding selected elements does not unintentionally affect unrelated ones.

### Selective show
Checks that showing selected elements does not unintentionally affect unrelated ones.

### No-op / leave-unchanged
Checks that omitted arguments do not accidentally mutate UI state.

### Convenience wrappers
Checks:

- `K_HideExcelUI`
- `K_ShowExcelUI`

### Structured-result clean success path
Checks that `K_SetExcelUI_WithResult`:

- returns a result object
- reports success when no failures occur
- records zero failures in a clean success path

### Structured-result no-op / leave-unchanged path
Checks that `K_SetExcelUI_WithResult`:

- respects omitted-argument semantics
- leaves managed UI unchanged when called with no arguments
- reports a clean success result for that no-op path

### Title-bar round-trip
Checks that title bar can be hidden and then shown again through the public API.

## State management

Before running tests, the harness attempts to snapshot current UI state:

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar
- per-window:
  - Headings
  - Workbook Tabs
  - Gridlines
- Title Bar

After execution, it attempts to restore the original state, even if a test failed.

This is best effort rather than a hard guarantee.

## Assertion style

The harness raises explicit assertion failures when expected and actual state differ.

It also writes readable log lines to the Immediate Window to show:

- pack start
- case start
- pass status
- failure details

For the structured-result path, the harness also asserts:

- object exists
- `Succeeded`
- `FailureCount`

## Environment sensitivity

The most stable areas are usually:

- Status Bar
- Scroll Bars
- Formula Bar
- Headings
- Workbook Tabs
- Gridlines

The least stable areas are usually:

- Ribbon visibility
- Title-bar behavior

That is why the harness includes dedicated helper readers and writers for those surfaces.

## Important limitations

- Windows only for title-bar validation
- title-bar behavior remains best effort
- Ribbon state reading is best effort
- window-level state depends on the currently open Excel windows
- restoration is best effort

## When to run the harness

Good times to run it:

- after changing `K_SetExcelUI`
- after changing `K_SetExcelUI_WithResult`
- after changing any WinAPI title-bar helper
- after changing demo sync logic that depends on current state reads
- before publishing or tagging a repository update

## Related wiki pages

- `Core API`
- `Title Bar / WinAPI Notes`
- `Troubleshooting`
- `Examples`
