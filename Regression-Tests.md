# Regression Tests

This page explains the regression-test harness provided by `M_EXCEL_UI_REGRESSION_TESTS.bas`.

## Overview

The regression test module validates the public behavior of the UI toolkit and helps catch regressions after refactoring.

Public runners:

- `Test_EXCEL_UI_RunAll`
- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`

## Quick start

Import:

- `M_EXCEL_UI.bas`
- `M_EXCEL_UI_REGRESSION_TESTS.bas`

Then run one of:

```vb
Test_EXCEL_UI_RunCore
```

```vb
Test_EXCEL_UI_RunTitleBarOnly
```

```vb
Test_EXCEL_UI_RunAll
```

Suggested manual order:

1. `Test_EXCEL_UI_RunCore`
2. `Test_EXCEL_UI_RunTitleBarOnly`
3. `Test_EXCEL_UI_RunAll`

## What the harness validates

Core tests:

- show-all baseline
- selective hide
- selective show
- no-op / leave-unchanged

Wrapper tests:

- convenience wrappers
- executed only in the full pack because they also affect Title Bar

Structured-result tests:

- clean success path
- no-op success path
- success path without `FailureList` capture
- invalid `UIVisibility` structured failure path

Snapshot / restore tests:

- explicit snapshot lifecycle
- reset without snapshot is a no-op

Environment-preservation tests:

- `ScreenUpdating` restored to the caller-visible prior state

Title-bar tests:

- hide / show round-trip

## State management

The harness is careful about cleanup.

It:

- snapshots current UI state before mutating it
- attempts to restore that state at the end
- skips snapshot-destructive lifecycle cases if an explicit `EXCEL_UI` snapshot already existed before the run

That last point matters because the harness can restore visible UI state, but it cannot safely recreate an already-existing explicit snapshot object lifecycle that belonged to user code.

## Important notes

- the harness is Windows-oriented because Title Bar validation is WinAPI-based
- Ribbon visibility is still best effort
- window-level assertions use the current `Application.Windows` collection at runtime
- Title Bar remains the most environment-sensitive area

## Useful internal helpers

Even though the public entry points are only the three runners above, the module also includes dedicated helpers for:

- snapshot / restore
- assertions
- Ribbon / Title Bar state reads
- test logging
- timed UI settle waits

That structure is one reason the repository is easier to maintain and release with confidence.
