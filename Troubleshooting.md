# Troubleshooting

This page covers common issues when using `EXCEL_UI`, the demo workbook, or the regression tests.

## Ribbon does not react

### Symptoms
- `Ribbon:=UI_Hide` appears to do nothing
- demo button changes other elements but not Ribbon
- regression tests fail on Ribbon assertions

### Likely causes
- host-specific Ribbon behavior
- Excel4 macro restrictions or environment differences
- transient UI lag after the call

### What to check
- confirm that the call reaches the Ribbon branch
- verify that other application-level elements respond
- allow a short `DoEvents` or settle period before judging the visible result
- run the core regression pack and check Immediate Window output

## Title bar does not disappear perfectly

### Symptoms
- a thin strip remains at the top
- the title bar seems mostly hidden but not fully clean
- hide and show round-trip looks slightly inconsistent

### Likely causes
- title-bar control is WinAPI-based and best effort
- residual non-client frame rendering
- Excel version, window state, or desktop composition differences

### What to check
- test in restored and maximized states
- run `Test_EXCEL_UI_RunTitleBarOnly`
- review the Immediate Window for WinAPI-related diagnostics

### Important note
This is the most environment-sensitive part of the toolkit. Some imperfection can still be expected even when the helper is working correctly.

## Demo check boxes do nothing

### Symptoms
- clicking the demo buttons has no visible effect
- some elements never respond
- expected selections are ignored

### Likely causes
- missing or misnamed controls
- the demo sheet was not built from the current module version
- the wrong workbook or worksheet is active

### What to check
- rebuild the sheet with:

```vb
Demo_CreateDemoSheet
```

- confirm the worksheet is named `DEMO_UI`
- confirm the expected check-box names exist
- check the Immediate Window for control-resolution failures

## Sync Checkboxes gives unexpected results

### Symptoms
- check boxes do not reflect what you expected
- window-level items look wrong

### Why this happens
The demo sync logic is intentionally simplified:

- application-level items are read directly from Excel
- window-level items are read from `ActiveWindow`
- title-bar state is read from the Excel window represented by `Application.Hwnd`

So sync is a useful convenience, but not a full multi-window state matrix.

## Demo builder removed my content

### Symptoms
- cells, shapes, or controls on the `DEMO_UI` sheet disappeared

### Cause
`Demo_CreateDemoSheet` performs a destructive rebuild of the `DEMO_UI` sheet.

### Recommendation
Do not store unrelated information on the `DEMO_UI` sheet.

## Regression tests fail after partial UI changes

### Symptoms
- a test fails and the shell state looks different afterward
- some but not all elements appear restored

### Cause
The harness attempts best-effort restoration, but restoration is not a hard guarantee in every environment.

### What to do
- run:

```vb
UI_ShowExcelUI
```

to restore a visible baseline for all managed elements
- if you rely on a custom prior shell state, re-apply it manually

## A window-level setting looks inconsistent across windows

### Symptoms
- one workbook window looks different from another
- demo sync does not match all windows

### Cause
Window-level properties are applied across `Application.Windows`, while demo sync reads only `ActiveWindow`.

### Recommendation
Keep that distinction in mind when demonstrating or testing the toolkit.

## Immediate Window has failure logs

### Meaning
The toolkit is designed to be fail-soft.

That means:

- it logs failures
- it attempts later requested elements where possible
- it does not always hard-stop on the first issue

### Recommendation
Use the log lines as diagnostic hints rather than assuming total failure.

## `UI_SetExcelUI_WithResult` reports failures

### Symptoms
- the Boolean result is `False`
- `FailureCount` is greater than `0`
- `FailureList(1)` contains an element-level diagnostic entry

### Meaning
The structured-result path mirrors the same best-effort behavior as `UI_SetExcelUI`, but returns diagnostics as data rather than relying only on Immediate Window logging.

A `False` result does **not** automatically mean that every requested UI change failed.

It means that one or more requested elements recorded a failure.

### What to check
- inspect `FailureCount`
- inspect each `FailureList(i)` entry
- verify which requested UI elements actually changed successfully
- compare the structured-result output with any Immediate Window diagnostics

## Explicit reset does not restore everything perfectly

### Symptoms
- reset restores most UI state, but not every window exactly
- one window differs after reset
- reset looks correct in one window but not another

### Likely cause
The explicit snapshot and reset path is best effort for per-window restore. It captures and restores window-level state by index across `Application.Windows`.

If the open-window set or order changed between capture and reset, restore can only be approximate.

### What to check
- whether workbook windows were opened or closed after capture
- whether window ordering changed between capture and reset
- whether the title-bar state itself restored correctly

## Reset says no snapshot is available

### Symptoms
- reset does nothing
- the demo Reset State button warns that no snapshot exists

### Likely cause
No explicit snapshot has been captured yet, or it has already been cleared.

### What to do
Use:

```vb
UI_CaptureExcelUIState
```

or the demo's **CAPTURE STATE** button first.

## Flicker still occurs

### Symptoms
- the screen redraw still flickers slightly
- title bar or Ribbon still visibly refreshes

### Meaning
The module now suppresses `ScreenUpdating` where possible and skips many no-op writes, but:

- Ribbon refresh is not purely worksheet redraw
- WinAPI non-client frame refresh is not controlled solely by `ScreenUpdating`

So reduced redraw helps, but it does not fully eliminate all visible UI churn.

## Related wiki pages

- `Core API`
- `Demo Workbook`
- `Regression Tests`
- `Title Bar / WinAPI Notes`
