# Troubleshooting

This page covers common issues when using `VBA-EXCEL_UI`, the demo workbook, or the regression tests.

## Ribbon does not react

### Symptoms

- `Ribbon:=UI_Hide` appears to do nothing
- the demo changes other elements but not Ribbon
- Ribbon assertions fail in the regression harness

### Likely causes

- host-specific Ribbon behavior
- Excel4 macro restrictions or environment differences
- transient UI lag after the call

### What to check

- verify that other application-level elements respond
- allow a short settle period after the call
- run `Test_EXCEL_UI_RunCore` and review Immediate Window output
- compare behavior in the demo by using **SYNC CHECKBOXES**

## Title Bar does not disappear perfectly

### Symptoms

- a thin strip remains at the top
- the title bar looks mostly hidden but not perfectly clean
- hide/show round-trip appears slightly inconsistent

### Likely causes

- Title Bar control is WinAPI-based and best effort
- residual non-client frame rendering
- Excel version, window state, or desktop composition differences

### What to check

- test in restored and maximized states
- run `Test_EXCEL_UI_RunTitleBarOnly`
- review Immediate Window diagnostics
- read [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)

## Check boxes do not sync

### What to verify

- the sheet name is `DEMO_UI`
- the expected check box names were created correctly
- you are using the current demo public routine names:
  - `Demo_CreateDemoSheet`
  - `Demo_SyncCheckBoxesToUI`

## Demo builder seems to overwrite my content

This is expected.

`Demo_CreateDemoSheet` performs a destructive rebuild of the demo sheet.

Do not store unrelated content on `DEMO_UI`.

## Snapshot reset does not restore everything exactly

This can happen when:

- the set of open windows changed
- the window order changed
- Title Bar behavior differs by environment
- Ribbon or Title Bar state could not be read during capture

Snapshot/reset is documented as best effort, especially for per-window restore.

## Tests fail after I already captured a snapshot manually

The regression harness intentionally avoids overwriting a pre-existing explicit snapshot lifecycle.

Some snapshot-related cases are skipped when an explicit `EXCEL_UI` snapshot already existed before the run.

## Immediate Window shows logged failures but execution continued

That is normal for many repository paths.

The project is intentionally fail-soft in many public-facing flows.
