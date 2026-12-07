# ❓ FAQ

[![Version](https://img.shields.io/badge/wiki_tracks-v1.1.2-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

---

## What is this, in one sentence?

A VBA component that centralizes control of the Excel shell so a workbook can behave like a guided application rather than a spreadsheet.

## What problem does it solve?

Without a central layer, `Application.Display…`, `Window.Display…` and WinAPI calls get scattered across many procedures with no single owner, no consistent failure behaviour, and no reliable way back to the original interface. This gives you one documented, fail-soft API instead.

## Which elements can it control?

Ribbon, Status Bar, Scroll Bars, Formula Bar, Headings, Workbook Tabs, Gridlines and Title Bar. See [Managed UI Elements](Managed-UI-Elements).

## What does "tri-state" mean?

Each element accepts `UI_Show`, `UI_Hide` or `UI_LeaveUnchanged`, so you change only what you care about. The neutral value is `-1` rather than `0` precisely so an omitted optional argument — which would default to `False` — can never accidentally mean "hide".

## Is `UI_ShowExcelUI` the same as restore?

**No.** It means *show all managed elements*. It does not restore a previously captured baseline. Those are deliberately separate operations. Use `UI_ResetExcelUIToSnapshot` for the baseline.

## How many modules do I need?

**Four**, all from `src/`. Importing only `M_EXCEL_UI.bas` will not compile. See [Installation](Installation).

## Do I need to change my v1.0.1 code?

No. Every public procedure, enum member, parameter order and default is preserved, so existing calls compile unchanged. `TargetScope` was added as an optional trailing parameter specifically so positional callers stay valid. Some behaviour is newly observable, though — for example a `TitleBar` failure where an earlier build wrote to the wrong window — so re-validate after upgrading. See [Installation](Installation).

## What is new in v1.1.2?

A correctness release with **no public API change**. Frame state the component claims is no longer reused on a window handle alone, since Windows reissues handles once a window closes — although a reissued handle whose window carries the same owned bits still passes the check ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)); a failed release certification now reaches its caller instead of returning silently; cleanup is judged against the state the run started from; a runtime-error diagnostic no longer loses the error it was describing; the house-style formatter no longer rewrites text inside string literals; and two title-bar cases that had never run under the release gate now do. See the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).

One behaviour is newly observable: while the component holds a frame hidden, a change made by Excel or another add-in discards the stored baseline, so a later show adopts the live frame rather than restoring the captured one.

## What was new in v1.1.1?

A corrective release with **no public API change**. Title-bar snapshot restoration is now identity-safe across workbook windows, frame state is per window, a failed frame repaint is retried instead of reported as a false no-op, failure accumulation can no longer raise, there is a single release-certification runner with machine-readable evidence, Ribbon behaviour has been measured rather than assumed, and the repository has its first CI check. See the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).

## What was new in v1.1.0?

Window targeting (`UIWindowTargetScope`), structured snapshot results, identity-safe window restoration, owned-bit title-bar control, and the four-module architecture.

## Does targeting affect the Ribbon?

No — but not because the Ribbon is application-wide. Targeting applies only to Headings, Workbook Tabs and Gridlines. Status Bar, Scroll Bars and Formula Bar are genuinely application-level. The **Ribbon and the title bar are per workbook window**, but neither API accepts a window argument, so both act on whichever window is active. See [Target Scopes](Target-Scopes).

## Is everything restored to the window it came from?

Almost. Window-level elements and the title bar are identity-safe: the snapshot records which window each value came from and restores it there, reporting a failure if that window has closed.

The **Ribbon is the exception**. Nothing Excel exposes for it accepts a window, so a restore applies the captured value to whichever window is active. Capture and restore with the same window active, or set the Ribbon explicitly per window. See [RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md).

## How do I certify a build?

```vb
Test_EXCEL_UI_RunReleaseCertification
```

One runner, one verdict, plus a JSON document and text report written to `%TEMP%`. All four counters matter — `failed=0` alone is not a pass. See [Regression Tests](Regression-Tests).

## Do snapshots survive closing Excel?

No. Storage is in memory only and is lost on a VBA project reset or Excel restart. Persist your own state if a workflow must survive a restart.

## Do I need to clear a snapshot?

Yes, when it is no longer needed. A snapshot retains a live `Window` reference per captured window, and restoring does not release them — only `UI_ClearExcelUIStateSnapshot`, a replacing capture, or a project reset does. `Workbook_BeforeClose` is the natural place. See [Snapshots](Snapshots).

## What happens if a window is closed between capture and restore?

It is reported and skipped. Its captured state is never applied to a replacement window occupying the same collection index. Matching is by retained object identity.

## Is title-bar control reliable?

Best effort. It works through WinAPI on `Application.Hwnd` and is more environment-sensitive than the object-model surfaces. See [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes).

## Why does my failure list say `Stage | Detail`?

That is the diagnostic contract. `Stage` names the element or phase (`Ribbon`, `TitleBar`, `Headings [Book1 :: Book1]`, `TargetScope`, `Unexpected`); `Detail` carries the host error text or an explicit validation reason. Entries are in insertion order.

## Does the demo represent production code?

No. It is for interactive showcase and validation. Production orchestration should call the core API directly.

## Where is the demo workbook?

Published as a **GitHub Release asset**, not version-controlled. The demo *source modules* are in `demo/`. See [Demo Workbook](Demo-Workbook).

## Which modules do I need for the tests?

All four `src/` modules plus `test/M_EXCEL_UI_REGRESSION_TESTS.bas`. The harness calls the public API, the internal test seams listed on [Regression Tests](Regression-Tests#-test-seams) and a few project-internal helpers.

## Does it work on Mac?

No. Windows only — title-bar control is WinAPI-based. Excel for the web and non-Excel VBA hosts are also unsupported.

## Are there external dependencies?

None. No installer, COM add-in, third-party DLL, package manager or non-standard VBA reference.

## Is hidden UI a security boundary?

**No.** Hiding Excel UI does not prevent a knowledgeable user or other code from changing workbook or application state. Use workbook protection and Excel security features for that.
