# ❓ FAQ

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

No. Every public procedure, enum member, parameter order and default is preserved. Existing calls compile and behave identically. `TargetScope` was added as an optional trailing parameter specifically so positional callers stay valid.

## What is new in v1.1.0?

Window targeting (`UIWindowTargetScope`), structured snapshot results, identity-safe window restoration, owned-bit title-bar control, and the four-module architecture. See the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).

## Does targeting affect the Ribbon?

No. Targeting applies only to Headings, Workbook Tabs and Gridlines. The Ribbon, Status Bar, Scroll Bars and Formula Bar are application-level; the Title Bar is main-window. See [Target Scopes](Target-Scopes).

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

All four `src/` modules plus `test/M_EXCEL_UI_REGRESSION_TESTS.bas`. The harness calls the public API and two internal test seams.

## Does it work on Mac?

No. Windows only — title-bar control is WinAPI-based. Excel for the web and non-Excel VBA hosts are also unsupported.

## Are there external dependencies?

None. No installer, COM add-in, third-party DLL, package manager or non-standard VBA reference.

## Is hidden UI a security boundary?

**No.** Hiding Excel UI does not prevent a knowledgeable user or other code from changing workbook or application state. Use workbook protection and Excel security features for that.
