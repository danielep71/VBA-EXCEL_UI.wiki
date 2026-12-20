# 🏗️ Architecture

[![Modules](https://img.shields.io/badge/Production_Modules-4-c2185b?style=flat-square)](Installation)
[![Graph](https://img.shields.io/badge/dependency_graph-acyclic-2ea44f?style=flat-square)](#-dependency-graph)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

v1.1.0 decomposed the original single-module implementation into four cohesive modules, keeping `M_EXCEL_UI` as the public facade.

---

## 🧱 Module responsibilities

### `M_EXCEL_UI` — the facade

Owns the documented `UI_…` surface, the three public enums, visibility and scope validation, and apply orchestration. Delegates everything else.

Holds **no** mutable state.

### `M_EXCEL_UI_RUNTIME` — shared services

| Group | Members |
|---|---|
| Diagnostics | `UI_RuntimeHandleFailure`, `UI_RuntimeClearResultBuffer`, `UI_RuntimeBuildErrorText`, `UI_RuntimeBuildWindowLabel`, `UI_RuntimeLogFailure` |
| Quiet-update scope | `UI_RuntimeBeginQuietUpdate`, `UI_RuntimeEndQuietUpdate` |
| Host access | `UI_RuntimeTryGetRibbonVisible`, `UI_RuntimeTrySetRibbonVisibleIfNeeded`, `UI_RuntimeTryGetBooleanProperty`, `UI_RuntimeTrySetBooleanPropertyIfNeeded`, `UI_RuntimeSetScrollBarsKeepingTabs` (from v1.2.0, writes back each window's Workbook Tabs after a Scroll Bars change, [#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)) |

Has **no** project-module dependency.

Its only mutable state is three one-shot regression seams: failure-list growth, failure-list first allocation and the quiet-update scope. Everything else is stateless.

> [!IMPORTANT]
> The failure accumulator is reached **from error handlers**, so it is built so that the outputs which cannot fail happen before the ones that can. `Succeeded` is cleared and `FailureCount` incremented before any allocation is attempted, because a diagnostic that replaces the failure it was invoked to record is worse than no diagnostic at all.
>
> `FailureCount` is therefore authoritative and `FailureList` is best effort. They can disagree. When the list cannot grow, a `Diagnostics` marker replaces the last existing entry in place, without copying the list, because reporting an allocation failure must not itself allocate ([#277](https://github.com/danielep71/VBA-EXCEL_UI/issues/277)). When not even the first entry can be allocated there is no slot to mark, so the list stays `Empty` while `FailureCount` still counts every failure. Neither case guarantees diagnostic text when Excel is out of memory; the count is the reliable signal.

### `M_EXCEL_UI_SNAPSHOT` — snapshot subsystem

Owns all snapshot state, the retained `Window` identities, the captured title-bar frame identity, and both capture and restoration passes. From v1.2.0 it also owns the Ribbon restore policies, the activation and focus return of `UI_RibbonActivateCapturedWindow`, and the guard that keeps a running restore from being changed by a handler it triggers. See **[Snapshots](Snapshots)**.

### `M_EXCEL_UI_TITLEBAR` — WinAPI subsystem

Owns every WinAPI declaration, the owned style-bit mask, and a **per-window frame registry** keyed by top-level handle, in which each entry retains the Excel `Window` that owns the handle as its generation identity. See **[Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)**.

Has **no** project-module dependency — which is why it carries its own error-text builder rather than calling the runtime one. The duplication is the price of that isolation and is intentional.

Its surface is split deliberately: explicit-handle entry points for callers that must read now and write later, and active-window wrappers for callers that have no target of their own.

| Form | Used by |
|---|---|
| `UI_TryGetActiveFramePair`, `…ForHwnd` / `…ForHwndIfNeeded`, `UI_InternalIsTitleBarFrameAlive` | `M_EXCEL_UI_SNAPSHOT` — pairs the active `Window` with its handle at capture, then writes through the captured handle |
| `UI_TryGetTitleBarVisible` / `UI_TrySetTitleBarVisibleIfNeeded` | `M_EXCEL_UI` — acts on the active window |

---

## 🔗 Dependency graph

```text
M_EXCEL_UI
├── M_EXCEL_UI_RUNTIME
├── M_EXCEL_UI_TITLEBAR
└── M_EXCEL_UI_SNAPSHOT
    ├── M_EXCEL_UI_RUNTIME
    └── M_EXCEL_UI_TITLEBAR
```

Deliberately acyclic. No snapshot state or title-bar state is duplicated in the facade.

---

## 🔀 Call flow — a selective apply

```text
UI_SetExcelUI  /  UI_SetExcelUI_WithResult
        │
        ▼
UI_ApplyExcelUIState                    (shared worker)
        │
        ├─ enter quiet-update scope
        ├─ validate every UIVisibility and the TargetScope
        ├─ Ribbon            ──► UI_RuntimeTrySetRibbonVisibleIfNeeded
        ├─ application-level ──► UI_RuntimeTrySetBooleanPropertyIfNeeded
        ├─ window-level      ──► UI_ApplyWindowLevelState   (per window)
        ├─ title bar         ──► UI_TrySetTitleBarVisibleIfNeeded   (active window)
        └─ leave quiet-update scope
```

Both selective entry points delegate to one worker, so validation, ordering and best-effort semantics cannot drift between the logging and structured-result paths.

Snapshot restoration takes a different route for the title bar, and the difference is the point:

```text
UI_ResetExcelUIToSnapshot  /  …_WithResult
        │
        ▼
UI_SnapshotRestoreCore
        │
        ├─ title bar         ──► UI_SnapshotTryResolveTitleBarFrame (Window/hWnd pair)
        │                        then UI_TrySetTitleBarVisibleForHwndIfNeeded
        ├─ Ribbon            ──► by RibbonPolicy (from v1.2.0):
        │                          refuse (default)  UI_SnapshotTryResolveRibbonWindow (captured window must be open and active)
        │                                            then UI_RuntimeTrySetRibbonVisibleIfNeeded
        │                          activate          UI_SnapshotRestoreRibbonByActivation (activate, write, return focus)
        │                          leave unchanged   skipped
        ├─ application-level ──► UI_RuntimeTrySetBooleanPropertyIfNeeded
        │                        (Scroll Bars through UI_RuntimeSetScrollBarsKeepingTabs)
        └─ per window        ──► retained Window object, liveness-probed
```

The apply path acts on the active window; the restore path acts on the **captured** window. The Ribbon has no window argument, so from v1.1.3 restore writes it only while the captured window is the active one, and otherwise reports a failure without activating anything. That is still the default. From v1.2.0, `RibbonPolicy:=UI_RibbonActivateCapturedWindow` activates the captured window, proves each activation by `Window.hWnd`, writes the Ribbon and returns focus, reporting `RibbonActivate`, `Ribbon` and `RibbonFocus` in that order ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). See [Ribbon restore policies](Snapshots#ribbon-restore-policies).

---

## 🛡️ Error boundaries

Failure containment is layered:

| Layer | Boundary |
|---|---|
| Property write | `UI_RuntimeTrySet…` returns `False` plus a reason; never raises |
| Per window | `UI_ApplyWindowLevelState` handles errors locally, records one entry, returns — so the enumeration continues |
| Whole pass | `UI_ApplyExcelUIState` records an `Unexpected` entry and ends the quiet-update scope, which restores `ScreenUpdating` only if it confirmed the suppression |

> [!NOTE]
> The per-window boundary matters most with multi-window targeting: without it, one unusable window would abandon every window still to be visited.

---

## 🧰 Internal test seams

The `UI_Internal*` members of `M_EXCEL_UI_RUNTIME`, `M_EXCEL_UI_SNAPSHOT` and `M_EXCEL_UI_TITLEBAR` are `Public` only for same-project regression access; the one exception, `UI_InternalIsTitleBarFrameAlive`, is a liveness probe the snapshot engine uses. `Option Private Module` keeps them out of the cross-project automation namespace, and `tools/public_api_manifest.txt` tracks them under `[project-public]`, with no compatibility promise. **Production code must not call the seams.** The two below shape the title-bar design; [Regression Tests](Regression-Tests#-test-seams) lists all of them.

| Seam | Purpose |
|---|---|
| `UI_InternalMergeTitleBarStyleBits` | Validate the merge policy as pure arithmetic, with no window and no host |
| `UI_InternalResetTitleBarBaseline` | Discard the captured owned-bit baseline, reproducing post-project-reset state |

The second exists because a regression case cannot otherwise reach the cold-start branch: VBA offers no supported way to clear another module's private state, and any earlier title-bar operation in the session captures a baseline first.

---

## 🎨 Source style

All modules follow one house style: 79-column banner rules, structured headers with nine fields (`PURPOSE` / `WHY THIS EXISTS` / `INPUTS` / `RETURNS` / `BEHAVIOR` / `ERROR POLICY` / `DEPENDENCIES` / `NOTES` / `UPDATED`) plus a `CALLED FROM` section after `NOTES`, two-level indentation, and aligned declaration blocks with per-variable purpose comments.

`tools/reformat.py` applies the mechanical parts deterministically. It never alters text inside a string literal — a literal is data the module evaluates at run time, so rewriting one changes behaviour rather than layout, and the change hides in a diff the reader is scanning for whitespace. `--selftest` holds fixtures for that rule, and `check_repo.py` runs them on every pull request.
