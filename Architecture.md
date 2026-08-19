# 🏗️ Architecture

[![Modules](https://img.shields.io/badge/Production_Modules-4-c2185b?style=flat-square)](Installation)
[![Graph](https://img.shields.io/badge/dependency_graph-acyclic-2ea44f?style=flat-square)](#-dependency-graph)

v1.1.0 decomposed the original single-module implementation into four cohesive modules, keeping `M_EXCEL_UI` as the public facade.

---

## 🧱 Module responsibilities

### `M_EXCEL_UI` — the facade

Owns the documented `UI_…` surface, both public enums, visibility and scope validation, and apply orchestration. Delegates everything else.

Holds **no** mutable state.

### `M_EXCEL_UI_RUNTIME` — shared services

| Group | Members |
|---|---|
| Diagnostics | `UI_RuntimeHandleFailure`, `UI_RuntimeClearResultBuffer`, `UI_RuntimeBuildErrorText`, `UI_RuntimeBuildWindowLabel`, `UI_RuntimeLogFailure` |
| Quiet-update scope | `UI_RuntimeBeginQuietUpdate`, `UI_RuntimeEndQuietUpdate` |
| Host access | `UI_RuntimeTryGetRibbonVisible`, `UI_RuntimeTrySetRibbonVisibleIfNeeded`, `UI_RuntimeTryGetBooleanProperty`, `UI_RuntimeTrySetBooleanPropertyIfNeeded` |

Holds **no** mutable state, and has **no** project-module dependency.

### `M_EXCEL_UI_SNAPSHOT` — snapshot subsystem

Owns all snapshot state, the retained `Window` identities, and both capture and restoration passes. See **[Snapshots](Snapshots)**.

### `M_EXCEL_UI_TITLEBAR` — WinAPI subsystem

Owns every WinAPI declaration, the owned style-bit mask, and handle-scoped mutable state. See **[Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)**.

Has **no** project-module dependency — which is why it carries its own error-text builder rather than calling the runtime one. The duplication is the price of that isolation and is intentional.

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
        ├─ validate every UIVisibility and the TargetScope
        ├─ enter quiet-update scope
        ├─ application-level ──► UI_RuntimeTrySetBooleanPropertyIfNeeded
        ├─ Ribbon            ──► UI_RuntimeTrySetRibbonVisibleIfNeeded
        ├─ window-level      ──► UI_ApplyWindowLevelState   (per window)
        ├─ title bar         ──► UI_TrySetTitleBarVisibleIfNeeded
        └─ leave quiet-update scope
```

Both selective entry points delegate to one worker, so validation, ordering and best-effort semantics cannot drift between the logging and structured-result paths.

---

## 🛡️ Error boundaries

Failure containment is layered:

| Layer | Boundary |
|---|---|
| Property write | `UI_RuntimeTrySet…` returns `False` plus a reason; never raises |
| Per window | `UI_ApplyWindowLevelState` handles errors locally, records one entry, returns — so the enumeration continues |
| Whole pass | `UI_ApplyExcelUIState` records an `Unexpected` entry and restores `ScreenUpdating` |

> [!NOTE]
> The per-window boundary matters most with multi-window targeting: without it, one unusable window would abandon every window still to be visited.

---

## 🧰 Internal test seams

Two members are `Public` solely for same-project regression access. `Option Private Module` keeps them out of the cross-project automation namespace. **Production code must not call them.**

| Seam | Purpose |
|---|---|
| `UI_InternalMergeTitleBarStyleBits` | Validate the merge policy as pure arithmetic, with no window and no host |
| `UI_InternalResetTitleBarBaseline` | Discard the captured owned-bit baseline, reproducing post-project-reset state |

The second exists because a regression case cannot otherwise reach the cold-start branch: VBA offers no supported way to clear another module's private state, and any earlier title-bar operation in the session captures a baseline first.

---

## 🎨 Source style

All modules follow one house style: 79-column banner rules, structured procedure headers with `PURPOSE` / `WHY THIS EXISTS` / `INPUTS` / `RETURNS` / `BEHAVIOR` / `ERROR POLICY` / `DEPENDENCIES` / `CALLED FROM`, two-level indentation, and aligned declaration blocks with per-variable purpose comments.

`tools/reformat.py` applies the mechanical parts deterministically.
