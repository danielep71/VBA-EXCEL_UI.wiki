<div align="center">

# 🪟 VBA Excel UI — Wiki

**A structured Windows Excel UI controller for application-style workbooks**

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-32%20%2F%2064--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](https://github.com/danielep71/VBA-EXCEL_UI)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](Title-Bar---WinAPI-Notes)
[![Modules](https://img.shields.io/badge/Production_Modules-4-c2185b?style=for-the-badge)](Installation)
[![API](https://img.shields.io/badge/API-Backward_Compatible-6f42c1?style=for-the-badge)](Core-API)

[![Version](https://img.shields.io/badge/wiki_tracks-v1.1.2-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)
[![License](https://img.shields.io/github/license/danielep71/VBA-EXCEL_UI?style=flat-square&color=2ea44f)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/LICENSE)
[![Issues](https://img.shields.io/github/issues/danielep71/VBA-EXCEL_UI?style=flat-square&color=d73a49)](https://github.com/danielep71/VBA-EXCEL_UI/issues)

</div>

---

## 📖 What this is

**VBA Excel UI** centralizes visibility control for the Excel shell behind one documented, fail-soft API — so a workbook can behave like a guided application instead of a spreadsheet with scattered `Application.Display…` calls.

> [!IMPORTANT]
> This wiki documents **v1.1.2**, which uses a **four-module production package**. Importing only `M_EXCEL_UI.bas` will not compile. See **[Installation](Installation)**.

---

## 🎚️ Managed surfaces

Three different scopes are in play, and the distinction matters more than it first appears.

| Surface | Scope | Mechanism | `TargetScope` | Identity-safe restore |
|---|---|---|:---:|:---:|
| 🎀 Ribbon | **Active window** | `ExecuteExcel4Macro` | — | ❌ |
| 📊 Status Bar | Application | `Application.DisplayStatusBar` | — | n/a |
| ↕️ Scroll Bars | Application | `Application.DisplayScrollBars` | — | n/a |
| ƒ Formula Bar | Application | `Application.DisplayFormulaBar` | — | n/a |
| 🔢 Headings | Window | `Window.DisplayHeadings` | ✅ | ✅ |
| 📑 Workbook Tabs | Window | `Window.DisplayWorkbookTabs` | ✅ | ✅ |
| ▦ Gridlines | Window | `Window.DisplayGridlines` | ✅ | ✅ |
| 🪟 Title Bar | **Active window** | WinAPI on the captured window handle | — | ✅ |

Only Status Bar, Scroll Bars and Formula Bar are genuinely application-level.

The Ribbon and the title bar look application-level because neither API accepts a window argument — but modern Excel uses the **Single Document Interface**, where every workbook window is a separate top-level window with its own Ribbon and its own frame. Both therefore act on whichever window is active.

They differ in how far the component can keep that promise:

- 🪟 **Title bar** — a snapshot records the window a value came from and restores it *there*. If that window has closed, restoration reports a `TitleBar` failure naming it, rather than applying the value somewhere else.
- 🎀 **Ribbon** — every mechanism Excel exposes acts on the active window and none accepts a window argument, so restoring a snapshot applies the captured value to whichever window is active at that moment. Measured and documented in [RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md). v1.1.3 makes that restore fail closed, writing nothing when the captured window is not the active one ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23)); optionally activating the captured window is a v1.2.0 feature ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)).

See **[Managed UI Elements](Managed-UI-Elements)** for per-surface detail.

---

## 🧭 Where to start

| # | Page | Read it for |
|:--:|---|---|
| 1 | **[Installation](Installation)** | The four modules and their import order |
| 2 | **[Core API](Core-API)** | Every public member, with examples |
| 3 | **[Target Scopes](Target-Scopes)** | Window targeting, and what it deliberately does not reach |
| 4 | **[Managed UI Elements](Managed-UI-Elements)** | Per-surface behaviour, scope and reliability |
| 5 | **[Architecture](Architecture)** | Module responsibilities and dependencies |
| 6 | **[Snapshots](Snapshots)** | Capture, restore, identity, lifetime |
| 7 | **[Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)** | The most OS-sensitive subsystem |
| 8 | **[Regression Tests](Regression-Tests)** | The harness and the release gate |
| 9 | **[Demo Workbook](Demo-Workbook)** | The interactive showcase |
| 10 | **[Examples](Examples)** · **[Troubleshooting](Troubleshooting)** · **[FAQ](FAQ)** | Practical usage |

---

## ✨ What's new in v1.1.2

A **correctness release**. The public API is unchanged. Every item was a mechanism that reported success, or the wrong failure, over work it had not done.

| Change | Summary |
|---|---|
| 🗝️ **Frame entries are checked before reuse** | A window handle is not an identity. Windows reissues handles, so an entry claiming the frame is now checked against the owned bits this component last wrote before it is reused, and discarded when the live window contradicts them. *Incomplete: a reissued handle whose window carries the same owned bits still passes this check ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)).* |
| 🧾 **A failed certification raises** | The handler read `Err` after calling a logging routine that cleared it, so a failed run returned silently while its log line said FAIL. |
| 🧹 **Cleanup compares, not asserts** | Cleanup required `ScreenUpdating = True` rather than the value the run started from, so a run started inside a quiet scope reported a leak that did not exist. |
| 🔍 **Diagnostics keep their error** | `Demo_GetRuntimeErrorText` read `Err` after suppressing errors and described nothing. |
| 🧰 **The formatter leaves literals alone** | `tools/reformat.py` rewrote text inside string literals, changing what a module printed rather than how it was laid out. It now ships with its own fixtures, run by CI. |
| 🎯 **The gate reaches every case** | Two title-bar cases were registered only in the title-bar-only pack and had never run under release certification. |

> [!IMPORTANT]
> One behaviour is newly *observable*. While the component holds a frame hidden, a frame change made by Excel or another add-in now discards the stored baseline rather than being overridden by it: the next show adopts the live frame instead of restoring the one captured before the hide. See [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes).

---

## 📦 What was new in v1.1.1

A **corrective release**. The public API is unchanged — no procedure, enum or parameter added, removed or renamed, and no call site needs editing.

| Change | Summary |
|---|---|
| 🔒 **Identity-safe title bar** | A snapshot restores the frame to the window it was captured from, or reports why it cannot. Previously it wrote to whichever window was active. |
| 🪟 **Per-window frame state** | Frame baselines are keyed by window instead of one value per process, so operating on one window no longer discards another's. |
| 🔁 **Transactional frame refresh** | A style write whose repaint failed is recorded and retried, instead of being short-circuited as a false no-op. |
| 🛡️ **Unraisable diagnostics** | Failure accumulation runs inside error handlers and can no longer replace the failure it was invoked to record. |
| ✅ **Release certification** | One runner, explicit counters, cleanup verification and machine-readable evidence. |
| 🔬 **Ribbon behaviour measured** | Characterized across workbook windows and documented, rather than assumed. |
| ⚙️ **Automated checks** | The first CI status check this repository has carried. |

> [!NOTE]
> Two behaviours are newly *observable* to existing callers: a `TitleBar` failure can be reported where the previous build silently wrote to the wrong window, and `FailureList` may hold fewer entries than `FailureCount` under memory pressure. When the list cannot grow, its last entry is replaced by a `Diagnostics` marker; when not even the first entry can be allocated, the list stays `Empty`. `FailureCount` is the reliable signal. Both are described in the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).

Every public member from v1.0.1 is still preserved. **No migration is required**, but all four `src/` modules must be replaced together — the boundaries between them changed at v1.1.0.

---

## ⚡ Sixty-second start

```vb
'1. Import all four src/ modules, then compile.

'2. Capture what the user had
UI_CaptureExcelUIState

'3. Apply a constrained shell
UI_HideExcelUI

'4. ... your workflow ...

'5. Give the interface back
UI_ResetExcelUIToSnapshot
```

> [!TIP]
> Lost? `UI_ShowExcelUI` asks every managed element to show and needs no snapshot. It is the recovery path after an interruption or a VBA reset, but it is best effort — see [Troubleshooting](Troubleshooting#-title-bar-will-not-come-back). Keep it reachable from the Quick Access Toolbar during development.

> [!WARNING]
> `UI_HideExcelUI`, `UI_ShowExcelUI` and `UI_SetExcelUI` act on the **active** window for the Ribbon and title bar. Activate the window you mean before calling them. Snapshot restoration is different: it targets the captured window regardless of which is active.

---

## 🧱 Repository structure

```text
VBA-EXCEL_UI/
├─ .github/
│  └─ workflows/
│     └─ static-checks.yml       CI gate, runs on every PR
├─ src/
│  ├─ M_EXCEL_UI.bas             public facade
│  ├─ M_EXCEL_UI_RUNTIME.bas     shared host operations, diagnostics
│  ├─ M_EXCEL_UI_SNAPSHOT.bas    snapshot state and lifecycle
│  └─ M_EXCEL_UI_TITLEBAR.bas    WinAPI and owned style bits
├─ demo/
│  ├─ M_EXCEL_UI_DEMO.bas
│  └─ M_DEMO_BUILDER.bas
├─ test/
│  └─ M_EXCEL_UI_REGRESSION_TESTS.bas
├─ tools/
│  ├─ reformat.py                house-style reformatter
│  ├─ check_repo.py              static gate
│  └─ public_api_manifest.txt    versioned public surface
├─ docs/
│  ├─ RIBBON_SDI_BEHAVIOR.md     measured Ribbon behaviour
│  ├─ INDEPENDENT_CODE_REVIEW_V1.1.0_2026-08-19.md
│  └─ INDEPENDENT_CODE_REVIEW_V1.1.1_2026-08-20.md
├─ CHANGELOG.md
├─ INSTALLATION.md
└─ README.md
```

> [!NOTE]
> The macro-enabled demo workbook is **not** version-controlled. Tested builds are published as GitHub Release assets.

---

## 🧭 Design principles

1. **Explicit caller intent** — tri-state values, never ambiguous optional Booleans.
2. **One owner for UI state** — no scattered raw toggles.
3. **Continue where safe** — one failed element never blocks the rest.
4. **Diagnostics on demand** — log, or receive failures as data.
5. **Show-all is not restore** — two different operations, two different calls.
6. **Preserve host state** — skip no-op writes, restore `ScreenUpdating`.
7. **Never write to an object you cannot prove is the right one** — refusing and reporting beats a silent misdirection.
8. **Document platform sensitivity** — Ribbon and title bar are explicitly best effort, and their measured limits are published rather than assumed.
