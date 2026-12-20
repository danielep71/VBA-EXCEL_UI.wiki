<div align="center">

# 🪟 VBA Excel UI — Wiki

**A structured Windows Excel UI controller for application-style workbooks**

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-64--bit_Office-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](https://github.com/danielep71/VBA-EXCEL_UI)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](Title-Bar---WinAPI-Notes)
[![Modules](https://img.shields.io/badge/Production_Modules-4-c2185b?style=for-the-badge)](Installation)
[![API](https://img.shields.io/badge/API-Backward_Compatible-6f42c1?style=for-the-badge)](Core-API)

[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)
[![License](https://img.shields.io/github/license/danielep71/VBA-EXCEL_UI?style=flat-square&color=2ea44f)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/LICENSE)
[![Issues](https://img.shields.io/github/issues/danielep71/VBA-EXCEL_UI?style=flat-square&color=d73a49)](https://github.com/danielep71/VBA-EXCEL_UI/issues)

</div>

---

## 📖 What this is

**VBA Excel UI** centralizes visibility control for the Excel shell behind one documented, fail-soft API — so a workbook can behave like a guided application instead of a spreadsheet with scattered `Application.Display…` calls.

> [!IMPORTANT]
> This wiki documents **v1.2.0**. The component ships as a **four-module production package**: importing only `M_EXCEL_UI.bas` will not compile. See **[Installation](Installation)**.

---

## 🎚️ Managed surfaces

Three different scopes are in play, and the distinction matters more than it first appears.

| Surface | Scope | Mechanism | `TargetScope` | Identity-safe restore |
|---|---|---|:---:|:---:|
| 🎀 Ribbon | **Active window** | `ExecuteExcel4Macro` | — | ⚠️ fails closed by default |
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

- 🪟 **Title bar** — a snapshot records the Excel `Window` a value came from, together with the frame handle that `Window` reports, and restores the value to that frame. Restore refuses with a `TitleBar` failure, and writes nothing, when the captured window has closed, when the retained `Window` no longer responds, or when it no longer reports the captured handle. A handle alone is never accepted as the window's identity.
- 🎀 **Ribbon** — every mechanism Excel exposes acts on the active window and none accepts a window argument. In v1.1.2, restoring a snapshot applied the captured value to whichever window was active. From v1.1.3, the snapshot records the window the Ribbon was read from, and restore writes the Ribbon only while that window is open and active. Otherwise it reports a `Ribbon` failure, writes nothing and activates no window. That is still the default. From v1.2.0, you can opt in with `RibbonPolicy:=UI_RibbonActivateCapturedWindow`: restore activates the captured window, writes the Ribbon and returns focus, which fires window and workbook activation events in your code ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). Measurements: [RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md).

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

## ✨ What's new in v1.2.0

**Opt-in Ribbon activation and a working demo.** One backward-compatible choice is added to snapshot restore, one side effect of the Scroll Bars is corrected, and the demo is rebuilt. No existing call needs editing.

| Change | Summary |
|---|---|
| 🎀 **Opt-in Ribbon activation** | `UI_ResetExcelUIToSnapshot` and `UI_ResetExcelUIToSnapshot_WithResult` take an optional trailing `RibbonPolicy` of the new `UIRibbonRestorePolicy` enum. `UI_RibbonActivateCapturedWindow` restores the Ribbon from any window by activating the captured one and returning focus. The default, `UI_RibbonRefuseInactiveWindow`, keeps the v1.1.3 fail-closed restore ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). See [Ribbon restore policies](Snapshots#ribbon-restore-policies). |
| ↕️ **Scroll Bars keep the sheet tabs** | Changing only the Scroll Bars no longer changes the Workbook Tabs. Excel changes each window's tabs with the Scroll Bars, so the API writes back the Workbook Tabs each window had ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)). |
| 🖼️ **Rebuilt demo** | The demo sheet separates what you select from what Excel shows ([#22](https://github.com/danielep71/VBA-EXCEL_UI/issues/22)), and `tools\Build-EXCEL_UI-Demo.cmd` builds, checks and saves the demo workbook without a click ([#345](https://github.com/danielep71/VBA-EXCEL_UI/issues/345)). See [Demo Workbook](Demo-Workbook). |
| 🔏 **Verified releases** | The source archives of each release carry a build provenance attestation, and the release is published only after its draft passes every check ([#234](https://github.com/danielep71/VBA-EXCEL_UI/issues/234)). |
| ✅ **Certification** | The case manifest is version 4, with 69 mandatory cases. It adds five Ribbon policy cases to `TitleBarSdiIdentity` and one Scroll Bars case to `RegressionPack`. See [Regression Tests](Regression-Tests). |

> [!IMPORTANT]
> `UI_RibbonActivateCapturedWindow` is visible: it fires `Workbook_WindowActivate` and `Workbook_WindowDeactivate` in your code twice, once for the captured window and once for the return. Pass it only where your handlers tolerate that. [INSTALLATION.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#current-release-boundaries) states what the release certifies, and the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md) lists every change.

---

## 📦 What was new in v1.1.3

A **correctness and hardening release**. The supported public API is unchanged.

| Change | Summary |
|---|---|
| 🎀 **Ribbon restore fails closed** | Restore writes the Ribbon only while the captured window is open and active. Otherwise it reports a `Ribbon` failure, writes nothing and activates no window ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23)). |
| 🪟 **Paired title-bar identity** | The snapshot keeps the Excel `Window` and the handle read from that same `Window`. Restore refuses when they no longer agree ([#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45)). |
| 🎯 **Active-frame check** | The title-bar wrappers and capture read the handle from the active Excel `Window`, and refuse, writing nothing, when no window is active or `Application.Hwnd` names another frame. |
| 🗝️ **Registry generation identity** | Each frame-registry entry retains the Excel `Window` that owns its handle. Equal style bits are only a consistency check ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)). |
| 🔠 **Complete caption mask** | A title bar counts as visible only when `WS_BORDER` and `WS_DLGFRAME` are both set. A show falls back to the full owned frame for any baseline without that mask, and reports success only when a readback confirms it ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)). |
| 🧾 **Failure-list contract** | The degradation contract is stated and tested: when you passed `FailureList`, an `Empty` list with a non-zero `FailureCount` means the first entry could not be allocated ([#38](https://github.com/danielep71/VBA-EXCEL_UI/issues/38)). The truncation marker is written in place ([#277](https://github.com/danielep71/VBA-EXCEL_UI/issues/277)), and a `FailureList` that cannot take the list counts as one more failure instead of looping ([#276](https://github.com/danielep71/VBA-EXCEL_UI/issues/276)). |
| 🖥️ **Confirmed quiet-update ownership** | The quiet-update scope claims a `ScreenUpdating` suppression only when a readback confirms it ([#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)). |
| 🔍 **WinAPI diagnostics** | Title-bar failures report the error their own API call left ([#27](https://github.com/danielep71/VBA-EXCEL_UI/issues/27)). |
| ✅ **Certification** | Six units, a mandatory 63-case inventory ([#42](https://github.com/danielep71/VBA-EXCEL_UI/issues/42)), an itemized cleanup comparison with an explicit unverified list ([#35](https://github.com/danielep71/VBA-EXCEL_UI/issues/35)), and achieved-state readback after every write ([#28](https://github.com/danielep71/VBA-EXCEL_UI/issues/28)). |
| 🧪 **Snapshot ownership** | Destructive test runners refuse, and keep, a caller-owned snapshot ([#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43)). |
| 🧩 **Six test modules** | The single regression module is replaced by a harness and five suite modules. |

> [!IMPORTANT]
> Some failures are newly *observable* where v1.1.2 wrote to a window it could not identify or reported a show it had not achieved. See [Upgrading from v1.1.2](Installation#%EF%B8%8F-upgrading-from-v112). I certify releases on 64-bit Office only ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)).

---

## 📦 What was new in v1.1.2

A **correctness release**. The public API is unchanged. Every item was a mechanism that reported success, or the wrong failure, over work it had not done.

| Change | Summary |
|---|---|
| 🗝️ **Frame entries are checked before reuse** | A window handle is not an identity. Windows reissues handles, so an entry claiming the frame is now checked against the owned bits this component last wrote before it is reused, and discarded when the live window contradicts them. *Incomplete: a reissued handle whose window carries the same owned bits still passed this check. Corrected in v1.1.3 ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)).* |
| 🧾 **A failed certification raises** | The handler read `Err` after calling a logging routine that cleared it, so a failed run returned silently while its log line said FAIL. |
| 🧹 **Cleanup compares, not asserts** | Cleanup required `ScreenUpdating = True` rather than the value the run started from, so a run started inside a quiet scope reported a leak that did not exist. |
| 🔍 **Diagnostics keep their error** | `Demo_GetRuntimeErrorText` read `Err` after suppressing errors and described nothing. |
| 🧰 **The formatter leaves literals alone** | `tools/reformat.py` rewrote text inside string literals, changing what a module printed rather than how it was laid out. It now ships with its own fixtures, run by CI. |
| 🎯 **The gate reaches every case** | Two title-bar cases were registered only in the title-bar-only pack and had never run under release certification. |

> [!NOTE]
> Two v1.1.2 corrections were incomplete. Equal owned style bits could still let a reissued window handle reuse stale frame state: style equality is a consistency check, not proof of identity ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)). `Test_EXCEL_UI_RunCertificationSelfTest` refused a caller's snapshot, but its cleanup still cleared it ([#43](https://github.com/danielep71/VBA-EXCEL_UI/issues/43)). Both are corrected in v1.1.3.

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
> Lost? `UI_ShowExcelUI` asks every managed element to show and needs no snapshot. It is the recovery path after an interruption or a VBA reset, but it is best effort: when an element does not come back, it logs the failure instead of claiming success — for the title bar, a `TitleBar` entry. Keep it reachable from the Quick Access Toolbar during development.

> [!WARNING]
> `UI_HideExcelUI`, `UI_ShowExcelUI` and `UI_SetExcelUI` act on the **active** window for the Ribbon and title bar. Activate the window you mean before calling them. Snapshot restoration is different: it targets the captured window regardless of which is active, except the Ribbon, which by default it restores only while the captured window is active; otherwise it reports a `Ribbon` failure and writes nothing ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23)). From v1.2.0, `RibbonPolicy:=UI_RibbonActivateCapturedWindow` activates the captured window for the write and then returns focus ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)).

---

## 🧱 Repository structure

```text
VBA-EXCEL_UI/
├─ .github/                      workflows, rulesets and templates
├─ src/
│  ├─ M_EXCEL_UI.bas             public facade
│  ├─ M_EXCEL_UI_RUNTIME.bas     shared host operations, diagnostics
│  ├─ M_EXCEL_UI_SNAPSHOT.bas    snapshot state and lifecycle
│  └─ M_EXCEL_UI_TITLEBAR.bas    WinAPI and owned style bits
├─ demo/
│  ├─ M_EXCEL_UI_DEMO.bas
│  ├─ M_DEMO_BUILDER.bas
│  └─ M_DEMO_CLEANUP_TESTS.bas   demo cleanup harness
├─ test/
│  ├─ M_EXCEL_UI_TEST_HARNESS.bas
│  ├─ M_EXCEL_UI_TEST_RUNTIME.bas
│  ├─ M_EXCEL_UI_TEST_SNAPSHOT.bas
│  ├─ M_EXCEL_UI_TEST_TITLEBAR.bas
│  ├─ M_EXCEL_UI_TEST_ACHIEVED.bas
│  └─ M_EXCEL_UI_TEST_CERTIFICATION.bas
├─ tests/                        unit tests for the tools
├─ tools/                        static gate, release tool, Windows workbook scripts
├─ docs/
│  ├─ EXCEL_CERTIFICATION.md
│  ├─ EXCEL_CHECKS.md
│  ├─ GOVERNANCE.md
│  ├─ ISSUE_LABELS.md
│  ├─ REPOSITORY_STRUCTURE.md
│  ├─ RIBBON_SDI_BEHAVIOR.md     measured Ribbon behaviour
│  ├─ VBA_CALL_CHECKER.md
│  ├─ VBA_HOUSE_STYLE.md
│  └─ WORKBOOK_SYNC.md
├─ CHANGELOG.md
├─ INSTALLATION.md
├─ README.md
└─ RELEASING.md
```

The authoritative file list is [docs/REPOSITORY_STRUCTURE.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/REPOSITORY_STRUCTURE.md).

> [!NOTE]
> The macro-enabled demo workbook is **not** version-controlled. Releases v1.1.0, v1.1.1 and v1.1.2 each carry their workbook; v1.1.3 carries none. From v1.2.0, the workbook is built from the tag with `tools\Build-EXCEL_UI-Demo.cmd`. See [Demo Workbook](Demo-Workbook).

---

## 🧭 Design principles

1. **Explicit caller intent** — tri-state values, never ambiguous optional Booleans.
2. **One owner for UI state** — no scattered raw toggles.
3. **Continue where safe** — one failed element never blocks the rest.
4. **Diagnostics on demand** — log, or receive failures as data.
5. **Show-all is not restore** — two different operations, two different calls.
6. **Preserve host state** — skip no-op writes, and restore only a `ScreenUpdating` suppression confirmed by readback.
7. **Never write to an object you cannot prove is the right one** — refusing and reporting beats a silent misdirection.
8. **Document platform sensitivity** — Ribbon and title bar are explicitly best effort, and their measured limits are published rather than assumed.
