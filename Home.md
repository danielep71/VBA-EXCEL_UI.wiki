<div align="center">

# 🪟 VBA Excel UI — Wiki

**A structured Windows Excel UI controller for application-style workbooks**

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-32%20%2F%2064--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](https://github.com/danielep71/VBA-EXCEL_UI)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](Title-Bar---WinAPI-Notes)
[![Modules](https://img.shields.io/badge/Production_Modules-4-c2185b?style=for-the-badge)](Installation)
[![API](https://img.shields.io/badge/API-Backward_Compatible-6f42c1?style=for-the-badge)](Core-API)

[![Version](https://img.shields.io/badge/wiki_tracks-v1.1.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)
[![License](https://img.shields.io/github/license/danielep71/VBA-EXCEL_UI?style=flat-square&color=2ea44f)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/LICENSE)
[![Issues](https://img.shields.io/github/issues/danielep71/VBA-EXCEL_UI?style=flat-square&color=d73a49)](https://github.com/danielep71/VBA-EXCEL_UI/issues)

</div>

---

## 📖 What this is

**VBA Excel UI** centralizes visibility control for the Excel shell behind one documented, fail-soft API — so a workbook can behave like a guided application instead of a spreadsheet with scattered `Application.Display…` calls.

> [!IMPORTANT]
> This wiki documents **v1.1.0**, which uses a **four-module production package**. Importing only `M_EXCEL_UI.bas` will not compile. See **[Installation](Installation)**.

---

## 🎚️ Managed surfaces

| Surface | Scope | Mechanism | Targetable |
|---|---|---|:---:|
| 🎀 Ribbon | Application | `ExecuteExcel4Macro` | — |
| 📊 Status Bar | Application | `Application.DisplayStatusBar` | — |
| ↕️ Scroll Bars | Application | `Application.DisplayScrollBars` | — |
| ƒ Formula Bar | Application | `Application.DisplayFormulaBar` | — |
| 🔢 Headings | Window | `Window.DisplayHeadings` | ✅ |
| 📑 Workbook Tabs | Window | `Window.DisplayWorkbookTabs` | ✅ |
| ▦ Gridlines | Window | `Window.DisplayGridlines` | ✅ |
| 🪟 Title Bar | Main window | WinAPI on `Application.Hwnd` | — |

---

## 🧭 Where to start

| # | Page | Read it for |
|:--:|---|---|
| 1 | **[Installation](Installation)** | The four modules and their import order |
| 2 | **[Core API](Core-API)** | Every public member, with examples |
| 3 | **[Target Scopes](Target-Scopes)** | Window targeting — new in v1.1.0 |
| 4 | **[Managed UI Elements](Managed-UI-Elements)** | Per-surface behaviour and scope |
| 5 | **[Architecture](Architecture)** | Module responsibilities and dependencies |
| 6 | **[Snapshots](Snapshots)** | Capture, restore, identity, lifetime |
| 7 | **[Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)** | The most OS-sensitive subsystem |
| 8 | **[Regression Tests](Regression-Tests)** | The 22-case harness |
| 9 | **[Demo Workbook](Demo-Workbook)** | The interactive showcase |
| 10 | **[Examples](Examples)** · **[Troubleshooting](Troubleshooting)** · **[FAQ](FAQ)** | Practical usage |

---

## ✨ What's new in v1.1.0

| Feature | Summary |
|---|---|
| 🎯 **Window targeting** | `UIWindowTargetScope` — all windows, active window, or active workbook's windows |
| 📋 **Structured snapshot results** | `UI_CaptureExcelUIState_WithResult`, `UI_ResetExcelUIToSnapshot_WithResult` |
| 🔒 **Identity-safe restoration** | Windows matched by retained object, never by collection index |
| 🛡️ **Owned-bit title-bar control** | Only five style bits are claimed; unrelated bits preserved |
| 🏗️ **Four-module architecture** | Facade, runtime, snapshot and title-bar subsystems |

Every public member from v1.0.1 is preserved with unchanged names, parameter order and defaults. **No migration is required** — see the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).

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
> Lost? `UI_ShowExcelUI` shows every managed element and needs no snapshot. It is the emergency recovery path — keep it reachable from the Quick Access Toolbar during development.

---

## 🧱 Repository structure

```text
VBA-EXCEL_UI/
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
│  └─ reformat.py                house-style reformatter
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
7. **Document platform sensitivity** — Ribbon and title bar are explicitly best effort.
