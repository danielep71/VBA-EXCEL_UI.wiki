# 🖼️ Demo Workbook

[![Modules](https://img.shields.io/badge/Import-6_modules-c2185b?style=flat-square)](#-quick-start)
[![Sheet](https://img.shields.io/badge/Sheet-DEMO__UI-217346?style=flat-square)](#%EF%B8%8F-destructive-rebuild)
[![Distribution](https://img.shields.io/badge/Workbook-Release_asset-6f42c1?style=flat-square)](#-where-the-workbook-lives)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.1.2-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

A clickable worksheet showcase for the core API, built by `M_EXCEL_UI_DEMO.bas` with helpers from `M_DEMO_BUILDER.bas`.

---

## 📦 Where the workbook lives

> [!IMPORTANT]
> The macro-enabled demo workbook is **not** version-controlled. Only the demo *source modules* are in the repository. Tested workbooks are published as **GitHub Release assets**.

To use the demo, you either download the release asset or build it yourself from the source modules.

---

## 🚀 Quick start

Import **all six** modules into one project:

```text
src/M_EXCEL_UI_RUNTIME.bas
src/M_EXCEL_UI_TITLEBAR.bas
src/M_EXCEL_UI_SNAPSHOT.bas
src/M_EXCEL_UI.bas
demo/M_EXCEL_UI_DEMO.bas
demo/M_DEMO_BUILDER.bas
```

Compile, then run:

```vb
Demo_CreateDemoSheet
```

> [!NOTE]
> The four `src/` modules are required. The demo calls the public API and will not compile without them — see [Installation](Installation).

---

## 🎛️ Public demo procedures

| Procedure | Action |
|---|---|
| `Demo_CreateDemoSheet` | Build or rebuild the `DEMO_UI` sheet |
| `Demo_ShowSelectedUI` | Show the checked elements |
| `Demo_HideSelectedUI` | Hide the checked elements |
| `Demo_SyncCheckBoxesToUI` | Read current UI state back into the check boxes |
| `Demo_SelectAllUI` | Check everything |
| `Demo_ClearAllUI` | Uncheck everything |
| `Demo_PresetKiosk` | Kiosk selection profile |
| `Demo_PresetAnalyst` | Analyst selection profile |
| `Demo_PresetMinimal` | Minimal selection profile |

> [!WARNING]
> **The preset controls are known not to work** in the published demo workbook, and the demo does not yet exercise the v1.1.0 or v1.1.1 headline features — window targeting, structured `*_WithResult` diagnostics, the snapshot lifecycle, or multi-window behaviour.
>
> A rebuilt demo is scheduled for v1.2.0. Until then, the [Examples](Examples) page is the accurate reference for what the component does.
| `Demo_CaptureUIState` | Capture the managed baseline |
| `Demo_ResetUIToCapturedState` | Restore the captured baseline |

---

## ☑️ Check box names

| Application-level | Window-level |
|---|---|
| `chkRibbon` | `chkHeadings` |
| `chkStatusBar` | `chkWorkbookTabs` |
| `chkScrollBars` | `chkGridlines` |
| `chkFormulaBar` | `chkTitleBar` |

Both Forms and ActiveX check boxes are supported when reading and writing.

---

## 🧠 Demo semantics

> [!TIP]
> A checked box means **"include this element in the next action"** — not "this element is currently visible".

| State | Meaning |
|---|---|
| ☑️ Checked | Selected for the next **SHOW** or **HIDE** |
| ☐ Unchecked | Leave unchanged |

**SYNC CHECKBOXES** is the action that reads the live UI and marks currently visible elements as checked — useful for seeing where you are before deciding what to change.

---

## ⚠️ Destructive rebuild

`Demo_CreateDemoSheet` performs a **destructive rebuild** of the `DEMO_UI` worksheet. Do not store unrelated data there.

---

## 🔍 Scope note

The demo's window-level sync reads from `ActiveWindow`. The underlying API can target all windows, the active window, or the active workbook's windows — see [Target Scopes](Target-Scopes).

---

## 🎯 Intended use

The demo exists for interactive validation, presentation and exploration. **Production orchestration should call the core API directly**, not route through demo procedures.
