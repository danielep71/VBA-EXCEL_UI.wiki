# 🖼️ Demo Workbook

[![Modules](https://img.shields.io/badge/Import-6_modules-c2185b?style=flat-square)](#-quick-start)
[![Sheet](https://img.shields.io/badge/Sheet-DEMO__UI-217346?style=flat-square)](#%EF%B8%8F-destructive-rebuild)
[![Distribution](https://img.shields.io/badge/Workbook-Release_asset-6f42c1?style=flat-square)](#-where-the-workbook-lives)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

A clickable worksheet showcase for the core API, built by `M_EXCEL_UI_DEMO.bas` with helpers from `M_DEMO_BUILDER.bas`. The demo sheet, `DEMO_UI`, shows each feature of the API on one page.

---

## 📦 Where the workbook lives

> [!IMPORTANT]
> The macro-enabled demo workbook is **not** version-controlled. Only the demo *source modules* are in the repository. A tested workbook is published as a **GitHub Release asset**, named for the tag it was built from: `EXCEL_UI_DEMO_v<major>.<minor>.<patch>.xlsm`.

Releases v1.1.0, v1.1.1 and v1.1.2 each carry their workbook; v1.1.3 carries none. From v1.2.0, the workbook is built from the tag with `tools\Build-EXCEL_UI-Demo.cmd`, which creates the demo sheet described below and checks the saved file, as [RELEASING.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md) describes.

> [!NOTE]
> The workbooks of v1.1.0, v1.1.1 and v1.1.2 predate the demo sheet described here, and their control wiring does not match it. Use the workbook of the release you install, or build one yourself. The [Examples](Examples) page remains the reference for the API.

---

## 🏗️ Building the workbook

On Windows with Excel, from a clean checkout of the tag:

```powershell
git checkout vX.Y.Z
.\tools\Build-EXCEL_UI-Demo.cmd
```

It needs no key press and no click. It needs Python 3.11 or later, and it stops when **Trust access to the VBA project object model** is off. It:

1. refuses a working tree with changes, and names the workbook `EXCEL_UI_DEMO_vX.Y.Z.xlsm` when a `vX.Y.Z` tag points at the commit, otherwise after the commit, which is not a release build;
2. creates the workbook with `tools\Sync-EXCEL_UI-VBA.ps1 -Mode Demo -NewWorkbook`, compiles it, runs `Demo_CreateDemoSheet` and saves it;
3. checks the saved file: the exported VBA matches the source of the commit, every document module holds only `Option Explicit`, every `OnAction` names a public parameterless `Sub` of the demo, and no module holds an `Auto_Open` procedure;
4. reopens it with macros enabled, runs no macro, and checks that the demo sheet shows the check boxes and the **LAST RESULT** text it was saved with and that the file is unchanged;
5. writes `<workbook>.sha256` and `build.json` to a new folder next to the checkout.

Only the Excel instances the script starts have their macro security lowered; the Trust Center, the registry and the Trusted Locations are left as they are. A build that does not end in a pass must not be published.

---

## 🚀 Quick start

To build the sheet by hand instead, import the four `src/` modules, then the two demo modules, into one project:

```text
src/M_EXCEL_UI_RUNTIME.bas
src/M_EXCEL_UI_TITLEBAR.bas
src/M_EXCEL_UI_SNAPSHOT.bas
src/M_EXCEL_UI.bas
demo/M_EXCEL_UI_DEMO.bas
demo/M_DEMO_BUILDER.bas
```

`demo/M_DEMO_CLEANUP_TESTS.bas` is the demo's optional check harness (`Demo_Test_RunCleanupChecks`, `Demo_Test_RunSelectorChecks`); `tools\Sync-EXCEL_UI-VBA.cmd` imports all three demo modules in its demo configuration.

Compile, then run:

```vb
Demo_CreateDemoSheet
```

> [!NOTE]
> The four `src/` modules are required. The demo calls the public API and will not compile without them — see [Installation](Installation).

---

## 🧠 The demo sheet

| Area | What it does |
|---|---|
| ☑️ Check boxes | Only the **selection** for the next **SHOW SELECTED UI** or **HIDE SELECTED UI**. An unchecked element is left unchanged. Only **SELECT ALL**, **CLEAR ALL** and **RESET SHEET** change them |
| 👁️ **NOW** column | The current state of each element, read from the active window: `Visible`, `Hidden` or `Unknown`. **REFRESH STATE** reads it again; it never changes the check boxes |
| 🎛️ Preset views | **KIOSK**, **ANALYST** and **MINIMAL** apply a complete view of all eight elements and leave the check boxes alone. **SHOW ALL UI** shows every element in every window |
| 🎯 **Target scope** | Chooses the windows that SHOW, HIDE and the views reach for Headings, Workbook Tabs and Gridlines: *All windows*, *Active window* or *Active workbook windows* |
| 🎀 **Ribbon restore** | Chooses the `RibbonPolicy` of **RESTORE STATE**: *Refuse inactive window*, *Activate captured window* or *Leave Ribbon unchanged*. See [Ribbon restore policies](Snapshots#ribbon-restore-policies) |
| 📸 Snapshot | **CAPTURE STATE**, **RESTORE STATE** and **CLEAR SNAPSHOT** drive the snapshot |
| 🧾 **LAST RESULT** | The outcome of the last action. A failure lists each entry the API returned, so a partial result never looks like a success |

> [!TIP]
> A checked box means **"include this element in the next SHOW or HIDE"** — not "this element is currently visible". The **NOW** column says what is visible.

The preset views apply these states:

| View | Ribbon | Status Bar | Scroll Bars | Formula Bar | Headings | Workbook Tabs | Gridlines | Title Bar |
|---|:---:|:---:|:---:|:---:|:---:|:---:|:---:|:---:|
| **KIOSK** | Hide | Hide | Hide | Hide | Hide | Hide | Hide | Hide |
| **ANALYST** | Hide | Show | Show | Show | Show | Show | Show | Show |
| **MINIMAL** | Hide | Show | Show | Hide | Hide | Hide | Hide | Show |
| **SHOW ALL UI** | Show | Show | Show | Show | Show | Show | Show | Show |

Opening a saved demo workbook runs no macro and keeps the saved selection: `ThisWorkbook` holds no code.

---

## 🎛️ Public demo procedures

| Procedure | Button | Action |
|---|---|---|
| `Demo_CreateDemoSheet` | **RESET SHEET** | Build or rebuild the `DEMO_UI` sheet; the selection starts empty |
| `Demo_ShowSelectedUI` | **SHOW SELECTED UI** | Show the checked elements under the chosen target scope |
| `Demo_HideSelectedUI` | **HIDE SELECTED UI** | Hide the checked elements under the chosen target scope |
| `Demo_SelectAllUI` | **SELECT ALL** | Check every element |
| `Demo_ClearAllUI` | **CLEAR ALL** | Uncheck every element |
| `Demo_PresetKiosk` | **KIOSK** | Apply the kiosk view |
| `Demo_PresetAnalyst` | **ANALYST** | Apply the analyst view |
| `Demo_PresetMinimal` | **MINIMAL** | Apply the minimal view |
| `Demo_ShowAllUI` | **SHOW ALL UI** | Show every element in every window; needs no snapshot |
| `Demo_RefreshUIState` | **REFRESH STATE** | Read the current state into the **NOW** column |
| `Demo_CaptureUIState` | **CAPTURE STATE** | Capture the managed baseline |
| `Demo_ResetUIToCapturedState` | **RESTORE STATE** | Restore the captured baseline with the chosen Ribbon policy |
| `Demo_ClearSnapshot` | **CLEAR SNAPSHOT** | Discard the snapshot |
| `Demo_LastResultText` | — | Return the **LAST RESULT** text, for the demo checks |

v1.2.0 renamed **RESET STATE** to **RESTORE STATE**, replaced **SYNC CHECKBOXES** and `Demo_SyncCheckBoxesToUI` with **REFRESH STATE** and `Demo_RefreshUIState`, and added **CLEAR SNAPSHOT** and **SHOW ALL UI** ([#22](https://github.com/danielep71/VBA-EXCEL_UI/issues/22)).

---

## ☑️ Check box names

| Application | Active window | Window (targetable) |
|---|---|---|
| `chkStatusBar` | `chkRibbon` | `chkHeadings` |
| `chkScrollBars` | `chkTitleBar` | `chkWorkbookTabs` |
| `chkFormulaBar` | | `chkGridlines` |

The names follow each element's production scope. On the sheet, `chkRibbon` sits in the **APPLICATION LEVEL UI** section and `chkTitleBar` in the **WINDOW LEVEL UI** section. Both Forms and ActiveX check boxes are supported when reading and writing; a check box that cannot be read leaves its element unchanged.

---

## ⚠️ Destructive rebuild

`Demo_CreateDemoSheet` performs a **destructive rebuild** of the `DEMO_UI` worksheet and clears the selection. Do not store unrelated data there.

---

## 🔍 Scope note

The **NOW** column describes one window: the window active when the refresh starts. When another window becomes active during the read, the cells of the window-dependent elements read `Unknown` rather than mixing two windows. The API itself can target all windows, the active window, or the active workbook's windows — see [Target Scopes](Target-Scopes).

---

## 🎯 Intended use

The demo exists for interactive validation, presentation and exploration, and is not part of the supported API. **Production orchestration should call the core API directly**, not route through demo procedures.
