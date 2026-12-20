# 📦 Installation

[![Modules](https://img.shields.io/badge/Required_Modules-4-c2185b?style=flat-square)](#-required-production-modules)
[![Optional](https://img.shields.io/badge/Optional-demo_%2B_tests-6f42c1?style=flat-square)](#-optional-modules)
[![Dependencies](https://img.shields.io/badge/External_Dependencies-none-2ea44f?style=flat-square)](#-no-external-dependencies)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

> [!IMPORTANT]
> **The component ships as a four-module production package.** Importing only `M_EXCEL_UI.bas` is not a valid installation and will fail to compile with *Sub or Function not defined*.

> [!NOTE]
> **Current release boundaries.** v1.2.0 keeps every v1.1.3 correction. It adds the optional `RibbonPolicy` of snapshot restore ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)) and stops a Scroll Bars change from changing the Workbook Tabs ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)). The final v1.2.0 head is certified on Excel before the tag ([#373](https://github.com/danielep71/VBA-EXCEL_UI/issues/373)); the release evidence names the Excel build and bitness. See [Current release boundaries](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#current-release-boundaries).

> [!IMPORTANT]
> In v1.1.2, the frame registry treated equal owned style bits as proof of a window's identity, so a recycled handle could reuse stale frame state, and a show re-applied any non-zero baseline, even one without a caption. From v1.1.3, each registry entry retains the Excel `Window` that owns its handle. A title bar counts as visible only when the complete `WS_CAPTION` mask (`WS_BORDER` and `WS_DLGFRAME`) is set, and a show reports success only when it reads that mask back. See [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes).

---

## 🧭 Support baseline

Desktop Microsoft Excel for Windows, VBA7, 64-bit Office. I certify releases on 64-bit Office only. I have no 32-bit host, so the 32-bit WinAPI declarations are kept and checked statically, but 32-bit Office is not certified ([#51](https://github.com/danielep71/VBA-EXCEL_UI/issues/51)). Excel for macOS, Excel for the web and non-Excel VBA hosts are not supported.

---

## 🧩 Required production modules

All four, into the same VBA project:

```text
src/M_EXCEL_UI_RUNTIME.bas     ← import first
src/M_EXCEL_UI_TITLEBAR.bas
src/M_EXCEL_UI_SNAPSHOT.bas
src/M_EXCEL_UI.bas             ← import last
```

| Module | Owns | Public API |
|---|---|:---:|
| `M_EXCEL_UI` | The documented `UI_…` facade | ✅ |
| `M_EXCEL_UI_RUNTIME` | Result buffers, diagnostics, property access, quiet-update scope | — |
| `M_EXCEL_UI_SNAPSHOT` | Snapshot state, retained window identities, capture and restore | — |
| `M_EXCEL_UI_TITLEBAR` | WinAPI declarations, owned style bits, frame refresh | test seam only |

> [!TIP]
> Import the modules in the order above, as `INSTALLATION.md` requires. VBA resolves names at compile time, so the order mainly matches the dependency direction and makes a partial import obvious sooner.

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

The graph is deliberately acyclic. `M_EXCEL_UI_RUNTIME` and `M_EXCEL_UI_TITLEBAR` have **no project-module dependency**, which is why `M_EXCEL_UI_TITLEBAR` carries its own error-text builder rather than calling the runtime one.

---

## 🧪 Optional modules

| Purpose | Modules (import in this order, after the four `src/` modules) |
|---|---|
| Regression and certification | `test/M_EXCEL_UI_TEST_HARNESS.bas`, `test/M_EXCEL_UI_TEST_RUNTIME.bas`, `test/M_EXCEL_UI_TEST_SNAPSHOT.bas`, `test/M_EXCEL_UI_TEST_TITLEBAR.bas`, `test/M_EXCEL_UI_TEST_ACHIEVED.bas`, `test/M_EXCEL_UI_TEST_CERTIFICATION.bas` |
| Interactive demo | `demo/M_EXCEL_UI_DEMO.bas`, `demo/M_DEMO_BUILDER.bas`, and `demo/M_DEMO_CLEANUP_TESTS.bas` (the demo's cleanup harness) |

Both sets are optional. Neither is required by production code. Import all six test modules from the same tag or commit as the production modules.

---

## 🚀 Fresh installation

1. Open the VBA editor — <kbd>Alt</kbd>+<kbd>F11</kbd>
2. **File → Import File…** for each of the four `src/` modules
3. **Debug → Compile VBAProject**
4. Verify:

```vb
Debug.Print UI_HasExcelUIStateSnapshot   'expect False
UI_ShowExcelUI                           'expect no error
```

5. With the six test modules imported from the same tag or commit, certify the installation:

```vb
Test_EXCEL_UI_RunReleaseCertification
```

```text
RESULT: PASS | COMPLETE | units=6 failed=0 skipped=0 cleanup=OK
```

Treat any incomplete, skipped, failed or cleanup-failed run as not passing. If the workbook should not keep test code, record the result, remove the test modules, recompile and repeat the check in step 4.

> [!WARNING]
> The certification runner creates and closes temporary workbooks and toggles every managed element. Save unsaved work first, and run it in a controlled Excel instance.

---

## ⬆️ Upgrading from v1.0.1

The single-module installation must be **replaced**, not supplemented:

1. Remove the existing `M_EXCEL_UI` module from the project.
2. Import all four `src/` modules.
3. Recompile.

> [!NOTE]
> No call site needs editing. Every public procedure, enum member, parameter order and default from v1.0.1 is preserved; v1.1.0 and v1.2.0 only added members and optional trailing parameters. Some behaviour is newly observable, though — for example a `TitleBar` or `Ribbon` failure where an earlier build wrote to the wrong window, or a shorter or `Empty` `FailureList`. Review the upgrade notes below and re-validate: a clean compile does not prove that nothing changed.

---

## ⬆️ Upgrading from v1.1.3

Replace **all four** `src/` modules together and recompile. No call site needs editing: `RibbonPolicy` is an optional trailing parameter of `UI_ResetExcelUIToSnapshot` and `UI_ResetExcelUIToSnapshot_WithResult`, and its default, `UI_RibbonRefuseInactiveWindow`, is the v1.1.3 behaviour. The new public enum `UIRibbonRestorePolicy` holds its values. If you validate with the test modules, import all six from the same tag.

| Change | What you may see |
|---|---|
| Scroll Bars keep the Workbook Tabs | A call that changes only the Scroll Bars leaves each window's sheet tabs as they were, where v1.1.3 showed or hid them too. A failed write-back is reported as `WorkbookTabs [<window>]` ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)) |
| Opt-in Ribbon activation | Only when you pass `RibbonPolicy:=UI_RibbonActivateCapturedWindow`: restore activates the captured window and returns focus, which fires `Workbook_WindowActivate` and `Workbook_WindowDeactivate` in your code twice, and can report `RibbonActivate` or `RibbonFocus` ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)) |
| Re-entry guard | A restore or capture called from an event handler while a restore runs returns `False` with a `RestoreInProgress` entry, and a clear takes effect when the restore ends |

See [Ribbon restore policies](Snapshots#ribbon-restore-policies) and the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).

---

## ⬆️ Upgrading from v1.1.2

Replace **all four** `src/` modules together and recompile. The supported API is unchanged. If you validate with the test modules, remove `M_EXCEL_UI_REGRESSION_TESTS` first: the six test modules replace it and declare the same runners, so the project does not compile while both are present.

Some behaviour becomes newly observable:

| Change | What you may see |
|---|---|
| Ribbon restore fails closed | A `Ribbon` failure on restore when the captured window is closed or not active. Nothing is written and no window is activated |
| Title-bar identity | A `TitleBar` failure (`captured title-bar Window/hWnd identity no longer matches`) where v1.1.2 could reach a frame it could not identify |
| Active-frame check | `UI_SetExcelUI`, `UI_HideExcelUI`, `UI_ShowExcelUI` and capture report `TitleBar` with `no active Excel Window is available` or `the active Excel Window is not the active native frame` instead of writing to a frame they cannot pair |
| Verified show | A show that does not leave a complete caption reports `TitleBar` (`title-bar show did not produce a visible caption`) instead of success |
| WinAPI diagnostics | Title-bar failure text names the API, the operation, `LastDllError` and the window handle |
| Quiet-update readback | When the readback after suppressing `ScreenUpdating` fails, the component owns nothing and restores nothing, so redraw can stay off ([#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)) |
| `FailureList` type | A `FailureList` variable that cannot take the list, such as a `String` or a `Long`, is left as it was; the call returns `False` and counts one more failure instead of looping ([#276](https://github.com/danielep71/VBA-EXCEL_UI/issues/276)) |

None requires a code change, except declaring `FailureList` as `Variant` where it is not. Re-validate after upgrading: a clean compile does not prove that nothing changed.

---

## ⬆️ Upgrading from v1.1.1

Replace **all four** `src/` modules together and recompile. The public API is unchanged and no call site needs editing.

One behaviour becomes newly observable:

| Change | What you may see |
|---|---|
| Provable frame state | While the component holds a frame hidden, a frame change made by Excel or another add-in discards the stored baseline. A later show adopts the live frame rather than restoring the one captured before the hide. |

From inside the component that case cannot be told apart from a window handle Windows has issued to a different window, and applying a stale baseline to an unrelated window is the worse failure. Described in the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).

---

## ⬆️ Upgrading from v1.1.0

Replace **all four** `src/` modules together and recompile. The public API is unchanged, but the boundaries between the modules changed at v1.1.0 and a project holding a mixture of versions will not compile.

Two behaviours become newly observable:

| Change | What you may see |
|---|---|
| Identity-safe title bar | A `TitleBar` failure where the previous build silently wrote to whichever window was active |
| Best-effort failure list | `FailureList` may hold fewer entries than `FailureCount` under memory pressure. A `Diagnostics` marker replaces the last entry when the list cannot grow; when the first entry cannot be allocated, the list stays `Empty` |

Neither requires a code change. Both are described in the [changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).

---

## ⚙️ Module settings

All production modules use:

```vb
Option Explicit
Option Private Module
```

`Option Private Module` keeps members available inside the containing VBA project while preventing cross-project automation exposure. The `Public` enums remain usable throughout your project.

---

## 🧯 Common problems

| Symptom | Cause | Fix |
|---|---|---|
| *Sub or Function not defined* | Partial import | Import all four `src/` modules |
| *Ambiguous name detected* | Module imported twice | Remove duplicates, re-import once |
| *Expected module name differs* | Renamed file | The `Attribute VB_Name` line wins; keep filenames matching |
| *Compile error on `LongPtr`* | Pre-VBA7 host | Not supported: the component requires VBA7 on 64-bit Office |
| Excel UI left hidden after an interrupted test | Project reset mid-run | Run `UI_ShowExcelUI` |
| Certification refuses to start | A snapshot already exists | `UI_ClearExcelUIStateSnapshot`, then retry |
| `TitleBar` failure on restore | The captured window has closed, or its retained `Window` no longer responds or reports another handle | Expected: nothing was written. Capture again, or use `UI_ShowExcelUI` |
| `Ribbon` failure on restore | The captured window is closed, or not the active window under the default `RibbonPolicy` | Expected: nothing was written and no window was activated. Activate the captured window and restore again, pass `RibbonPolicy:=UI_RibbonActivateCapturedWindow` (from v1.2.0), or set the Ribbon with `UI_SetExcelUI` |

---

## 🚫 No external dependencies

No installer. No COM add-in. No third-party DLL. No non-standard VBA reference. No package manager.

---

## 📄 Canonical reference

The authoritative installation document is [`INSTALLATION.md`](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md) in the repository, which additionally covers the current release boundaries, validation evidence, snapshot lifetime, troubleshooting, removal, and security and privacy.
