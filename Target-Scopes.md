# 🎯 Target Scopes

[![Added](https://img.shields.io/badge/added_in-v1.1.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)
[![Default](https://img.shields.io/badge/default-all_windows-0969da?style=flat-square)](#-the-three-scopes)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

Window targeting lets you apply window-level changes to a subset of Excel windows instead of all of them.

---

## 🧭 The three scopes

```vb
Public Enum UIWindowTargetScope
    UI_TargetAllExcelWindows = 0          'Every current Excel window
    UI_TargetActiveWindow = 1             'Application.ActiveWindow only
    UI_TargetActiveWorkbookWindows = 2    'ActiveWorkbook.Windows
End Enum
```

| Scope | Applies to | Use when |
|---|---|---|
| `UI_TargetAllExcelWindows` | Every window in `Application.Windows` | You want a consistent shell across the instance |
| `UI_TargetActiveWindow` | `Application.ActiveWindow` | Only the window in front should change |
| `UI_TargetActiveWorkbookWindows` | Every window of `ActiveWorkbook` | A workbook has multiple windows and all should match |

> [!NOTE]
> `UI_TargetAllExcelWindows` is `0` and is the default, so callers written against v1.0.1 — which pass no scope at all — keep the original behaviour exactly.

---

## ⚠️ What targeting does *not* reach

Targeting is **window-level only**. These three elements respond to it:

- 🔢 Headings
- 📑 Workbook Tabs
- ▦ Gridlines

These five do **not** — but for two quite different reasons, and the difference matters.

### Genuinely application-level

| Element | Why targeting is meaningless |
|---|---|
| 📊 Status Bar | `Application.DisplayStatusBar` is instance-wide |
| ↕️ Scroll Bars | `Application.DisplayScrollBars` is instance-wide |
| ƒ Formula Bar | `Application.DisplayFormulaBar` is instance-wide |

One state exists. There is nothing to select between.

Excel also changes each window's Workbook Tabs when the Scroll Bars change. From v1.2.0, the API writes back the Workbook Tabs each window had, so a call that changes only the Scroll Bars leaves the sheet tabs as they were ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)).

### Per-window, but unaddressable

| Element | Why targeting cannot be applied |
|---|---|
| 🎀 Ribbon | Per workbook window, but no Ribbon API accepts a window argument |
| 🪟 Title Bar | Per workbook window, and the API *does* accept a handle — but the caller has no way to name a window through `TargetScope` |

> [!IMPORTANT]
> These two are **not** application-wide. Modern Excel uses the Single Document Interface, in which every workbook window has its own Ribbon and its own frame. Both act on **whichever window is active** when the call is made.
>
> Passing `TargetScope:=UI_TargetActiveWindow` alongside `Ribbon:=UI_Hide` therefore does not extend the Ribbon change to other windows, and passing `UI_TargetAllExcelWindows` does not apply it to all of them. The scope silently does not apply to the Ribbon at all — the active window is what changes, either way.

**Measured, not assumed.** Hiding the Ribbon with window A active leaves A hidden and B visible; showing it with B active leaves A still hidden. See [RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md).

> [!TIP]
> To give several windows the same Ribbon or title-bar state, activate each in turn and call `UI_SetExcelUI` for each. There is no shortcut, because Excel provides none. Snapshot restore is the one place the component does the activation for you, and only when you ask: from v1.2.0, `RibbonPolicy:=UI_RibbonActivateCapturedWindow` activates the captured window for the Ribbon write and then returns focus. See [Ribbon restore policies](Snapshots#ribbon-restore-policies).

---

## 💡 Usage

Both selective entry points accept it as an **optional trailing argument**:

```vb
'Dim only the active window's worksheet aids
UI_SetExcelUI _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TargetScope:=UI_TargetActiveWindow
```

```vb
'Every window of the active workbook, with diagnostics
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant

OK = UI_SetExcelUI_WithResult( _
        Gridlines:=UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList, _
        TargetScope:=UI_TargetActiveWorkbookWindows)
```

> [!TIP]
> Always use **named arguments**. In `UI_SetExcelUI_WithResult`, `TargetScope` is the eleventh parameter, declared after `FailureCount` and `FailureList` specifically so v1.0.1 positional callers stay valid.

---

## 🚫 Failure behaviour

| Situation | Result |
|---|---|
| `UI_TargetActiveWindow` with no active window | `TargetScope \| active Excel window is unavailable` |
| `UI_TargetActiveWorkbookWindows` with no active workbook | `TargetScope \| active workbook is unavailable` |
| Value outside the enum | `TargetScope \| invalid UIWindowTargetScope value: <n>` |

In all three cases the **application-level and title-bar work still proceeds**. Only the window-level portion is skipped, and the failure is recorded in insertion order.

```text
TargetScope | invalid UIWindowTargetScope value: 999
```

This mirrors the tri-state validation policy: an invalid value is reported, not silently coerced.

---

## 🧪 Coverage

| Case | Validates |
|---|---|
| `TST_Case_TargetScope_ActiveWindow` | Only the active window changed |
| `TST_Case_TargetScope_ActiveWorkbookWindows` | Only that workbook's windows changed |
| `TST_Case_TargetScope_InvalidValue` | Invalid scope reported while application-level work continued |

All three run under `Test_EXCEL_UI_RunCore`, `Test_EXCEL_UI_RunAll` and `Test_EXCEL_UI_RunReleaseCertification`. See [Regression Tests](Regression-Tests).
