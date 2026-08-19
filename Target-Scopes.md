# 🎯 Target Scopes

[![New](https://img.shields.io/badge/new_in-v1.1.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)
[![Default](https://img.shields.io/badge/default-all_windows-0969da?style=flat-square)](#-the-three-scopes)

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

## ⚠️ What targeting does *not* affect

Targeting is **window-level only**. These three elements respond to it:

- 🔢 Headings
- 📑 Workbook Tabs
- ▦ Gridlines

These five do **not**, and keep their existing scope:

| Element | Scope | Why |
|---|---|---|
| 🎀 Ribbon | Application | One Ribbon per Excel instance |
| 📊 Status Bar | Application | `Application.DisplayStatusBar` is instance-wide |
| ↕️ Scroll Bars | Application | `Application.DisplayScrollBars` is instance-wide |
| ƒ Formula Bar | Application | `Application.DisplayFormulaBar` is instance-wide |
| 🪟 Title Bar | Main window | One frame, on `Application.Hwnd` |

> [!IMPORTANT]
> Passing `TargetScope:=UI_TargetActiveWindow` alongside `Ribbon:=UI_Hide` still hides the Ribbon for the whole instance. The scope silently does not apply to it — this is by design, not a defect.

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

All three run under `Test_EXCEL_UI_RunCore` and `Test_EXCEL_UI_RunAll`.
