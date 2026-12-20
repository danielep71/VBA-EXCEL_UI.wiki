# 🧩 Core API

[![Members](https://img.shields.io/badge/Public_Members-13-217346?style=flat-square)](#-public-surface)
[![Compatibility](https://img.shields.io/badge/v1.0.1_calls-unchanged-2ea44f?style=flat-square)](#-backward-compatibility)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

Everything documented here lives in `M_EXCEL_UI.bas`, the public facade. The other three production modules are internal.

> [!NOTE]
> **Backward compatible since v1.0.1.** v1.1.0 added `UIWindowTargetScope`, the optional trailing `TargetScope` argument and the two snapshot `_WithResult` functions, marked 🆕 below. v1.2.0 added `UIRibbonRestorePolicy` and the optional trailing `RibbonPolicy` argument of both restore calls, marked 🆕 v1.2.0. Nothing has been removed or renamed since v1.0.1. The corrective and correctness releases v1.1.1, v1.1.2 and v1.1.3 changed behaviour and diagnostics, not signatures — so no call site needs editing. The supported surface is recorded declaration by declaration in the `[supported]` section of [`tools/public_api_manifest.txt`](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/tools/public_api_manifest.txt) and checked on every pull request. The `Public` helpers of the other three modules are project-internal and carry no compatibility promise.

---

## 📋 Public surface

### Enums

| Member | Purpose |
|---|---|
| `UIVisibility` | Tri-state per element: show, hide, leave unchanged |
| `UIWindowTargetScope` | 🆕 Which windows receive window-level changes |
| `UIRibbonRestorePolicy` | 🆕 v1.2.0 How snapshot restore treats the Ribbon |

### Selective application

| Member | Type | Diagnostics |
|---|---|---|
| `UI_SetExcelUI` | `Sub` | Immediate Window |
| `UI_SetExcelUI_WithResult` | `Function` | Structured, returned as data |

### Convenience wrappers

| Member | Meaning |
|---|---|
| `UI_HideExcelUI` | Hide every managed element |
| `UI_ShowExcelUI` | Show every managed element — **not** "restore" |

### Snapshot lifecycle

| Member | Type | Diagnostics |
|---|---|---|
| `UI_CaptureExcelUIState` | `Sub` | Immediate Window |
| `UI_CaptureExcelUIState_WithResult` | 🆕 `Function` | Structured |
| `UI_ResetExcelUIToSnapshot` | `Sub`, optional `RibbonPolicy` (🆕 v1.2.0) | Immediate Window |
| `UI_ResetExcelUIToSnapshot_WithResult` | 🆕 `Function`, optional `RibbonPolicy` (🆕 v1.2.0) | Structured |
| `UI_HasExcelUIStateSnapshot` | `Function` | — |
| `UI_ClearExcelUIStateSnapshot` | `Sub` | — |

---

## 🎚️ `UIVisibility`

```vb
Public Enum UIVisibility
    UI_LeaveUnchanged = -1     'Do not touch this UI element
    UI_Hide = 0                'Hide this UI element
    UI_Show = 1                'Show this UI element
End Enum
```

| Value | Meaning |
|---|---|
| `UI_Show` | Make the element visible |
| `UI_Hide` | Make the element hidden |
| `UI_LeaveUnchanged` | Do not read or write the element |
| *argument omitted* | Equivalent to `UI_LeaveUnchanged` |

> [!NOTE]
> The neutral member is **negative**, deliberately. An omitted optional `Boolean` defaults to `False`, which would read as an instruction to hide. Making the neutral value `-1` means a forgotten argument can never accidentally hide something.

Invalid numeric values can still reach an enum-typed parameter at runtime, so every requested value is validated before use and an out-of-range argument is reported as a failure rather than silently treated as a hide.

---

## 🎯 `UIWindowTargetScope` 🆕

```vb
Public Enum UIWindowTargetScope
    UI_TargetAllExcelWindows = 0          'Every current Excel window
    UI_TargetActiveWindow = 1             'Application.ActiveWindow only
    UI_TargetActiveWorkbookWindows = 2    'ActiveWorkbook.Windows
End Enum
```

Affects **only** Headings, Workbook Tabs and Gridlines. See **[Target Scopes](Target-Scopes)**.

---

## 🎀 `UIRibbonRestorePolicy` 🆕 v1.2.0

```vb
Public Enum UIRibbonRestorePolicy
    UI_RibbonRefuseInactiveWindow = 0
    UI_RibbonActivateCapturedWindow = 1
    UI_RibbonLeaveUnchanged = 2
End Enum
```

| Value | When the captured Ribbon window is not active at restore |
|---|---|
| `UI_RibbonRefuseInactiveWindow` *(default)* | A `Ribbon` failure; nothing is written and no window is activated — the v1.1.3 behaviour |
| `UI_RibbonActivateCapturedWindow` | The captured window is activated, the Ribbon is written, and the window that was active is activated again |
| `UI_RibbonLeaveUnchanged` | The Ribbon is not read or written, and nothing is reported for it |

Used **only** by the optional trailing `RibbonPolicy` argument of `UI_ResetExcelUIToSnapshot` and `UI_ResetExcelUIToSnapshot_WithResult` ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). Any other value is a `RibbonPolicy` failure that leaves the Ribbon alone while the other elements are still restored. The activation policy fires window and workbook activation events in your code and can report `RibbonActivate`, `Ribbon` and `RibbonFocus`. See **[Ribbon restore policies](Snapshots#ribbon-restore-policies)**.

---

## 🔧 `UI_SetExcelUI`

The primary selective entry point.

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Show, _
    ScrollBars:=UI_Hide, _
    FormulaBar:=UI_LeaveUnchanged, _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TitleBar:=UI_Hide, _
    TargetScope:=UI_TargetActiveWindow
```

- Only explicitly requested elements are touched. From v1.2.0, that includes the Workbook Tabs when only `ScrollBars` changes: Excel changes each window's tabs with the Scroll Bars, so the call writes back the tabs each window had ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)).
- Best effort: one failed element does not prevent later ones.
- Failures are logged to the Immediate Window as `ProcName failed @ Stage | Detail`.
- `ScreenUpdating` is restored only when a readback confirmed this call suppressed it; if that readback fails, nothing is restored and redraw can stay off ([#26](https://github.com/danielep71/VBA-EXCEL_UI/issues/26)).

---

## 📊 `UI_SetExcelUI_WithResult`

Same behaviour, diagnostics returned as data instead of logged.

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = UI_SetExcelUI_WithResult( _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Show, _
        Headings:=UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

If Not OK Then
    Debug.Print CStr(FailureCount) & " failure(s)"
    If IsArray(FailureList) Then
        For i = LBound(FailureList) To UBound(FailureList)
            Debug.Print FailureList(i)
        Next i
    End If
End If
```

| Output | Meaning |
|---|---|
| `True` | No failure recorded |
| `False` | One or more failures recorded |
| `FailureCount` | Number of recorded failures |
| `FailureList` | Optional 1-based `String` array, `"Stage \| Detail"` |

`FailureCount` is authoritative and `FailureList` is best effort. Both are cleared on entry. When you pass `FailureList`, read them together, and loop over the list's own bounds, never up to `FailureCount`:

| `FailureCount` | `FailureList` | Meaning |
|---|---|---|
| `0` | `Empty` | No failure was recorded |
| Greater than `0` | `Empty` | The first entry could not be allocated, so no failure is listed ([#38](https://github.com/danielep71/VBA-EXCEL_UI/issues/38)) |
| Greater than the number of entries | Array | The list could not grow; its last entry was replaced by a `Diagnostics \| failure list could not be grown; …` marker |

The marker is written in place into a slot that already exists, without copying the list ([#277](https://github.com/danielep71/VBA-EXCEL_UI/issues/277)). Composing its text still needs one short string, so under real memory exhaustion even the marker can be lost. A failed first allocation has no slot to mark, so the list stays `Empty`. The count is the reliable signal.

The second row holds only when you passed `FailureList`. When you omit it, no list is built, so an `Empty` variable then says nothing about allocation.

Declare `FailureList` as `Variant`. A variable of another type that cannot take the list, such as a `String` or a `Long`, is left as it was: the call returns `False` and counts the list it could not deliver as one more failure ([#276](https://github.com/danielep71/VBA-EXCEL_UI/issues/276)).

> [!TIP]
> `FailureList` is populated **only** when you supply the argument. Omit it if you only need the count.

**Choose this entry point when** initialization must confirm success, automated tests need deterministic failure data, or a workflow must display or persist diagnostics.

---

## 🔁 Convenience wrappers

```vb
UI_HideExcelUI    'every managed element hidden
UI_ShowExcelUI    'every managed element shown
```

> [!WARNING]
> `UI_ShowExcelUI` means **show all managed UI**. It does **not** restore a previously captured baseline. Those are deliberately separate operations — see [Snapshots](Snapshots).

Both use the default all-windows scope.

---

## 📸 Snapshot lifecycle

```vb
UI_CaptureExcelUIState          'record the current managed baseline
UI_HideExcelUI                  'constrain the shell
'   ... workflow ...
UI_ResetExcelUIToSnapshot       'give the interface back
UI_ClearExcelUIStateSnapshot    'release retained window references
```

Structured variants return the same contract as `UI_SetExcelUI_WithResult`:

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant

OK = UI_CaptureExcelUIState_WithResult(FailureCount, FailureList)
OK = UI_ResetExcelUIToSnapshot_WithResult(FailureCount, FailureList)
```

From v1.2.0, both restore calls accept an optional trailing `RibbonPolicy`:

```vb
UI_ResetExcelUIToSnapshot RibbonPolicy:=UI_RibbonActivateCapturedWindow

OK = UI_ResetExcelUIToSnapshot_WithResult( _
        FailureCount:=FailureCount, _
        FailureList:=FailureList, _
        RibbonPolicy:=UI_RibbonActivateCapturedWindow)
```

Omitted, it is `UI_RibbonRefuseInactiveWindow`, so existing calls keep the v1.1.3 behaviour. While a restore runs, a restore or capture started from one of your activation handlers returns `False` with a `RestoreInProgress` entry, and `UI_ClearExcelUIStateSnapshot` takes effect when the restore ends.

`UI_HasExcelUIStateSnapshot` reports availability, not completeness — a snapshot built from a partially readable UI still returns `True`.

> [!IMPORTANT]
> A snapshot retains a live `Window` reference per captured window. Restoring does **not** release them; only `UI_ClearExcelUIStateSnapshot`, a replacing capture, or a project reset does. See [Snapshots](Snapshots).

---

## 🛡️ Error model

- Public entry points are **fail-soft** and never raise to callers.
- Fire-and-forget procedures log; `_WithResult` procedures return data.
- One failed element does not prevent later requested elements.
- Diagnostic format: `Stage | Detail`, in insertion order.

---

## 🔒 Backward compatibility

Every v1.0.1 member is preserved with unchanged name, parameter order and default. `TargetScope` is declared **after** `FailureCount` and `FailureList` in `UI_SetExcelUI_WithResult`, so existing positional callers are unaffected. From v1.2.0, `RibbonPolicy` follows the same rule: it is the last parameter of both restore calls, after `FailureCount` and `FailureList` in `UI_ResetExcelUIToSnapshot_WithResult`, and its default is the v1.1.3 behaviour.
