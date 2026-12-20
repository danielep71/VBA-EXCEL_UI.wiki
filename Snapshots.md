# 📸 Snapshots

[![Identity](https://img.shields.io/badge/matching-object_identity-217346?style=flat-square)](#-identity-model)
[![Storage](https://img.shields.io/badge/storage-in--memory_only-d97706?style=flat-square)](#%EF%B8%8F-lifetime)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

A snapshot records the current managed UI so it can be given back later — the interface the user actually had, rather than a generic show-everything state.

---

## 🔄 Lifecycle

```vb
UI_CaptureExcelUIState          'record
UI_HideExcelUI                  'constrain
'   ... workflow ...
UI_ResetExcelUIToSnapshot       'give back
UI_ClearExcelUIStateSnapshot    'release
```

| Call | Effect |
|---|---|
| `UI_CaptureExcelUIState` | Replaces any prior snapshot |
| `UI_ResetExcelUIToSnapshot` | Restores, and **retains** the snapshot so it can be replayed. From v1.2.0 it takes an optional `RibbonPolicy` |
| `UI_HasExcelUIStateSnapshot` | Reports availability, not completeness |
| `UI_ClearExcelUIStateSnapshot` | Discards state and releases retained window references |

Structured variants return `Boolean` + `FailureCount` + ordered `FailureList`:

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant

OK = UI_CaptureExcelUIState_WithResult(FailureCount, FailureList)
```

Both restore calls take an optional trailing `RibbonPolicy` from v1.2.0. Its default keeps the earlier behaviour; see [Ribbon restore policies](#ribbon-restore-policies).

---

## 🔒 Identity model

Window state is keyed by the **captured `Window` object**, never by position in `Application.Windows`, and never by caption, workbook name or `hWnd`.

Re-enumerating `Application.Windows` can return a *different* COM wrapper for the same live window, so comparing a fresh wrapper against the retained one with `Is` can reject a window that is perfectly alive. The retained reference is therefore authoritative, subject to a liveness probe.

| Situation | Behaviour |
|---|---|
| Windows reordered | ✅ Restore correctly — position is never used |
| Window opened after capture | ➖ Left unchanged — nothing was captured for it |
| Captured window closed | ⚠️ Reported and skipped |
| Window recreated at the same index | 🛡️ **Never** receives the old window's state |

That last row is the point of the design. Index-based restoration would silently apply one window's captured state to an unrelated replacement.

```text
WindowIdentity [Book1 :: Book1] | captured window is no longer open or usable; no state was applied
```

---

## 🪟 The title bar has its own identity

The title bar is not a `Window` property. It lives on the **top-level operating system window**, and under the Single Document Interface each workbook window has one of its own. `Application.Hwnd` reports whichever is active when it is read.

A snapshot storing only a Boolean and re-reading `Application.Hwnd` on restore would therefore apply one window's captured frame to another — and report success. The frame is consequently captured **with its identity**:

| Retained | Purpose |
|---|---|
| `Hwnd` | Addresses the frame — the only thing that can be written through |
| `Window` | The Excel `Window` the handle was read from. Restore requires it to respond and to report the captured handle |
| Label | Diagnostics only, never used for matching |

In v1.1.2, the retained `Window` and the native handle were checked separately, so nothing proved that they still formed the captured pair. From v1.1.3, capture reads the handle from the captured `Window` itself (`Window.hWnd`), and restore writes nothing and reports a `TitleBar` failure in each of these cases ([#45](https://github.com/danielep71/VBA-EXCEL_UI/issues/45)):

| Failure text | Cause |
|---|---|
| `captured title-bar window is no longer open` | The handle no longer names a window |
| `captured title-bar window is no longer open or usable` | The retained `Window` does not respond |
| `captured title-bar Window/hWnd identity no longer matches` | The retained `Window` reports another handle |

```text
TitleBar | captured title-bar window is no longer open; no state was applied
```

There is deliberately no path on which verification fails and a write still proceeds.

> [!NOTE]
> In v1.1.2, when Excel exposed no active `Window` at capture time, the handle was retained alone. From v1.1.3, when Excel exposes no active `Window`, or the active `Window` and `Application.Hwnd` disagree, capture records a `TitleBar` failure and leaves the title bar out of the snapshot. Restore then does not touch the title bar. A handle is never retained alone.

---

## 🎀 The Ribbon is the exception

One managed element is **not** identity-safe, and it is worth knowing before you rely on a snapshot.

Ribbon visibility is per workbook window, but every mechanism Excel exposes acts on the **active** window and none accepts a window argument:

```text
CommandBars("Ribbon").Visible                     no window argument
ExecuteExcel4Macro("Show.TOOLBAR(""Ribbon"",…)")  no window argument
```

In v1.1.2, a snapshot captured while window A was active, restored while window B was active, applied A's captured Ribbon value to **B**:

```text
captured from  A  (Ribbon visible)
restored to    B  (active at restore time)
A              still hidden, never restored
result         success
```

From v1.1.3, capture records the window the Ribbon was read from, and restore checks it first ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23)):

```text
Ribbon | captured Ribbon window is not the active window; the Ribbon acts only on the active window, so no state was applied and no window was activated | <window>
```

Restore also refuses, writing nothing, when the captured window is closed or unusable, or when no Excel window is active.

That fail-closed restore is still the default. From v1.2.0, you can opt in to restoring the Ribbon from any window by letting restore activate the captured window and then return focus ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)).

### Ribbon restore policies

The optional `RibbonPolicy` argument of both restore calls decides what happens to the Ribbon:

| Policy | When the captured window is not active |
|---|---|
| `UI_RibbonRefuseInactiveWindow` *(default)* | A `Ribbon` failure; nothing is written and no window is activated |
| `UI_RibbonActivateCapturedWindow` | The captured window is activated, the Ribbon is written, and the window that was active is activated again |
| `UI_RibbonLeaveUnchanged` | The Ribbon is not read or written, and nothing is reported for it |

Under every policy a captured window that has closed is a `Ribbon` failure, and nothing is activated. Any other value is a `RibbonPolicy` failure: the Ribbon is left alone and the other elements are still restored.

```vb
OK = UI_ResetExcelUIToSnapshot_WithResult( _
        FailureCount:=FailureCount, _
        FailureList:=FailureList, _
        RibbonPolicy:=UI_RibbonActivateCapturedWindow)
```

The activation policy proves each step by the window's handle, never by caption or position:

1. It checks that the captured window is still open and still reports the captured `Window.hWnd`.
2. It records the active window and its handle.
3. It activates the captured window and checks that it became active. If it did not, it reports `RibbonActivate` and writes nothing.
4. It writes the Ribbon, and reports `Ribbon` if the write fails.
5. If focus moved, it checks that the window that was active is still open with the same handle, activates it and checks that it became active. Otherwise it reports `RibbonFocus` and leaves focus where it is.

The failures appear in that order in the result, before the application-level and window-level elements. The policy runs inside the restore's quiet-update scope, after the title bar. When no window was active before the restore, focus stays on the captured window.

> [!WARNING]
> Activation is visible. It fires `Workbook_WindowActivate` and `Workbook_WindowDeactivate` in your code twice, once for the captured window and once for the return, and it does not change `Application.EnableEvents`.
>
> A handler that runs during the restore cannot change the snapshot being restored. A restore or capture call from the handler returns `False` with a `RestoreInProgress` entry, and the capture keeps the existing snapshot. `UI_ClearExcelUIStateSnapshot` takes effect when the restore ends.
>
> Measurements and reasoning: [RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md).

**Without the activation policy:** activate the captured window and restore again, or set the Ribbon with `UI_SetExcelUI Ribbon:=…` with each window active in turn.

---

## 🧩 Per-element `Known` flags

Every captured element carries a flag recording whether its value was actually readable:

| Element | Flag | Restored when |
|---|---|---|
| Ribbon | `Known` | readable at capture, with an active Excel window that stayed active during the read |
| Status Bar | `Known` | readable at capture |
| Scroll Bars | `Known` | readable at capture |
| Formula Bar | `Known` | readable at capture |
| Title Bar | `Known` | readable at capture |
| Headings / Tabs / Gridlines | `Known` per window | readable at capture |

> [!IMPORTANT]
> Restore **never** writes a value that was not successfully captured. A partial capture is still a usable snapshot; the elements that could not be read are left alone rather than being set to a default.

A capture that cannot read one element records an ordered failure and continues. Only a genuinely unexpected error discards the partial snapshot, so no caller can restore from a half-built baseline.

---

## ⏱️ Lifetime

Snapshot state lives in **module memory only**. It is lost when:

- Excel closes;
- the host workbook or add-in unloads;
- the VBA project resets, including from code editing or an unhandled error.

> [!WARNING]
> This is not durable recovery across sessions. If a workflow must survive an Excel restart, persist your own state.

### Retained window references

A snapshot holds a live `Window` reference per captured window, plus one for the captured title-bar frame and, from v1.1.3, one for the window the Ribbon was read from. That retention is what makes identity matching possible — and it creates an ownership obligation.

Those references are released only by:

- `UI_ClearExcelUIStateSnapshot`;
- a replacing capture;
- a project reset or Excel closing.

**Restoring does not release them.** `UI_ResetExcelUIToSnapshot` deliberately retains the snapshot so it can be replayed.

```vb
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    UI_ResetExcelUIToSnapshot
    UI_ClearExcelUIStateSnapshot
End Sub
```

Holding `Window` references past the lifetime of their workbook can delay workbook and window teardown, and a stale snapshot can make old state look current. Clear it as soon as you no longer need to retry or inspect it. A closed captured window is detected and skipped on restore.

There is one snapshot slot per VBA project, and a new capture replaces it, so code sharing a project must agree on who owns it. Call `UI_HasExcelUIStateSnapshot` before any helper that might replace it. The destructive test runners refuse to run while a snapshot exists rather than replace it.

---

## 🆚 Snapshot restore vs `UI_ShowExcelUI`

|  | `UI_ResetExcelUIToSnapshot` | `UI_ShowExcelUI` |
|---|---|---|
| Needs a snapshot | ✅ Yes | ❌ No |
| Result | The captured baseline | Everything visible |
| Use for | Normal workflow exit | 🆘 Emergency recovery |

> [!TIP]
> After a VBA project reset the snapshot is gone, so `UI_ShowExcelUI` is the intended show-all recovery path. It is best effort. In v1.1.2, a show could report success over a non-zero baseline without a caption. From v1.1.3, a show falls back to the full owned frame whenever the baseline lacks the complete `WS_CAPTION` mask, and it reports a `TitleBar` failure if the caption is still not there afterwards ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)).

---

## 🧪 Coverage

| Case | Validates |
|---|---|
| `TST_Case_SnapshotCaptureResultSuccess` | Clean capture, stale outputs cleared |
| `TST_Case_SnapshotResetResultSuccess` | Clean restore |
| `TST_Case_SnapshotResetResultNoSnapshot` | Ordered `NoSnapshot` failure, host untouched |
| `TST_Case_SnapshotCapturePartialApplicationRead` | Per-element independence and idempotent restore |
| `TST_Case_SnapshotLifecycle` | Compatibility-wrapper lifecycle |
| `TST_Case_ResetWithoutSnapshot_NoOp` | Wrapper no-op without a snapshot |
| `TST_Case_DestructiveRunnersPreserveCallerSnapshot` | Destructive runners refuse, and keep, a caller-owned snapshot |
| `TST_Case_RibbonRestoreRefusesOtherActiveWindow` | Ribbon restore refused with another window active; nothing written, no window activated |
| `TST_Case_RibbonRestoreRefusesClosedWindow` | Ribbon restore refused when the captured window has closed |
| `TST_Case_RibbonActivatePolicyRestoresCapturedWindow` | The activation policy restores the captured window's Ribbon from another window and returns focus |
| `TST_Case_RibbonActivatePolicyRefusesClosedWindow` | The activation policy refuses a closed captured window; nothing is activated or written |
| `TST_Case_RibbonActivatePolicyReportsEachFailure` | A failed activation, a failed write and a lost entry window are reported as distinct stages, in order |
| `TST_Case_RibbonPolicyLeaveUnchangedAndInvalid` | The leave-unchanged policy skips the Ribbon; an unknown policy is a `RibbonPolicy` failure and the other elements are restored |
| `TST_Case_RibbonActivatePolicyGuardsReentry` | Clear, capture and restore calls made where activation handlers run leave the running restore unchanged |
| `Test_EXCEL_UI_RunSnapshotIdentity` | Closed window reported; replacement untouched |
