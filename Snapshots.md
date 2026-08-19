# 📸 Snapshots

[![Identity](https://img.shields.io/badge/matching-object_identity-217346?style=flat-square)](#-identity-model)
[![Storage](https://img.shields.io/badge/storage-in--memory_only-d97706?style=flat-square)](#%EF%B8%8F-lifetime)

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
| `UI_ResetExcelUIToSnapshot` | Restores, and **retains** the snapshot so it can be replayed |
| `UI_HasExcelUIStateSnapshot` | Reports availability, not completeness |
| `UI_ClearExcelUIStateSnapshot` | Discards state and releases retained window references |

Structured variants return `Boolean` + `FailureCount` + ordered `FailureList`:

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant

OK = UI_CaptureExcelUIState_WithResult(FailureCount, FailureList)
```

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

## 🧩 Per-element `Known` flags

Every captured element carries a flag recording whether its value was actually readable:

| Element | Flag | Restored when |
|---|---|---|
| Ribbon | `Known` | readable at capture |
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

A snapshot holds a live `Window` reference per captured window. That retention is what makes identity matching possible — and it creates an ownership obligation.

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

Holding `Window` references past the lifetime of their workbook can prevent Excel from releasing those objects cleanly. Restoration stays correct either way — a closed captured window is detected and skipped — so clearing is about resource lifetime, not correctness.

---

## 🆚 Snapshot restore vs `UI_ShowExcelUI`

|  | `UI_ResetExcelUIToSnapshot` | `UI_ShowExcelUI` |
|---|---|---|
| Needs a snapshot | ✅ Yes | ❌ No |
| Result | The captured baseline | Everything visible |
| Use for | Normal workflow exit | 🆘 Emergency recovery |

> [!TIP]
> After a VBA project reset the snapshot is gone, so `UI_ShowExcelUI` is the recovery path. It works from any starting state.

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
| `Test_EXCEL_UI_RunSnapshotIdentity` | Closed window reported; replacement untouched |
