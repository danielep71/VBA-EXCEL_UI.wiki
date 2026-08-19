# ✅ Regression Tests

[![Cases](https://img.shields.io/badge/cases-22-217346?style=flat-square)](#-case-inventory)
[![Runners](https://img.shields.io/badge/runners-4-0969da?style=flat-square)](#-runners)
[![Scope](https://img.shields.io/badge/manipulates-live_Excel_UI-d73a49?style=flat-square)](#%EF%B8%8F-before-you-run)

`test/M_EXCEL_UI_REGRESSION_TESTS.bas` — optional, not required by production code.

---

## ⚠️ Before you run

> [!WARNING]
> These tests manipulate the **real Excel UI of the current process**, including the title bar. Run them in a controlled Excel instance, not one holding work you care about.

If a run is interrupted and the UI is left constrained:

```vb
UI_ShowExcelUI
```

---

## ▶️ Runners

```vb
Test_EXCEL_UI_RunCore              'everything except the title-bar pack
Test_EXCEL_UI_RunTitleBarOnly      'the three title-bar cases
Test_EXCEL_UI_RunSnapshotIdentity  'focused identity-safe restoration
Test_EXCEL_UI_RunAll               'the complete pack
```

**Recommended order**

```text
Debug → Compile VBAProject
Test_EXCEL_UI_RunCore
Test_EXCEL_UI_RunTitleBarOnly
Test_EXCEL_UI_RunSnapshotIdentity
Test_EXCEL_UI_RunAll
```

Then a manual `UI_HideExcelUI` / `UI_ShowExcelUI` recovery check and a capture / hide / reset check.

> [!TIP]
> Run `Test_EXCEL_UI_RunTitleBarOnly` first in a **fresh Excel session** when investigating title-bar behaviour, so the subsystem starts with no captured baseline.

---

## 📋 Case inventory

### Core behaviour

| Case | Validates |
|---|---|
| `TST_Case_ShowAllBaseline` | Show-all establishes a known baseline |
| `TST_Case_SelectiveHide` | Only requested elements hidden |
| `TST_Case_SelectiveShow` | Only requested elements shown |
| `TST_Case_NoOpLeaveUnchanged` | `UI_LeaveUnchanged` touches nothing |
| `TST_Case_ConvenienceWrappers` | `UI_HideExcelUI` / `UI_ShowExcelUI` — full pack only, since they also toggle the title bar |

### Structured results

| Case | Validates |
|---|---|
| `TST_Case_WithResult_AllSuccess` | Clean success path |
| `TST_Case_WithResult_NoOpSuccess` | Success when nothing needed changing |
| `TST_Case_WithResult_SuccessWithoutFailureList` | Success without requesting a list |
| `TST_Case_WithResult_InvalidVisibility` | Invalid enum reported as an ordered failure |

### Window targeting

| Case | Validates |
|---|---|
| `TST_Case_TargetScope_ActiveWindow` | Only the active window changed |
| `TST_Case_TargetScope_ActiveWorkbookWindows` | Only that workbook's windows changed |
| `TST_Case_TargetScope_InvalidValue` | Invalid scope reported; application-level work continued |

### Snapshots

| Case | Validates |
|---|---|
| `TST_Case_SnapshotCaptureResultSuccess` | Clean capture, stale outputs cleared |
| `TST_Case_SnapshotResetResultSuccess` | Clean restore |
| `TST_Case_SnapshotResetResultNoSnapshot` | Ordered `NoSnapshot` failure, host untouched |
| `TST_Case_SnapshotCapturePartialApplicationRead` | Per-element independence; idempotent restore |
| `TST_Case_SnapshotLifecycle` | Compatibility-wrapper lifecycle |
| `TST_Case_ResetWithoutSnapshot_NoOp` | Wrapper no-op without a snapshot |

### Title bar

| Case | Validates |
|---|---|
| `TST_Case_TitleBarRoundTrip` | Live hide/show against the real window |
| `TST_Case_TitleBarOwnedBitPreservation` | Merge policy as pure arithmetic |
| `TST_Case_TitleBarShowRecoversWithoutBaseline` | Cold-start recovery with no baseline |

### Environment

| Case | Validates |
|---|---|
| `TST_Case_ScreenUpdatingPreserved` | `ScreenUpdating` restored to the caller-visible prior state |

---

## 🧹 State management

The harness snapshots the current managed UI before mutating anything and restores it afterwards. Individual cases that disturb the frame restore the entry style on **both** the success and the failure path, so a failing case never leaves you with a hidden title bar.

---

## 📖 Reading the output

Everything goes to the Immediate Window:

```text
TST_Case_SelectiveHide @ START | Hiding only selected elements
TST_Case_SelectiveHide @ PASS  | Selective hide behaved as expected
```

A failure carries the assertion name, expected and actual:

```text
Test_EXCEL_UI_RunTitleBarOnly @ FAIL | -2147216803: TitleBarShowRecovery.Show expected=True actual=False | Source: TitleBarShowRecovery.Show
```

`-2147216803` is `TEST_ERR_BASE`-derived — a harness assertion, not a host error.

> [!NOTE]
> Some fail-soft diagnostics appear during a **passing** run. `UI_ResetExcelUIToSnapshot failed @ NoSnapshot` during `TST_Case_ResetWithoutSnapshot_NoOp` is the expected behaviour being observed, not a problem.

---

## 🧰 Test seams

Two `Public` members exist in the production modules solely for same-project regression access, kept out of the cross-project namespace by `Option Private Module`:

| Seam | Used by |
|---|---|
| `UI_InternalMergeTitleBarStyleBits` | `TST_Case_TitleBarOwnedBitPreservation` |
| `UI_InternalResetTitleBarBaseline` | `TST_Case_TitleBarShowRecoversWithoutBaseline` |

> [!IMPORTANT]
> Neither is part of the supported API. Production code must never call them — `UI_InternalResetTitleBarBaseline` in particular discards the frame the next show would restore.

---

## 🔬 Verifying a case actually guards something

A regression case that passes both with and without the fix it targets is worse than no case, because it gives false confidence.

To check one:

1. Revert the production fix.
2. Run the pack — the case **must fail**.
3. Restore the fix.
4. Run again — the case must pass.

This is not theoretical: `TST_Case_TitleBarShowRecoversWithoutBaseline` originally passed with its fix reverted, because an earlier case in the same pack captured a baseline first. The seam described above exists to make it deterministic.
