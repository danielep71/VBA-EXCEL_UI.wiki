# ✅ Regression Tests

[![Runners](https://img.shields.io/badge/runners-8-0969da?style=flat-square)](#-runners)
[![Gate](https://img.shields.io/badge/release_gate-certification-6f42c1?style=flat-square)](#-the-release-gate)
[![Scope](https://img.shields.io/badge/manipulates-live_Excel_UI-d73a49?style=flat-square)](#%EF%B8%8F-before-you-run)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.1.2-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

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

## 🏁 The release gate

One command certifies a build:

```text
Debug → Compile VBAProject
Test_EXCEL_UI_RunReleaseCertification
```

```text
RESULT: PASS | COMPLETE | units=3 failed=0 skipped=0 cleanup=OK
  PASS  RegressionPack
  PASS  SnapshotIdentity
  PASS  TitleBarSdiIdentity
```

**All four numbers matter.** `failed=0` on its own is not a pass:

| Counter | Answers |
|---|---|
| `units` | How many mandatory units ran |
| `failed` | How many reported a failure |
| `skipped` | Whether anything was silently omitted — **any skip makes the run `INCOMPLETE`** |
| `cleanup` | Whether a snapshot, stray workbook or suppressed screen update was left behind |

Completeness and correctness are separate axes on purpose. A run that skipped a mandatory unit is not a pass, whatever the assertions that did execute reported.

> [!WARNING]
> **None of the four counters says which cases ran.** Until v1.1.2 two title-bar cases were registered only in `Test_EXCEL_UI_RunTitleBarOnly`, so this same green verdict was reported over runs that never dispatched them — including the run that certified v1.1.1. The case names printed in the log are the only record of what actually executed. Read them.

The runner also:

- **refuses to start** if a snapshot already exists, rather than degrading into a partial run;
- holds the anchor window **by object reference**, so cleanup cannot be satisfied by a different window occupying the same index;
- writes a JSON document and a text report to `%TEMP%`, naming your exact Excel build, bitness and operating system;
- raises **after** writing evidence, so a failed run is still documented.

> [!NOTE]
> Evidence exists precisely so a green result can be attached to a release. Prose in the Immediate Window cannot be compared between hosts or checked by a workflow.

---

## ▶️ Runners

```vb
Test_EXCEL_UI_RunReleaseCertification  'the release gate — run this to certify
Test_EXCEL_UI_RunAll                   'interactive; opens and closes temporary windows
Test_EXCEL_UI_RunCore                  'everything except the title-bar pack
Test_EXCEL_UI_RunTitleBarOnly          'the five title-bar cases
Test_EXCEL_UI_RunSnapshotIdentity      'focused identity-safe restoration
Test_EXCEL_UI_RunTitleBarSdiIdentity   'two-window title-bar identity — destructive
Test_EXCEL_UI_RunRibbonSdiProbe        'characterization only — asserts nothing
Test_EXCEL_UI_RunCertificationSelfTest 'asserts a certification failure reaches its caller
```

> [!IMPORTANT]
> `Test_EXCEL_UI_RunAll` is **not** the release gate. It runs neither the snapshot-identity nor the two-window title-bar identity unit, skips the snapshot cases when a snapshot already exists, and produces no machine-readable evidence, so a green `RunAll` cannot distinguish a complete pass from a partial one. It remains the right runner while iterating.

**While developing**, use the narrowest runner that covers your change, then certify before opening a pull request. Follow either with a manual `UI_HideExcelUI` / `UI_ShowExcelUI` recovery check and a capture / hide / reset check.

> [!TIP]
> Run `Test_EXCEL_UI_RunTitleBarOnly` first in a **fresh Excel session** when investigating title-bar behaviour, so the subsystem starts with no captured baseline.

> [!WARNING]
> `Test_EXCEL_UI_RunAll`, `Test_EXCEL_UI_RunCore`, `Test_EXCEL_UI_RunSnapshotIdentity`, `Test_EXCEL_UI_RunTitleBarSdiIdentity`, `Test_EXCEL_UI_RunRibbonSdiProbe` and the certification runner all **create and close temporary windows or workbooks**. Save unsaved work first.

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
| `TST_Case_TitleBarFrameRefreshDebtRetried` | A failed repaint is recorded and retried, not short-circuited as a false no-op |
| `TST_Case_TitleBarStaleFrameEntryNotReused` | A frame entry that cannot be proved to describe the live window is discarded, not applied |

### Multi-window identity 🆕

Destructive — run under `Test_EXCEL_UI_RunTitleBarSdiIdentity`.

| Case | Validates |
|---|---|
| `TST_Case_TitleBarSdiRestoreTargetsCapturedFrame` | Restore reaches the captured window **and leaves the active one untouched** |
| `TST_Case_TitleBarCapturedFrameClosedIsReported` | A closed captured window is reported, never redirected |

> [!NOTE]
> The negative assertion is the one that discriminates. A case checking only that the captured frame was restored would have **passed against the defective build**, because that build wrote to whichever window was active — which is where such a check would have been looking.

### Diagnostics

| Case | Validates |
|---|---|
| `TST_Case_FailureAccumulatorDegradesSafely` | Failure accumulation degrades visibly instead of raising when the list cannot grow |
| `TST_Case_CertificationCleanupUsesBaseline` | Cleanup is judged against the state the run started from, and a real change is still reported |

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

Several `Public` members exist in the production modules solely for same-project regression access, kept out of the cross-project namespace by `Option Private Module`:

| Seam | Used by | Exists because |
|---|---|---|
| `UI_InternalMergeTitleBarStyleBits` | `TST_Case_TitleBarOwnedBitPreservation` | The merge policy can be validated as arithmetic, with no host involved |
| `UI_InternalResetTitleBarBaseline` | `TST_Case_TitleBarShowRecoversWithoutBaseline` | VBA offers no supported way to clear another module's private state |
| `UI_InternalInjectFrameRefreshFailure` | `TST_Case_TitleBarFrameRefreshDebtRetried` | There is no supported way to make Windows fail `SetWindowPos` on demand |
| `UI_InternalIsFrameRefreshPending` | `TST_Case_TitleBarFrameRefreshDebtRetried` | The refresh debt is invisible from outside the module |
| `UI_InternalInjectFailureListGrowthFailure` | `TST_Case_FailureAccumulatorDegradesSafely` | An exhausted allocation cannot be produced on demand |

> [!IMPORTANT]
> None is part of the supported API. Production code must never call them — `UI_InternalResetTitleBarBaseline` in particular discards the frame the next show would restore.

The injection seams are **one-shot and self-disarming**, so a test that forgets its own cleanup cannot leave the component permanently broken.

> [!NOTE]
> A recovery path that can be reasoned about but never executed is indistinguishable from one that was never written. That is the case for every seam here — and why each has a caller.

---

## 🔬 Verifying a case actually guards something

A regression case that passes both with and without the fix it targets is worse than no case, because it gives false confidence.

To check one:

1. Revert the production fix.
2. Run the pack — the case **must fail**.
3. Restore the fix.
4. Run again — the case must pass.

This is not theoretical, and it has happened three times.

`TST_Case_TitleBarShowRecoversWithoutBaseline` originally passed with its fix reverted, because an earlier case in the same pack captured a baseline first. The reset seam exists to make it deterministic.

More recently, `Test_EXCEL_UI_RunSnapshotIdentity` began failing on a **correct** second failure: closing the captured window destroyed both its window identity and its title-bar frame. `Test_EXCEL_UI_RunAll` had stayed green throughout — the certification runner caught it on its first execution.

Third, and differently: a case can be correct, discriminating, and never run. `TST_Case_TitleBarFrameRefreshDebtRetried` and `TST_Case_TitleBarStaleFrameEntryNotReused` were registered only in the title-bar-only pack, so the release gate certified two releases without either. Reverting the fix and watching the case fail proves the case works; it does not prove the gate reaches it.

> [!TIP]
> When a case fails for a reason that turns out to be correct behaviour, fix the **case**, not the component. Anchoring it to something that survives the scenario keeps it testing one thing.

> [!IMPORTANT]
> After adding a case, check it appears in the **certification** output, not only in the pack you wrote it for. `TST_RunRegressionPack` is the body of the `RegressionPack` unit; a case reachable only from another runner is invisible to the gate.
