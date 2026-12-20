# ✅ Regression Tests

[![Runners](https://img.shields.io/badge/runners-10-0969da?style=flat-square)](#%EF%B8%8F-runners)
[![Gate](https://img.shields.io/badge/release_gate-certification-6f42c1?style=flat-square)](#-the-release-gate)
[![Scope](https://img.shields.io/badge/manipulates-live_Excel_UI-d73a49?style=flat-square)](#%EF%B8%8F-before-you-run)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

Six optional modules in `test/`, imported after the four production modules in this order: `M_EXCEL_UI_TEST_HARNESS`, `M_EXCEL_UI_TEST_RUNTIME`, `M_EXCEL_UI_TEST_SNAPSHOT`, `M_EXCEL_UI_TEST_TITLEBAR`, `M_EXCEL_UI_TEST_ACHIEVED`, `M_EXCEL_UI_TEST_CERTIFICATION`. None is required by production code.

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

On Windows, `tools\Certify-EXCEL_UI.cmd` certifies a clean checkout in one step. It builds a development workbook from the commit, compiles it, runs `Test_EXCEL_UI_RunReleaseCertification` and collects an evidence bundle that `tools/check_excel_evidence.py` validates against the commit. `tools\Check-EXCEL_UI.cmd` runs that certification, then the other runners and the demo checks, and writes a log per runner and a `summary.txt`. With `-Unattended`, a run needs no key press: the script sets `AutomationSecurity` to low on the Excel instance it starts, and records that in `host.json`. It is opt-in for `Certify-EXCEL_UI`, whose launcher never adds it; the `Check-EXCEL_UI.cmd` launcher passes it. I accept certification evidence from 64-bit Office only. See [EXCEL_CERTIFICATION.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL_CERTIFICATION.md) and [EXCEL_CHECKS.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL_CHECKS.md).

```text
RESULT: PASS | COMPLETE | units=6 failed=0 skipped=0 cleanup=OK
```

| Unit | Execution | Cases |
|---|---|---:|
| `CertificationSelfTest` | isolated | 1 |
| `OwnershipCleanupChecks` | isolated | 1 |
| `RegressionPack` | live | 47 |
| `SnapshotIdentity` | live | 1 |
| `TitleBarSdiIdentity` | live | 11 |
| `AchievedStateVerification` | live | 8 |

The two isolated units call certification themselves, so each runs once before the live record opens and is recorded afterwards. [`tools/certification-manifest.json`](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/tools/certification-manifest.json) (version 4) lists the 69 mandatory cases. v1.2.0 adds six: one Scroll Bars case in `RegressionPack` and five Ribbon policy cases in `TitleBarSdiIdentity`.

**All four numbers matter.** `failed=0` on its own is not a pass:

| Counter | Answers |
|---|---|
| `units` | How many mandatory units ran |
| `failed` | How many reported a failure |
| `skipped` | Whether anything was silently omitted — **any skip makes the run `INCOMPLETE`** |
| `cleanup` | Whether every value in the cleanup table that could be read on entry was read again on exit and matched |

Completeness and correctness are separate axes on purpose. A run that skipped a mandatory unit is not a pass, whatever the assertions that did execute reported.

> [!WARNING]
> **None of the four counters says which cases ran.** `units=6 failed=0 skipped=0` says how the dispatched units ended. It does not say that the cases a release needs were present, unique and executed. Certification therefore also compares the 69 cases the manifest expects with the cases that ran. Each difference is an inventory finding (`missing`, `noStart`, `duplicate`, `noResult` or `unexpected`). Any finding, or a comparison that could not run, makes the run `FAIL | INCOMPLETE`, even when every assertion passed. So does a run that could not record a unit, a skip or a cleanup finding. Before v1.1.3 there was no inventory. Until v1.1.2, two title-bar cases were registered only in `Test_EXCEL_UI_RunTitleBarOnly`, so the same green verdict was reported over runs that never dispatched them — including the run that certified v1.1.1.

The runner also:

- **refuses to start** if a snapshot already exists, rather than degrading into a partial run;
- holds the anchor window **by object reference**, so cleanup cannot be satisfied by a different window occupying the same index;
- writes a JSON document and a text report to `%TEMP%`, naming your exact Excel build, bitness and operating system;
- raises **after** writing evidence, so a failed run is still documented.

> [!NOTE]
> Evidence exists precisely so a green result can be attached to a release. Prose in the Immediate Window cannot be compared between hosts or checked by a workflow.

### What `cleanup=OK` covers

Certification takes its own baseline before the first unit and compares it on exit. The comparison covers:

- the snapshot slot;
- `Workbooks.Count` and `Windows.Count`;
- every entry window, by the handle its retained `Window` reports;
- any window that was not open on entry;
- `DisplayStatusBar`, `DisplayScrollBars`, `DisplayFormulaBar` and `ScreenUpdating`;
- each entry window's Headings, Workbook Tabs and Gridlines;
- each entry window's caption mask and owned frame bits;
- frame refresh debt and component ownership;
- the active window;
- the Ribbon of the entry active window, only while that window is active.

Every difference is a finding in `cleanupFindings` and on the `CLEANUP` lines. It does **not** cover what the documents list as unverified (`cleanupUnverified` and the `UNVERIFIED` lines):

- the Ribbon of any other window;
- registry entries of windows opened and closed during the run;
- any value that could not be read on entry;
- everything the component does not manage, such as `Calculation`, `EnableEvents`, `DisplayAlerts`, the status-bar text or the selection.

`cleanup=OK` is a statement about that table on the host that ran it, not proof that no host state changed.

---

## ▶️ Runners

```vb
Test_EXCEL_UI_RunReleaseCertification      'the release gate — run this to certify
Test_EXCEL_UI_RunAll                       'interactive, not certification; opens and closes temporary windows
Test_EXCEL_UI_RunCore                      'interactive, not certification; the pack without the title-bar cases
Test_EXCEL_UI_RunTitleBarOnly              'interactive, not certification; the twelve title-bar cases
Test_EXCEL_UI_RunSnapshotIdentity          'a unit of the release gate; also runnable alone
Test_EXCEL_UI_RunTitleBarSdiIdentity       'a unit of the release gate; destructive
Test_EXCEL_UI_RunAchievedStateVerification 'a unit of the release gate; destructive: toggles every managed element and reads it back
Test_EXCEL_UI_RunRibbonSdiProbe            'characterization, asserts nothing, not part of the gate
Test_EXCEL_UI_RunCertificationSelfTest     'an isolated unit of the release gate
Test_EXCEL_UI_RunOwnershipCleanupChecks    'an isolated unit of the release gate
```

> [!IMPORTANT]
> `Test_EXCEL_UI_RunAll` is **not** the release gate. It opens and closes temporary windows and workbooks for its targeting and handle-reuse cases. It does not run the snapshot-identity, SDI-identity or isolated units, records no case inventory and produces no machine-readable evidence, so a green `RunAll` cannot distinguish a complete pass from a partial one. It remains the right runner while iterating.

**While developing**, use the narrowest runner that covers your change, then certify before opening a pull request. Follow either with a manual `UI_HideExcelUI` / `UI_ShowExcelUI` recovery check and a capture / hide / reset check.

> [!TIP]
> Run `Test_EXCEL_UI_RunTitleBarOnly` first in a **fresh Excel session** when investigating title-bar behaviour, so the subsystem starts with no captured baseline.

> [!WARNING]
> `Test_EXCEL_UI_RunAll`, `Test_EXCEL_UI_RunCore`, `Test_EXCEL_UI_RunSnapshotIdentity`, `Test_EXCEL_UI_RunTitleBarSdiIdentity`, `Test_EXCEL_UI_RunRibbonSdiProbe` and the certification runner all **create and close temporary windows or workbooks**. `Test_EXCEL_UI_RunAchievedStateVerification` toggles every managed element. Save unsaved work first. Every destructive runner refuses to start while a snapshot exists, and leaves that snapshot in place.

---

## 📋 Case inventory

The authoritative list of mandatory cases, in execution order, is [`tools/certification-manifest.json`](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/tools/certification-manifest.json). The static gate fails when the manifest, the certification registry, its dispatch and the case call sites disagree. The tables below group the cases by area; the two isolated units and `SnapshotIdentity` are each one case, run by their own runner.

### Core behaviour

| Case | Validates |
|---|---|
| `TST_Case_ShowAllBaseline` | Show-all establishes a known baseline |
| `TST_Case_SelectiveHide` | Only requested elements hidden |
| `TST_Case_SelectiveShow` | Only requested elements shown |
| `TST_Case_NoOpLeaveUnchanged` | `UI_LeaveUnchanged` touches nothing |
| `TST_Case_ConvenienceWrappers` | `UI_HideExcelUI` / `UI_ShowExcelUI` — full pack only, since they also toggle the title bar |
| `TST_Case_ScrollBarsKeepWorkbookTabs` 🆕 | Changing only the Scroll Bars leaves every window's Workbook Tabs as they were, in both directions ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)) |

### Structured results

| Case | Validates |
|---|---|
| `TST_Case_WithResult_AllSuccess` | Clean success path |
| `TST_Case_WithResult_NoOpSuccess` | Success when nothing needed changing |
| `TST_Case_WithResult_SuccessWithoutFailureList` | Success without requesting a list |
| `TST_Case_WithResult_InvalidVisibility` | Invalid enum reported as an ordered failure |
| `TST_Case_WithResult_ListPublishFailure` | A `FailureList` variable that cannot take the list is left as it was; the call returns `False` and counts one more failure ([#276](https://github.com/danielep71/VBA-EXCEL_UI/issues/276)) |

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
| `TST_Case_DestructiveRunnersPreserveCallerSnapshot` | Every destructive runner refuses, and keeps, a caller-owned snapshot |

### Title bar

| Case | Validates |
|---|---|
| `TST_Case_TitleBarRoundTrip` | Live hide/show against the real window |
| `TST_Case_TitleBarOwnedBitPreservation` | Merge policy as pure arithmetic |
| `TST_Case_TitleBarShowRecoversWithoutBaseline` | Cold-start recovery with no baseline |
| `TST_Case_TitleBarFrameRefreshDebtRetried` | A failed repaint is recorded and retried, not short-circuited as a false no-op |
| `TST_Case_TitleBarStaleFrameEntryNotReused` | A frame entry that cannot be proved to describe the live window is discarded, not applied |
| `TST_Case_TitleBarShowRejectsCaptionlessBaseline` | A show does not adopt a non-zero baseline without a caption |
| `TST_Case_TitleBarVisibilityRequiresCompleteCaption` | A frame with only `WS_BORDER` or only `WS_DLGFRAME` reads as not visible |
| `TST_Case_TitleBarShowRejectsPartialCaptionBaseline` | A show does not adopt a baseline with only one of the two caption bits |
| `TST_Case_TitleBarShowPublicPaths` | The show contract through both public paths |
| `TST_Case_TitleBarSameHwndGenerationReuse` | Frame state never crosses to another window generation with the same numeric hWnd and owned bits |
| `TST_Case_ActiveFramePairRefusesMismatch` | The active-frame pair is refused when the host disagrees |
| `TST_Case_TitleBarApiErrorCapture` | A zero `GWL_STYLE` result is told apart from a failure, and a failure names the API, operation, error and hWnd |

### Multi-window identity

Destructive — run under `Test_EXCEL_UI_RunTitleBarSdiIdentity`. The five cases marked 🆕 cover the Ribbon restore policies of v1.2.0 ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)); see [Snapshots](Snapshots#ribbon-restore-policies).

| Case | Validates |
|---|---|
| `TST_Case_TitleBarSdiRestoreTargetsCapturedFrame` | Restore reaches the captured window **and leaves the active one untouched** |
| `TST_Case_TitleBarCapturedFrameClosedIsReported` | A closed captured window is reported, never redirected |
| `TST_Case_RibbonRestoreRefusesOtherActiveWindow` | Ribbon restore refused with another window active; nothing written, no window activated |
| `TST_Case_RibbonRestoreRefusesClosedWindow` | Ribbon restore refused when the captured window has closed |
| `TST_Case_TitleBarPairRefusalLeavesFrameUntouched` | A refused active-frame pair leaves the active frame exactly as it was |
| `TST_Case_TitleBarClosedFrameReopenedIsRefused` | A closed captured frame is refused after a new window opens; nothing is written |
| `TST_Case_RibbonActivatePolicyRestoresCapturedWindow` 🆕 | The activation policy restores the captured window's Ribbon while another window is active, and returns focus to that window |
| `TST_Case_RibbonActivatePolicyRefusesClosedWindow` 🆕 | The activation policy reports a closed captured window, activates nothing and writes nothing to the surviving window |
| `TST_Case_RibbonActivatePolicyReportsEachFailure` 🆕 | A failed activation, a failed Ribbon write and a lost entry window are distinct stages, in a fixed order, with focus where each contract says |
| `TST_Case_RibbonPolicyLeaveUnchangedAndInvalid` 🆕 | `UI_RibbonLeaveUnchanged` restores every element but the Ribbon without reporting it; an unknown policy is one `RibbonPolicy` failure and the other elements are still restored |
| `TST_Case_RibbonActivatePolicyGuardsReentry` 🆕 | Clear, capture and restore calls made where the caller's activation handlers run cannot change the snapshot being restored |

> [!NOTE]
> The negative assertion is the one that discriminates. A case checking only that the captured frame was restored would have **passed against the defective build**, because that build wrote to whichever window was active — which is where such a check would have been looking.

### Diagnostics

| Case | Validates |
|---|---|
| `TST_Case_FailureAccumulatorDegradesSafely` | Failure accumulation degrades visibly instead of raising when the list cannot grow |
| `TST_Case_FirstFailureAllocationKeepsContract` | A failed first allocation leaves a counted failure with an `Empty` list |
| `TST_Case_CertificationCleanupUsesBaseline` | Cleanup is judged against the state the run started from, and a real change is still reported |

### Certification

| Case | Validates |
|---|---|
| `TST_Case_CertBaselineMatchesUntouchedHost` | A baseline compared at once with the host finds nothing and names what it cannot compare |
| `TST_Case_CertCleanupDetectsLeakedAndReplacedWindows` | A leaked window, and a window replaced while the count stayed the same, are reported |
| `TST_Case_CertCleanupDetectsPropertyDrift` | An altered application-level and window-level property are reported with both values |
| `TST_Case_CertCleanupDetectsTitleBarMismatch` | A changed title bar, owned frame bit or registry state is reported |
| `TST_Case_CertCleanupHelperFailureIsFinding` | A failing cleanup helper is a finding, and the other comparisons still run |
| `TST_Case_CertCleanupReportsQuietUpdateResidue` | A suppression the quiet-update scope could not confirm is reported by cleanup |
| `TST_Case_CertRecordFailsClosed` | A record that cannot store an entry produces `FAIL \| INCOMPLETE` |
| `TST_Case_CertInventoryDetectsDrift` | A missing, duplicate, unexpected or result-less case makes the run `FAIL \| INCOMPLETE` |
| `TST_Case_CertUnitIsolatesCaptureFailure` | A unit that fails after a capture reports its failure list, leaves no snapshot and does not stop the next unit |

### Environment

| Case | Validates |
|---|---|
| `TST_Case_ScreenUpdatingPreserved` | `ScreenUpdating` restored to the caller-visible prior state |
| `TST_Case_QuietScopeOwnershipIsVerified` | The quiet-update scope claims only a suppression it confirmed, and restores only what it owns |

### Achieved state

Destructive — run under `Test_EXCEL_UI_RunAchievedStateVerification`.

| Case | Validates |
|---|---|
| `TST_Case_AchievedAppLevelState` | Status Bar, Scroll Bars and Formula Bar read back as requested |
| `TST_Case_AchievedWindowStateAllWindows` | Headings, Workbook Tabs and Gridlines under `UI_TargetAllExcelWindows` |
| `TST_Case_AchievedWindowStateActiveWindow` | The same elements under `UI_TargetActiveWindow` |
| `TST_Case_AchievedWindowStateActiveWorkbookWindows` | The same elements under `UI_TargetActiveWorkbookWindows` |
| `TST_Case_AchievedTitleBarFrameState` | The title bar of the active frame |
| `TST_Case_AchievedRibbonOwningWindow` | The Ribbon of the window that owned it |
| `TST_Case_AchievedOutcomesAreDistinct` | Each failure outcome is produced by its own fault seam, with its own text |
| `TST_Case_AchievedMismatchFailsTheUnit` | A mismatch fails the case, the unit and the verdict although the setter returned `True` |

---

## 🔍 Achieved-state verification

The production setters are best effort: a write that raises nothing, and a setter that returns `True`, do not prove that Excel kept the state. The `AchievedStateVerification` unit checks that for every managed element. Each observation writes one element through `UI_SetExcelUI_WithResult` under one scope, waits at most 20 reads 0.05 s apart, reads the state back without the production getters, and compares it with what the scope owes. Each observation records one outcome:

| Outcome | Meaning |
|---|---|
| `verified-no-op` | already correct, confirmed by readback |
| `verified-write` | changed and confirmed |
| `write-failed` | the setter reported a failure |
| `readback-failed` | the state could not be read after the write |
| `state-mismatch` | the setter returned `True` but the readback differs |
| `restore-failed` | the entry state was not put back |
| `not-verifiable` | the surface could not be addressed or read |

Only the Ribbon may be `not-verifiable`, and only when it is unverifiable for every observation. A window element may also name windows it could not read on entry. A title-bar entry frame without a complete caption is `readback-failed`. This is a certification feature: it adds no guarantee to the fire-and-forget API.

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
| `UI_InternalInjectFailureListFirstAllocationFailure` | `TST_Case_FirstFailureAllocationKeepsContract` | A failed first allocation cannot be produced on demand |
| `UI_InternalInjectQuietUpdateFault` | `TST_Case_QuietScopeOwnershipIsVerified` | A host that refuses or ignores a `ScreenUpdating` write cannot be produced on demand |
| `UI_InternalInjectFramePairFault` | `TST_Case_ActiveFramePairRefusesMismatch` | An activation race that makes the active pair disagree cannot be produced on demand |
| `UI_InternalInjectWindowStyleFault` | `TST_Case_TitleBarApiErrorCapture` | There is no supported way to make a `GWL_STYLE` read or write return zero on demand |
| `UI_InternalSimulateFrameGenerationReuse` | `TST_Case_TitleBarSameHwndGenerationReuse` | A recycled handle cannot be produced on demand |
| `UI_InternalTryReadFrameState` | Certification cleanup | The registry is invisible from outside; this view neither proves, discards nor creates an entry |
| `UI_InternalInjectRibbonActivationFault` 🆕 | `TST_Case_RibbonActivatePolicyReportsEachFailure` | A window that does not become active, a refused Ribbon write and an entry window that closes mid-restore cannot be produced on demand |
| `UI_InternalInjectRibbonActivationHook` 🆕 | `TST_Case_RibbonActivatePolicyGuardsReentry` | Event handlers need a class module, which this component does not ship, so the hook runs a macro at the point where the caller's activation handlers run |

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
> A new case must be listed in `tools/certification-manifest.json`, registered in the certification module and run through `TST_CertRunCase`. The static gate fails when any of these disagree, and the case inventory reports a mandatory case that did not run as `missing`. In v1.1.2 neither check existed, which is how two title-bar cases stayed out of the gate.
