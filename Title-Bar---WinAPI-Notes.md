# 🪟 Title Bar / WinAPI Notes

[![Platform](https://img.shields.io/badge/Windows-only-0078D6?style=flat-square&logo=windows&logoColor=white)](#-platform)
[![Effort](https://img.shields.io/badge/behaviour-best_effort-d97706?style=flat-square)](#%EF%B8%8F-why-best-effort-matters-here)
[![Owned bits](https://img.shields.io/badge/owned_mask-%26HCF0000-6f42c1?style=flat-square)](#-ownership-model)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.1.2-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

The most operating-system-sensitive part of the project, isolated in `M_EXCEL_UI_TITLEBAR`.

> [!IMPORTANT]
> **Erratum — 2026-10-28:** the v1.1.2 style-contradiction check described below detects different-style replacement; equal style bits do not prove window identity. [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32) remains open for unchanged-numeric-hWnd generation controls after the retained-Window implementation. The caption fallback also does not establish universal show success: [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6) requires complete composite-caption checks, and [#66](https://github.com/danielep71/VBA-EXCEL_UI/issues/66) requires bounded, host-restoring negative-control evidence. The historical tests below do not prove those outstanding criteria.

---

## ❓ Why it is special

Every other managed surface has an object-model property:

```vb
Application.DisplayStatusBar
Application.DisplayScrollBars
Application.DisplayFormulaBar
Window.DisplayHeadings
Window.DisplayWorkbookTabs
Window.DisplayGridlines
```

Excel exposes **no** equivalent for title-bar visibility. The only route from VBA is a `GWL_STYLE` update on a top-level window handle.

---

## 🎯 Which window?

Under the Single Document Interface, each workbook window is its own top-level window with its own frame. `Application.Hwnd` returns whichever of them is **active at the moment it is read** — not a property of the process.

That has a direct consequence for anything that reads now and writes later:

```text
capture with A active   ->  Application.Hwnd = A's frame
activate B
restore                 ->  Application.Hwnd = B's frame   ✗ wrong window
```

Every operation in this module therefore takes an **explicit handle**. The caller decides which frame it means and holds that decision for the whole round trip.

| Entry point | Targets |
|---|---|
| `UI_TryGetTitleBarVisibleForHwnd` | The handle you pass |
| `UI_TrySetTitleBarVisibleForHwndIfNeeded` | The handle you pass |
| `UI_TryGetTitleBarVisible` | The active window *(convenience wrapper)* |
| `UI_TrySetTitleBarVisibleIfNeeded` | The active window *(convenience wrapper)* |

> [!IMPORTANT]
> `UI_HideExcelUI`, `UI_ShowExcelUI` and `UI_SetExcelUI` use the wrappers and act on the **active** window — a contract this module can actually keep. Snapshot restoration uses the explicit form and targets the **captured** window. See [Snapshots](Snapshots).

---

## 🔐 Ownership model

The module claims exactly five style bits and nothing else:

| Constant | Value | Controls |
|---|---|---|
| `WS_CAPTION` | `&HC00000` | Caption bar |
| `WS_SYSMENU` | `&H80000` | System menu |
| `WS_THICKFRAME` | `&H40000` | Sizing frame |
| `WS_MINIMIZEBOX` | `&H20000` | Minimize box |
| `WS_MAXIMIZEBOX` | `&H10000` | Maximize box |

Their union is `TITLEBAR_OWNED_STYLE_MASK = &HCF0000`.

> [!IMPORTANT]
> **Showing merges only the owned bits into the *current* style.** It does not restore a whole historical `GWL_STYLE` value. That distinction matters: restoring a whole captured value would silently overwrite unrelated style changes made later by Excel, another add-in, or your own code.

```text
NewStyle = (CurrentStyle And Not OWNED_MASK) Or (RequestedBits And OWNED_MASK)
```

Bits supplied outside the mask are ignored defensively, so a caller cannot widen this module's ownership.

---

## 🗂️ Per-window frame registry

Frame state is keyed by handle, not held once for the process:

| Field | Meaning |
|---|---|
| `hWnd` | The window the entry belongs to |
| `OwnedStyleBits` | The baseline a show re-applies |
| `HasBaseline` | Whether a baseline has ever been captured |
| `ComponentHidden` | Whether **this component** is why the frame is hidden |
| `RefreshPending` | Whether a repaint is still owed |
| `LastWrittenBits` | The owned bits this component last wrote to that window |

Operating on one workbook window no longer discards the baseline captured for another. Entries whose window has closed are reclaimed before the registry grows, so a long session that opens and closes many windows does not accumulate dead slots.

### A handle is not an identity

Windows reissues a window handle once the window holding it has closed, and `IsWindow` answers for whichever window holds it **now**. So liveness cannot separate a reissued handle from the original window, and a handle match on its own is not evidence that an entry describes the window in front of it.

`LastWrittenBits` is the check an entry must pass. An entry that **claims** the frame — because this component hid it, or still owes it a repaint — must still find those bits on the live window before it is reused. When it cannot, the entry is evidence about some other window: it is discarded, and this window is treated as one the component has never touched. The check is partial: a window that inherited a closed window's handle and happens to carry the same owned bits passes it. Equal bits are a consistency check, not proof of identity ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)).

An entry that claims nothing needs no proof. Its baseline is recaptured from the live bits before anything is restored from it, so a reissued handle inherits no stale value through it.

> [!NOTE]
> There is no free identity token for a top-level window. `SetProp` would give one, at the cost of writing to a window this module does not own and cannot clean up on destruction. One layer up, the snapshot engine also retains the captured `Window` object. In v1.1.2 it checks that object and the handle separately, not as a pair — see [Snapshots](Snapshots).

### The self-healing baseline

`ComponentHidden` is what keeps the baseline honest.

- **While the component does not own a hidden state**, the live owned bits *are* the truth, so the baseline is re-read on every call. A legitimate frame change made by Excel or another add-in is therefore **adopted**, not reverted on your next show.
- **Once the component has hidden the frame**, the live bits are its own zeros and the stored baseline is the only surviving record of what to restore — so it is deliberately frozen.
- **If the frame changes anyway while the component holds it hidden**, the entry can no longer be proved and is discarded. The baseline is recaptured from the live bits, and the next show adopts the frame it finds rather than restoring the one captured before the hide.

> [!TIP]
> This is the interoperability contract. If another add-in removes the maximize box while your title bar is visible, the component inherits that decision rather than fighting it.

> [!IMPORTANT]
> The third rule is newly observable in **v1.1.2**. If you hide a frame, something else changes it, and you then show, only your own change is undone. From inside the component that case cannot be told apart from a handle Windows has issued to a different window — and applying a stale baseline to an unrelated window is the worse failure of the two.

---

## 🔁 Operation sequence

1. Reject a handle that no longer passes `IsWindow`
2. Resolve the registry entry for that window, discarding one whose claim no longer holds
3. Read the live `GWL_STYLE`
4. **Settle any outstanding frame refresh** (see below)
5. Refresh the baseline if the component does not own a hidden state
6. **Hide** — supply zero owned bits · **Show** — supply the stored baseline
7. Short-circuit if no owned bit would change *and* nothing is owed
8. Write the merged style
9. Refresh the non-client frame with `SWP_FRAMECHANGED`

### Why step 4 comes before step 7

`SetWindowLong` can succeed while `SetWindowPos` fails. The style is then already correct, so a naive next call would short-circuit at step 7 and **report success over a frame Windows never re-measured**.

The outstanding repaint is recorded against that window as `RefreshPending` and retried *before* the no-op test. Ordering is the entire fix — settling the debt afterwards would be useless.

> [!NOTE]
> Rollback was considered and rejected. A rollback write that itself fails leaves the window in a third state no contract describes, and it discards a change the caller explicitly asked for.

---

## 🆘 Cold-start recovery

The captured baseline lives in module memory. The window style does not — it belongs to the running Excel process and survives a VBA project reset.

> [!NOTE]
> When a **show** would re-apply an **all-zero** owned-bit baseline, the module restores the **full owned frame** instead.

That is the case after a project reset: a show issued while the frame was already hidden would capture an all-zero baseline, merge it, find nothing to change, and report success — leaving the title bar hidden with no way back through the public API. The fallback closes that case.

> [!WARNING]
> The fallback covers an all-zero baseline only. `WS_CAPTION` is the composite `WS_BORDER | WS_DLGFRAME`, and v1.1.2 reads a frame as visible when either bit is set. A non-zero baseline without the complete caption — left, for example, by another component changing the frame — is re-applied as it is, and the show reports success while no caption bar appears ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)). If that happens, restart Excel: the window style belongs to the process and resets with it.

---

## 🖥️ Platform

Windows only. Three declaration paths through conditional compilation:

| Host | APIs |
|---|---|
| VBA7 + Win64 | `GetWindowLongPtr` / `SetWindowLongPtr` |
| VBA7 + Win32 | `GetWindowLong` / `SetWindowLong`, `LongPtr` handles |
| Pre-VBA7 | `GetWindowLong` / `SetWindowLong`, `Long` handles |

`IsWindow` is declared on all three paths and used to probe handle liveness before any write.

---

## ⚠️ Why best effort matters here

Behaviour can vary with Excel version, window state, Windows desktop composition, other loaded add-ins, and the timing of non-client repaint.

**When validating:**

- test in both restored and maximized states;
- run `Test_EXCEL_UI_RunTitleBarOnly`, then `Test_EXCEL_UI_RunTitleBarSdiIdentity` with two workbooks open;
- observe visible behaviour through the demo;
- treat small visual differences as environment-specific until proven otherwise.

**Do not assume** the title bar behaves like Status Bar, Scroll Bars or Gridlines. Those are pure object-model surfaces; this is not.

---

## 🧪 Coverage

| Case | Validates |
|---|---|
| `TST_Case_TitleBarRoundTrip` | Live hide/show against the real window |
| `TST_Case_TitleBarOwnedBitPreservation` | Merge policy as pure arithmetic, no host required |
| `TST_Case_TitleBarShowRecoversWithoutBaseline` | Cold-start recovery with no captured baseline |
| `TST_Case_TitleBarFrameRefreshDebtRetried` | A failed repaint is recorded and retried, not short-circuited |
| `TST_Case_TitleBarStaleFrameEntryNotReused` | An entry that cannot be proved against the live window is discarded, not applied |
| `TST_Case_TitleBarSdiRestoreTargetsCapturedFrame` | Restore reaches the captured window while another is active |
| `TST_Case_TitleBarCapturedFrameClosedIsReported` | A closed captured window is reported, never redirected |

The first five run under `Test_EXCEL_UI_RunTitleBarOnly` **and** under the release gate. The last two are destructive and run under `Test_EXCEL_UI_RunTitleBarSdiIdentity`.

A reissued handle cannot be produced on demand, so the stale-entry case presents the registry with the same evidence one would: an entry claiming a hidden frame against a window carrying owned bits the component never wrote. It writes that frame through the harness's own WinAPI helpers, reads back what Windows actually accepted, and raises rather than passes if the normalised frame is no longer distinguishable from the stale baseline.

The recovery case clears the frame through the harness's own WinAPI helpers — which this module never observes — then discards the baseline via `UI_InternalResetTitleBarBaseline`, so both halves of the precondition are established explicitly.

> [!TIP]
> Under `Test_EXCEL_UI_RunTitleBarOnly` the round-trip case runs first and captures a baseline. That is why the recovery case must reset it explicitly rather than relying on session state.

---

## 🧰 Regression seams

Three `Public` members exist solely for same-project test access, kept out of the cross-project namespace by `Option Private Module`. Production code must never call them.

| Seam | Exists because |
|---|---|
| `UI_InternalResetTitleBarBaseline` | VBA offers no supported way to clear another module's private state, so the cold-start precondition cannot otherwise be reached |
| `UI_InternalInjectFrameRefreshFailure` | There is no supported way to make Windows fail `SetWindowPos` on demand |
| `UI_InternalIsFrameRefreshPending` | The refresh debt is invisible from outside; without this a test could only assert the second call succeeded, which it would also do if the debt had been forgotten |

> [!NOTE]
> A recovery path that can be reasoned about but never executed is indistinguishable from one that was never written. That is why these exist — and why each has a caller.
