# 🪟 Title Bar / WinAPI Notes

[![Platform](https://img.shields.io/badge/Windows-only-0078D6?style=flat-square&logo=windows&logoColor=white)](#-platform)
[![Effort](https://img.shields.io/badge/behaviour-best_effort-d97706?style=flat-square)](#%EF%B8%8F-why-best-effort-matters-here)
[![Owned bits](https://img.shields.io/badge/owned_mask-%26HCF0000-6f42c1?style=flat-square)](#-ownership-model)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.1.1-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

The most operating-system-sensitive part of the project, isolated in `M_EXCEL_UI_TITLEBAR`.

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

Operating on one workbook window no longer discards the baseline captured for another. Entries whose window has closed are reclaimed before the registry grows, so a long session that opens and closes many windows does not accumulate dead slots.

### The self-healing baseline

`ComponentHidden` is what keeps the baseline honest.

- **While the component does not own a hidden state**, the live owned bits *are* the truth, so the baseline is re-read on every call. A legitimate frame change made by Excel or another add-in is therefore **adopted**, not reverted on your next show.
- **Once the component has hidden the frame**, the live bits are its own zeros and the stored baseline is the only surviving record of what to restore — so it is deliberately frozen.

> [!TIP]
> This is the interoperability contract. If another add-in removes the maximize box while your title bar is visible, the component inherits that decision rather than fighting it.

---

## 🔁 Operation sequence

1. Reject a handle that no longer passes `IsWindow`
2. Resolve the registry entry for that window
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
> When a **show** is requested and **no baseline was ever captured** for that window, the module restores the **full owned frame** rather than re-applying whatever bits are currently set.

Without that fallback, a show issued after a project reset while the frame was already hidden would capture an all-zero baseline, merge it, find nothing to change, and report success — leaving the title bar hidden with no way back through the public API. The fallback is what keeps `UI_ShowExcelUI` a real recovery path.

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
| `TST_Case_TitleBarSdiRestoreTargetsCapturedFrame` | Restore reaches the captured window while another is active |
| `TST_Case_TitleBarCapturedFrameClosedIsReported` | A closed captured window is reported, never redirected |

The first four run under `Test_EXCEL_UI_RunTitleBarOnly`. The last two are destructive and run under `Test_EXCEL_UI_RunTitleBarSdiIdentity`.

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
