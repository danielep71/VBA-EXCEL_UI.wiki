# 🪟 Title Bar / WinAPI Notes

[![Platform](https://img.shields.io/badge/Windows-only-0078D6?style=flat-square&logo=windows&logoColor=white)](#-platform)
[![Effort](https://img.shields.io/badge/behaviour-best_effort-d97706?style=flat-square)](#%EF%B8%8F-why-best-effort-matters-here)
[![Owned bits](https://img.shields.io/badge/owned_mask-%26HCF0000-6f42c1?style=flat-square)](#-ownership-model)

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

Excel exposes **no** equivalent for title-bar visibility. The only route from VBA is a `GWL_STYLE` update on the top-level window identified by `Application.Hwnd`.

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

## 🔁 Operation sequence

1. Validate `Application.Hwnd`
2. Read the live `GWL_STYLE`
3. Capture the owned bits on first use for this handle; re-capture if the handle changes
4. **Hide** — supply zero owned bits · **Show** — supply the captured bits
5. Short-circuit if no owned bit would change
6. Write the merged style
7. Refresh the non-client frame with `SWP_FRAMECHANGED`

Steps 5 and 7 are paired deliberately: the frame is refreshed only after an actual write, never after a no-op.

---

## 🆘 Cold-start recovery

The captured baseline lives in module memory. The window style does not — it belongs to the running Excel process and survives a VBA project reset.

> [!NOTE]
> When a **show** is requested and **no baseline was ever captured** for the current handle, the module restores the **full owned frame** rather than re-applying whatever bits are currently set.

Without that fallback, a show issued after a project reset while the frame was already hidden would capture an all-zero baseline, merge it, find nothing to change, and report success — leaving the title bar hidden with no way back through the public API. The fallback is what keeps `UI_ShowExcelUI` a real recovery path.

---

## 🖥️ Platform

Windows only. Three declaration paths through conditional compilation:

| Host | APIs |
|---|---|
| VBA7 + Win64 | `GetWindowLongPtr` / `SetWindowLongPtr` |
| VBA7 + Win32 | `GetWindowLong` / `SetWindowLong`, `LongPtr` handles |
| Pre-VBA7 | `GetWindowLong` / `SetWindowLong`, `Long` handles |

---

## ⚠️ Why best effort matters here

Behaviour can vary with Excel version, window state, Windows desktop composition, other loaded add-ins, and the timing of non-client repaint.

**When validating:**

- test in both restored and maximized states;
- run `Test_EXCEL_UI_RunTitleBarOnly`;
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

The third clears the frame through the harness's own WinAPI helpers — which this module never observes — then discards the baseline via `UI_InternalResetTitleBarBaseline`, so both halves of the precondition are established explicitly.

> [!TIP]
> Under `Test_EXCEL_UI_RunTitleBarOnly` the round-trip case runs first and captures a baseline. That is why the recovery case must reset it explicitly rather than relying on session state.
