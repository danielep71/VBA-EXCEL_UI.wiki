# 🧯 Troubleshooting

[![Recovery](https://img.shields.io/badge/stuck%3F-UI__ShowExcelUI-d73a49?style=flat-square)](#-excel-ui-is-stuck-hidden)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

> [!IMPORTANT]
> Recovery is best effort. In v1.1.2, a same-style recycled window handle could reuse stale frame state, and `UI_ShowExcelUI` could report success over a baseline without a complete caption. From v1.1.3, registry entries carry a `Window` generation identity ([#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32)), and every title-bar show reads the complete `WS_CAPTION` mask back before it reports success ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)). See [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes).

---

## 🆘 Excel UI is stuck hidden

**Run this first:**

```vb
UI_ShowExcelUI
```

It asks every managed element to show and needs no snapshot, so it also works after a VBA project reset, when the snapshot is gone. It is best effort. If an element does not come back, it logs the failure in the Immediate Window: for the title bar, `TitleBar | title-bar show did not produce a visible caption`, or a refusal such as `no active Excel Window is available`. Activate a workbook window and run it again. See [Title bar will not come back](#-title-bar-will-not-come-back).

If the module is not currently importable — for example a broken project state — restart Excel. The window style belongs to the process and resets with it.

---

## ⚙️ Compile errors after upgrading

### *Sub or Function not defined*

> [!IMPORTANT]
> **All four `src/` modules are required.** Importing only `M_EXCEL_UI.bas` is not a valid installation.

Import `M_EXCEL_UI_RUNTIME`, `M_EXCEL_UI_TITLEBAR`, `M_EXCEL_UI_SNAPSHOT` and `M_EXCEL_UI`, then recompile. See [Installation](Installation).

### *Ambiguous name detected*

A module was imported twice, or the v1.0.1 single module was left in place alongside the new ones. Remove duplicates and re-import once each.

---

## 🎀 Ribbon changed on the wrong window

**Symptom** — the Ribbon hid or reappeared on a different workbook window than expected, or a restored snapshot left the original window's Ribbon unchanged.

**This is expected.** Ribbon visibility is **per workbook window** under the Single Document Interface, and every mechanism Excel exposes acts on the *active* window — none accepts a window argument.

| Operation | Reaches |
|---|---|
| `UI_SetExcelUI Ribbon:=…` | The active window |
| Snapshot restore (default policy) | The captured window only, and only while it is active. Otherwise a `Ribbon` failure is reported and nothing is written (from v1.1.3; v1.1.2 wrote to the active window) |
| Snapshot restore with `RibbonPolicy:=UI_RibbonActivateCapturedWindow` | The captured window, which restore activates for the write before returning focus (from v1.2.0) |

**Work around it** by restoring with the captured window active, or by activating each window in turn and calling `UI_SetExcelUI Ribbon:=…` for each. From v1.2.0, you can instead pass `RibbonPolicy:=UI_RibbonActivateCapturedWindow`, which fires window and workbook activation events in your code twice ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)). See [Ribbon restore policies](Snapshots#ribbon-restore-policies).

Measured behaviour: [RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md).

---

## 🎀 A Ribbon policy failure is reported on restore

From v1.2.0, these stages come from the `RibbonPolicy` of a restore, or from an activation handler that calls the API while the restore runs:

| Stage | Meaning |
|---|---|
| `RibbonActivate` | The activation policy could not make the captured window active; the Ribbon was not written |
| `RibbonFocus` | The Ribbon was written, but the window that was active before could not be activated again; focus stays where it is |
| `RibbonPolicy` | The `RibbonPolicy` value is not a `UIRibbonRestorePolicy` member; the Ribbon was left alone and the other elements were restored |
| `RestoreInProgress` | A restore or capture was called, for example from a `Workbook_WindowActivate` handler, while a restore was running; the running restore is unchanged |

---

## 🪟 Title bar changed on the wrong window

**Symptom** — a hide or show affected a different window than intended.

`UI_HideExcelUI`, `UI_ShowExcelUI` and `UI_SetExcelUI` act on the **active** window. Activate the one you mean first.

Snapshot restoration behaves differently and deliberately so: it targets the **captured** window regardless of which is active. If those two look inconsistent, that is the design — the apply path follows you, the restore path follows the snapshot.

---

## ⚠️ A `TitleBar` failure is reported on restore

```text
TitleBar | captured title-bar window is no longer open; no state was applied
```

**This is correct behaviour, not a defect.** The window whose frame was captured has closed, so there is nothing correct to restore to. The alternative — applying one window's captured frame to whichever window happens to be active — is the silent misdirection this reporting exists to replace.

The same refusal, with nothing written, appears as `captured title-bar window is no longer open or usable` when the retained `Window` no longer responds. From v1.1.3, it appears as `captured title-bar Window/hWnd identity no longer matches` when the retained `Window` reports a different handle: the captured window was recreated, or its handle was reissued.

**Fix** — capture again from the window you intend to restore, or call `UI_ShowExcelUI`, which acts on the active window and needs no snapshot.

> [!NOTE]
> If you upgraded from v1.1.0 and started seeing this, nothing regressed. The previous build performed the wrong write and reported success.

---

## 🪟 A show did not restore the frame I captured

**Symptoms** — you hid the title bar, something else changed the window frame, and your next `UI_ShowExcelUI` left that change in place instead of restoring the frame as it was before your hide.

**This is intended behaviour, not a defect.** While this component holds a frame hidden, a frame change made by Excel or another add-in contradicts the bits it last wrote. The registry then discards its stored baseline instead of overriding the other component's change. The next show starts from the live frame. From v1.1.3, it keeps that frame if it already has a complete caption; otherwise it merges in the full owned frame (caption, system menu, sizing frame, minimize and maximize boxes).

**Fix** — if you need specific frame bits back, set them yourself after the show. A snapshot does not help here: it records only whether the title bar was visible, and restores it through the same frame registry as a show. From v1.1.3, `UI_ShowExcelUI` either leaves a complete caption or reports a `TitleBar` failure. It does not promise the frame you had before the hide.

> [!NOTE]
> Upgrading from v1.1.1 and seeing this for the first time is expected. The previous build re-applied its stored baseline over whatever the window actually carried. See [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes).

---

## 🪟 A title-bar call is refused

From v1.1.3, these texts can follow `TitleBar |` or `Ribbon |` in a failure entry:

| Text | Meaning | What to do |
|---|---|---|
| `no active Excel Window is available` | No workbook window is active, so there is no frame to address | Activate a workbook window and retry |
| `the active Excel Window is not the active native frame` | `Application.ActiveWindow` and `Application.Hwnd` disagree, usually during an activation change | Retry once the window switch has finished |
| `unable to allocate title-bar frame state` | No open Excel window reports the handle, or the frame registry could not grow | Activate a workbook window and retry |
| `title-bar show did not produce a visible caption` / `title-bar show completed without a visible caption` | The readback after a show lacks `WS_BORDER` or `WS_DLGFRAME` | Retry `UI_ShowExcelUI`; if it persists, restart Excel |
| `no active Excel Window owns the Ribbon; its state was not captured` | Capture found no active window for the Ribbon | Capture with a workbook window active |

---

## 🎀 Ribbon does not react

**Symptoms** — `Ribbon:=UI_Hide` appears to do nothing, while other elements respond.

**Causes** — host-specific Ribbon behaviour, Excel 4 macro restrictions in the environment, or transient UI lag.

**Check**

- Do other application-level elements respond? If so, the API path is fine.
- Allow a short settle period after the call.
- Run `Test_EXCEL_UI_RunCore` and read the Immediate Window.
- Run `Test_EXCEL_UI_RunRibbonSdiProbe` to characterize the behaviour on your host.
- In the demo, use **REFRESH STATE** and read the **NOW** column to see what the active window reports.

> [!NOTE]
> Ribbon control depends on legacy macro support and is documented as best effort. A failed Ribbon *read* does not block the *write* — it only disables no-op suppression.

---

## 🪟 Title bar does not hide cleanly

**Symptoms** — a thin strip remains, or the round-trip looks slightly inconsistent.

**Causes** — the WinAPI path is best effort; residual non-client frame rendering; Excel version, window state or desktop composition differences.

**Check**

- Test in both restored and maximized states.
- Run `Test_EXCEL_UI_RunTitleBarOnly`.
- With two workbooks open, run `Test_EXCEL_UI_RunTitleBarSdiIdentity`.
- Read [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes).

---

## 🔁 Title bar will not come back

**Symptom** — `UI_ShowExcelUI` reports success but the title bar stays hidden.

**Cause** — up to v1.1.2, a show fell back to the full owned frame only when its baseline was all zero. Pre-release v1.1.0 builds lacked even that: if the first title-bar call after a VBA project reset was a *show* while the frame was already hidden, the module captured an all-zero baseline and the merge became a no-op. A baseline with some owned bits but not the complete caption (`WS_BORDER` and `WS_DLGFRAME` together) was re-applied and reported as success. A style with only one of the two bits has no caption bar.

**Fixed in v1.1.3** — a show uses the full owned frame for every baseline without the complete `WS_CAPTION` mask, and reports `TitleBar | title-bar show did not produce a visible caption` when the readback still lacks it ([#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6)).

**If you see it on v1.1.2** — upgrade all four `src/` modules. To recover immediately, restart Excel: the window style belongs to the process and resets with it.

---

## 📸 Restore does not reproduce everything

**Expected when:**

| Situation | Behaviour |
|---|---|
| A captured window was closed | Reported and skipped — state is never applied to a replacement |
| A window opened after capture | Left unchanged — nothing was captured for it |
| An element was unreadable at capture | Left alone — restore never writes an uncaptured value |
| The captured title-bar window was closed | Reported as a `TitleBar` failure — never redirected |
| The captured Ribbon window is closed or not active at restore | Reported as a `Ribbon` failure; nothing is written and no window is activated (in v1.1.2, applied to the active window). From v1.2.0, `RibbonPolicy:=UI_RibbonActivateCapturedWindow` restores a captured window that is open but not active |

Windows being **reordered** is *not* a cause. Restoration matches by retained object identity, not collection index. See [Snapshots](Snapshots).

Look for entries like:

```text
WindowIdentity [Book1 :: Book1] | captured window is no longer open or usable; no state was applied
```

---

## ☑️ Demo check boxes do not follow the UI

Expected from v1.2.0. The check boxes are only the **selection** for the next **SHOW SELECTED UI** or **HIDE SELECTED UI**; only **SELECT ALL**, **CLEAR ALL** and **RESET SHEET** change them. The current state is in the read-only **NOW** column, which **REFRESH STATE** reads again. `Demo_SyncCheckBoxesToUI` no longer exists; `Demo_RefreshUIState` replaces it.

If the sheet looks wrong, verify it is named `DEMO_UI` and rebuild it with `Demo_CreateDemoSheet`. A workbook from v1.1.0, v1.1.1 or v1.1.2 predates this sheet, and its control wiring does not match it. See [Demo Workbook](Demo-Workbook).

---

## 💥 Demo builder overwrote my content

Expected. `Demo_CreateDemoSheet` performs a destructive rebuild of `DEMO_UI`. Do not store unrelated data on that sheet.

---

## 📝 Immediate Window shows failures but execution continued

Normal. The project is deliberately fail-soft: one failed element does not stop later ones.

Some diagnostics appear during a **passing** test run — `UI_ResetExcelUIToSnapshot failed @ NoSnapshot` during `TST_Case_ResetWithoutSnapshot_NoOp` is the expected behaviour being observed.

> [!TIP]
> If you need failures as data rather than log output, use `UI_SetExcelUI_WithResult` and inspect `FailureCount` and `FailureList`.

---

## 🔢 A diagnostic reads `0:` with no description

You are on an intermediate pre-release build. The error-text builders read the `Err` object *after* `On Error Resume Next`, and any form of `On Error` resets `Err`. Fixed in v1.1.0 as shipped — update all four `src/` modules.
