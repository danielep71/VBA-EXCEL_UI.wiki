# 🧯 Troubleshooting

[![Recovery](https://img.shields.io/badge/stuck%3F-UI__ShowExcelUI-d73a49?style=flat-square)](#-excel-ui-is-stuck-hidden)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.1.2-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

> [!IMPORTANT]
> **Erratum — 2026-10-28:** recovery remains best effort. A different-style registry check does not prove same-style recycled-hWnd identity, and `UI_ShowExcelUI` can still report false success for incomplete caption styles. See the [title-bar erratum](Title-Bar---WinAPI-Notes) and open [#32](https://github.com/danielep71/VBA-EXCEL_UI/issues/32), [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6) and [#66](https://github.com/danielep71/VBA-EXCEL_UI/issues/66). Do not rerun the unbounded mutation control in a working Excel session.

---

## 🆘 Excel UI is stuck hidden

**Run this first:**

```vb
UI_ShowExcelUI
```

It asks every managed element to show and needs no snapshot, so it also works after a VBA project reset, when the snapshot is gone. It is best effort: a title-bar show can report success without bringing the caption back — see [Title bar will not come back](#-title-bar-will-not-come-back).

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
| Snapshot restore | The active window, **not** the captured one ⚠️ |

**Work around it** by capturing and restoring with the same window active, or by activating each window in turn and calling `UI_SetExcelUI Ribbon:=…` for each.

Measured behaviour: [RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md). v1.1.3 makes a snapshot restore fail closed when the captured window is not the active one ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23)); optionally activating the captured window is a v1.2.0 feature ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)).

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

**Fix** — capture again from the window you intend to restore, or call `UI_ShowExcelUI`, which acts on the active window and needs no snapshot.

> [!NOTE]
> If you upgraded from v1.1.0 and started seeing this, nothing regressed. The previous build performed the wrong write and reported success.

---

## 🪟 A show did not restore the frame I captured

**Symptoms** — you hid the title bar, something else changed the window frame, and your next `UI_ShowExcelUI` left that change in place instead of restoring the frame as it was before your hide.

**This is correct behaviour in v1.1.2, not a defect.** Frame state is keyed by window handle, and Windows reissues a handle once the window holding it has closed. An entry that claims the frame is therefore checked against the live window before it is reused. When the owned bits no longer match what the component wrote, the entry cannot be shown to describe *this* window — it is discarded and the live frame adopted.

The component cannot distinguish "another add-in changed my window" from "this handle now names a different window". Applying a stale baseline to an unrelated window is the worse of the two failures, so it does neither.

**Fix** — if you need specific frame bits back, set them yourself after the show. A snapshot does not help here: it records only whether the title bar was visible, and restores it through the same frame registry as a show. `UI_ShowExcelUI` asks for a visible title bar; it does not promise the frame you had before the hide, and it can report success without a complete caption (see [Title bar will not come back](#-title-bar-will-not-come-back)).

> [!NOTE]
> Upgrading from v1.1.1 and seeing this for the first time is expected. The previous build re-applied its stored baseline over whatever the window actually carried. See [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes).

---

## 🎀 Ribbon does not react

**Symptoms** — `Ribbon:=UI_Hide` appears to do nothing, while other elements respond.

**Causes** — host-specific Ribbon behaviour, Excel 4 macro restrictions in the environment, or transient UI lag.

**Check**

- Do other application-level elements respond? If so, the API path is fine.
- Allow a short settle period after the call.
- Run `Test_EXCEL_UI_RunCore` and read the Immediate Window.
- Run `Test_EXCEL_UI_RunRibbonSdiProbe` to characterize the behaviour on your host.
- In the demo, use **SYNC CHECKBOXES** to see what the module can actually read.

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

**Cause** — the show falls back to the full owned frame only when the baseline it would re-apply is all zero. Pre-release v1.1.0 builds lacked even that: if the first title-bar call after a VBA project reset was a *show* while the frame was already hidden, the module captured an all-zero baseline and the merge became a no-op. v1.1.0 as shipped restores the full owned frame in that case.

A baseline that has some owned bits but not the complete caption (`WS_BORDER` and `WS_DLGFRAME` together) is still re-applied as it is in v1.1.2, and the show reports success. A style with only one of the two bits has no caption bar. Tracked in [#6](https://github.com/danielep71/VBA-EXCEL_UI/issues/6).

**If you see it** — restart Excel. The window style belongs to the process and resets with it.

---

## 📸 Restore does not reproduce everything

**Expected when:**

| Situation | Behaviour |
|---|---|
| A captured window was closed | Reported and skipped — state is never applied to a replacement |
| A window opened after capture | Left unchanged — nothing was captured for it |
| An element was unreadable at capture | Left alone — restore never writes an uncaptured value |
| The captured title-bar window was closed | Reported as a `TitleBar` failure — never redirected |
| The Ribbon was captured with a different window active | ⚠️ Applied to the **active** window — the one known non-identity-safe element |

Windows being **reordered** is *not* a cause. Restoration matches by retained object identity, not collection index. See [Snapshots](Snapshots).

Look for entries like:

```text
WindowIdentity [Book1 :: Book1] | captured window is no longer open or usable; no state was applied
```

---

## ☑️ Demo check boxes do not sync

Verify the sheet is named `DEMO_UI`, the expected check box names exist, and you are calling `Demo_SyncCheckBoxesToUI`. If the sheet looks wrong, rebuild with `Demo_CreateDemoSheet`.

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
