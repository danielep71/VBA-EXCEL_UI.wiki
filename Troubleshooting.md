# 🧯 Troubleshooting

[![Recovery](https://img.shields.io/badge/stuck%3F-UI__ShowExcelUI-d73a49?style=flat-square)](#-excel-ui-is-stuck-hidden)

---

## 🆘 Excel UI is stuck hidden

**Run this first:**

```vb
UI_ShowExcelUI
```

It shows every managed element, needs no snapshot, and works from any state — including after a VBA project reset, when the snapshot is gone.

If the module is not currently importable — for example a broken project state — restart Excel. The window style belongs to the process and resets with it.

---

## ⚙️ Compile errors after upgrading

### *Sub or Function not defined*

> [!IMPORTANT]
> **v1.1.0 requires all four `src/` modules.** Importing only `M_EXCEL_UI.bas` is not a valid installation.

Import `M_EXCEL_UI_RUNTIME`, `M_EXCEL_UI_TITLEBAR`, `M_EXCEL_UI_SNAPSHOT` and `M_EXCEL_UI`, then recompile. See [Installation](Installation).

### *Ambiguous name detected*

A module was imported twice, or the v1.0.1 single module was left in place alongside the new ones. Remove duplicates and re-import once each.

---

## 🎀 Ribbon does not react

**Symptoms** — `Ribbon:=UI_Hide` appears to do nothing, while other elements respond.

**Causes** — host-specific Ribbon behaviour, Excel 4 macro restrictions in the environment, or transient UI lag.

**Check**

- Do other application-level elements respond? If so, the API path is fine.
- Allow a short settle period after the call.
- Run `Test_EXCEL_UI_RunCore` and read the Immediate Window.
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
- Read [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes).

---

## 🔁 Title bar will not come back

**Symptom** — `UI_ShowExcelUI` reports success but the title bar stays hidden.

**Cause** — this was a defect in pre-release v1.1.0 builds. If the first title-bar call after a VBA project reset was a *show* while the frame was already hidden, the module captured an all-zero baseline and the merge became a no-op.

**Fixed in v1.1.0 as shipped.** A show with no captured baseline now restores the full owned frame.

**If you see it** — you are running an intermediate build. Update `M_EXCEL_UI_TITLEBAR.bas` to the released version. To recover immediately, restart Excel.

---

## 📸 Restore does not reproduce everything

**Expected when:**

| Situation | Behaviour |
|---|---|
| A captured window was closed | Reported and skipped — state is never applied to a replacement |
| A window opened after capture | Left unchanged — nothing was captured for it |
| An element was unreadable at capture | Left alone — restore never writes an uncaptured value |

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
