# 🎚️ Managed UI Elements

[![Elements](https://img.shields.io/badge/managed_elements-8-217346?style=flat-square)](#-at-a-glance)
[![Scopes](https://img.shields.io/badge/scope_categories-3-0969da?style=flat-square)](#-three-scopes-not-two)
[![Version](https://img.shields.io/badge/wiki_tracks-v1.2.0-217346?style=flat-square)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)

Eight elements, three scope categories, and one distinction that is easy to get wrong.

---

## 📊 At a glance

| Element | Scope | Mechanism | `TargetScope` | Identity-safe restore | Reliability |
|---|---|---|:---:|:---:|---|
| 🎀 Ribbon | **Active window** | `ExecuteExcel4Macro` | — | ⚠️ fails closed by default | ⚠️ Best effort |
| 📊 Status Bar | Application | `Application.DisplayStatusBar` | — | n/a | ✅ Object model |
| ↕️ Scroll Bars | Application | `Application.DisplayScrollBars` | — | n/a | ✅ Object model |
| ƒ Formula Bar | Application | `Application.DisplayFormulaBar` | — | n/a | ✅ Object model |
| 🔢 Headings | Window | `Window.DisplayHeadings` | ✅ | ✅ | ✅ Object model |
| 📑 Workbook Tabs | Window | `Window.DisplayWorkbookTabs` | ✅ | ✅ | ✅ Object model |
| ▦ Gridlines | Window | `Window.DisplayGridlines` | ✅ | ✅ | ✅ Object model |
| 🪟 Title Bar | **Active window** | WinAPI on the captured handle | — | ✅ | ⚠️ Best effort |

---

## 🧭 Three scopes, not two

It is tempting to read this table as *application-level* versus *window-level*. That reading is wrong, and it is wrong in the direction that causes bugs.

```text
Application            one state for the whole Excel process
Active window          per window, but no API accepts a window argument
Window (targetable)    per window, and TargetScope selects which
```

The middle row is the one that surprises people. Modern Excel uses the **Single Document Interface**: each workbook window is a separate top-level OS window with its own Ribbon and its own frame. Neither the Ribbon API nor the title-bar API takes a window parameter, so both act on **whichever window is active at the moment of the call** — which looks application-level from the outside and is not.

> [!IMPORTANT]
> `TargetScope` does not apply to the Ribbon or the title bar, but that is **not** because they are application-wide. It is because Excel exposes no way to address a specific window for either one. See [Target Scopes](Target-Scopes).

---

## 🖥️ Application-level

Genuinely one state for the Excel process. Window targeting does not apply, and there is nothing per-window to be safe about.

### 📊 Status Bar · ↕️ Scroll Bars · ƒ Formula Bar

Straightforward `Application.Display…` properties, written through the shared late-bound helper with read-before-write no-op suppression.

> [!NOTE]
> Excel also changes each window's Workbook Tabs when the Scroll Bars change. Before v1.2.0, `UI_SetExcelUI(ScrollBars:=UI_Show)` therefore showed the sheet tabs as well, and `UI_Hide` hid them, although `WorkbookTabs` was `UI_LeaveUnchanged`. From v1.2.0, `UI_SetExcelUI`, `UI_SetExcelUI_WithResult` and snapshot restore write back the Workbook Tabs each window had, so a call that changes only the Scroll Bars leaves the sheet tabs as they were. A failed write-back is reported as `WorkbookTabs [<window>]` ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)).

---

## 🪟 Active-window elements

### 🎀 Ribbon

The only element without a plain Boolean property.

- **Write** — `Show.TOOLBAR("Ribbon", True/False)` via `Application.ExecuteExcel4Macro`
- **Read** — `Application.CommandBars("Ribbon").Visible`, falling back to `Get.ToolBar(7, "Ribbon")`

> [!NOTE]
> A failed Ribbon **read** is not a failure of the operation. It only disables no-op suppression; the write is still attempted. Ribbon control depends on legacy macro support in the host and is documented as best effort throughout.

**Measured behaviour.** Hiding the Ribbon while window A is active leaves A hidden and **B visible**. Showing it while B is active leaves B visible and A still hidden. A window created *after* a hide inherits the hidden state.

> [!WARNING]
> **Ribbon restoration is not window-identity-safe.** In v1.1.2, a snapshot captured with window A active and restored with window B active applied A's value to **B** and reported success. From v1.1.3, capture records the window the Ribbon was read from. Restore writes the Ribbon only while that window is open and active. Otherwise it reports a `Ribbon` failure, writes nothing and activates no window ([#23](https://github.com/danielep71/VBA-EXCEL_UI/issues/23)).
>
> That is still the default. From v1.2.0, you can opt in with `RibbonPolicy:=UI_RibbonActivateCapturedWindow`: restore activates the captured window, writes the Ribbon and returns focus. Because activation changes focus and fires your event handlers, you have to ask for it ([#44](https://github.com/danielep71/VBA-EXCEL_UI/issues/44)); see [Ribbon restore policies](Snapshots#ribbon-restore-policies). Measurements: [RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md).

### 🪟 Title Bar

Excel exposes no object-model switch, so this uses WinAPI on the top-level window handle.

The module claims exactly five `GWL_STYLE` bits — `WS_CAPTION`, `WS_SYSMENU`, `WS_THICKFRAME`, `WS_MINIMIZEBOX`, `WS_MAXIMIZEBOX` — and **merges only those into the current style**.

> [!WARNING]
> It does **not** restore a whole previously captured style value. Doing so would overwrite unrelated style changes made later by Excel or another component. Every unrelated bit is preserved exactly.

Unlike the Ribbon, the title bar **is** identity-safe on restore. `SetWindowLong` accepts an explicit handle, so a snapshot records the window a value was read from and writes back to that same window. If it has closed, restoration reports a failure naming it rather than writing elsewhere. The snapshot keeps the Excel `Window` and the handle read from that same `Window`, and from v1.1.3 restore also refuses when they no longer agree.

`WS_CAPTION` is the composite `WS_BORDER | WS_DLGFRAME`, and a title bar is visible only when both bits are set. From v1.1.3, every visibility read and every show tests `(style And WS_CAPTION) = WS_CAPTION`, and a show reports success only when a readback finds the complete mask. Otherwise it reports a `TitleBar` failure.

Frame state is held **per window**, so operating on one workbook window never discards the baseline captured for another.

Full detail in **[Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)**.

---

## 🎯 Targetable window elements

### 🔢 Headings · 📑 Workbook Tabs · ▦ Gridlines

Written through `Window.DisplayHeadings`, `Window.DisplayWorkbookTabs` and `Window.DisplayGridlines`.

Which windows are visited depends on the requested scope:

| Scope | Visits |
|---|---|
| `UI_TargetAllExcelWindows` *(default)* | `Application.Windows` |
| `UI_TargetActiveWindow` | `Application.ActiveWindow` |
| `UI_TargetActiveWorkbookWindows` | `ActiveWorkbook.Windows` |

> [!IMPORTANT]
> Snapshot restoration for these three is **identity-safe**. State is matched by the retained `Window` object, never by collection index, so reordered windows restore correctly and a replacement window never inherits another window's state. See [Snapshots](Snapshots).

Each window has its own error boundary: one unusable window is recorded and skipped, and the remaining windows are still attempted.

---

## 🧭 Diagnosing by scope

When something behaves unexpectedly, the scope category usually points at the cause:

| Symptom | Look at |
|---|---|
| Whole Excel instance affected | Application-level property |
| Some windows changed, others not | Target scope, or a per-window failure entry |
| Ribbon changed on the wrong window | Expected — the Ribbon follows the active window |
| `Ribbon` failure reported on restore | The captured window is closed or, under the default policy, not active; nothing was written |
| `RibbonActivate` or `RibbonFocus` failure on restore | The activation policy could not activate the captured window, or could not return focus to the window that was active |
| Sheet tabs changed with the Scroll Bars | Expected only before v1.2.0 ([#348](https://github.com/danielep71/VBA-EXCEL_UI/issues/348)) |
| Title bar changed on the wrong window | `UI_SetExcelUI` acts on the active window; restore does not |
| `TitleBar` failure reported on restore | The captured window has closed, or its retained `Window` no longer responds or reports another handle; nothing was written |
| Frame looks wrong | WinAPI path, window state, desktop composition |

Failure entries name the element and, for window-level work, the window:

```text
Headings [Book1 :: Book1] | <reason>
TitleBar | captured title-bar window is no longer open; no state was applied
```

---

## 🚫 Not a security boundary

Hiding Excel UI does not prevent a knowledgeable user or other code from changing workbook or application state. Use workbook protection and Excel security features for that.
