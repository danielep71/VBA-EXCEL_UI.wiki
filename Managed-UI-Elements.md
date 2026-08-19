# 🎚️ Managed UI Elements

[![Elements](https://img.shields.io/badge/managed_elements-8-217346?style=flat-square)](#-at-a-glance)
[![Scopes](https://img.shields.io/badge/scope_categories-3-0969da?style=flat-square)](#-at-a-glance)

Eight elements across three scope categories. The distinction matters, because Excel does not expose them all at the same level.

---

## 📊 At a glance

| Element | Category | Mechanism | Targetable | Reliability |
|---|---|---|:---:|---|
| 🎀 Ribbon | Application | `ExecuteExcel4Macro` | — | ⚠️ Best effort |
| 📊 Status Bar | Application | `Application.DisplayStatusBar` | — | ✅ Object model |
| ↕️ Scroll Bars | Application | `Application.DisplayScrollBars` | — | ✅ Object model |
| ƒ Formula Bar | Application | `Application.DisplayFormulaBar` | — | ✅ Object model |
| 🔢 Headings | Window | `Window.DisplayHeadings` | ✅ | ✅ Object model |
| 📑 Workbook Tabs | Window | `Window.DisplayWorkbookTabs` | ✅ | ✅ Object model |
| ▦ Gridlines | Window | `Window.DisplayGridlines` | ✅ | ✅ Object model |
| 🪟 Title Bar | Main window | WinAPI on `Application.Hwnd` | — | ⚠️ Best effort |

---

## 🖥️ Application-level

Affect the **current Excel instance**, not one workbook. Window targeting does not apply.

### 🎀 Ribbon

The only application-level element without a plain Boolean property.

- **Write** — `Show.TOOLBAR("Ribbon", True/False)` via `Application.ExecuteExcel4Macro`
- **Read** — `Application.CommandBars("Ribbon").Visible`, falling back to `Get.ToolBar(7, "Ribbon")`

> [!NOTE]
> A failed Ribbon **read** is not a failure of the operation. It only disables no-op suppression; the write is still attempted. Ribbon control depends on legacy macro support in the host and is documented as best effort throughout.

### 📊 Status Bar · ↕️ Scroll Bars · ƒ Formula Bar

Straightforward `Application.Display…` properties, written through the shared late-bound helper with read-before-write no-op suppression.

---

## 🪟 Window-level

Applied per Excel window. **These three respond to [target scopes](Target-Scopes).**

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

## 🖼️ Window frame

### 🪟 Title Bar

Excel exposes no object-model switch, so this uses WinAPI against `Application.Hwnd`.

The module claims exactly five `GWL_STYLE` bits — `WS_CAPTION`, `WS_SYSMENU`, `WS_THICKFRAME`, `WS_MINIMIZEBOX`, `WS_MAXIMIZEBOX` — and **merges only those into the current style**.

> [!WARNING]
> It does **not** restore a whole previously captured style value. Doing so would overwrite unrelated style changes made later by Excel or another component. Every unrelated bit is preserved exactly.

Full detail in **[Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)**.

---

## 🧭 Diagnosing by scope

When something behaves unexpectedly, the scope category usually points at the cause:

| Symptom scope | Look at |
|---|---|
| Whole Excel instance affected | Application-level property, or the Ribbon's Excel 4 path |
| Some windows changed, others not | Target scope, or a per-window failure entry |
| Frame looks wrong | WinAPI path, window state, desktop composition |

Failure entries name the element and, for window-level work, the window:

```text
Headings [Book1 :: Book1] | <reason>
```

---

## 🚫 Not a security boundary

Hiding Excel UI does not prevent a knowledgeable user or other code from changing workbook or application state. Use workbook protection and Excel security features for that.
