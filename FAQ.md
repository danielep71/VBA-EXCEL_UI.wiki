# VBA-EXCEL_UI FAQ

## 1) What is VBA-EXCEL_UI in one sentence?

It is a VBA module that centralizes control of Excel interface visibility so your workbook can behave like a guided application.

---

## 2) What problem does it solve?

Without a central UI layer, VBA projects often scatter `Application.Display...` and window settings everywhere. This module gives you one consistent, reusable API for UI policies.

---

## 3) Which Excel UI elements can I control?

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar
- Headings
- Workbook Tabs
- Gridlines
- Title Bar (Windows via WinAPI)

---

## 4) What does “tri-state API” mean?

For each UI element you can choose:

- `uiShow`
- `uiHide`
- `uiLeaveUnchanged`

This lets you modify only what you care about without disturbing the rest.

---

## 5) How do I avoid leaving Excel in a weird state?

Use snapshot + restore:

1. `UI_CaptureExcelUIState`
2. Apply your UI changes
3. `UI_ResetExcelUIToSnapshot`

This is the safest pattern for temporary workflow-specific UI changes.

---

## 6) Is it Windows-only?

Core UI toggles are broadly VBA/Excel concepts, but full support (especially title bar behavior) is designed for Excel on Windows.

---

## 7) Can I use this in production workbooks?

Yes. The project includes a regression-test module and a structured-result path to improve reliability and diagnosability.

---

## 8) What is `UI_SetExcelUI_WithResult` for?

It returns structured diagnostics so callers can inspect outcomes programmatically, instead of relying only on Immediate Window logging.

---

## 9) What if I only need “hide all” or “show all” quickly?

Use convenience wrappers:

- `UI_HideExcelUI`
- `UI_ShowExcelUI`

Then refine behavior with `UI_SetExcelUI` if needed.

---

## 10) Does this module modify workbook content?

No. It controls interface presentation only.

---

## 11) How do I run the tests?

Import `test/M_EXCEL_UI_REGRESSION_TESTS.bas` and run:

- `Test_EXCEL_UI_RunAll`
- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`

---

## 12) Do I need the demo files?

No. They are optional but useful for onboarding and manual verification.

---

## 13) Where does this fit in the broader ecosystem?

It is a module inside the Excel VBA Runtime Framework and acts as the UI-control layer.

---

## 14) Best practices checklist

- Keep UI policy in one place.
- Prefer tri-state calls over broad toggles when possible.
- Capture before temporary changes; reset after.
- Run regression tests before shipping.
- Avoid mixing UI concerns with business logic code.
