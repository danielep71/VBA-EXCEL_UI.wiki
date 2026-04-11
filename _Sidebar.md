### EXCEL_UI Wiki

- [Home](Home)
- [Core API](Core-API)
- [Managed UI Elements](Managed-UI-Elements)
- [Demo Workbook](Demo-Workbook)
- [Regression Tests](Regression-Tests)
- [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)
- [Troubleshooting](Troubleshooting)
- [Examples](Examples)

---

### Core workflows

- **Selective control**
  - `K_SetExcelUI`
  - `K_SetExcelUI_WithResult`

- **Full managed shell**
  - `K_HideExcelUI`
  - `K_ShowExcelUI`

- **Explicit state lifecycle**
  - `K_CaptureExcelUIState`
  - `K_ResetExcelUIToSnapshot`
  - `K_HasExcelUIStateSnapshot`
  - `K_ClearExcelUIStateSnapshot`

---

### Demo workbook

- `Demo_CreateExcelUISheet`
- `Demo_ShowSelectedExcelUI`
- `Demo_HideSelectedExcelUI`
- `Demo_SyncCheckBoxesToCurrentUI`
- `Demo_CaptureCurrentExcelUIState`
- `Demo_ResetExcelUIToCapturedState`

---

### Validation

- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`
- `Test_EXCEL_UI_RunAll`
