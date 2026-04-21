### EXCEL_UI Wiki

- [Home](Home)
- [Core API](Core-API)
- [Managed UI Elements](Managed-UI-Elements)
- [Demo Workbook](Demo-Workbook)
- [Regression Tests](Regression-Tests)
- [Title Bar / WinAPI Notes](Title-Bar---WinAPI-Notes)
- [Troubleshooting](Troubleshooting)
- [Examples](Examples)
- [FAQ](FAQ)

---

### Core workflows

- **Selective control**
  - `UI_SetExcelUI`
  - `UI_SetExcelUI_WithResult`

- **Full managed shell**
  - `UI_HideExcelUI`
  - `UI_ShowExcelUI`

- **Explicit state lifecycle**
  - `UI_CaptureExcelUIState`
  - `UI_ResetExcelUIToSnapshot`
  - `UI_HasExcelUIStateSnapshot`
  - `UI_ClearExcelUIStateSnapshot`

---

### Demo workbook

- `Demo_CreateDemoSheet`
- `Demo_ShowSelectedUI`
- `Demo_HideSelectedUI`
- `Demo_SyncCheckBoxesToUI`
- `Demo_CaptureUIState`
- `Demo_ResetUIToCapturedState`

---

### Validation

- `Test_EXCEL_UI_RunCore`
- `Test_EXCEL_UI_RunTitleBarOnly`
- `Test_EXCEL_UI_RunAll`
