### 🪟 VBA Excel UI

**[🏠 Home](Home)**

---

### 📚 Guides

- [📦 Installation](Installation)
- [🧩 Core API](Core-API)
- [🎯 Target Scopes](Target-Scopes)
- [🎚️ Managed UI Elements](Managed-UI-Elements)
- [📸 Snapshots](Snapshots)
- [🏗️ Architecture](Architecture)
- [🪟 Title Bar / WinAPI](Title-Bar---WinAPI-Notes)

### 🛠️ Practical

- [💡 Examples](Examples)
- [🖼️ Demo Workbook](Demo-Workbook)
- [✅ Regression Tests](Regression-Tests)
- [🧯 Troubleshooting](Troubleshooting)
- [❓ FAQ](FAQ)

---

### ⚡ Core workflow

```vb
UI_SetExcelUI
UI_SetExcelUI_WithResult
UI_HideExcelUI
UI_ShowExcelUI
```

### 📸 Snapshot workflow

```vb
UI_CaptureExcelUIState
UI_CaptureExcelUIState_WithResult
UI_ResetExcelUIToSnapshot
UI_ResetExcelUIToSnapshot_WithResult
UI_HasExcelUIStateSnapshot
UI_ClearExcelUIStateSnapshot
```

### 🎯 Enums

```vb
UIVisibility
UIWindowTargetScope
UIRibbonRestorePolicy
```

### ✅ Release gate

```vb
Test_EXCEL_UI_RunReleaseCertification
```

### 🔬 Other runners

```vb
Test_EXCEL_UI_RunAll
Test_EXCEL_UI_RunCore
Test_EXCEL_UI_RunTitleBarOnly
Test_EXCEL_UI_RunSnapshotIdentity
Test_EXCEL_UI_RunTitleBarSdiIdentity
Test_EXCEL_UI_RunAchievedStateVerification
Test_EXCEL_UI_RunRibbonSdiProbe
Test_EXCEL_UI_RunCertificationSelfTest
Test_EXCEL_UI_RunOwnershipCleanupChecks
```

---

### 🆘 Stuck?

```vb
UI_ShowExcelUI
```

---

- [📄 Changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)
- [🔬 Ribbon SDI behaviour](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md)
- [⬇️ Releases](https://github.com/danielep71/VBA-EXCEL_UI/releases)
