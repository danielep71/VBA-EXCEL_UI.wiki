# 📦 Installation

[![Modules](https://img.shields.io/badge/Required_Modules-4-c2185b?style=flat-square)](#required-production-modules)
[![Optional](https://img.shields.io/badge/Optional-demo_%2B_tests-6f42c1?style=flat-square)](#optional-modules)
[![Dependencies](https://img.shields.io/badge/External_Dependencies-none-2ea44f?style=flat-square)](#no-external-dependencies)

> [!IMPORTANT]
> **v1.1.0 uses a four-module production package.** Importing only `M_EXCEL_UI.bas` is not a valid installation and will fail to compile with *Sub or Function not defined*.

---

## 🧩 Required production modules

All four, into the same VBA project:

```text
src/M_EXCEL_UI_RUNTIME.bas     ← import first
src/M_EXCEL_UI_TITLEBAR.bas
src/M_EXCEL_UI_SNAPSHOT.bas
src/M_EXCEL_UI.bas             ← import last
```

| Module | Owns | Public API |
|---|---|:---:|
| `M_EXCEL_UI` | The documented `UI_…` facade | ✅ |
| `M_EXCEL_UI_RUNTIME` | Result buffers, diagnostics, property access, quiet-update scope | — |
| `M_EXCEL_UI_SNAPSHOT` | Snapshot state, retained window identities, capture and restore | — |
| `M_EXCEL_UI_TITLEBAR` | WinAPI declarations, owned style bits, frame refresh | test seam only |

> [!TIP]
> Import order does not strictly matter — VBA resolves at compile time — but the order above matches the dependency direction and makes a partial import obvious sooner.

---

## 🔗 Dependency graph

```text
M_EXCEL_UI
├── M_EXCEL_UI_RUNTIME
├── M_EXCEL_UI_TITLEBAR
└── M_EXCEL_UI_SNAPSHOT
    ├── M_EXCEL_UI_RUNTIME
    └── M_EXCEL_UI_TITLEBAR
```

The graph is deliberately acyclic. `M_EXCEL_UI_RUNTIME` and `M_EXCEL_UI_TITLEBAR` have **no project-module dependency**, which is why `M_EXCEL_UI_TITLEBAR` carries its own error-text builder rather than calling the runtime one.

---

## 🧪 Optional modules

| Purpose | Modules |
|---|---|
| Regression harness | `test/M_EXCEL_UI_REGRESSION_TESTS.bas` |
| Interactive demo | `demo/M_EXCEL_UI_DEMO.bas` + `demo/M_DEMO_BUILDER.bas` |

Both are optional. Neither is required by production code.

---

## 🚀 Fresh installation

1. Open the VBA editor — <kbd>Alt</kbd>+<kbd>F11</kbd>
2. **File → Import File…** for each of the four `src/` modules
3. **Debug → Compile VBAProject**
4. Verify:

```vb
Debug.Print UI_HasExcelUIStateSnapshot   'expect False
UI_ShowExcelUI                           'expect no error
```

---

## ⬆️ Upgrading from v1.0.1

The single-module installation must be **replaced**, not supplemented:

1. Remove the existing `M_EXCEL_UI` module from the project.
2. Import all four `src/` modules.
3. Recompile.

> [!NOTE]
> No caller code changes. Every public procedure, enum member, parameter order and default from v1.0.1 is preserved. Existing calls compile and behave identically.

---

## ⚙️ Module settings

All production modules use:

```vb
Option Explicit
Option Private Module
```

`Option Private Module` keeps members available inside the containing VBA project while preventing cross-project automation exposure. The `Public` enums remain usable throughout your project.

---

## 🧯 Common problems

| Symptom | Cause | Fix |
|---|---|---|
| *Sub or Function not defined* | Partial import | Import all four `src/` modules |
| *Ambiguous name detected* | Module imported twice | Remove duplicates, re-import once |
| *Expected module name differs* | Renamed file | The `Attribute VB_Name` line wins; keep filenames matching |
| *Compile error on `LongPtr`* | Pre-VBA7 host | Supported via conditional compilation; check the host is Excel for Windows |
| Excel UI left hidden after an interrupted test | Project reset mid-run | Run `UI_ShowExcelUI` |

---

## 🚫 No external dependencies

No installer. No COM add-in. No third-party DLL. No non-standard VBA reference. No package manager.

---

## 📄 Canonical reference

The authoritative installation document is [`INSTALLATION.md`](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md) in the repository, which additionally covers snapshot lifetime, release-asset building, line-ending policy and component removal.
