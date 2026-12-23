# 🏠 VBA Excel UI

[![Release](https://img.shields.io/github/v/release/danielep71/VBA-EXCEL_UI?style=for-the-badge&label=Release&color=2ea44f)](https://github.com/danielep71/VBA-EXCEL_UI/releases/latest)
[![Excel VBA](https://img.shields.io/badge/Excel_VBA-64--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](Getting-Started)
[![Windows](https://img.shields.io/badge/Platform-Windows-0078D6?style=for-the-badge&logo=windows&logoColor=white)](Getting-Started)
[![Excel certification](https://img.shields.io/badge/Excel_certification-6%2F6_units_PASS-2ea44f?style=for-the-badge)](Testing-and-Certification)
[![License](https://img.shields.io/badge/License-MIT-2ea44f?style=for-the-badge)](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/LICENSE)

> Applies to v1.3.0. The Excel add-in pages describe v1.4.0, which is not
> released yet.

VBA Excel UI shows and hides the parts of the Excel window on Windows: the
Ribbon, the status bar, the scroll bars, the formula bar, the row and column
headings, the sheet tabs, the gridlines and the title bar. Use it to turn a
workbook into something that looks like an application, such as a dashboard,
a data-entry form or a kiosk screen, and to give Excel back to the user as it
was when they are done.

You can call it from VBA, with one call per change and a snapshot that puts
everything back. From v1.4.0 you can also load it as an Excel add-in with its
own Ribbon tab, with no VBA at all. It makes no change you did not ask for. A
failure never stops the rest of the call, and you can ask for every failure as
data.

<p align="center">
  <img width="100%"
       alt="VBA Excel UI hides and shows the Excel shell"
       src="https://github.com/user-attachments/assets/702a3603-3744-4012-8a4c-fcf44d39bba8">
</p>

| On a Ribbon tab, with the add-in | From VBA, as in the demo workbook |
|---|---|
| <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/addin-tab.png" alt="The Excel UI tab of the add-in"> | <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/demo-kiosk.png" alt="The demo workbook with all eight elements hidden"> |

## 👥 Who it is for

- **People who use Excel and do not write VBA.** Load the add-in and use the
  **Excel UI** tab: see [Excel add-in](Excel-Add-in).
- **People who build workbooks in VBA.** Import four modules and call
  `UI_SetExcelUI`, `UI_HideExcelUI` and `UI_ShowExcelUI`: see
  [Getting started](Getting-Started) and [Using the API](Using-the-API).

## 📌 Current version

The current release is
[v1.3.0](https://github.com/danielep71/VBA-EXCEL_UI/releases/tag/v1.3.0). It
runs on desktop Excel for Windows, and I certify it on 64-bit Office only.
Excel for macOS, Excel for the web and 32-bit Office are not certified. The
[changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)
lists what each release changed.

## 🧭 Start here

| I want to… | Read |
|---|---|
| Hide and show Excel elements without writing code | [Excel add-in](Excel-Add-in) |
| Install the modules and make my first call | [Getting started](Getting-Started) |
| Understand the calls, the scopes and the results | [Using the API](Using-the-API) |
| Hide the UI and put it back exactly as it was | [Snapshots and the Ribbon policy](Snapshots-and-Ribbon-Policy) |
| Know what hiding the title bar does | [Title bar](Title-Bar) |
| Copy working code for a common case | [Recipes](Recipes) |
| Try every feature on one sheet | [Demo workbook](Demo-Workbook) |
| Get the Excel UI back, or understand a failure | [Troubleshooting and FAQ](Troubleshooting-and-FAQ) |
| Know how a release is tested in Excel | [Testing and certification](Testing-and-Certification) |
| Check a file I downloaded | [Releases and verification](Releases-and-Verification) |
| Change the code | [Development](Development) |

> [!TIP]
> If the Excel interface is stuck hidden, run `UI_ShowExcelUI` in the
> Immediate Window (Alt+F11, then Ctrl+G), or press Ctrl+Shift+U while the
> add-in is loaded. [Troubleshooting](Troubleshooting-and-FAQ#-excel-is-stuck-hidden)
> explains what else to try.

## 📚 Repository documents

This Wiki is a guide. The exact rules, signatures and procedures are in the
repository, next to the code, and each page links to the ones it relies on:

- [README](https://github.com/danielep71/VBA-EXCEL_UI#readme): what the
  component does and the public API
- [INSTALLATION](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md):
  modules, import order, the add-in, upgrade and removal
- [docs/](https://github.com/danielep71/VBA-EXCEL_UI/tree/main/docs): examples,
  troubleshooting, architecture, the title bar and the Excel tooling
