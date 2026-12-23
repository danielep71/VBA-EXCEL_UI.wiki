# 🚀 Getting started

> Applies to v1.3.0 for the modules, and to v1.4.0, not released yet, for the
> add-in.

There are two ways in. Pick the one that fits you; both take about ten minutes.

| Path | For | You need |
|---|---|---|
| [A. Load the add-in](#-a-load-the-add-in) | Using the features from a Ribbon tab | Desktop Excel for Windows, and permission to load an add-in |
| [B. Import the modules](#-b-import-the-modules) | Calling the API from your own VBA | Desktop Excel for Windows, the VBA editor, and a macro-enabled workbook |

Both need desktop Excel for Windows. I certify releases on 64-bit Office only.

---

## 🧩 A. Load the add-in

<p align="center">
  <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/addin-tab.png" alt="The Excel UI tab of the add-in">
</p>

The add-in is a release asset from v1.4.0 on. Until v1.4.0 is published, you
can build it from a clone of the repository with
`tools\Build-EXCEL_UI-AddIn.cmd`, as
[RELEASING](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md#excel-add-in)
describes.

1. **Download** `EXCEL_UI_vX.Y.Z.xlam` from the
   [release](https://github.com/danielep71/VBA-EXCEL_UI/releases). Check its
   SHA-256 against the one the release page shows next to the file:

   ```powershell
   Get-FileHash -Algorithm SHA256 .\EXCEL_UI_vX.Y.Z.xlam
   ```

2. **Unblock it.** Right-click the file, choose **Properties**, tick
   **Unblock** and click **OK**. Excel blocks the macros of a downloaded file
   until you do.
3. **Keep it in one place**, for example `%APPDATA%\Microsoft\AddIns`.
4. **Load it.** In Excel, open **File → Options → Add-ins**, choose
   **Excel Add-ins** in **Manage**, click **Go…**, then **Browse…**, select
   the file and make sure its box is ticked.
5. **Enable its macros** if Excel shows a security notice. The add-in is not
   signed, so Excel applies your macro settings to it.
6. **Try it.** Open a workbook, go to the **Excel UI** tab and press
   **Gridlines**: the gridlines of the active window disappear. Press it again
   to bring them back.
7. **Learn the way back.** Press **Ribbon** to hide the Ribbon, then press
   **Ctrl+Shift+U**: every element comes back, the Ribbon included.

If the buttons do nothing, see
[the add-in does nothing](Troubleshooting-and-FAQ#-the-add-in-tab-does-nothing).
The [Excel add-in](Excel-Add-in) page describes every button.

---

## 💻 B. Import the modules

The component is four modules, and all four are required. Importing only
`M_EXCEL_UI.bas` is not a valid installation.

1. **Get the source** of one release: download
   `VBA-EXCEL_UI-X.Y.Z.zip` from the
   [release](https://github.com/danielep71/VBA-EXCEL_UI/releases), or check out
   its tag. Do not mix files from different versions.
2. **Back up** the workbook you will change.
3. **Import the modules.** Open the workbook, press **Alt+F11**, select its
   project and use **File → Import File…** for each module, in this order:

   ```text
   src/M_EXCEL_UI_RUNTIME.bas
   src/M_EXCEL_UI_TITLEBAR.bas
   src/M_EXCEL_UI_SNAPSHOT.bas
   src/M_EXCEL_UI.bas
   ```

4. **Compile** with **Debug → Compile VBAProject**. No error should appear.
5. **Save** in a macro-enabled format such as `.xlsm`, `.xlsb` or `.xlam`.
6. **Make your first calls.** Open the Immediate Window with **Ctrl+G** and run
   each line in turn:

   ```vb
   UI_HideExcelUI
   UI_ShowExcelUI
   ?UI_HasExcelUIStateSnapshot
   ```

   The first hides all eight elements: the Ribbon and the title bar of the
   active window, the headings, sheet tabs and gridlines of every window, and
   Excel's status bar, scroll bars and formula bar. The second shows them
   again. The third prints `False`, because nothing has been captured yet.

7. **Change only what you need.** An argument you leave out is not touched:

   ```vb
   UI_SetExcelUI Headings:=UI_Hide, Gridlines:=UI_Hide
   ```

8. **Put things back as they were.** Capture first, then restore:

   ```vb
   UI_CaptureExcelUIState
   UI_HideExcelUI
   UI_ResetExcelUIToSnapshot
   UI_ClearExcelUIStateSnapshot
   ```

`UI_ShowExcelUI` shows everything; it does not put back what was there before.
Use a [snapshot](Snapshots-and-Ribbon-Policy) when the user's own layout
matters.

From a clone of the repository on Windows, `tools\Sync-EXCEL_UI-VBA.cmd`
imports the modules into a closed `.xlsm` for you
([docs/EXCEL.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md#workbook-sync)).

## 👉 Next steps

- [Using the API](Using-the-API): every call, the target scopes and the
  structured results.
- [Recipes](Recipes): complete code for a dashboard, an analyst view and more.
- [Demo workbook](Demo-Workbook): try every feature from one sheet.

## 📚 Repository documents

- [INSTALLATION: Production source package](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#production-source-package)
- [INSTALLATION: Excel add-in](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#excel-add-in)
- [INSTALLATION: Validation](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#validation)
- [README: Quick start](https://github.com/danielep71/VBA-EXCEL_UI#quick-start)
