# 🧯 Troubleshooting and FAQ

> Applies to v1.3.0, and to v1.4.0, not released yet, for the add-in.

## 🆘 Excel is stuck hidden

Bring every element back, in this order, until it works:

1. **With the add-in loaded**, press **Ctrl+Shift+U**.
2. **With the modules in a workbook**, press **Alt+F11**, then **Ctrl+G**, type
   `UI_ShowExcelUI` in the Immediate Window and press Enter. It needs no
   snapshot, so it also works after a VBA project reset.
3. **If an element is still hidden**, activate a workbook window and run it
   again: the Ribbon and the title bar act on the active window.
4. **If nothing works**, save your work and close Excel. The frame style
   belongs to the running Excel process, so a new session starts with a normal
   title bar.

`UI_ShowExcelUI` shows everything; it does not put back the layout you had. If
you still have a snapshot, `UI_ResetExcelUIToSnapshot` does.

## 🩺 Symptoms

| Symptom | Cause | Fix |
|---|---|---|
| *Sub or Function not defined* when you compile | Only some of the four modules were imported | Import all four modules of `src/`, from one release, in order ([Getting started](Getting-Started#-b-import-the-modules)) |
| *Ambiguous name detected* | A module was imported twice, or an old single-module version is still there | Remove the duplicates and import each module once |
| The Ribbon changed on the wrong window | The Ribbon acts on the active window | Activate the window you mean first ([Using the API](Using-the-API#-the-eight-elements)) |
| The title bar changed on the wrong window | Same as the Ribbon | Activate the window you mean first ([Title bar](Title-Bar#-which-window)) |
| Restore left the Ribbon as it was | The captured window was not active, under the default policy | Activate it and restore again, or pass `UI_RibbonActivateCapturedWindow` ([Ribbon policy](Snapshots-and-Ribbon-Policy#-the-ribbon-policy)) |
| Restore did not change a new window | Nothing was captured for it | Capture after the window opens |
| Restore reports a closed window | The captured window was closed | Expected: the state is never written to another window. Capture again |
| `Ribbon:=UI_Hide` does nothing, other elements respond | Ribbon control is best effort and depends on legacy macro support | Wait a moment, then check with `Test_EXCEL_UI_RunCore` or the demo's **NOW** column |
| A thin strip remains when the title bar is hidden | The Windows API path is best effort | Try both the restored and maximized states ([Title bar](Title-Bar#-limits)) |
| A show did not bring back the exact frame I had | Another component changed the frame while it was hidden | Intended: the component adopts the live frame ([Title bar](Title-Bar#-limits)) |
| A test runner refuses to start | A snapshot exists, and the runners never replace yours | Run `UI_ClearExcelUIStateSnapshot`, then try again |
| Failures in the Immediate Window, but the code went on | Normal: one failed element does not stop the others | Use a `_WithResult` call to get them as data |

## 🧩 The add-in tab does nothing

| Symptom | Cause | Fix |
|---|---|---|
| Pressing a button does nothing, and Excel says macros are disabled | The add-in was loaded with its macros blocked | Close Excel. Right-click the `.xlam`, **Properties**, tick **Unblock**. Open Excel and enable the macros at the security notice, or keep the file in a trusted location |
| Two **Excel UI** tabs | Two versions of the add-in are loaded | Clear the box of the old one in **File → Options → Add-ins → Excel Add-ins → Go…** |
| No **Excel UI** tab | The add-in is not loaded, or the Ribbon is hidden | Press **Ctrl+Shift+U**; if nothing happens, load the add-in again |
| The buttons do not match the window | You switched windows, or changed an element from the **View** tab | Press **Refresh** |
| **Restore** leaves the Ribbon as it was | The window active at the capture is not active | Activate it and press **Restore** again |
| Ctrl+Shift+U expands the formula bar | The add-in is not loaded, or its macros are disabled, so Excel's own shortcut applies | Load the add-in and enable its macros |

Excel can tell you why it rejected a Ribbon: turn on **File → Options →
Advanced → General → Show add-in user interface errors**, restart Excel and
load the add-in again.

## 📋 Failure entries

Every failure is one line, `Stage | Detail`. A plain call writes it to the
Immediate Window as `ProcName failed @ Stage | Detail`; a `_WithResult` call
and the add-in's message return it as data. The common ones:

| Entry | Meaning | What to do |
|---|---|---|
| `TitleBar \| no active Excel Window is available` | No workbook window is active | Activate one and try again |
| `TitleBar \| the active Excel Window is not the active native frame` | Excel was switching windows | Try again once the switch has finished |
| `TitleBar \| title-bar show did not produce a visible caption` | The caption did not come back | Run `UI_ShowExcelUI` again; if it persists, restart Excel |
| `TitleBar \| captured title-bar window is no longer open; no state was applied \| …` | The captured window was closed | Expected; capture again |
| `TitleBar \| captured title-bar Window/hWnd identity no longer matches` | The captured window was recreated | Expected; capture again |
| `Ribbon \| captured Ribbon window is not the active window; …` | Default policy and another window is active | Activate the captured window and restore again |
| `RibbonActivate`, `RibbonFocus` | A step of `UI_RibbonActivateCapturedWindow` failed | See [the Ribbon policy](Snapshots-and-Ribbon-Policy#ui_ribbonactivatecapturedwindow) |
| `RestoreInProgress` | An event handler called capture or restore during a restore | The running restore is unchanged; call it after the restore |
| `WindowIdentity [Book1 :: Book1] \| captured window is no longer open or usable; no state was applied \| …` | A captured window was closed | Expected; capture again |
| `TargetScope \| active Excel window is unavailable` | `UI_TargetActiveWindow` with no active window | Activate a window, or use another scope |
| `NoSnapshot` | A restore without a snapshot | Capture first |

[docs/TROUBLESHOOTING.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/TROUBLESHOOTING.md)
explains every entry.

## ❓ FAQ

**Does the snapshot survive closing Excel?**
No. It lives in the memory of the VBA project and is lost on a VBA reset, when
the workbook or add-in that holds the modules closes, and when Excel exits.

**Why does `UI_ShowExcelUI` not restore my layout?**
It shows everything, by design, so that it works without a snapshot. Capture
and restore to get your layout back.

**Can I use it in my own add-in?**
Yes. Import the four modules into your `.xlam`. Each VBA project has its own
snapshot, so coordinate if several parts of one project capture.

**Does it work on Mac, in Excel for the web, or in Word?**
No. It needs desktop Excel for Windows.

**Is 32-bit Office supported?**
The 32-bit declarations are kept and checked statically, but I certify only
64-bit Office.

**Is hiding the interface a security measure?**
No. Any user who knows Excel, and any other code, can bring it back.

**Does it write files or registry settings?**
The production modules write neither. Excel itself saves the headings, sheet
tabs and gridlines with a workbook when you save it. The certification runner
writes its evidence to `%TEMP%`.

**Which licence?**
MIT.

## 📚 Repository documents

- [docs/TROUBLESHOOTING.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/TROUBLESHOOTING.md)
- [README: Emergency recovery](https://github.com/danielep71/VBA-EXCEL_UI#emergency-recovery)
- [INSTALLATION: Troubleshooting](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#-troubleshooting)
- [SECURITY](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/SECURITY.md):
  reporting a vulnerability
