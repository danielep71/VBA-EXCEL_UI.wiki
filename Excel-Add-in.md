# 🧩 Excel add-in

> Applies to v1.4.0, not released yet. The add-in is on `main` and is first
> published with v1.4.0.

The add-in, `EXCEL_UI_vX.Y.Z.xlam`, puts the features of VBA Excel UI on a
Ribbon tab, for people who do not write VBA. It holds the four production
modules and one module of its own, `M_EXCEL_UI_ADDIN`, which answers the
buttons. [Getting started](Getting-Started#-a-load-the-add-in) explains how to
load it.

## 🎀 The Excel UI tab

<p align="center">
  <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/addin-tab.png" alt="The Excel UI tab: the Elements (active window), Snapshot and Recovery groups">
</p>

The tab has three groups:

| Group | Buttons |
|---|---|
| **Elements (active window)** | One toggle button per element: Ribbon, Status bar, Scroll bars, Formula bar, Headings, Sheet tabs, Gridlines, Title bar |
| **Snapshot** | Capture, Restore, Clear |
| **Recovery** | Show all UI, Refresh |

### Elements

Each toggle button shows or hides one element. A **pressed** button means the
element is visible; press it to hide the element, press it again to show it.

| Button | What it changes | Where |
|---|---|---|
| Ribbon | The Ribbon, and with it this tab | The active window |
| Status bar | The status bar at the bottom of Excel | Every window: Excel has one setting |
| Scroll bars | The horizontal and vertical scroll bars | Every window: Excel has one setting |
| Formula bar | The formula bar | Every window: Excel has one setting |
| Headings | The row numbers and column letters | The active window |
| Sheet tabs | The worksheet tabs at the bottom | The active window |
| Gridlines | The cell gridlines | The active window |
| Title bar | The window caption, with its system menu, sizing border and minimize and maximize boxes | The active window |

The group is called *active window* because every button acts on the window
you are looking at. Excel itself keeps one status bar, formula bar and
scroll-bar setting for all its windows, so those three change everywhere.

The tab reads the elements again after each of its own actions. When you
switch to another window, open a workbook, or change an element from Excel's
**View** tab, press **Refresh** so that the buttons show the window in front
of you.

When an element cannot be read, its button is unavailable. With no workbook
open, for example, the add-in cannot read the headings, sheet tabs, gridlines
and title bar: open a workbook and press **Refresh**.

| Gridlines pressed: visible | Gridlines released: hidden |
|---|---|
| <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/addin-gridlines-shown.png" alt="Gridlines pressed and the gridlines visible"> | <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/addin-gridlines-hidden.png" alt="Gridlines released and the gridlines hidden"> |

### Snapshot

| Button | What it does |
|---|---|
| **Capture** | Remembers the current state: the status bar, scroll bars and formula bar, the headings, sheet tabs and gridlines of every window, and the Ribbon and title bar of the active window. A new capture replaces the earlier one. |
| **Restore** | Puts every element back as it was at the last capture. The capture is kept, so you can restore it again. |
| **Clear** | Forgets the captured state. |

**Restore** and **Clear** are unavailable until you capture, and again after
**Clear**.

**Restore** follows the default Ribbon policy: it restores the Ribbon only
while the window that was active at the capture is active again. If another
window is active, the Ribbon is left as it is and the tab tells you so; the
other elements are restored. Activate the captured window and press
**Restore** again.
[Snapshots and the Ribbon policy](Snapshots-and-Ribbon-Policy) explains why.

A window opened after the capture is left as it is, and a window closed since
the capture is reported, never replaced by another one.

### Recovery

| Button | What it does |
|---|---|
| **Show all UI** | Shows every element again: the Ribbon and the title bar of the active window, the headings, sheet tabs and gridlines of every window, and Excel's status bar, scroll bars and formula bar. It needs no snapshot. |
| **Refresh** | Reads every element again, so the buttons show the active window. |

**Show all UI** shows everything. It does not put back what you had before:
use **Capture** and **Restore** for that.

## 🆘 Ctrl+Shift+U

**Ctrl+Shift+U** runs **Show all UI**. Use it when the Ribbon is hidden, because
the tab is hidden with it.

While the add-in is loaded, the shortcut replaces Excel's own Ctrl+Shift+U,
which expands and collapses the formula bar. The add-in gives the shortcut back
to Excel when you unload it or close Excel.

## 🚨 When something goes wrong

The add-in never stops on an error. When an action does not complete, it shows
a message titled **Excel UI** that names the button by its label on the tab and
lists each failure, for example:

```text
"Restore" did not complete.

1 failure(s):
- Ribbon | captured Ribbon window is not the active window; …
```

Each line has the form `Stage | Detail`, the same entries the API returns.
[Troubleshooting](Troubleshooting-and-FAQ#-failure-entries) explains the common
ones.

## 🔐 Security notice

The add-in is not signed. Excel applies your macro settings to it:

- With **Disable VBA macros with notification**, Excel shows a security
  notice the first time it loads the add-in. The tab works only after you
  enable its macros.
- A file downloaded from the internet stays blocked until you tick
  **Unblock** in its **Properties**.
- If your organization allows it, keep the file in a trusted location instead.

Do not lower your macro settings for it. If the buttons do nothing, see
[the add-in tab does nothing](Troubleshooting-and-FAQ#-the-add-in-tab-does-nothing).

## 🔄 Update and remove

1. Press **Show all UI** in each window where the Ribbon or the title bar is
   hidden: it shows them in the active window only. Check that every window
   shows them before you go on, because once the add-in is unloaded neither the
   tab nor Ctrl+Shift+U can bring them back.
2. In **File → Options → Add-ins → Excel Add-ins → Go…**, clear the box of the
   add-in, then close Excel and delete the file.
3. To update, load the new file. Each version has its own file name, so clear
   the old one first; otherwise both tabs appear, and both claim Ctrl+Shift+U.

## ❓ FAQ

**Does the add-in change my workbooks?**
It adds no code to them and runs nothing when a workbook opens. Headings,
sheet tabs and gridlines belong to the workbook window, so Excel saves them
with the workbook when you save it, exactly as when you change them from the
**View** tab. Press **Show all UI** before you save a workbook that others
will open.

**Is the add-in's snapshot the same as the one of my VBA code?**
No. Each VBA project keeps its own snapshot. A workbook that imports the
modules itself has a separate one.

**Can I use the add-in and my own VBA at the same time?**
Yes. They do not share state, so a capture in one is not seen by the other.

**Does it work on Mac or in Excel for the web?**
No. It needs desktop Excel for Windows; I certify releases on 64-bit Office
only.

**Can I add my own views, such as a dashboard view?**
Not from the tab. Use the API from VBA: [Recipes](Recipes) has complete
examples.

**Is hiding the Excel UI a way to lock a workbook?**
No. It is not a security boundary: a user who knows Excel can show every
element again.

## 📚 Repository documents

- [INSTALLATION: Excel add-in](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#excel-add-in)
- [INSTALLATION: Update or remove the add-in](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#update-or-remove-the-add-in)
- [RELEASING: Excel add-in](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md#excel-add-in)
- [docs/EXCEL.md: Check steps](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md#check-steps)
- [`addin/customUI14.xml`](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/addin/customUI14.xml)
  and [`addin/M_EXCEL_UI_ADDIN.bas`](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/addin/M_EXCEL_UI_ADDIN.bas)
