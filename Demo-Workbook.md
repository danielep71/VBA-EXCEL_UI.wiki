# 🎬 Demo workbook

> Applies to v1.3.0. The demo sheet described here exists from v1.2.0 on.

The demo workbook has one sheet, `DEMO_UI`, that drives every feature of the
API from buttons and check boxes. Use it to see what each element does on your
host before you write code. It is an example of calling the API, not a second
product: production code calls the API directly.

## 📥 Get the workbook

**From a release.** Download `EXCEL_UI_DEMO_vX.Y.Z.xlsm` from the
[release](https://github.com/danielep71/VBA-EXCEL_UI/releases) you install.
Not every release carries one. Then:

1. Check its SHA-256 against the one the release page shows next to the file.
2. Right-click it, choose **Properties**, tick **Unblock** and click **OK**.
3. Open it and enable macros. Opening the workbook runs no macro.

**From the source.** Import the four modules of `src/` and the three of
`demo/` into a macro-enabled workbook, compile, and run:

```vb
Demo_CreateDemoSheet
```

On Windows, `tools\Build-EXCEL_UI-Demo.cmd` builds and checks the whole
workbook from a clean checkout.

## 📄 The sheet

<p align="center">
  <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/demo-sheet.png" alt="The DEMO_UI sheet: action, selection, preset and snapshot buttons on the left; the elements with their NOW column and the options on the right">
</p>

### Elements and the NOW column

| Section | Rows |
|---|---|
| **APPLICATION LEVEL UI** | Ribbon, Status bar, Scroll bars, Formula bar |
| **WINDOW LEVEL UI** | Headings, Workbook tabs, Gridlines, Title bar |

Each row has a check box and a **NOW** cell.

- A **ticked check box** means *selected* for the next **SHOW SELECTED UI** or
  **HIDE SELECTED UI**. It does not say whether the element is visible.
- The **NOW** column shows whether the element is visible in the active window.
  It is read-only and is read again after every action and when you press
  **REFRESH STATE**.

Only **SELECT ALL**, **CLEAR ALL** and **RESET SHEET** change the check boxes.

### Options

| Option | Choices | API value |
|---|---|---|
| **Target scope** | All windows · Active window · Active workbook windows | `TargetScope` of the actions: which windows the headings, sheet tabs and gridlines reach |
| **Ribbon restore** | Refuse inactive window · Activate captured window · Leave Ribbon unchanged | `RibbonPolicy` of **RESTORE STATE** |

[Using the API](Using-the-API#-target-scopes-uiwindowtargetscope) and
[Snapshots and the Ribbon policy](Snapshots-and-Ribbon-Policy#-the-ribbon-policy)
explain both.

### Buttons

| Group | Button | What it does |
|---|---|---|
| ACTIONS | **SHOW SELECTED UI** | Shows the selected elements |
| ACTIONS | **HIDE SELECTED UI** | Hides the selected elements |
| SELECT / CLEAR | **SELECT ALL**, **CLEAR ALL** | Ticks or clears every check box |
| PRESET VIEWS | **KIOSK** | Hides all eight elements |
| PRESET VIEWS | **ANALYST** | Hides the Ribbon and shows everything else |
| PRESET VIEWS | **MINIMAL** | Shows the status bar, the scroll bars and the title bar, and hides the rest |
| SNAPSHOT | **CAPTURE STATE** | Captures the current state; replaces any earlier snapshot |
| SNAPSHOT | **RESTORE STATE** | Restores the snapshot with the chosen Ribbon policy |
| SNAPSHOT | **CLEAR SNAPSHOT** | Discards the snapshot |
| | **REFRESH STATE** | Reads the NOW column again |
| | **SHOW ALL UI** | Shows every element: the Ribbon and title bar of the active window, the window elements of every window, and the Excel-wide ones; needs no snapshot |
| | **RESET SHEET** | Builds the sheet again |

The preset views and **SHOW ALL UI** apply a complete state and ignore the
check boxes.

| KIOSK: all eight elements hidden | ANALYST: Ribbon hidden, the rest shown |
|---|---|
| <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/demo-kiosk.png" alt="The demo sheet after KIOSK: no Ribbon, title bar, formula bar, headings, sheet tabs, gridlines, scroll bars or status bar"> | <img src="https://raw.githubusercontent.com/wiki/danielep71/VBA-EXCEL_UI/images/demo-analyst.png" alt="The demo sheet after ANALYST: the Ribbon is hidden, the title bar, formula bar, headings, sheet tabs, scroll bars and status bar are shown"> |

### LAST RESULT

**LAST RESULT** lists every entry the API returned for the last action, so a
partial result never looks like a success.

## 🧪 Things to try

1. Press **CAPTURE STATE**, then **KIOSK**. Press **RESTORE STATE**: your
   layout comes back.
2. Open a second workbook, set **Target scope** to *Active window*, select
   **Gridlines** and press **HIDE SELECTED UI**. Only the active window loses
   its gridlines.
3. Open a second window of the demo workbook with **View → New Window**.
   Press **CAPTURE STATE** in the first window, switch to the second and press
   **RESTORE STATE** there, once with each **Ribbon restore** choice. **LAST
   RESULT** shows how each policy treats a captured window that is not active.

## 🚧 Caveats

- `Demo_CreateDemoSheet` and **RESET SHEET** delete every cell and shape of
  `DEMO_UI` and build it again: do not keep other data on that sheet. They
  refuse a protected sheet.
- Never use the demo procedures from production code; call the API.

## 📚 Repository documents

- [README: Demo and release assets](https://github.com/danielep71/VBA-EXCEL_UI#demo-and-release-assets)
- [docs/EXAMPLES.md: Demo quick start](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXAMPLES.md#10-demo-quick-start)
- [RELEASING: Demo workbook](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md#demo-workbook)
