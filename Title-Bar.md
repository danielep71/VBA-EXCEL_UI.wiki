# 🪟 Title bar

> Applies to v1.3.0.

The title bar is the strip at the top of an Excel window, with the workbook
name and the minimize, maximize and close buttons. Excel offers no property to
hide it, unlike the other seven elements. VBA Excel UI hides it through the
Windows API, by changing the style of the window's frame.

## 👻 What hiding it does

```vb
UI_SetExcelUI TitleBar:=UI_Hide
```

The component removes five style bits from the frame of the **active**
window, and it never touches any other bit:

| Style bit | What disappears |
|---|---|
| `WS_CAPTION` | The caption bar with the workbook name |
| `WS_SYSMENU` | The system menu and the close button |
| `WS_THICKFRAME` | The sizing border |
| `WS_MINIMIZEBOX` | The minimize button |
| `WS_MAXIMIZEBOX` | The maximize button |

While it is hidden, you cannot drag the window by its caption, resize it from
its border or close it from the close button. Excel and its keyboard shortcuts
still work.

Showing it again puts back only these five bits and keeps every other bit of
the current style. So a change that Excel or another add-in made to the frame
in the meantime is kept, not undone.

## 🪟 Which window

Under Excel's Single Document Interface, each workbook window has its own
frame. So the title-bar calls act on one window:

| Call | Window |
|---|---|
| `UI_SetExcelUI TitleBar:=…`, `UI_HideExcelUI`, `UI_ShowExcelUI` | The window that is active when you call |
| `UI_ResetExcelUIToSnapshot` | The window that was captured, whichever window is active |

The calls on the active window refuse, and write nothing, in two cases:

| Failure entry | Meaning | What to do |
|---|---|---|
| `TitleBar \| no active Excel Window is available` | No workbook window is active | Activate a workbook window and call again |
| `TitleBar \| the active Excel Window is not the active native frame` | Excel was switching windows during the call | Call again once the switch has finished |

To hide the title bar of several windows, activate each in turn:
[Recipes](Recipes#-apply-a-shell-to-several-windows) shows how.

## 🆘 How to get it back

1. **Run `UI_ShowExcelUI`**, or press **Ctrl+Shift+U** while the
   [add-in](Excel-Add-in) is loaded, with the window concerned active. It needs
   no snapshot, so it also works after a VBA project reset. It either brings
   the caption back or reports why not: one of the refusals above, or
   `TitleBar | title-bar show did not produce a visible caption`.
2. **If the caption still does not appear**, activate the window and run
   `UI_ShowExcelUI` again.
3. **As a last resort, close Excel.** The frame style belongs to the running
   Excel process, so a new Excel session starts with a normal title bar.

A snapshot restore targets the captured window. If that window has closed, it
reports `TitleBar | captured title-bar window is no longer open; no state was
applied | …` and writes nothing: it never applies one window's frame to another.

## 🚧 Limits

- **Windows only, certified on 64-bit Office.** The 32-bit declarations are
  kept and checked statically, but I do not certify 32-bit Office.
- **Best effort.** The result can vary with the Excel version, the window
  state, desktop composition, other add-ins and the timing of the repaint. A
  thin strip can remain on some hosts; test in both the restored and the
  maximized state.
- **A frame changed by someone else is adopted.** If another component changes
  the frame while the title bar is hidden, the next show starts from the live
  frame: it keeps a frame that already has a full caption, and otherwise adds
  the five bits. It does not bring back the exact frame you had before the
  hide.
- **A visible caption means both parts.** `WS_CAPTION` is `WS_BORDER` and
  `WS_DLGFRAME` together. A frame with only one of them counts as hidden, and
  a show adds the missing one.

## 📚 Repository documents

- [README: Title-bar ownership](https://github.com/danielep71/VBA-EXCEL_UI#title-bar-ownership)
- [docs/TITLE_BAR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/TITLE_BAR.md):
  the owned bits, the frame registry, the recovery fallback and the test seams
- [docs/TROUBLESHOOTING.md: Title bar does not hide cleanly](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/TROUBLESHOOTING.md#-title-bar-does-not-hide-cleanly)
