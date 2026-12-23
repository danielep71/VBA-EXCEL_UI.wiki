# 🎯 Using the API

> Applies to v1.3.0. The API is unchanged on `main`.

Every public call is in `M_EXCEL_UI`. The other three modules are its
private services: call them only through `M_EXCEL_UI`. The supported surface
is three enums and ten procedures, covered by Semantic Versioning: a minor
or patch upgrade needs no call site edited.

## 🧱 The eight elements

| Element | Argument | Where it applies | `TargetScope` reaches it |
|---|---|---|:---:|
| Ribbon | `Ribbon` | The active window | No |
| Status bar | `StatusBar` | Excel: one setting for every window | No |
| Scroll bars | `ScrollBars` | Excel: one setting for every window | No |
| Formula bar | `FormulaBar` | Excel: one setting for every window | No |
| Headings | `Headings` | Each window | Yes |
| Sheet tabs | `WorkbookTabs` | Each window | Yes |
| Gridlines | `Gridlines` | Each window | Yes |
| Title bar | `TitleBar` | The active window | No |

Under Excel's Single Document Interface, each workbook window has its own
Ribbon and its own frame. That is why the Ribbon and the title bar act on the
window that is active when you call, although their arguments take no window.

When the scroll bars change, Excel also changes the sheet tabs of each window.
The API writes back the sheet tabs each window had, so a call that changes
only the scroll bars leaves the sheet tabs as they were.

## 🙈 Show, hide or leave alone: `UIVisibility`

```vb
Public Enum UIVisibility
    UI_LeaveUnchanged = -1
    UI_Hide = 0
    UI_Show = 1
End Enum
```

- An argument you leave out is `UI_LeaveUnchanged`: the element is neither
  read nor written.
- `UI_LeaveUnchanged` is negative so that it cannot be confused with an
  omitted `Boolean`, which reads as `False`, that is *hide*.
- A number outside the enum is reported as `invalid UIVisibility value: <n>`,
  never treated as a hide.

## 📞 The calls

| Call | What it does |
|---|---|
| `UI_SetExcelUI` | Shows or hides the elements you name, and leaves the others alone |
| `UI_SetExcelUI_WithResult` | The same, and returns the failures as data |
| `UI_HideExcelUI` | Hides all eight elements |
| `UI_ShowExcelUI` | Shows all eight elements; the recovery call |
| `UI_CaptureExcelUIState` | Captures the current state: the window elements of every window, the Excel-wide ones, and the Ribbon and title bar of the active window |
| `UI_CaptureExcelUIState_WithResult` | The same, and returns the failures as data |
| `UI_ResetExcelUIToSnapshot` | Restores the captured state, with an optional `RibbonPolicy` |
| `UI_ResetExcelUIToSnapshot_WithResult` | The same, and returns the failures as data |
| `UI_HasExcelUIStateSnapshot` | `True` while a snapshot exists |
| `UI_ClearExcelUIStateSnapshot` | Discards the snapshot and the windows it holds |

The snapshot calls and `UIRibbonRestorePolicy` have their own page:
[Snapshots and the Ribbon policy](Snapshots-and-Ribbon-Policy).

```vb
'Hide the Ribbon and the status bar; leave everything else as it is
UI_SetExcelUI Ribbon:=UI_Hide, StatusBar:=UI_Hide
```

Pass every argument by name. The order of the parameters is stable, but named
arguments say what each value is for, and `TargetScope` comes after
`FailureCount` and `FailureList` in `UI_SetExcelUI_WithResult`.

## 🎯 Target scopes: `UIWindowTargetScope`

`TargetScope` decides which windows the window-level elements reach: headings,
sheet tabs and gridlines. It does not extend the Ribbon or the title bar to
other windows, and the status bar, scroll bars and formula bar are always
Excel-wide.

```vb
Public Enum UIWindowTargetScope
    UI_TargetAllExcelWindows = 0        'The default
    UI_TargetActiveWindow = 1
    UI_TargetActiveWorkbookWindows = 2
End Enum
```

```mermaid
flowchart LR
    subgraph Book1["Book1.xlsx"]
        W1["Book1:1<br/>active window"]
        W2["Book1:2"]
    end
    subgraph Book2["Book2.xlsx"]
        W3["Book2"]
    end
    A["UI_TargetActiveWindow"] --> W1
    B["UI_TargetActiveWorkbookWindows"] --> W1
    B --> W2
    C["UI_TargetAllExcelWindows"] --> W1
    C --> W2
    C --> W3
```

```vb
'Hide the gridlines of the window in front of the user only
UI_SetExcelUI Gridlines:=UI_Hide, TargetScope:=UI_TargetActiveWindow
```

When the scope cannot be resolved, the window-level writes are skipped and one
failure is recorded; the other elements are still applied:

| Situation | Failure entry |
|---|---|
| `UI_TargetActiveWindow` with no active window | `TargetScope \| active Excel window is unavailable` |
| `UI_TargetActiveWorkbookWindows` with no active workbook | `TargetScope \| active workbook is unavailable` |
| A value outside the enum | `TargetScope \| invalid UIWindowTargetScope value: <n>` |

To give several windows the same Ribbon or title bar, activate each in turn:
see [Recipes](Recipes#-apply-a-shell-to-several-windows).

## 🚑 What happens when something fails

The component works on a best-effort basis:

1. each failure is recorded;
2. the remaining elements are still attempted;
3. `ScreenUpdating` is restored only where the component confirmed that it
   changed it;
4. no public call raises an error to your code.

A plain call, such as `UI_SetExcelUI`, writes each failure to the Immediate
Window:

```text
UI_SetExcelUI failed @ TitleBar | no active Excel Window is available
```

`Stage` names the element or the phase, for example `Ribbon`, `TitleBar`,
`Headings [Book1 :: Book1]`, `TargetScope` or `Unexpected`. `Detail` is the
error text from Excel or the reason for the refusal.

## 📋 Structured results: the `_WithResult` calls

Use a `_WithResult` call when your code must know the outcome: before it
hides the UI of a user who cannot get it back alone, in a test, or when you
show the outcome to the user.

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = UI_SetExcelUI_WithResult( _
        StatusBar:=UI_Show, _
        Headings:=UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList, _
        TargetScope:=UI_TargetActiveWindow)

If Not OK Then
    Debug.Print FailureCount & " failure(s)"
    If IsArray(FailureList) Then
        For i = LBound(FailureList) To UBound(FailureList)
            Debug.Print FailureList(i)
        Next i
    End If
End If
```

| Output | Meaning |
|---|---|
| Return value `True` | No failure was recorded |
| Return value `False` | One or more failures were recorded |
| `FailureCount` | The number of failures; always reliable |
| `FailureList` | A 1-based array of `Stage \| Detail` entries, in order; filled only when you pass it |

Three rules keep the result correct:

- **Declare `FailureList` as `Variant`.** A variable that cannot take the
  list, such as a `String`, is left as it was, and the call returns `False`
  with one more counted failure.
- **Loop over the list's own bounds**, not up to `FailureCount`. Under memory
  pressure the list can hold fewer entries than the count, or stay `Empty`
  while the count is not zero.
- **Trust `FailureCount`.** The count is authoritative; the list is best
  effort.

| `FailureCount` | `FailureList` | Meaning |
|---|---|---|
| `0` | `Empty` | No failure |
| Greater than `0` | `Empty` | The first entry could not be allocated |
| Greater than the number of entries | Array | The list is degraded or truncated |

Both buffers are cleared when the call starts.

## 📚 Repository documents

- [README: Public API](https://github.com/danielep71/VBA-EXCEL_UI#public-api)
- [README: Target scopes](https://github.com/danielep71/VBA-EXCEL_UI#target-scopes)
- [README: Execution and diagnostics](https://github.com/danielep71/VBA-EXCEL_UI#execution-and-diagnostics)
- [`tools/public_api_manifest.txt`](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/tools/public_api_manifest.txt):
  the exact signature of every supported member
- [docs/ARCHITECTURE.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/ARCHITECTURE.md)
