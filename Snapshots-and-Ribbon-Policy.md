# 📸 Snapshots and the Ribbon policy

> Applies to v1.3.0.

`UI_ShowExcelUI` shows everything. It does not know what the user had before
your code hid it. A **snapshot** does: capture the state first, change what
you need, and restore it when you are done.

## 📸 Capture, restore, clear

```vb
UI_CaptureExcelUIState          'Remember the current state
UI_HideExcelUI                  'Change what you need
'... the user works in your application ...
UI_ResetExcelUIToSnapshot       'Put everything back
UI_ClearExcelUIStateSnapshot    'Release the snapshot
```

| Call | What it does |
|---|---|
| `UI_CaptureExcelUIState` | Records the status bar, scroll bars and formula bar, the headings, sheet tabs and gridlines of every window, and the Ribbon and title bar of the active window. Replaces any earlier snapshot. |
| `UI_ResetExcelUIToSnapshot` | Writes the recorded state back. The snapshot is kept, so you can restore it again. |
| `UI_HasExcelUIStateSnapshot` | `True` while a snapshot exists. |
| `UI_ClearExcelUIStateSnapshot` | Discards the snapshot and releases the `Window` objects it holds. |

Capture and restore take no `TargetScope`: the window elements are always
recorded for every window, and the Ribbon and the title bar for the window that
is active at the capture, because Excel offers them only for that window.
The `_WithResult` forms, `UI_CaptureExcelUIState_WithResult` and
`UI_ResetExcelUIToSnapshot_WithResult`, return the failures as data
([Using the API](Using-the-API#-structured-results-the-_withresult-calls)).

### Where the snapshot lives

The snapshot is held in the memory of the VBA project that captured it. It is
lost when:

- the VBA project is reset, for example by **Run → Reset** or an unhandled
  error you choose to **End**;
- the workbook or add-in that holds the modules is closed;
- Excel exits.

If a workflow must survive a restart, save your own state. Each VBA project
has its own snapshot: the add-in's snapshot and your workbook's snapshot are
separate.

Call `UI_ClearExcelUIStateSnapshot` when you no longer need the snapshot, for
example in `Workbook_BeforeClose`. Until then it holds references to the
captured windows, which can delay their teardown.

### A partial capture is still a snapshot

Capture records each element with a *known* flag. If one element cannot be
read, capture records the others, and restore never writes a value that was
not captured. So `UI_CaptureExcelUIState_WithResult` can return `False` while
`UI_HasExcelUIStateSnapshot` is `True`: the snapshot exists, and the failure
list names what it lacks.

## 🔗 Window identity

The snapshot keeps the `Window` object of each captured window, and for the
title bar the window handle that object reported. Restore never picks a window
by its position in `Application.Windows`, so:

| What happened since the capture | What restore does |
|---|---|
| The windows were reordered or activated in another order | Restores each captured window as it was |
| A new window was opened | Leaves it as it is; nothing was captured for it |
| A captured window was closed | Reports it and skips it; its state is never written to another window |
| A captured window was closed and a new one reuses its handle | Reports it: a handle alone is never accepted as identity |

A closed window appears in the results as:

```text
WindowIdentity [Book1 :: Book1] | captured window is no longer open or usable; no state was applied | …
```

## 🎀 The Ribbon policy

Each workbook window has its own Ribbon, but Excel offers no way to read or
write the Ribbon of a window that is not active. Capture therefore records the
window the Ribbon was read from, and restore needs a rule for the case in which
that window is not active any more. The optional `RibbonPolicy` argument of
both restore calls is that rule:

```vb
Public Enum UIRibbonRestorePolicy
    UI_RibbonRefuseInactiveWindow = 0      'The default
    UI_RibbonActivateCapturedWindow = 1
    UI_RibbonLeaveUnchanged = 2
End Enum
```

Under the default and the activation policies, a captured window that has
closed is a `Ribbon` failure and nothing is activated; under
`UI_RibbonLeaveUnchanged`, nothing is reported for the Ribbon. A value outside the enum is a `RibbonPolicy`
failure: the Ribbon is left alone and the other elements are still restored.

### `UI_RibbonRefuseInactiveWindow` (default)

**Scenario.** Your code captures with `Book1` active, then hides the UI. The
user switches to `Book2` and your code restores from there.

```mermaid
sequenceDiagram
    participant Code as Your code
    participant API as VBA Excel UI
    participant B1 as Book1 window
    participant B2 as Book2 window (active)
    Code->>API: UI_ResetExcelUIToSnapshot
    API->>B1: Restore the title bar of the captured window
    API->>B2: Is this the captured window?
    B2-->>API: No
    API-->>Code: Ribbon failure; Ribbon not written
    API->>B1: Restore the window and Excel-wide elements
    API->>B2: Restore the window and Excel-wide elements
```

The Ribbon is left as it is, no window is activated, and the other elements
are restored. To restore the Ribbon too, activate `Book1` and restore again:
the snapshot is still there.

Choose this policy when your code must never move the user's focus.

### `UI_RibbonActivateCapturedWindow`

**Scenario.** The same, but the Ribbon matters: a kiosk workbook must give
the user back the Ribbon they had, from whichever window they close it.

```vb
UI_ResetExcelUIToSnapshot RibbonPolicy:=UI_RibbonActivateCapturedWindow
```

```mermaid
sequenceDiagram
    participant Code as Your code
    participant API as VBA Excel UI
    participant B1 as Book1 window
    participant B2 as Book2 window (active)
    Code->>API: UI_ResetExcelUIToSnapshot(RibbonPolicy:=Activate)
    API->>B1: Restore the title bar of the captured window
    API->>B1: Activate
    Note over B1: Workbook_WindowActivate runs in your code
    API->>B1: Write the Ribbon
    API->>B2: Activate again
    Note over B2: Workbook_WindowActivate runs in your code
    API->>B1: Restore the window and Excel-wide elements
    API->>B2: Restore the window and Excel-wide elements
```

Restore activates the captured window, writes its Ribbon and activates the
window that was active before. Windows are matched by handle, never by caption
or position. Your activation and deactivation event handlers run twice, and
`Application.EnableEvents` is not changed. When no window was active before the
restore, focus stays on the captured window.

A failed step is reported, in this order, before the failures of the
Excel-wide and window elements:

| Stage | Meaning |
|---|---|
| `RibbonActivate` | The captured window did not become active; the Ribbon was not written |
| `Ribbon` | The write failed |
| `RibbonFocus` | The previous window could not be made active again, after the Ribbon was written or after a failed write; focus stays where it is |

Choose this policy when the Ribbon must come back and your event handlers can
run during the restore.

### `UI_RibbonLeaveUnchanged`

**Scenario.** Your workbook sets the Ribbon itself, for example in
`Workbook_Activate`, and the snapshot should restore everything else.

```vb
UI_ResetExcelUIToSnapshot RibbonPolicy:=UI_RibbonLeaveUnchanged
```

```mermaid
sequenceDiagram
    participant Code as Your code
    participant API as VBA Excel UI
    participant W as Every captured window
    Code->>API: UI_ResetExcelUIToSnapshot(RibbonPolicy:=LeaveUnchanged)
    API->>W: Restore every element except the Ribbon
    API-->>Code: Nothing reported for the Ribbon
```

The Ribbon is neither read nor written, and nothing is reported for it.

### Event handlers during a restore

An event handler that runs during a restore cannot change the snapshot being
restored. A restore or capture called from the handler returns `False` with a
`RestoreInProgress` entry, and the existing snapshot is kept.
`UI_ClearExcelUIStateSnapshot` called from the handler takes effect when the
restore ends.

## 📚 Repository documents

- [README: Snapshot lifecycle and identity](https://github.com/danielep71/VBA-EXCEL_UI#snapshot-lifecycle-and-identity)
- [README: Ribbon restore policies](https://github.com/danielep71/VBA-EXCEL_UI#ribbon-restore-policies)
- [INSTALLATION: Snapshot lifetime and Window references](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#snapshot-lifetime-and-window-references)
- [docs/RIBBON_SDI_BEHAVIOR.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/RIBBON_SDI_BEHAVIOR.md):
  the measured Ribbon behaviour under the Single Document Interface
- [docs/EXAMPLES.md: Working with more than one window](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXAMPLES.md#11-working-with-more-than-one-window)
