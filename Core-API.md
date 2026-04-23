# Core API

This page documents the public API exposed by `M_EXCEL_UI.bas`.

## Public surface

- `UIVisibility`
- `UI_SetExcelUI`
- `UI_SetExcelUI_WithResult`
- `UI_HideExcelUI`
- `UI_ShowExcelUI`
- `UI_CaptureExcelUIState`
- `UI_ResetExcelUIToSnapshot`
- `UI_HasExcelUIStateSnapshot`
- `UI_ClearExcelUIStateSnapshot`

## Enum: `UIVisibility`

The core module uses an explicit tri-state enum instead of Boolean optional arguments.

```vb
Public Enum UIVisibility
    UI_LeaveUnchanged = -1
    UI_Hide = 0
    UI_Show = 1
End Enum
```

This prevents omitted optional arguments from accidentally behaving like `False`.

## `UI_SetExcelUI`

Main selective entry point.

Example:

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Show, _
    ScrollBars:=UI_Hide, _
    FormulaBar:=UI_LeaveUnchanged, _
    Headings:=UI_Hide, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Hide, _
    TitleBar:=UI_Hide
```

Main characteristics:

- tri-state per element
- best-effort processing
- fire-and-forget behavior
- Immediate Window diagnostics on unexpected or element-level issues

## `UI_SetExcelUI_WithResult`

Structured-result variant of the same selective API.

It returns:

- Boolean success flag
- `FailureCount`
- optional `FailureList`

Example:

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant
Dim i As Long

OK = UI_SetExcelUI_WithResult( _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Show, _
        ScrollBars:=UI_Hide, _
        FormulaBar:=UI_LeaveUnchanged, _
        Headings:=UI_Hide, _
        WorkbookTabs:=UI_Hide, _
        Gridlines:=UI_Hide, _
        TitleBar:=UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

If Not OK Then
    For i = 1 To FailureCount
        Debug.Print FailureList(i)
    Next i
End If
```

Failure list entries follow this pattern:

```text
Stage | Detail
```

## Convenience wrappers

### `UI_HideExcelUI`

Hide all managed UI elements.

```vb
UI_HideExcelUI
```

### `UI_ShowExcelUI`

Show all managed UI elements.

```vb
UI_ShowExcelUI
```

Important:

- this means **show all managed UI**
- it does **not** restore a previously captured custom state

## Explicit snapshot lifecycle

Use this workflow when you want to restore a captured managed baseline later.

### `UI_CaptureExcelUIState`

Capture the current managed UI state.

```vb
UI_CaptureExcelUIState
```

### `UI_ResetExcelUIToSnapshot`

Best-effort restore to the most recently captured managed snapshot.

```vb
UI_ResetExcelUIToSnapshot
```

### `UI_HasExcelUIStateSnapshot`

Check whether a snapshot is currently available.

```vb
Debug.Print UI_HasExcelUIStateSnapshot
```

### `UI_ClearExcelUIStateSnapshot`

Clear any captured snapshot.

```vb
UI_ClearExcelUIStateSnapshot
```

## Error model

The core API is deliberately fail-soft:

- public procedures do not re-raise ordinary element-level failures
- best-effort processing continues across later elements
- the structured-result path lets callers inspect failures explicitly

## Scope model

The API manages three surface categories:

- **Application-level**
  - Ribbon
  - Status Bar
  - Scroll Bars
  - Formula Bar
- **Window-level**
  - Headings
  - Workbook Tabs
  - Gridlines
- **Window frame**
  - Title Bar through WinAPI on `Application.Hwnd`
