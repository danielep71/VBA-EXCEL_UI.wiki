# Core API

This page documents the public API exposed by `M_EXCEL_UI.bas`.

## Overview

The core module provides a small, explicit API for controlling the Excel UI shell on Windows.

Public surface:

- `UIVisibility`
- `UI_SetExcelUI`
- `UI_SetExcelUI_WithResult`
- `UI_HideExcelUI`
- `UI_ShowExcelUI`
- `UI_CaptureExcelUIState`
- `UI_ResetExcelUIToSnapshot`
- `UI_HasExcelUIStateSnapshot`
- `UI_ClearExcelUIStateSnapshot`

The design goal is to make UI control:

- explicit
- selective
- best effort
- easier to maintain than scattered direct property assignments
- available both as a simple procedural call and as structured diagnostics
- able to support an explicit capture / reset lifecycle

## Enum: `UIVisibility`

The module uses a tri-state enum instead of Boolean optional arguments.

```vb
Public Enum UIVisibility
    UI_LeaveUnchanged = -1
    UI_Hide = 0
    UI_Show = 1
End Enum
```

### Why this matters

A Boolean-based API is easy to misuse because omitted optional arguments can accidentally imply `False`.

The tri-state enum avoids that problem:

- `UI_Show` means explicitly show the UI element
- `UI_Hide` means explicitly hide the UI element
- `UI_LeaveUnchanged` means do not touch the UI element

This makes caller intent precise.

## Procedure: `UI_SetExcelUI`

Main selective entry point.

### Signature

```vb
Public Sub UI_SetExcelUI( _
    Optional ByVal Ribbon As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal StatusBar As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal ScrollBars As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal FormulaBar As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal Headings As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal WorkbookTabs As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal Gridlines As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal TitleBar As UIVisibility = UI_LeaveUnchanged)
```

### Managed arguments

#### Application-level
These affect the Excel application instance:

- `Ribbon`
- `StatusBar`
- `ScrollBars`
- `FormulaBar`

#### Window-level
These are applied across the open Excel windows in the current instance:

- `Headings`
- `WorkbookTabs`
- `Gridlines`

#### Window-frame
This is controlled through WinAPI:

- `TitleBar`

### Behavior

`UI_SetExcelUI`:

- applies only the arguments that differ from `UI_LeaveUnchanged`
- leaves omitted elements unchanged
- validates `UIVisibility` inputs before converting them to Boolean targets
- uses best-effort processing so one failed element does not prevent later elements from being attempted
- logs element-level failures to the Immediate Window instead of raising them to the caller
- suppresses `ScreenUpdating` where possible during the apply path
- skips no-op writes when the current visible state already matches the requested target

### Example: hide selected elements only

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Hide, _
    ScrollBars:=UI_Hide
```

### Example: mixed show / hide / unchanged

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Show, _
    ScrollBars:=UI_Hide, _
    FormulaBar:=UI_LeaveUnchanged, _
    Headings:=UI_Show, _
    WorkbookTabs:=UI_Hide, _
    Gridlines:=UI_Show, _
    TitleBar:=UI_Hide
```

### Example: no-op

```vb
UI_SetExcelUI
```

Effect:

- no managed UI element is changed

This is an important part of the contract.

## Function: `UI_SetExcelUI_WithResult`

Selective entry point returning structured diagnostics.

### Signature

```vb
Public Function UI_SetExcelUI_WithResult( _
    Optional ByVal Ribbon As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal StatusBar As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal ScrollBars As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal FormulaBar As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal Headings As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal WorkbookTabs As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal Gridlines As UIVisibility = UI_LeaveUnchanged, _
    Optional ByVal TitleBar As UIVisibility = UI_LeaveUnchanged, _
    Optional ByRef FailureCount As Long = 0, _
    Optional ByRef FailureList As Variant) As Boolean
```

### Behavior

`UI_SetExcelUI_WithResult` mirrors the best-effort semantics of `UI_SetExcelUI`, but instead of relying only on Immediate Window diagnostics it returns:

- a Boolean success flag
- `FailureCount`
- optional `FailureList`

`FailureList`, when captured, is a 1-based string array of entries formatted as:

```text
Stage | Detail
```

### Example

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

### When to use it

Use `UI_SetExcelUI_WithResult` when you need:

- structured diagnostics rather than only logging
- higher-level orchestration
- test assertions against the outcome
- element-level failure enumeration

## Procedure: `UI_HideExcelUI`

Convenience wrapper that hides all managed UI elements.

### Signature

```vb
Public Sub UI_HideExcelUI()
```

### Behavior

Internally, this is equivalent in intent to requesting `UI_Hide` for every managed UI element.

## Procedure: `UI_ShowExcelUI`

Convenience wrapper that shows all managed UI elements.

### Signature

```vb
Public Sub UI_ShowExcelUI()
```

### Important note

`UI_ShowExcelUI` means:

- show all managed UI elements

It does **not** mean:

- restore a previously captured user-specific shell state

That distinction matters.

## Explicit snapshot / reset API

### `UI_CaptureExcelUIState`

Capture the current managed Excel UI state explicitly.

```vb
UI_CaptureExcelUIState
```

### `UI_HasExcelUIStateSnapshot`

Return whether an explicit snapshot is currently available.

```vb
Debug.Print UI_HasExcelUIStateSnapshot
```

### `UI_ResetExcelUIToSnapshot`

Attempt best-effort restore to the most recently captured managed UI snapshot.

```vb
UI_ResetExcelUIToSnapshot
```

### `UI_ClearExcelUIStateSnapshot`

Clear any previously captured managed UI snapshot.

```vb
UI_ClearExcelUIStateSnapshot
```

### Snapshot lifecycle example

```vb
UI_CaptureExcelUIState
UI_HideExcelUI
UI_ResetExcelUIToSnapshot
```

## Scope notes

### Application-level scope
These affect the current Excel application instance:

- Ribbon
- Status Bar
- Scroll Bars
- Formula Bar

### Window-level scope
These are applied across the open Excel windows in the current instance:

- Headings
- Workbook Tabs
- Gridlines

### Title-bar scope
Title-bar control is narrower and more WinAPI-specific than the object-model elements. It targets the Excel window represented by `Application.Hwnd`.

## Internal helpers

The public API is supported by internal helpers such as:

- `UI_ApplyExcelUIState`
- `UI_HandleApplyFailure`
- `UI_ClearResultBuffer`
- `UI_AddFailureToResult`
- `UI_BeginQuietUIUpdate`
- `UI_EndQuietUIUpdate`
- `UI_IsValidVisibility`
- `UI_TrySetRibbonVisibleIfNeeded`
- `UI_TrySetTitleBarVisibleIfNeeded`
- `UI_TrySetBooleanPropertyIfNeeded`
- `UI_TryGetRibbonVisible`
- `UI_TryGetTitleBarVisible`
- `UI_TryGetBooleanProperty`
- `UI_TrySetRibbonVisible`
- `UI_TrySetBooleanProperty`
- `UI_TrySetTitleBarVisible`
- `UI_TryGetWindowStyle`
- `UI_TrySetWindowStyle`
- `UI_TryRefreshWindowFrame`
- `UI_VisibilityToBoolean`
- `UI_BuildRuntimeErrorText`
- `UI_LogFailure`

These are internal implementation details rather than the public interface, but they explain the structure of the module.

## Common usage patterns

### Pattern 1: selective shell reduction

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Hide, _
    FormulaBar:=UI_Hide
```

### Pattern 2: worksheet-focused presentation

```vb
UI_SetExcelUI _
    Ribbon:=UI_Hide, _
    StatusBar:=UI_Hide, _
    ScrollBars:=UI_Show, _
    FormulaBar:=UI_Show, _
    Headings:=UI_Show, _
    WorkbookTabs:=UI_Show, _
    Gridlines:=UI_Show
```

### Pattern 3: aggressive minimal shell

```vb
UI_HideExcelUI
```

### Pattern 4: visible baseline before a demo or test

```vb
UI_ShowExcelUI
```

### Pattern 5: structured diagnostics for orchestration or tests

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant

OK = UI_SetExcelUI_WithResult( _
        Ribbon:=UI_Hide, _
        StatusBar:=UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)
```

### Pattern 6: explicit capture / mutate / reset

```vb
UI_CaptureExcelUIState
UI_HideExcelUI
UI_ResetExcelUIToSnapshot
```

## Import requirements

Import:

- `M_EXCEL_UI.bas`

## Limitations relevant to the core API

- Windows only
- `UI_ShowExcelUI` is not reset-to-baseline
- title-bar control is WinAPI-based rather than object-model-based
- title-bar behavior is best effort and may remain somewhat sensitive to:
  - Excel version
  - window state
  - Windows desktop composition behavior
- explicit snapshot / reset is best effort, especially for per-window restore when the open-window set or order changes
- reduced redraw does not fully eliminate Ribbon or non-client frame refresh flicker

## Related wiki pages

- `Managed UI Elements`
- `Demo Workbook`
- `Regression Tests`
- `Title Bar / WinAPI Notes`
- `Examples`
