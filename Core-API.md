# Core API

This page documents the public API exposed by `M_EXCEL_UI.bas`.

## Overview

The core module provides a small, explicit API for controlling the Excel UI shell on Windows.

Public surface:

- `K_UIVisibility`
- `K_SetExcelUI`
- `K_SetExcelUI_WithResult`
- `K_HideExcelUI`
- `K_ShowExcelUI`
- `K_CaptureExcelUIState`
- `K_ResetExcelUIToSnapshot`
- `K_HasExcelUIStateSnapshot`
- `K_ClearExcelUIStateSnapshot`

The design goal is to make UI control:

- explicit
- selective
- best effort
- easier to maintain than scattered direct property assignments
- available both as a simple procedural call and as structured diagnostics
- able to support an explicit capture / reset lifecycle

## Enum: `K_UIVisibility`

The module uses a tri-state enum instead of Boolean optional arguments.

```vb
Public Enum K_UIVisibility
    K_UI_LeaveUnchanged = -1
    K_UI_Hide = 0
    K_UI_Show = 1
End Enum
```

### Why this matters

A Boolean-based API is easy to misuse because omitted optional arguments can accidentally imply `False`.

The tri-state enum avoids that problem:

- `K_UI_Show` means explicitly show the UI element
- `K_UI_Hide` means explicitly hide the UI element
- `K_UI_LeaveUnchanged` means do not touch the UI element

This makes caller intent precise.

## Procedure: `K_SetExcelUI`

Main selective entry point.

### Signature

```vb
Public Sub K_SetExcelUI( _
    Optional ByVal Ribbon As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal StatusBar As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal ScrollBars As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal FormulaBar As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal Headings As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal WorkbookTabs As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal Gridlines As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal TitleBar As K_UIVisibility = K_UI_LeaveUnchanged)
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

`K_SetExcelUI`:

- applies only the arguments that differ from `K_UI_LeaveUnchanged`
- leaves omitted elements unchanged
- uses best-effort processing so one failed element does not prevent later elements from being attempted
- logs element-level failures to the Immediate Window instead of raising them to the caller
- suppresses `ScreenUpdating` where possible during the apply path
- skips no-op writes when the current visible state already matches the requested target

### Example: hide selected elements only

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Hide, _
    ScrollBars:=K_UI_Hide
```

### Example: mixed show / hide / unchanged

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Show, _
    ScrollBars:=K_UI_Hide, _
    FormulaBar:=K_UI_LeaveUnchanged, _
    Headings:=K_UI_Show, _
    WorkbookTabs:=K_UI_Hide, _
    Gridlines:=K_UI_Show, _
    TitleBar:=K_UI_Hide
```

### Example: no-op

```vb
K_SetExcelUI
```

Effect:

- no managed UI element is changed

This is an important part of the contract.

## Function: `K_SetExcelUI_WithResult`

Selective entry point returning structured diagnostics.

### Signature

```vb
Public Function K_SetExcelUI_WithResult( _
    Optional ByVal Ribbon As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal StatusBar As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal ScrollBars As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal FormulaBar As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal Headings As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal WorkbookTabs As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal Gridlines As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByVal TitleBar As K_UIVisibility = K_UI_LeaveUnchanged, _
    Optional ByRef FailureCount As Long = 0, _
    Optional ByRef FailureList As Variant) As Boolean
```

### Behavior

`K_SetExcelUI_WithResult` mirrors the best-effort semantics of `K_SetExcelUI`, but instead of relying only on Immediate Window diagnostics it returns:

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

OK = K_SetExcelUI_WithResult( _
        Ribbon:=K_UI_Hide, _
        StatusBar:=K_UI_Show, _
        ScrollBars:=K_UI_Hide, _
        FormulaBar:=K_UI_LeaveUnchanged, _
        Headings:=K_UI_Hide, _
        WorkbookTabs:=K_UI_Hide, _
        Gridlines:=K_UI_Hide, _
        TitleBar:=K_UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)

If Not OK Then
    For i = 1 To FailureCount
        Debug.Print FailureList(i)
    Next i
End If
```

### When to use it

Use `K_SetExcelUI_WithResult` when you need:

- structured diagnostics rather than only logging
- higher-level orchestration
- test assertions against the outcome
- element-level failure enumeration

## Procedure: `K_HideExcelUI`

Convenience wrapper that hides all managed UI elements.

### Signature

```vb
Public Sub K_HideExcelUI()
```

### Behavior

Internally, this is equivalent in intent to requesting `K_UI_Hide` for every managed UI element.

## Procedure: `K_ShowExcelUI`

Convenience wrapper that shows all managed UI elements.

### Signature

```vb
Public Sub K_ShowExcelUI()
```

### Important note

`K_ShowExcelUI` means:

- show all managed UI elements

It does **not** mean:

- restore a previously captured user-specific shell state

That distinction matters.

## Explicit snapshot / reset API

### `K_CaptureExcelUIState`

Capture the current managed Excel UI state explicitly.

```vb
K_CaptureExcelUIState
```

### `K_HasExcelUIStateSnapshot`

Return whether an explicit snapshot is currently available.

```vb
Debug.Print K_HasExcelUIStateSnapshot
```

### `K_ResetExcelUIToSnapshot`

Best-effort restore the most recently captured snapshot.

```vb
K_ResetExcelUIToSnapshot
```

### `K_ClearExcelUIStateSnapshot`

Discard any previously captured explicit snapshot.

```vb
K_ClearExcelUIStateSnapshot
```

### Why this is separate from `K_ShowExcelUI`

The snapshot / reset lifecycle is explicit because:

- “show all” and “restore prior baseline” are different intents
- the caller may want to capture a specific working baseline, not merely a visible shell
- explicit state management is easier to reason about and test

## Error behavior

The core API is intentionally fail-soft.

### Public entry points

The public procedures / function:

- do not raise routine element-level failures to callers under normal operation
- log unexpected issues to the Immediate Window in the fire-and-forget path
- return structured diagnostics through `Boolean + FailureCount + FailureList` in the structured-result path

### Best-effort processing

For `K_SetExcelUI` and `K_SetExcelUI_WithResult`, the intended behavior is:

- attempt one requested UI element
- if it fails, record or log the failure
- continue with later requested UI elements

## Scope of managed elements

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

Title-bar control is applied to the Excel window represented by `Application.Hwnd`.

This is narrower and more WinAPI-specific than the object-model elements.

## Internal helpers

The public API is supported by internal helpers such as:

- `K_ApplyExcelUIState`
- `K_HandleApplyFailure`
- `K_BeginQuietUIUpdate`
- `K_EndQuietUIUpdate`
- `K_TrySetRibbonVisibleIfNeeded`
- `K_TrySetTitleBarVisibleIfNeeded`
- `K_TrySetBooleanPropertyIfNeeded`
- `K_TryGetRibbonVisible`
- `K_TryGetTitleBarVisible`
- `K_TryGetBooleanProperty`
- `K_TrySetRibbonVisible`
- `K_TrySetBooleanProperty`
- `K_TrySetTitleBarVisible`
- `K_TryGetWindowStyle`
- `K_TrySetWindowStyle`
- `K_TryRefreshWindowFrame`
- `K_VisibilityToBoolean`
- `K_BuildRuntimeErrorText`
- `K_LogFailure`

These are internal implementation details rather than the public interface, but they explain the structure of the module.

## Common usage patterns

### Pattern 1: selective shell reduction

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Hide, _
    FormulaBar:=K_UI_Hide
```

### Pattern 2: worksheet-focused presentation

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Hide, _
    ScrollBars:=K_UI_Show, _
    FormulaBar:=K_UI_Show, _
    Headings:=K_UI_Show, _
    WorkbookTabs:=K_UI_Show, _
    Gridlines:=K_UI_Show
```

### Pattern 3: aggressive minimal shell

```vb
K_HideExcelUI
```

### Pattern 4: visible baseline before a demo or test

```vb
K_ShowExcelUI
```

### Pattern 5: structured diagnostics for orchestration or tests

```vb
Dim OK As Boolean
Dim FailureCount As Long
Dim FailureList As Variant

OK = K_SetExcelUI_WithResult( _
        Ribbon:=K_UI_Hide, _
        StatusBar:=K_UI_Hide, _
        FailureCount:=FailureCount, _
        FailureList:=FailureList)
```

### Pattern 6: explicit capture / mutate / reset

```vb
K_CaptureExcelUIState
K_HideExcelUI
K_ResetExcelUIToSnapshot
```

## Import requirements

Import:

- `M_EXCEL_UI.bas`

## Limitations relevant to the core API

- Windows only
- `K_ShowExcelUI` is not reset-to-baseline
- title-bar control is WinAPI-based rather than object-model-based
- title-bar behavior is best effort and may remain somewhat sensitive to:
  - Excel version
  - window state
  - Windows desktop composition behavior
- explicit snapshot/reset is best effort, especially for per-window restore when the open-window set or order changes
- reduced redraw does not fully eliminate Ribbon or non-client frame refresh flicker

## Related wiki pages

- `Managed UI Elements`
- `Demo Workbook`
- `Regression Tests`
- `Title Bar / WinAPI Notes`
- `Examples`
