# Core API

This page documents the public API exposed by `M_EXCEL_UI.bas` and the structured result object used by the structured-result variant.

## Overview

The core module provides a small, explicit API for controlling the Excel UI shell on Windows.

Public surface:

- `K_UIVisibility`
- `K_SetExcelUI`
- `K_SetExcelUI_WithResult`
- `K_HideExcelUI`
- `K_ShowExcelUI`

Related structured result class:

- `C_UIResult`

The design goal is to make UI control:

- explicit
- selective
- best effort
- easier to maintain than scattered direct property assignments
- available both as a simple procedural call and as structured diagnostics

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

### Example: hide selected elements only

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Hide, _
    ScrollBars:=K_UI_Hide
```

Effect:

- Ribbon hidden
- Status Bar hidden
- Scroll Bars hidden
- everything else unchanged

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

Effect:

- Ribbon hidden
- Status Bar shown
- Scroll Bars hidden
- Formula Bar untouched
- Headings shown
- Workbook Tabs hidden
- Gridlines shown
- Title Bar hidden

### Example: no-op

```vb
K_SetExcelUI
```

Effect:

- no managed UI element is changed

This is an important part of the contract.

## Procedure: `K_SetExcelUI_WithResult`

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
    Optional ByVal TitleBar As K_UIVisibility = K_UI_LeaveUnchanged) As C_UIResult
```

### Behavior

`K_SetExcelUI_WithResult` mirrors the best-effort semantics of `K_SetExcelUI`, but instead of relying only on Immediate Window diagnostics it returns a `C_UIResult` object.

That result object tells the caller:

- whether the overall operation remained fully successful
- how many failures were recorded
- what each recorded failure was

### Example

```vb
Dim R As C_UIResult

Set R = K_SetExcelUI_WithResult( _
            Ribbon:=K_UI_Hide, _
            StatusBar:=K_UI_Show, _
            ScrollBars:=K_UI_Hide, _
            FormulaBar:=K_UI_LeaveUnchanged, _
            Headings:=K_UI_Hide, _
            WorkbookTabs:=K_UI_Hide, _
            Gridlines:=K_UI_Hide, _
            TitleBar:=K_UI_Hide)

If Not R.Succeeded Then
    Debug.Print "Failure count: " & R.FailureCount
    Debug.Print R.Failure(1)
End If
```

### When to use it

Use `K_SetExcelUI_WithResult` when you need:

- structured diagnostics rather than only logging
- higher-level orchestration
- test assertions against the outcome
- element-level failure enumeration

## Class: `C_UIResult`

Lightweight structured result object used by `K_SetExcelUI_WithResult`.

### Public surface

- `Succeeded`
- `FailureCount`
- `Failure(Index)`
- `AddFailure`

### Behavior

A new `C_UIResult` object starts in a successful state.

Each recorded failure:

- marks the result as unsuccessful
- increments the failure count
- stores a formatted failure entry

### Example

```vb
Dim R As C_UIResult

Set R = K_SetExcelUI_WithResult(StatusBar:=K_UI_Hide)

If R.Succeeded Then
    Debug.Print "UI update completed cleanly."
Else
    Debug.Print "UI update recorded " & R.FailureCount & " failure(s)."
    Debug.Print R.Failure(1)
End If
```

## Procedure: `K_HideExcelUI`

Convenience wrapper that hides all managed UI elements.

### Signature

```vb
Public Sub K_HideExcelUI()
```

### Behavior

Internally, this is equivalent in intent to:

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Hide, _
    ScrollBars:=K_UI_Hide, _
    FormulaBar:=K_UI_Hide, _
    Headings:=K_UI_Hide, _
    WorkbookTabs:=K_UI_Hide, _
    Gridlines:=K_UI_Hide, _
    TitleBar:=K_UI_Hide
```

### Use case

Use `K_HideExcelUI` when you want a simple one-call entry point for a strongly reduced Excel shell.

Example:

```vb
K_HideExcelUI
```

## Procedure: `K_ShowExcelUI`

Convenience wrapper that shows all managed UI elements.

### Signature

```vb
Public Sub K_ShowExcelUI()
```

### Behavior

Internally, this is equivalent in intent to:

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Show, _
    StatusBar:=K_UI_Show, _
    ScrollBars:=K_UI_Show, _
    FormulaBar:=K_UI_Show, _
    Headings:=K_UI_Show, _
    WorkbookTabs:=K_UI_Show, _
    Gridlines:=K_UI_Show, _
    TitleBar:=K_UI_Show
```

### Important note

`K_ShowExcelUI` means:

- show all managed UI elements

It does **not** mean:

- restore a previously captured user-specific shell state

That distinction matters. The core module does not snapshot or restore prior state.

Example:

```vb
K_ShowExcelUI
```

## Error behavior

The core API is intentionally fail-soft.

### Public entry points

The public procedures / function:

- do not raise routine element-level failures to callers under normal operation
- log unexpected issues to the Immediate Window in the fire-and-forget path
- return structured diagnostics through `C_UIResult` in the structured-result path

### Best-effort processing

For `K_SetExcelUI` and `K_SetExcelUI_WithResult`, the intended behavior is:

- attempt one requested UI element
- if it fails, record or log the failure
- continue with later requested UI elements

This is useful because UI control often spans multiple surfaces and partial success is often better than a hard stop.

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

- `K_TrySetRibbonVisible`
- `K_TrySetBooleanProperty`
- `K_TrySetTitleBarVisible`
- `K_TryGetWindowStyle`
- `K_TrySetWindowStyle`
- `K_TryRefreshWindowFrame`
- `K_VisibilityToBoolean`
- `K_BuildRuntimeErrorText`
- `K_LogFailure`

These are not intended as the public interface, but they explain the structure of the implementation.

## Common usage patterns

### Pattern 1: selective shell reduction

```vb
K_SetExcelUI _
    Ribbon:=K_UI_Hide, _
    StatusBar:=K_UI_Hide, _
    FormulaBar:=K_UI_Hide
```

Use when you want a lighter shell but do not want to disturb worksheet aids such as headings or gridlines.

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

Use when worksheet navigation and analysis remain important.

### Pattern 3: aggressive minimal shell

```vb
K_HideExcelUI
```

Use when you want the shortest and most forceful hide-all action.

### Pattern 4: visible baseline before a demo or test

```vb
K_ShowExcelUI
```

Use when you want to drive all managed elements to visible state before a demo, regression test, or reset step.

### Pattern 5: structured diagnostics for orchestration or tests

```vb
Dim R As C_UIResult

Set R = K_SetExcelUI_WithResult( _
            Ribbon:=K_UI_Hide, _
            StatusBar:=K_UI_Hide)

If Not R.Succeeded Then
    Debug.Print "UI update recorded " & R.FailureCount & " failure(s)."
End If
```

Use when the caller needs to inspect the outcome programmatically.

## Import requirements

### Fire-and-forget core API

Import:

- `M_EXCEL_UI.bas`

### Structured-result core API

Import:

- `M_EXCEL_UI.bas`
- `C_UIResult.cls`

## Limitations relevant to the core API

- Windows only
- no snapshot/restore of prior user-specific UI state
- title-bar control is WinAPI-based rather than object-model-based
- title-bar behavior is best effort and may remain somewhat sensitive to:
  - Excel version
  - window state
  - Windows desktop composition behavior

## Related wiki pages

- `Managed UI Elements`
- `Demo Workbook`
- `Regression Tests`
- `Title Bar / WinAPI Notes`
- `Examples`
