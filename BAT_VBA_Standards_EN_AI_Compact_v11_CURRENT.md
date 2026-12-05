# BAT VBA Standards - AI Compact v11 (CURRENT)

Status: CURRENT
Supersedes: v10 and older guidance where it conflicts with this document

## 1. Module baseline

- Use `Option Explicit` in every module.
- Define the module/class name once:

```vba
Private Const CLASS_NAME As String = "modExample"
```

- Use explicit variable declarations and appropriate VBA/Excel object types.
- Use `Long` instead of `Integer`.
- Fully qualify workbook, worksheet, range and application objects where ambiguity is possible.
- Avoid `Select`, `Activate`, `Selection`, `ActiveCell` and other UI-dependent object access.
- Prefer `ByVal` unless the called procedure is intentionally expected to modify the argument.
- Minimize line continuations and keep procedures readable.
- Keep normal VBA lines within a practical VBE window width where possible; target roughly 90-110 characters rather than creating very long single lines.
- Comments and procedure documentation should be in English.

## 2. Procedure documentation

Use a short procedure header for public and important private procedures.

```vba
'-------------------------------------------------------------------------------
' Author:        Pawel Ligezka
' Creation date: YYYY-MM-DD
' Parameters:    ...
' Returns:       ...
' Description:   ...
'-------------------------------------------------------------------------------
```

## 3. Error handling architecture

The corporate `ErrorManager` is provided by shared BAT core (`bat-core.xlam`).

- Add the deployed `bat-core.xlam` through `Tools -> References` in the VBE.
- Do NOT create a local `ErrorManager` class only to satisfy compliance.
- Do NOT instantiate `Dim errorManager As New ErrorManager` for the reviewer-confirmed BAT pattern.
- Do NOT require a local `Error_Log` worksheet.
- Do NOT require `ErrorManager.save`.
- Optional text logging such as `ErrorManager.logToTextFile(...)` is tool-specific and not mandatory.
- If the shared BAT reference is missing, fix deployment/reference instead of creating a replacement.

Every production procedure must have a controlled error path unless the BAT framework explicitly provides another one.

### DEV_MODE rule

```vba
If Not DEV_MODE Then On Error GoTo ErrHandler
```

- Production: handler is active.
- DEV_MODE: VBA breaks on the original failing line.

### GoTo policy

- Do not use `GoTo` as normal business-flow control.
- In particular, avoid patterns such as `If condition Then GoTo ExitPoint` for ordinary branching or early exits.
- Prefer structured `If / ElseIf / Else`, `Select Case`, `Exit For`, `Exit Do`, or equivalent structured control flow.
- Do not replace a `GoTo ExitPoint` with `Exit Sub` / `Exit Function` if that would bypass required cleanup.
- `GoTo` remains acceptable when it is part of the standard BAT error-handling path, including:
  - `On Error GoTo ErrHandler`
  - `ErrHandler:` followed by `GoTo ExitPoint`
- `ExitPoint:` may remain as the common cleanup label for success and failure paths.

## 4. MASTER / SLAVE hierarchy

MASTER / SLAVE describes the call hierarchy, not business concepts such as parent/child funds.

### SLAVE procedure

A child/helper procedure must:

1. capture the error,
2. call `ErrorManager.addError`,
3. perform common cleanup,
4. re-raise the preserved error.

Canonical pattern:

```vba
Private Const CLASS_NAME As String = "modExample"

Private Sub ProcessInput(ByVal strInput As String)
    Const METHOD_NAME As String = "ProcessInput"
    Dim errDescription As String
    Dim errNumber As Long

    If Not DEV_MODE Then On Error GoTo ErrHandler

    Call ExecuteProcessing(strInput)

ExitPoint:
    If errNumber <> 0 Then
        Call VBA.Err.Raise( _
            errNumber, CLASS_NAME & "." & METHOD_NAME, errDescription)
    End If
    Exit Sub

ErrHandler:
    errNumber = VBA.Err.Number
    errDescription = VBA.Err.Description
    Call ErrorManager.addError( _
        CLASS_NAME, METHOD_NAME, errNumber, errDescription, _
        "strInput", strInput)
    GoTo ExitPoint
End Sub
```

Cleanup must happen before the re-raise.

### MASTER procedure

The top-level/master procedure must:

1. capture the error,
2. call `ErrorManager.addError`,
3. perform common cleanup,
4. call `ErrorManager.display` once.

Canonical pattern:

```vba
Private Const CLASS_NAME As String = "modExample"

Public Sub RunProcess()
    Const METHOD_NAME As String = "RunProcess"
    Dim blnPreviousScreenUpdating As Boolean
    Dim errDescription As String
    Dim errNumber As Long

    If Not DEV_MODE Then On Error GoTo ErrHandler

    blnPreviousScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False

    Call ExecuteMainProcess

ExitPoint:
    Application.ScreenUpdating = blnPreviousScreenUpdating

    If errNumber <> 0 Then
        Call ErrorManager.display
    End If

    Exit Sub

ErrHandler:
    errNumber = VBA.Err.Number
    errDescription = VBA.Err.Description
    Call ErrorManager.addError( _
        CLASS_NAME, METHOD_NAME, errNumber, errDescription)
    GoTo ExitPoint
End Sub
```

## 5. Error context

- Always preserve `VBA.Err.Number` and `VBA.Err.Description`.
- Add useful, non-sensitive context to `ErrorManager.addError`.
- Keep `ErrorManager.addError` calls visually flat and compact: do not place every argument on its own line, but also do not create very long lines. Prefer logical grouping with line continuations and a practical target of roughly 90-110 characters per line. Example:

```vba
Call ErrorManager.addError( _
    CLASS_NAME, METHOD_NAME, errNumber, errDescription, _
    "clientName;filePath", clientName, filePath)
```

- Do not log passwords, secrets, personal data or unnecessarily sensitive client information.
- Validation failures should normally use `Err.Raise` so the normal BAT error path handles them.
- Do not replace error handling with `MsgBox` followed by silent `Exit Sub` / `Exit Function` when the caller needs to know that execution failed.
- Avoid `On Error Resume Next` / `On Error GoTo 0` as a general error-handling strategy. Use them only in tightly isolated cleanup/probe operations where the error is intentionally consumed and handled.

## 6. Cleanup and application state

- Use one common exit/cleanup path where practical.
- Restore the exact previous Excel state, not a hard-coded assumed state.
- Typical state to capture/restore when changed:
  - `Application.ScreenUpdating`
  - `Application.Calculation`
  - `Application.EnableEvents`
  - `Application.DisplayAlerts`
  - `Application.StatusBar`
  - active printer when changed
- Close temporary workbooks safely.
- Release object references when they are no longer needed.
- Cleanup code must not hide the original error.

## 7. Business logic preservation

For maintenance/refactoring tasks:

- Preserve calculations, formulas, filters, file naming and client-routing logic unless the change request explicitly requires modification.
- Do not silently change business meaning while doing style/BAT cleanup.
- Treat KVG/fund isolation and attachment routing as safety-critical logic.
- Parent/child/merge behavior must be preserved unless explicitly requested otherwise.

## 8. File/output safety

- Use explicit full paths for generated files.
- Avoid UI-driven Save As flows where a deterministic path is available.
- Verify source/target paths when moving or archiving files.
- Do not use broad wildcard archival if only a selected subset was processed or attached.
- For e-mail attachments, prefer exact file lists/manifests or strict client prefixes plus additional validation.

## 9. Naming and types

- Use clear English identifiers.
- Use module-level constants for repeated literal values.
- Prefer `Long` for row/column/index counters.
- Use `Double`/`Currency` deliberately for numeric business values.
- Avoid implicit Variant usage unless genuinely required.
- For local variables with primitive types, prefer descriptive names that explain purpose rather than relying only on a type prefix.
- Do not use a type prefix that contradicts the declared type. Example: avoid `lngTop As Single`; prefer a descriptive name such as `topPosition As Single`. If an existing project consistently uses type prefixes, the prefix must match the actual type.
- In `cls...` class modules, private member fields use prefix `p`, not `m`. Example: `pParent`, `pEventKind`, `pCheckBox`.
- When a `WithEvents` private field is renamed, rename the related event procedure accordingly. Example: `Private WithEvents pCheckBox ...` requires `Private Sub pCheckBox_Click()`.

## 10. Excel object access

Preferred:

```vba
Set ws = ThisWorkbook.Worksheets("ExampleSheet")
value = ws.Range("some_named_range").Value
```

Avoid:

```vba
Sheets("ExampleSheet").Select
Range("A1").Select
Selection.Value = ...
```

## 11. Validation after changes

After modifying VBA:

1. `Debug -> Compile VBAProject`
2. run targeted regression tests for the changed path,
3. verify unchanged business outputs where relevant,
4. verify cleanup/restoration after both success and failure paths,
5. verify client/fund isolation when files or e-mails are involved,
6. verify that no business-flow `GoTo` statements were introduced,
7. verify class-private member prefixes and `WithEvents` handler names after renaming.

## 12. modInfo baseline

Where the tool uses `modInfo`, preserve the agreed exact header structure, keep tool version `1.0.0` unless explicitly changed, and leave JIRA/change-log fields blank unless there is an approved change reference.
