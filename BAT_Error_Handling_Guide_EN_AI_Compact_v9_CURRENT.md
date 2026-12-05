# BAT Error Handling Guide - AI Compact v9 (CURRENT)

Status: CURRENT
Supersedes: v8 and older guidance where it conflicts with this document

## 1. Corporate ErrorManager source

The corporate `ErrorManager` is supplied by the shared BAT core (`bat-core.xlam`).

Required architecture:

- deploy `bat-core.xlam` with the tool,
- add it in VBE via `Tools -> References`,
- call shared `ErrorManager` methods directly.

Do not create a local ErrorManager class just for compliance.

## 2. Mandatory concepts

Each handled error must preserve:

```vba
Dim errDescription As String
Dim errNumber As Long
```

Capture:

```vba
errNumber = VBA.Err.Number
errDescription = VBA.Err.Description
```

Then log through:

```vba
Call ErrorManager.addError(...)
```

## 3. DEV_MODE

Reviewer-confirmed form:

```vba
If Not DEV_MODE Then On Error GoTo ErrHandler
```

This keeps production handling active but lets developers break on the original failing statement in DEV_MODE.

## 4. GoTo scope

`GoTo` is not a normal business-flow mechanism.

Do not use patterns such as:

```vba
If condition Then GoTo ExitPoint
```

for ordinary branching, optional work, or early exits. Restructure normal flow with `If / ElseIf / Else`, `Select Case`, `Exit For`, `Exit Do`, or another structured construct.

The standard BAT error-handling flow is an explicit exception. The following remain valid:

```vba
If Not DEV_MODE Then On Error GoTo ErrHandler
```

and:

```vba
ErrHandler:
    errNumber = VBA.Err.Number
    errDescription = VBA.Err.Description
    Call ErrorManager.addError( _
        CLASS_NAME, METHOD_NAME, errNumber, errDescription)
    GoTo ExitPoint
```

Do not replace the handler's `GoTo ExitPoint` with a direct `Exit Sub` / `Exit Function` if doing so would bypass cleanup.

## 5. SLAVE pattern

Use for helpers/children called by another procedure that owns the final user-facing error display.

```vba
Private Const CLASS_NAME As String = "modExample"

Private Sub ProcessInput(ByVal strInput As String)
    Const METHOD_NAME As String = "ProcessInput"
    Dim errDescription As String
    Dim errNumber As Long

    If Not DEV_MODE Then On Error GoTo ErrHandler

    Call ExecuteProcessing(strInput)

ExitPoint:
    ' Common cleanup here.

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

Rules:

- log once at the failing level,
- cleanup before propagation,
- re-raise the original number/description,
- preserve a useful source such as `CLASS_NAME & "." & METHOD_NAME`.

## 6. MASTER pattern

Use at the user-facing/top-level entry point.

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

Rules:

- only the MASTER displays the final error,
- child procedures propagate instead of displaying repeatedly,
- avoid multiple message boxes for one failure.

## 7. Context values

Optional context is strongly recommended when it helps investigation.

Example:

```vba
Call ErrorManager.addError( _
    CLASS_NAME, METHOD_NAME, errNumber, errDescription, _
    "clientName;filePath", clientName, filePath)
```

Context must be:

- relevant,
- compact,
- non-sensitive.

### `ErrorManager.addError` formatting

Keep reviewer-facing handlers flat and readable. Do not format `addError` with one argument per line, but do not force the entire call onto one very long line either. Prefer logical groups and keep lines within a practical VBE window width; roughly 90-110 characters per line is a good target.

Preferred:

```vba
Call ErrorManager.addError( _
    CLASS_NAME, METHOD_NAME, errNumber, errDescription, _
    "clientName;filePath", clientName, filePath)
```

Avoid overly vertical formatting:

```vba
Call ErrorManager.addError( _
    CLASS_NAME, _
    METHOD_NAME, _
    errNumber, _
    errDescription, _
    "clientName;filePath", _
    clientName, _
    filePath)
```

Also avoid an unnecessarily long single-line call that runs far outside the normal VBE editor window.

## 8. Cleanup isolation

Cleanup must not destroy the original error.

Preferred structure:

```vba
ExitPoint:
    Call RestoreStateSafe(...)

    If errNumber <> 0 Then
        Call VBA.Err.Raise( _
            errNumber, CLASS_NAME & "." & METHOD_NAME, errDescription)
    End If
    Exit Sub
```

If cleanup itself can fail, isolate it in a dedicated safe helper that logs its own failure without re-entering the caller's original handler.

## 9. Validation errors

Use `Err.Raise` for invalid state/configuration that should stop the current operation.

Example:

```vba
If Len(clientName) = 0 Then
    Err.Raise 1001, METHOD_NAME, "Client name is required."
End If
```

Do not silently continue after a safety-critical validation failure.

## 10. `On Error Resume Next`

Do not use it as the normal error model.

It may be used only for narrow operations such as:

- probing whether an optional object/property exists,
- cancelling an `Application.OnTime` callback that may already be gone,
- deleting/closing something during isolated cleanup where failure is explicitly inspected.

Clear and inspect `VBA.Err.Number`, then return to structured handling immediately.

## 11. What is NOT required

The following are NOT BAT requirements in the reviewer-confirmed architecture:

- `Dim errorManager As New ErrorManager`
- local `ErrorManager` class
- mandatory `Error_Log` worksheet
- mandatory `errorManager.save`
- mandatory text log file

Optional tool-specific logging can still be added when justified.

## 12. Regression checklist

After converting or modifying a procedure using BAT handling:

- success path unchanged,
- error number/description preserved,
- cleanup always runs,
- child re-raises,
- master displays once,
- application state restored exactly,
- no sensitive data logged,
- no business-flow `GoTo` statements introduced,
- `ErrorManager.addError` formatting remains compact and readable,
- `Debug -> Compile VBAProject` succeeds.
