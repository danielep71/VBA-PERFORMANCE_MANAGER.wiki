# Core API

This page explains the main public API of `cPerformanceManager` and how the class is intended to be used in normal practice.

The core timing workflow is built around three members:

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`

Everything else in the class either supports this workflow, inspects its state, or extends it for diagnostics and benchmark control.

---

## Core timing model

`cPerformanceManager` is built around a **session-bound timing model**.

That means a timing operation is not just a single timestamp read. It is a small, structured session:

1. choose a timing backend
2. start a timing session
3. run the workload
4. read the elapsed time
5. optionally inspect state or diagnostics
6. clean up environment changes if needed

This design is deliberate.

It prevents ambiguous timing usage and makes the behavior of the class more explicit and safer than a loose collection of unrelated timer calls.

---

## The three most important members

### `StartTimer`

Starts a timing session and binds the selected method to that session.

### `ElapsedSeconds`

Returns the elapsed time as a numeric `Double` in seconds.

### `ElapsedTime`

Returns the elapsed time as a formatted human-readable string.

These three members form the core API surface.

---

## Normal calling sequence

The normal sequence is:

```vb
Dim cPM         As cPerformanceManager
Dim ElapsedS    As Double

Set cPM = New cPerformanceManager

cPM.StartTimer 5

'Do work here
Range("A1:A10000").Value = 1

ElapsedS = cPM.ElapsedSeconds

Debug.Print ElapsedS

cPM.ResetEnvironment
Set cPM = Nothing
```

This is the intended baseline pattern.

---

## Why the class is session-bound

A timing session is established by `StartTimer`.

That session stores:

- the active timing backend
- the start timestamp
- whether a session is active
- internal state needed for elapsed-time evaluation

After that, elapsed reads are expected to stay consistent with the active session.

This prevents accidental misuse such as:

- starting with one timing method
- reading with another timing method
- mixing incompatible timing backends in the same measurement run

That design is one of the class’s main strengths.

---

## `StartTimer`

## Purpose

`StartTimer` begins a timing session using the selected method.

## Signature

```vb
cPM.StartTimer [iMethod], [AlignToNextTick]
```

### Parameters

#### `iMethod` As `Integer` (Optional)

Selects the timing backend.

Supported values are:

- `1 = Timer`
- `2 = GetTickCount / GetTickCount64`
- `3 = timeGetTime`
- `4 = timeGetSystemTime`
- `5 = QueryPerformanceCounter (QPC)`
- `6 = Now() * 86400`

Default:

```vb
5
```

That means if you omit the method, the class defaults to QPC.

#### `AlignToNextTick` As `Boolean` (Optional)

Controls whether the class waits for the next observable counter change before capturing the start timestamp.

Default:

```vb
False
```

## What `StartTimer` does

When called, `StartTimer`:

- normalizes and validates the method
- binds that method to the active timing session
- marks the session as active
- clears stale cached elapsed/end values
- captures the start timestamp
- handles QPC on its dedicated path

## Example: default use

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StartTimer
```

This is equivalent to:

```vb
cPM.StartTimer 5, False
```

## Example: explicit method

```vb
cPM.StartTimer 2
```

## Example: aligned start

```vb
cPM.StartTimer 5, True
```

## When to use `AlignToNextTick`

Use it only when:

- you are doing careful benchmark work
- you understand the extra polling cost
- you deliberately want to reduce start-capture quantization jitter

Do not treat it as a general default.

---

## `ElapsedSeconds`

## Purpose

`ElapsedSeconds` returns the elapsed time from the current timing session as a numeric `Double`.

## Signature

```vb
ElapsedS = cPM.ElapsedSeconds([iMethod])
```

### Parameter

#### `iMethod` As `Integer` (Optional)

Controls how the elapsed call resolves the method.

- `0` means: use the active session method
- `1..6` means: explicitly validate against the active session method

Default:

```vb
0
```

In normal usage, most callers should simply do:

```vb
ElapsedS = cPM.ElapsedSeconds
```

## What `ElapsedSeconds` does

`ElapsedSeconds`:

- resolves the timing method against the active session
- captures the current end timestamp
- computes elapsed time in seconds
- applies rollover correction where needed
- stores the result in the internal cache `ET`
- returns the numeric elapsed value

## Example

```vb
Dim cPM         As cPerformanceManager
Dim ElapsedS    As Double

Set cPM = New cPerformanceManager

cPM.StartTimer 5

Application.Calculate

ElapsedS = cPM.ElapsedSeconds

Debug.Print Format$(ElapsedS, "0.000000000")

cPM.ResetEnvironment
Set cPM = Nothing
```

## Why this is the primary numeric API

This is the class’s main machine-readable elapsed-time surface.

Use `ElapsedSeconds` when you need:

- comparisons
- thresholds
- assertions
- averages
- benchmark calculations
- logging in numeric form

If you want a number, this is usually the correct API.

---

## `ElapsedTime`

## Purpose

`ElapsedTime` returns the elapsed time as a formatted string.

## Signature

```vb
Debug.Print cPM.ElapsedTime([iMethod])
```

### Parameter

#### `iMethod` As `Integer` (Optional)

Same meaning as in `ElapsedSeconds`.

- `0` means: use the active session method
- `1..6` means: explicitly validate against the active session method

Default:

```vb
0
```

## Output format

The class formats the result like this:

```text
H:nn:ss - mmm milliseconds - uuu microseconds - nnn nanoseconds
```

Example shape:

```text
0:00:00 - 012 milliseconds - 345 microseconds - 678 nanoseconds
```

## What `ElapsedTime` does

`ElapsedTime`:

- calls `ElapsedSeconds`
- splits whole and fractional seconds
- decomposes the fractional part into display groups
- formats the result as human-readable text

## Example

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StartTimer 5

Worksheets(1).UsedRange.Calculate

Debug.Print cPM.ElapsedTime

cPM.ResetEnvironment
Set cPM = Nothing
```

## When to use it

Use `ElapsedTime` when you want:

- readable diagnostics
- quick inspection in the Immediate window
- logs intended for humans
- user-facing timing text

## When not to use it

Do not use it as your main numeric timing primitive when you need:

- mathematical comparison
- threshold logic
- aggregation
- average calculations
- machine-readable benchmark values

For those cases, use `ElapsedSeconds`.

---

## Minimal first working example

This is the smallest realistic example of the core API in use.

```vb
Option Explicit

Public Sub Example_CoreAPI_Minimal()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Range("A1:A10000").Value = 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## The two most common usage styles

There are two normal ways to consume the result.

## Style 1: numeric result

Use this when logic depends on the value.

```vb
Dim cPM         As cPerformanceManager
Dim ElapsedS    As Double

Set cPM = New cPerformanceManager

cPM.StartTimer 5

Range("A1:A50000").Formula = "=ROW()"

ElapsedS = cPM.ElapsedSeconds

If ElapsedS > 0.1 Then
    Debug.Print "Slow path detected."
End If

cPM.ResetEnvironment
Set cPM = Nothing
```

## Style 2: formatted text

Use this when readability matters more than computation.

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StartTimer 5

Application.CalculateFull

Debug.Print cPM.ElapsedTime

cPM.ResetEnvironment
Set cPM = Nothing
```

---

## What “active session” means

After `StartTimer` runs successfully, the class considers itself to have an active timing session.

You can inspect this through:

- `HasActiveSession`
- `ActiveMethodID`

Example:

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

Debug.Print cPM.HasActiveSession     'False

cPM.StartTimer 5

Debug.Print cPM.HasActiveSession     'True
Debug.Print cPM.ActiveMethodID       '5

cPM.ResetEnvironment
Set cPM = Nothing
```

This makes the timing lifecycle explicit and inspectable.

---

## Method-binding and validation

One of the most important core API rules is this:

A timing session must be read consistently with the method it was started with.

Example:

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StartTimer 5

Debug.Print cPM.ElapsedSeconds(5)   'Valid
```

But this is not valid in strict mode:

```vb
Debug.Print cPM.ElapsedSeconds(2)
```

because the session was started with method 5.

This is by design.

The class is intentionally protecting the timing session from cross-method misuse.

---

## Strict mode and core API behavior

`StrictMode` materially changes how the core API responds to invalid usage.

## In strict mode

The class raises errors for cases such as:

- invalid method at start
- unavailable QPC when requested
- elapsed read before `StartTimer`
- explicit method mismatch on elapsed read

Example:

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StrictMode = True
cPM.StartTimer 5

Debug.Print cPM.ElapsedSeconds(2)   'Raises in strict mode

cPM.ResetEnvironment
Set cPM = Nothing
```

## In non-strict mode

The class tries to coerce or fall back where allowed.

Example:

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StrictMode = False
cPM.StartTimer 5

Debug.Print cPM.ElapsedSeconds(2)   'Falls back to the active method

cPM.ResetEnvironment
Set cPM = Nothing
```

For most users, strict mode is the safer default because it exposes mistakes early.

---

## The state-inspection members related to the core API

The following members are not the primary API, but they are closely related to it.

### `T1`

Returns the raw start capture.

### `T2`

Returns the raw end capture.

### `ET`

Returns the cached elapsed-seconds value.

### `ActiveMethodID`

Returns the active timing method for the current session.

### `HasActiveSession`

Returns whether the class currently considers a timing session active.

### `MethodName`

Returns the human-readable label for a method index.

These are especially useful for:

- diagnostics
- verification
- debugging
- test assertions
- documentation examples

Example:

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StartTimer 5

Debug.Print "HasActiveSession = "; cPM.HasActiveSession
Debug.Print "ActiveMethodID   = "; cPM.ActiveMethodID
Debug.Print "MethodName       = "; cPM.MethodName(cPM.ActiveMethodID)
Debug.Print "T1               = "; cPM.T1

cPM.Pause 0.05, 1

Debug.Print "ElapsedSeconds   = "; cPM.ElapsedSeconds
Debug.Print "T2               = "; cPM.T2
Debug.Print "ET               = "; cPM.ET

cPM.ResetEnvironment
Set cPM = Nothing
```

---

## Cleanup in the core API

Even though the core timing API is centered on `StartTimer`, `ElapsedSeconds`, and `ElapsedTime`, cleanup still matters.

The key cleanup routine is:

```vb
cPM.ResetEnvironment
```

## Why cleanup matters

It is especially important when:

- method 3 may have enabled `timeBeginPeriod(1)`
- the instance has participated in shared TW suppression
- you want deterministic release of environment changes

## Good habit

Even when the timing run itself is simple, use this pattern:

```vb
If Not cPM Is Nothing Then
    cPM.ResetEnvironment
    Set cPM = Nothing
End If
```

This makes your examples and production code safer and more consistent.

---

## Recommended safe pattern

This is the best overall core API pattern for real code.

```vb
Option Explicit

Public Sub Example_CoreAPI_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Worksheets(1).UsedRange.Calculate

    Debug.Print "Elapsed: " & cPM.ElapsedTime

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

CleanFail:
    Debug.Print "Error " & Err.Number & " - " & Err.Description
    Resume CleanExit

End Sub
```

This pattern is appropriate because it:

- creates the object explicitly
- runs the timing session clearly
- prints a result
- ensures cleanup happens even on failure

---

## Common mistakes in core API usage

## 1. Reading elapsed time before starting a session

Wrong:

```vb
Dim cPM As cPerformanceManager
Set cPM = New cPerformanceManager

Debug.Print cPM.ElapsedSeconds
```

Correct:

```vb
Dim cPM As cPerformanceManager
Set cPM = New cPerformanceManager

cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds
```

## 2. Mixing methods in the same session

Wrong in strict mode:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

Correct:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(5)
```

or simply:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds
```

## 3. Using `ElapsedTime` when you really need a number

Wrong for calculation:

```vb
If cPM.ElapsedTime > 0.1 Then
```

Correct:

```vb
If cPM.ElapsedSeconds > 0.1 Then
```

## 4. Forgetting cleanup when environment changes may exist

Better pattern:

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

---

## Practical guidance for everyday use

For normal work, the core API can be reduced to a simple rule set.

### If you want the best default timing path

Use:

```vb
cPM.StartTimer 5
```

### If you want a numeric result

Use:

```vb
ElapsedS = cPM.ElapsedSeconds
```

### If you want a readable result

Use:

```vb
Debug.Print cPM.ElapsedTime
```

### If you want robust code

Always end with:

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

That simple pattern already covers most real use.

---

## Full first-use example

This is a fuller example that demonstrates the complete core API flow clearly.

```vb
Option Explicit

Public Sub Example_CoreAPI_Full()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    Debug.Print "Before start:"
    Debug.Print "  HasActiveSession = "; cPM.HasActiveSession

    cPM.StartTimer 5

    Debug.Print "After start:"
    Debug.Print "  HasActiveSession = "; cPM.HasActiveSession
    Debug.Print "  ActiveMethodID   = "; cPM.ActiveMethodID
    Debug.Print "  MethodName       = "; cPM.MethodName(cPM.ActiveMethodID)

    Range("A1:A10000").Value = 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Numeric elapsed: " & Format$(ElapsedS, "0.000000000")
    Debug.Print "Text elapsed   : " & cPM.ElapsedTime
    Debug.Print "Raw T1         : " & cPM.T1
    Debug.Print "Raw T2         : " & cPM.T2
    Debug.Print "Cached ET      : " & cPM.ET

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

CleanFail:
    Debug.Print "Error " & Err.Number & " - " & Err.Description
    Resume CleanExit

End Sub
```

---

## Core API reference summary

## `StartTimer`

Starts a method-bound timing session.

```vb
cPM.StartTimer [iMethod], [AlignToNextTick]
```

## `ElapsedSeconds`

Returns numeric elapsed time.

```vb
ElapsedS = cPM.ElapsedSeconds([iMethod])
```

## `ElapsedTime`

Returns formatted elapsed time text.

```vb
Debug.Print cPM.ElapsedTime([iMethod])
```

## Related state members

```vb
cPM.HasActiveSession
cPM.ActiveMethodID
cPM.MethodName(5)
cPM.T1
cPM.T2
cPM.ET
```

## Cleanup

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

---

## What to do next

After the Core API, the most natural next pages are:

- **Diagnostics and Benchmark Helpers**
- **Execution Control and Environment**
- **Time-Waster Suppression**

Those pages explain the secondary public surface beyond the core timing workflow.
