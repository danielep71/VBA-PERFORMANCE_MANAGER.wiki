# Examples and Usage Patterns

This page collects practical usage patterns for `cPerformanceManager`.

The goal here is not to explain every member in isolation, but to show how the class is typically used in real VBA code:

- simple timing
- formatted timing output
- explicit method selection
- aligned-start timing
- diagnostics
- strict vs non-strict behavior
- pause patterns
- time-waster suppression
- safe cleanup patterns

This page is intentionally example-driven.

---

# Before you begin

All examples assume that:

- `cPerformanceManager` has already been imported
- `M_cPM_TimeWasters.bas` has also been imported
- the project compiles successfully
- you are running on Windows

Use `ALT + F11` to open the VBA editor and place the examples in a standard module such as:

```vb
M_cPM_Examples
```

---

# Example 1: The simplest working timing example

This is the most basic usage pattern and the one most users should learn first.

It uses:

- the default timing method
- numeric elapsed-time output
- explicit cleanup

## Code

```vb
Option Explicit

Public Sub Example_BasicTiming_DefaultQPC()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    'Start timing with the default method (5 = QPC).
        cPM.StartTimer

    'Do some work.
        Range("A1:A10000").Value = 1

    'Read numeric elapsed time in seconds.
        ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- `StartTimer` can be called with no arguments
- the class defaults to method `5` (`QPC`)
- `ElapsedSeconds` returns a numeric `Double`
- `ResetEnvironment` should still be called even when no visible environment changes were made

---

# Example 2: Human-readable elapsed-time output

Sometimes you want a readable timing string rather than a raw numeric value.

That is what `ElapsedTime` is for.

## Code

```vb
Option Explicit

Public Sub Example_ElapsedTime_Text()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    'Do some work.
        Application.Calculate

    'Read formatted elapsed time.
        Debug.Print cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- `ElapsedTime` is the presentation-oriented companion to `ElapsedSeconds`
- the timing session is still method-bound
- the output is intended for logs, debug output, and diagnostics

---

# Example 3: Selecting a specific timing method explicitly

The class supports multiple timing methods.
You can choose one directly when starting the session.

## Code

```vb
Option Explicit

Public Sub Example_SpecificMethod()

    Dim cPM     As cPerformanceManager
    Dim Idx     As Integer

    Set cPM = New cPerformanceManager

    'Method map:
    '1 = Timer
    '2 = GetTickCount / GetTickCount64
    '3 = timeGetTime
    '4 = timeGetSystemTime
    '5 = QPC
    '6 = Now() * 86400

    Randomize
    Idx = Int(6 * Rnd) + 1

    cPM.StartTimer Idx

    'Do some work.
        Worksheets(1).Range("A1").Formula = "=RAND()"

    Debug.Print "Method used: " & cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Elapsed seconds: " & Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Practical guidance

For normal benchmark work, method `5` is still the preferred choice.

This example is useful mainly for exploration and comparison.

---

# Example 4: Aligned-start timing

Some benchmark scenarios benefit from aligning the start point to the next observable counter tick.

This is what the `AlignToNextTick` argument is for.

## Code

```vb
Option Explicit

Public Sub Example_AlignedStart()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5, True

    DoEvents

    Debug.Print "Aligned elapsed seconds: " & _
                Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Important note

Use aligned-start timing only when the extra polling overhead is justified.

It is a specialized benchmark option, not the default path.

---

# Example 5: Time-waster suppression during a benchmark

The class supports shared Excel Application-state suppression through the required companion module.

## Code

```vb
Option Explicit

Public Sub Example_TimeWasters()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    cPM.StartTimer 5

    Range("A1:A50000").Formula = "=ROW()"

    Debug.Print cPM.ElapsedSeconds

    cPM.TW_Turn_ON
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- TW suppression is coordinated through shared manager logic
- `TW_Turn_OFF` begins this instance's participation
- `TW_Turn_ON` ends this instance's participation
- `ResetEnvironment` still remains the final cleanup routine

---

# Example 6: Time-waster suppression with exemptions

Sometimes you want benchmark-oriented suppression, but not for every supported flag.

## Code

```vb
Option Explicit

Public Sub Example_TimeWasters_WithExceptions()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF TW_Enum.ScreenUpdating Or TW_Enum.EnableEvents
    cPM.StartTimer 5

    Application.CalculateFull

    Debug.Print cPM.ElapsedTime

    cPM.TW_Turn_ON
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- TW suppression is mask-driven
- selected flags can be exempted from disable behavior
- the effective Excel state is still shared and recomputed globally

---

# Example 7: Strict-mode validation

This example intentionally misuses the elapsed-time surface to show strict-mode behavior.

## Code

```vb
Option Explicit

Public Sub Example_StrictMode()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StrictMode = True
    cPM.StartTimer 5

    On Error Resume Next

    Debug.Print cPM.ElapsedSeconds(2)

    If Err.Number <> 0 Then
        Debug.Print "Error number: " & Err.Number
        Debug.Print "Error text  : " & Err.Description
        Err.Clear
    End If

    On Error GoTo 0

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Example 8: Non-strict fallback behavior

## Code

```vb
Option Explicit

Public Sub Example_NonStrictMode()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StrictMode = False
    cPM.StartTimer 5

    cPM.Pause 0.03, 1

    Debug.Print cPM.ElapsedSeconds(2)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- non-strict mode can fall back to the active session method
- the class becomes more permissive
- benchmark users should still prefer strict mode for safer validation

---

# Example 9: Safe cleanup pattern

This is the most important defensive pattern for production or benchmark scripts.

## Code

```vb
Option Explicit

Public Sub Example_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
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

## Why this pattern matters

Even though the class has `Class_Terminate` as a fallback safety net, explicit cleanup is still the primary contract.

Use this pattern when:

- timing code may error
- TW suppression is active
- method `3` may have enabled timer-resolution changes
- you want deterministic cleanup regardless of failure path

---

# Final recommendation

If you only remember one pattern from this page, make it this one:

1. create `cPM`
2. call `StartTimer`
3. do work
4. read `ElapsedSeconds` or `ElapsedTime`
5. always call `ResetEnvironment`
6. release the object
