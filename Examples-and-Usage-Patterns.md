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
- any optional shared TW support module has also been imported if you want to use TW features
- the project compiles successfully
- you are running on Windows

Use `ALT + F11` to open the VBA editor and place the examples in a standard module such as:

```vb
mPerformanceManager_Examples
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

## When to use this pattern

Use this pattern when:

- you want a quick numeric measurement
- you want the recommended timing backend
- you do not need special alignment or custom method selection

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

## When to use this pattern

Use it when:

- you want something readable in the Immediate Window
- you are documenting or demonstrating timing results
- you want one-line formatted output without building strings yourself

## Important note

For benchmark logic and programmatic comparisons, prefer `ElapsedSeconds`.

For readable inspection, prefer `ElapsedTime`.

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

## What this example shows

- method selection is explicit via `StartTimer iMethod`
- the active method can be inspected afterward
- `MethodName()` converts the numeric method ID into a readable label

## When to use this pattern

Use it when:

- comparing methods
- validating behavior across backends
- demonstrating the method map in training or documentation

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

    'Useful only for specialized benchmark scenarios.
        cPM.StartTimer 5, True

    'Do some tiny operation.
        DoEvents

    Debug.Print "Aligned elapsed seconds: " & _
                Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- `StartTimer` accepts an optional second argument
- `True` means: align the captured start point to the next observable tick
- this is a benchmark-oriented feature, not a general default

## When to use this pattern

Use it only when:

- you are running micro-benchmarks
- you specifically care about start-edge quantization effects
- you accept the additional polling cost

## When not to use it

Do **not** use aligned start by default in ordinary code.
It adds overhead and complexity and is only useful in specialized cases.

---

# Example 5: Inspecting session state

The class exposes a set of state-inspection members that are useful for diagnostics and testing.

## Code

```vb
Option Explicit

Public Sub Example_StateInspection()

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

End Sub
```

## What this example shows

- `HasActiveSession` tells you whether a session has been established
- `ActiveMethodID` tells you which backend is bound to the session
- `MethodName()` shows the readable backend label
- `T1`, `T2`, and `ET` expose internal captured/cached values

## When to use this pattern

Use it when:

- writing regression tests
- debugging timing behavior
- validating that your timing session is behaving as expected

## Important note

These members are inspection-oriented surfaces.
They are useful, but they are not the primary timing API.

The primary timing API remains:

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`

---

# Example 6: Strict-mode error behavior

Strict mode is enabled by default.
It raises when the class is used incorrectly.

## Code

```vb
Option Explicit

Public Sub Example_StrictMode()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StrictMode = True
    cPM.StartTimer 5

    On Error Resume Next

    'This is invalid because the active session was started with method 5.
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

## What this example shows

- the session is method-bound
- you cannot safely mix timing methods inside the same session
- strict mode turns that misuse into an explicit error

## Why this matters

This prevents invalid benchmarks.
Without this protection, code could silently compare timestamps coming from different backends.

---

# Example 7: Non-strict fallback behavior

Non-strict mode is more forgiving.

## Code

```vb
Option Explicit

Public Sub Example_NonStrictMode()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StrictMode = False
    cPM.StartTimer 5

    cPM.Pause 0.03, 1

    'In non-strict mode the class falls back to the active method.
        Debug.Print cPM.ElapsedSeconds(2)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- non-strict mode allows certain documented fallback paths
- an explicit mismatched elapsed-time method can fall back to the active session method

## When to use this pattern

Use non-strict mode only when:

- you understand the fallback behavior
- you prefer resilience over fail-fast validation
- you are writing exploratory or convenience-oriented code

## Recommendation

For serious benchmarking, strict mode is usually the better choice.

---

# Example 8: Measuring timing overhead

The class can estimate the cost of a near-empty timing cycle.

## Code

```vb
Option Explicit

Public Sub Example_OverheadMeasurement()

    Dim cPM         As cPerformanceManager
    Dim OverheadS   As Double

    Set cPM = New cPerformanceManager

    OverheadS = cPM.OverheadMeasurement_Seconds(5, 1000)

    Debug.Print "Numeric overhead: " & Format$(OverheadS, "0.000000000")
    Debug.Print cPM.OverheadMeasurement_Text(5)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- `OverheadMeasurement_Seconds()` returns a numeric estimate
- `OverheadMeasurement_Text()` returns a formatted diagnostic string
- both are useful when evaluating the cost of the timing wrapper itself

## When to use this pattern

Use it when:

- comparing timer backends
- calibrating very small benchmark loops
- documenting the wrapper’s approximate timing cost

## Important note

This does **not** measure the raw API call alone.
It measures the approximate cost of a minimal class-based timing cycle.

---

# Example 9: Reading diagnostics

The class exposes diagnostic properties for system and QPC timebase information.

## Code

```vb
Option Explicit

Public Sub Example_Diagnostics()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Print cPM.Get_SystemTickInterval
    Debug.Print cPM.QPC_Get_SystemTickInterval
    Debug.Print cPM.QPC_FrequencyPerSecond
    Debug.Print cPM.QPC_FrequencyPerSecond_Value

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- system tick interval can be inspected
- QPC tick interval can be inspected
- QPC frequency is available in both text and numeric form

## When to use this pattern

Use it when:

- documenting the host machine
- diagnosing timing-source behavior
- validating that QPC is available and sensible
- writing environment diagnostics for benchmark reports

---

# Example 10: Using `Pause`

The class provides a small execution-control utility for controlled waits.

## Code

```vb
Option Explicit

Public Sub Example_Pause()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    'Method 1 = Sleep
        cPM.Pause 0.25, 1

    'Method 2 = Timer + DoEvents
        cPM.Pause 0.25, 2

    'Method 3 = Application.Wait
        cPM.Pause 1, 3

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- `Pause` supports multiple wait mechanisms
- not all pause mechanisms have the same characteristics
- you can choose between blocking and UI-yielding patterns

## Practical interpretation

- **Method 1** is the simplest and lowest-overhead
- **Method 2** yields via `DoEvents`
- **Method 3** uses `Application.Wait`
- the `Else` branch uses a `Now + DoEvents` loop

## When to use this pattern

Use it when:

- you need small controlled delays in demos or diagnostics
- you want to simulate workload spacing
- you want to test session timing across short waits

---

# Example 11: Basic time-waster suppression

If you imported the shared TW support module, you can suppress common Excel overhead sources during a benchmark.

## Code

```vb
Option Explicit

Public Sub Example_TimeWasters_Basic()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    'Disable all supported TW settings.
        cPM.TW_Turn_OFF

    cPM.StartTimer 5

    'Do benchmark work here.
        Range("A1:A50000").Formula = "=ROW()"

    Debug.Print "Elapsed seconds with TW off: " & cPM.ElapsedSeconds

    'Restore shared TW participation for this instance.
        cPM.TW_Turn_ON

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- TW suppression can be activated before a benchmark
- the benchmark can then run with reduced Excel-side interference
- the suppression is shared-session-based, not a naive per-instance toggle

## When to use this pattern

Use it when:

- benchmarking worksheet writes
- benchmarking recalculation
- comparing “normal Excel state” versus “suppressed Excel state”

## Important note

This feature depends on the shared TW manager module.
Without it, the class will not compile.

---

# Example 12: TW suppression with exceptions

Sometimes you want to suppress most Excel overhead sources, but deliberately keep one or more specific behaviors enabled.

## Code

```vb
Option Explicit

Public Sub Example_TimeWasters_WithExceptions()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    'Keep ScreenUpdating and EnableEvents ON.
        cPM.TW_Turn_OFF TW_Enum.ScreenUpdating Or TW_Enum.EnableEvents

    cPM.StartTimer 5

    'Do benchmark work here.
        Application.CalculateFull

    Debug.Print cPM.ElapsedTime

    cPM.TW_Turn_ON
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- `TW_Enum` is a bitmask-based exemption model
- you can keep selected behaviors enabled
- the shared manager uses the instance mask to compute the effective global state

## When to use this pattern

Use it when:

- you want partial suppression
- you want to preserve event behavior
- you want visual feedback while still suppressing other cost drivers

---

# Example 13: The recommended safe cleanup pattern

This is one of the most important examples in the entire page.

It demonstrates:

- explicit instance creation
- explicit cleanup
- safe error handling
- correct use of `ResetEnvironment`

## Code

```vb
Option Explicit

Public Sub Example_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    cPM.StartTimer 5

    'Do work.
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

This is the pattern you should prefer when:

- timer-resolution changes might have been requested
- TW suppression might have been activated
- benchmark code may raise unexpectedly
- you want deterministic cleanup

## Why not rely only on `Class_Terminate`

The class does call `ResetEnvironment` from `Class_Terminate`, but explicit cleanup is still better because:

- it is deterministic
- it is easier to reason about
- it makes your code clearer
- it is safer in larger projects

---

# Example 14: Loop benchmark pattern

A common use case is measuring repeated work inside a controlled benchmark loop.

## Code

```vb
Option Explicit

Public Sub Example_LoopBenchmark()

    Dim cPM         As cPerformanceManager
    Dim i           As Long
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    For i = 1 To 10000
        Cells(i, 1).Value = i
    Next i

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Loop benchmark elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- the class fits naturally around loop-based benchmark bodies
- the benchmark body can be anything, not only worksheet calculation
- the pattern scales from toy examples to more serious measurements

---

# Example 15: Comparing two strategies

A useful pattern is to time two competing implementations separately.

## Code

```vb
Option Explicit

Public Sub Example_CompareTwoApproaches()

    Dim cPM     As cPerformanceManager
    Dim S1      As Double
    Dim S2      As Double

    Set cPM = New cPerformanceManager

    'Approach 1
        cPM.StartTimer 5
        Range("A1:A20000").Value = 1
        S1 = cPM.ElapsedSeconds

    'Approach 2
        cPM.StartTimer 5
        Range("B1:B20000").Formula = "=1"
        S2 = cPM.ElapsedSeconds

    Debug.Print "Approach 1 seconds = "; Format$(S1, "0.000000000")
    Debug.Print "Approach 2 seconds = "; Format$(S2, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this example shows

- one instance can be reused across multiple separate timing sessions
- each `StartTimer` starts a fresh session
- each elapsed-time read belongs to the current session

## Important note

Do not try to compare two approaches inside one session unless that is exactly what you intend to measure.

Normally, each approach should get its own `StartTimer`.

---

# Example 16: Immediate Window diagnostics harness

Sometimes you want a compact inspection routine you can run quickly after importing the class.

## Code

```vb
Option Explicit

Public Sub Example_QuickInspection()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Print "StrictMode             = "; cPM.StrictMode
    Debug.Print "HasActiveSession       = "; cPM.HasActiveSession
    Debug.Print "QPC Frequency (text)   = "; cPM.QPC_FrequencyPerSecond
    Debug.Print "QPC Frequency (value)  = "; cPM.QPC_FrequencyPerSecond_Value
    Debug.Print "System Tick Interval   = "; cPM.Get_SystemTickInterval
    Debug.Print "QPC Tick Interval      = "; cPM.QPC_Get_SystemTickInterval

    cPM.StartTimer 5
    cPM.Pause 0.05, 1

    Debug.Print "ActiveMethodID         = "; cPM.ActiveMethodID
    Debug.Print "MethodName             = "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "ElapsedSeconds         = "; cPM.ElapsedSeconds
    Debug.Print "ElapsedTime            = "; cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Why this is useful

This gives you a quick sanity check that:

- the class imports correctly
- QPC appears available
- timing sessions work
- the key properties are returning sensible values

---

# Recommended usage patterns by scenario

## Scenario 1: I just want to time some code quickly

Use:

```vb
cPM.StartTimer
Debug.Print cPM.ElapsedSeconds
```

That is the simplest practical pattern.

---

## Scenario 2: I want readable output for a log or demo

Use:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedTime
```

---

## Scenario 3: I want benchmark discipline

Use:

- method `5`
- `StrictMode = True`
- explicit cleanup
- optional TW suppression when relevant

---

## Scenario 4: I want to compare implementations

Use separate sessions:

```vb
cPM.StartTimer 5
'Approach A
S1 = cPM.ElapsedSeconds

cPM.StartTimer 5
'Approach B
S2 = cPM.ElapsedSeconds
```

---

## Scenario 5: I want to inspect internal state

Use:

- `HasActiveSession`
- `ActiveMethodID`
- `MethodName`
- `T1`
- `T2`
- `ET`

---

## Scenario 6: I want benchmark support with reduced Excel noise

Use:

```vb
cPM.TW_Turn_OFF
cPM.StartTimer 5
'Benchmark work
Debug.Print cPM.ElapsedSeconds
cPM.TW_Turn_ON
```

and always keep the cleanup path.

---

# Common mistakes to avoid

## Mistake 1: Reading elapsed time before starting a session

Wrong:

```vb
Debug.Print cPM.ElapsedSeconds
```

Correct:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds
```

---

## Mistake 2: Mixing methods in one session

Wrong:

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

---

## Mistake 3: Forgetting cleanup

Even if timing itself looks simple, keep the cleanup habit:

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

That becomes especially important once timer-resolution changes or TW suppression are involved.

---

## Mistake 4: Using aligned start everywhere

`AlignToNextTick = True` is not a default benchmark setting.
It is a specialized tool.

Use it intentionally, not automatically.

---

# Suggested learning order

If you are new to the class, learn the examples in this order:

1. **BasicTiming_DefaultQPC**
2. **ElapsedTime_Text**
3. **StateInspection**
4. **StrictMode**
5. **OverheadMeasurement**
6. **TimeWasters_Basic**
7. **SafePattern**

That sequence moves from basic usage to more advanced and safety-oriented usage.

---

# Summary

`cPerformanceManager` can be used in a very small pattern:

```vb
Set cPM = New cPerformanceManager
cPM.StartTimer
'Do work
Debug.Print cPM.ElapsedSeconds
cPM.ResetEnvironment
Set cPM = Nothing
```

But it also supports much more advanced usage:

- backend comparison
- method-bound validation
- strict/non-strict behavior
- overhead diagnostics
- pause control
- TW suppression
- internal state inspection
- safe benchmark cleanup

The examples in this page are meant to give you reusable patterns, not just isolated syntax fragments.

