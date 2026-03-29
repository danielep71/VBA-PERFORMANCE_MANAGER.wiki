# Benchmarking Guidance

This page explains how to use `cPerformanceManager` for meaningful benchmarking in Excel VBA.

The class gives you a strong timing surface, but good timing results still depend on how you design the benchmark itself.

This page focuses on:

- choosing the right timing method
- designing valid benchmark sessions
- reducing measurement noise
- avoiding common benchmark mistakes
- structuring repeatable benchmark runs
- interpreting results responsibly

---

# What benchmarking means here

In the context of `cPerformanceManager`, benchmarking means measuring the time cost of some VBA, worksheet, calculation, or Excel interaction pattern as consistently and fairly as possible.

Typical examples include:

- comparing two implementations of the same logic
- measuring worksheet write speed
- measuring recalculation behavior
- measuring object-model overhead
- measuring the approximate cost of a repeated loop
- measuring the impact of Excel “time-waster” suppression

The class measures elapsed time reliably within a session.
Your job as the benchmark author is to make the session meaningful.

---

# The first rule: measure the right thing

Before writing any timing code, define exactly what you want to measure.

Examples:

- only the assignment into a range
- assignment plus recalculation
- full end-user workflow including screen refresh
- raw VBA loop cost without worksheet interaction
- worksheet interaction with Excel noise reduced

If the benchmark scope is unclear, the numbers will not be useful.

---

# Use the recommended default unless you have a reason not to

For most benchmark work, use:

- `StartTimer` with the default method
- or `StartTimer 5`

Method `5` is `QPC`, which is the preferred benchmark path.

## Why method 5 is usually best

It is the class’s recommended timing backend because it is:

- high resolution
- monotonic
- appropriate for benchmark-grade elapsed-time measurement
- the default path chosen by the class

## Simple benchmark skeleton

```vb
Option Explicit

Public Sub Benchmark_Simple()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    'Benchmark target.
        Range("A1:A10000").Value = 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Keep the benchmark body minimal and explicit

A benchmark should clearly separate:

- setup
- timed work
- reporting
- cleanup

## Good pattern

```vb
'Setup.
    Arr = SourceRange.Value

'Start timing immediately before the target work.
    cPM.StartTimer 5

'Target work.
    Result = SomeFunction(Arr)

'Read elapsed immediately after the target work.
    ElapsedS = cPM.ElapsedSeconds
```

## Bad pattern

```vb
cPM.StartTimer 5

'Unknown mix of setup, work, debug printing, and formatting.
LoadData
BuildHeaders
Debug.Print "starting"
Result = SomeFunction(Arr)
FormatWorksheet
Application.StatusBar = "done"

ElapsedS = cPM.ElapsedSeconds
```

The second pattern measures too many unrelated activities.

---

# Benchmark one thing at a time

A good benchmark isolates a single question.

Examples of good benchmark questions:

- Is writing values faster than writing formulas?
- Is array-based processing faster than cell-by-cell processing?
- Does TW suppression materially reduce elapsed time?
- Is recalculation dominating total cost?

Examples of weak benchmark questions:

- Which of these very different macros is better?
- Why is my workbook slow in general?

The broader the question, the less interpretable the benchmark result.

---

# Prefer repeated runs over single-run conclusions

One timing result is rarely enough.

Even with a good timing backend, real environments introduce noise:

- Excel state
- recalculation state
- memory effects
- object-model variability
- OS scheduling
- workbook complexity
- transient system load

## Better pattern

Run the same benchmark multiple times and compare:

- minimum
- maximum
- average
- spread

## Example looped benchmark

```vb
Option Explicit

Public Sub Benchmark_RepeatedRuns()

    Dim cPM         As cPerformanceManager
    Dim i           As Long
    Dim ElapsedS    As Double
    Dim BestS       As Double
    Dim WorstS      As Double
    Dim TotalS      As Double

    Set cPM = New cPerformanceManager

    BestS = 1E+30
    WorstS = 0#

    For i = 1 To 10

        cPM.StartTimer 5

        'Benchmark target.
            Range("A1:A20000").Value = 1

        ElapsedS = cPM.ElapsedSeconds

        If ElapsedS < BestS Then BestS = ElapsedS
        If ElapsedS > WorstS Then WorstS = ElapsedS
        TotalS = TotalS + ElapsedS

    Next i

    Debug.Print "Best  : "; Format$(BestS, "0.000000000")
    Debug.Print "Worst : "; Format$(WorstS, "0.000000000")
    Debug.Print "Avg   : "; Format$(TotalS / 10#, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Warm up before serious measurement

The first execution can behave differently from later executions.

Possible reasons:

- first-touch memory behavior
- workbook state changes
- Excel caches
- formula graph activity
- one-time timer-resolution activation for method `3`
- object creation overhead

## Recommended practice

Use one untimed or throwaway warm-up execution before collecting the real measurements.

## Example

```vb
Option Explicit

Public Sub Benchmark_WithWarmUp()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    'Warm-up run.
        Range("A1:A10000").Value = 1
        Range("A1:A10000").ClearContents

    cPM.StartTimer 5

    'Measured run.
        Range("A1:A10000").Value = 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Use strict mode for benchmark discipline

Strict mode is enabled by default, and that is usually what you want for benchmarks.

## Why strict mode helps

It prevents accidental misuse such as:

- reading elapsed time before starting a session
- mixing methods inside one session
- passing invalid method IDs silently

That makes benchmark code safer and more trustworthy.

## Recommendation

Leave:

```vb
cPM.StrictMode = True
```

unless you deliberately want non-strict fallback behavior for exploratory code.

---

# Do not mix timing methods inside one session

A session is method-bound.

That means:

- `StartTimer 5`
- then `ElapsedSeconds(5)` or just `ElapsedSeconds`

is valid

but:

- `StartTimer 5`
- then `ElapsedSeconds(2)`

is not valid in strict mode

## Good

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds
```

## Also good

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(5)
```

## Bad

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

---

# Use separate sessions for separate implementations

When comparing two approaches, give each approach its own timing session.

## Good comparison pattern

```vb
Option Explicit

Public Sub Benchmark_TwoApproaches()

    Dim cPM     As cPerformanceManager
    Dim S1      As Double
    Dim S2      As Double

    Set cPM = New cPerformanceManager

    'Approach 1.
        cPM.StartTimer 5
        Range("A1:A20000").Value = 1
        S1 = cPM.ElapsedSeconds

    'Approach 2.
        cPM.StartTimer 5
        Range("B1:B20000").Formula = "=1"
        S2 = cPM.ElapsedSeconds

    Debug.Print "Approach 1: " & Format$(S1, "0.000000000")
    Debug.Print "Approach 2: " & Format$(S2, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Why this matters

A new `StartTimer` creates a fresh session and avoids ambiguity.
That keeps each measured path separate and interpretable.

---

# Know what Excel is adding to your measurement

Excel can add substantial timing noise and workload through:

- screen refresh
- events
- alerts
- recalculation
- cursor changes
- worksheet volatility
- object-model interactions

If you want to benchmark the business logic or worksheet operation itself, those factors may distort the result.

---

# Use TW suppression when the benchmark calls for it

If your project includes the shared TW manager module, you can benchmark in a more controlled Excel environment.

## Example

```vb
Option Explicit

Public Sub Benchmark_WithTWOff()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF

    cPM.StartTimer 5

    'Benchmark target.
        Range("A1:A50000").Formula = "=ROW()"

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds with TW off: " & Format$(ElapsedS, "0.000000000")

    cPM.TW_Turn_ON
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## When TW suppression is helpful

Use it when benchmarking:

- worksheet writes
- formula assignment
- recalculation-heavy work
- code sensitive to screen/event overhead

## When TW suppression is not automatically appropriate

Do not assume TW suppression is always correct.

If the real end-user scenario includes:

- visible UI updates
- events
- ordinary workbook behavior

then suppressing those may produce a benchmark that is valid technically but not representative operationally.

---

# Benchmark both with and without TW suppression when useful

A powerful comparison is:

- benchmark under normal Excel conditions
- benchmark with TW suppression
- compare the difference

That helps answer questions such as:

- is Excel overhead the real bottleneck?
- is the VBA logic itself slow?
- how much of the total cost is UI or recalculation related?

## Example comparison

```vb
Option Explicit

Public Sub Benchmark_CompareTWStates()

    Dim cPM         As cPerformanceManager
    Dim NormalS     As Double
    Dim SuppressedS As Double

    Set cPM = New cPerformanceManager

    'Normal state.
        cPM.StartTimer 5
        Range("A1:A30000").Formula = "=ROW()"
        NormalS = cPM.ElapsedSeconds

    'Suppressed state.
        cPM.TW_Turn_OFF
        cPM.StartTimer 5
        Range("B1:B30000").Formula = "=ROW()"
        SuppressedS = cPM.ElapsedSeconds
        cPM.TW_Turn_ON

    Debug.Print "Normal Excel state : "; Format$(NormalS, "0.000000000")
    Debug.Print "TW suppressed      : "; Format$(SuppressedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Use `ElapsedSeconds` for logic and `ElapsedTime` for reporting

This distinction matters.

## Use `ElapsedSeconds` when:

- storing numeric results
- comparing runs
- aggregating statistics
- building benchmark summaries
- calculating averages or ratios

## Use `ElapsedTime` when:

- printing a human-readable line
- logging a demo result
- showing a readable diagnostic string

## Recommended pattern

```vb
ElapsedS = cPM.ElapsedSeconds
Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")
Debug.Print "Elapsed text   : " & cPM.ElapsedTime
```

---

# Understand what `OverheadMeasurement_Seconds` really measures

The overhead helpers are useful, but they must be interpreted correctly.

They measure the approximate cost of a minimal class timing cycle, not the isolated raw system API cost.

That includes things like:

- class method calls
- session setup
- elapsed-time read path
- internal dispatch logic

## Example

```vb
Option Explicit

Public Sub Benchmark_TimingOverhead()

    Dim cPM         As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Print cPM.OverheadMeasurement_Text(5)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Use cases

This is useful when:

- interpreting very small benchmark bodies
- comparing backends
- deciding whether the timing wrapper cost is material relative to the target work

---

# Very small benchmarks require extra caution

If the thing you are timing is extremely tiny, benchmark interpretation becomes harder.

Why?

Because the target work may be close to the cost of:

- the timer wrapper itself
- VBA call overhead
- loop overhead
- Excel object-model access overhead
- scheduler noise

## Better approach for tiny operations

Repeat the tiny operation many times inside one measured block.

## Example

```vb
Option Explicit

Public Sub Benchmark_TinyOperation()

    Dim cPM         As cPerformanceManager
    Dim i           As Long
    Dim ElapsedS    As Double
    Dim X           As Long

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    For i = 1 To 1000000
        X = X + 1
    Next i

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

This makes the measured work large enough to dominate wrapper overhead.

---

# Do not benchmark debug printing inside the timed block

`Debug.Print` can distort timing if included inside the measured section.

## Bad

```vb
cPM.StartTimer 5

Debug.Print "Step 1"
DoWork
Debug.Print "Step 2"

Debug.Print cPM.ElapsedSeconds
```

## Better

```vb
cPM.StartTimer 5
DoWork
ElapsedS = cPM.ElapsedSeconds

Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")
```

Keep reporting outside the measured body whenever possible.

---

# Be careful with worksheet state and workbook contamination

A benchmark can be affected by workbook conditions such as:

- formulas already present
- volatile formulas
- existing formatting
- conditional formatting
- worksheet protection
- external links
- event handlers
- calculation mode
- used-range expansion

## Good practice

Where possible:

- benchmark on a controlled worksheet
- clear the test range between runs
- keep the workbook state consistent across comparisons
- use the same test size for each competing approach

---

# Benchmark representative workloads

Avoid measuring toy inputs only.

A benchmark that writes 10 cells may tell you little about behavior at:

- 1,000 cells
- 10,000 cells
- 100,000 cells

## Recommended practice

Test across more than one scale.

For example:

- small
- medium
- large

That often reveals whether the cost is:

- fixed
- roughly linear
- dominated by a threshold or Excel-side effect

---

# Use stable reporting formats

When comparing runs, print results consistently.

## Example

```vb
Debug.Print "Method: " & cPM.MethodName(cPM.ActiveMethodID)
Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")
```

Consistent formatting makes:

- comparisons easier
- logs cleaner
- pasted benchmark results easier to read

---

# A recommended benchmark harness pattern

The following pattern is a solid default for many practical cases.

## Code

```vb
Option Explicit

Public Sub Benchmark_RecommendedPattern()

    Dim cPM         As cPerformanceManager
    Dim RunIdx      As Long
    Dim ElapsedS    As Double
    Dim BestS       As Double
    Dim WorstS      As Double
    Dim TotalS      As Double

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    BestS = 1E+30
    WorstS = 0#

    'Optional warm-up.
        Range("A1:A10000").ClearContents
        Range("A1:A10000").Value = 1
        Range("A1:A10000").ClearContents

    For RunIdx = 1 To 10

        Range("A1:A10000").ClearContents

        cPM.StartTimer 5

        'Benchmark target.
            Range("A1:A10000").Value = 1

        ElapsedS = cPM.ElapsedSeconds

        If ElapsedS < BestS Then BestS = ElapsedS
        If ElapsedS > WorstS Then WorstS = ElapsedS
        TotalS = TotalS + ElapsedS

    Next RunIdx

    Debug.Print "Runs  : 10"
    Debug.Print "Best  : " & Format$(BestS, "0.000000000")
    Debug.Print "Worst : " & Format$(WorstS, "0.000000000")
    Debug.Print "Avg   : " & Format$(TotalS / 10#, "0.000000000")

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

## Why this is a good default

It includes:

- explicit setup
- warm-up
- repeated runs
- numeric output
- cleanup discipline
- error-safe release

---

# Common benchmark mistakes

## Mistake 1: timing setup instead of target work

If the timed block includes too much setup, the result becomes hard to interpret.

## Mistake 2: using only one run

Single-run timing can be misleading.

## Mistake 3: changing workbook state between approaches

If two approaches run under different workbook conditions, the comparison is weak.

## Mistake 4: comparing different workloads

Both implementations must process the same logical workload.

## Mistake 5: ignoring Excel overhead sources

Sometimes you think you are timing VBA logic, but you are actually timing recalculation, UI refresh, or object-model overhead.

## Mistake 6: timing code that is too small

Very tiny targets are easily dominated by wrapper and runtime noise.

## Mistake 7: failing to clean up

Always keep `ResetEnvironment` in the pattern.

---

# How to interpret results responsibly

A benchmark result is rarely a universal truth.
It is a measurement in a specific context.

Interpret it with respect to:

- workbook state
- hardware
- Excel version
- calculation mode
- test size
- whether TW suppression was active
- whether the benchmark was warm or cold
- whether repeated runs were consistent

A strong benchmark report normally states:

- what was measured
- which method was used
- how many runs were performed
- whether TW suppression was active
- whether the result is best, worst, or average

---

# Suggested benchmark workflow

A practical workflow is:

1. Define the exact benchmark question.
2. Build the smallest benchmark that answers that question.
3. Use method `5`.
4. Warm up once.
5. Repeat several runs.
6. Compare numeric results.
7. Optionally compare with TW suppression.
8. Record any important workbook/environment assumptions.
9. Keep cleanup explicit.

---

# Summary

`cPerformanceManager` gives you a disciplined timing surface, but reliable benchmarking still depends on benchmark design.

The key practices are:

- use method `5` by default
- measure one thing at a time
- keep the timed block narrow
- repeat runs
- warm up first
- use strict mode for benchmark discipline
- use TW suppression only when it supports the benchmark question
- keep cleanup explicit

Good benchmarks are not just about capturing time.
They are about capturing the right time, under the right conditions, for the right question.
