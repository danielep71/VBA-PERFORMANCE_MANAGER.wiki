# Diagnostics and Benchmark Helpers

This page explains the diagnostic and benchmark-oriented members of `cPerformanceManager`.

These members are not the primary timing workflow. They are the **secondary analysis surface** of the class: they help you inspect timer characteristics, estimate measurement cost, and better understand the environment in which your timings are running.

---

## What belongs to this page

The diagnostics and benchmark helper surface includes:

- `OverheadMeasurement_Seconds`
- `OverheadMeasurement_Text`
- `Get_SystemTickInterval`
- `QPC_Get_SystemTickInterval`
- `QPC_FrequencyPerSecond`
- `QPC_FrequencyPerSecond_Value`

These members help answer questions such as:

- How expensive is a near-empty measurement cycle?
- What is the nominal system clock increment?
- What is the effective QPC frequency?
- What is the nominal QPC tick interval?

---

## Why these helpers matter

When benchmarking small operations, it is not enough to measure only the workload.

You also need to understand:

- the **cost of the measurement process itself**
- the **granularity of the underlying timer**
- the **host/runtime noise floor**
- the **difference between wall-clock diagnostics and benchmark-grade counters**

That is the role of this part of the class.

The main timing API tells you **how long something took**.

The diagnostics and benchmark helpers help you understand **how trustworthy, fine-grained, and interpretable that result is**.

---

## Overview of the helper groups

There are two logical groups here.

### 1. Measurement overhead helpers

These estimate the cost of the class’s own near-empty timing cycle.

Members:

- `OverheadMeasurement_Seconds`
- `OverheadMeasurement_Text`

### 2. Timer-environment diagnostics

These inspect the timing environment and counter characteristics.

Members:

- `Get_SystemTickInterval`
- `QPC_Get_SystemTickInterval`
- `QPC_FrequencyPerSecond`
- `QPC_FrequencyPerSecond_Value`

---

# Measurement overhead helpers

## What “measurement overhead” means here

In this class, measurement overhead means the approximate cost of doing a minimal timing cycle such as:

1. `StartTimer`
2. immediate `ElapsedSeconds`

with almost no real workload in between.

This is useful because very small benchmarks can otherwise be distorted by the cost of the measurement machinery itself.

Important: this is **not** the raw cost of a single Windows API call in isolation.

It is the approximate cost of the class’s own timing workflow for the selected method.

---

## `OverheadMeasurement_Seconds`

## Purpose

Returns a numeric estimate of average near-empty measurement overhead in seconds.

## Signature

```vb
OverheadS = cPM.OverheadMeasurement_Seconds([iMethod], [Iterations])
```

### Parameters

#### `iMethod` As `Integer` (Optional)

The timing backend to benchmark.

Supported values:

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

#### `Iterations` As `Long` (Optional)

The number of near-empty timing cycles to average.

Default:

```vb
1000
```

Values less than `1` are coerced to `1`.

## What it does

`OverheadMeasurement_Seconds`:

- normalizes and validates the requested method
- optionally warms up the timing path once
- repeats a minimal `StartTimer` / `ElapsedSeconds` cycle
- accumulates the measured values
- returns the arithmetic mean in seconds

## Example

```vb
Dim cPM          As cPerformanceManager
Dim OverheadS    As Double

Set cPM = New cPerformanceManager

OverheadS = cPM.OverheadMeasurement_Seconds(5, 1000)

Debug.Print "Numeric overhead: " & Format$(OverheadS, "0.000000000")

cPM.ResetEnvironment
Set cPM = Nothing
```

## When to use it

Use it when you want to:

- compare timer backends
- estimate whether a workload is too small for meaningful benchmarking
- understand the approximate floor of a measurement path
- document benchmark conditions

## How to interpret the result

If your workload takes much longer than the reported overhead, the timing result is generally easier to interpret.

If your workload is close to the reported overhead, the benchmark may be dominated by:

- measurement cost
- scheduler effects
- runtime noise
- UI / Excel state
- cache/warm-up effects

In that case, consider:

- increasing workload size
- repeating the workload many times inside one measurement
- averaging multiple runs
- preferring QPC for the benchmark path

---

## `OverheadMeasurement_Text`

## Purpose

Returns a human-readable report of average near-empty measurement overhead.

## Signature

```vb
Debug.Print cPM.OverheadMeasurement_Text([iMethod])
```

### Parameter

#### `iMethod` As `Integer` (Optional)

The timing backend to benchmark.

Default:

```vb
5
```

## What it does

`OverheadMeasurement_Text`:

- normalizes and validates the requested method
- calls `OverheadMeasurement_Seconds`
- formats a readable text message that includes:
  - the backend name
  - the average overhead in seconds

## Example

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

Debug.Print cPM.OverheadMeasurement_Text(5)

cPM.ResetEnvironment
Set cPM = Nothing
```

Typical output shape:

```text
Average measurement overhead - QPC - 0.000000123 seconds
```

## When to use it

Use it when you want:

- quick inspection in the Immediate window
- readable documentation output
- benchmark notes
- human-facing diagnostics

## When not to use it

Do not use it as your machine-readable benchmark input.

For calculations, use:

```vb
OverheadMeasurement_Seconds
```

---

## Comparing multiple methods

One useful diagnostic exercise is to compare measurement overhead across methods.

```vb
Option Explicit

Public Sub Example_CompareMeasurementOverhead()

    Dim cPM         As cPerformanceManager
    Dim iMethod     As Integer
    Dim OverheadS   As Double

    Set cPM = New cPerformanceManager

    For iMethod = 1 To 6
        OverheadS = cPM.OverheadMeasurement_Seconds(iMethod, 1000)

        Debug.Print "Method " & iMethod & _
                    " - " & cPM.MethodName(iMethod) & _
                    " - " & Format$(OverheadS, "0.000000000")
    Next iMethod

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

This can help you understand which backends are more suitable for very small timing workloads in your environment.

---

## Important caveat about overhead measurement

Do not interpret `OverheadMeasurement_Seconds` as a stable hardware constant.

It is affected by:

- selected timer backend
- Office bitness
- machine load
- Excel state
- background processes
- warm-up effects
- CPU scheduling
- timer-resolution state
- other workbook activity

Treat it as an empirical estimate, not a universal constant.

---

# Timer-environment diagnostics

These helpers expose information about the timing environment itself.

They do **not** time your workload directly.

Instead, they help you understand the environment in which your workload measurements are taking place.

---

## `Get_SystemTickInterval`

## Purpose

Returns the nominal system clock tick interval in milliseconds, derived from `GetSystemTimeAdjustment`.

## Signature

```vb
Debug.Print cPM.Get_SystemTickInterval
```

## What it does

This property:

- calls `GetSystemTimeAdjustment`
- retrieves `lpTimeIncrement`
- converts it from 100-nanosecond units to milliseconds
- returns a readable string

## Example

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

Debug.Print cPM.Get_SystemTickInterval

cPM.ResetEnvironment
Set cPM = Nothing
```

Typical output shape:

```text
Tick Interval = 15.625 milliseconds
```

## What it means

This is a coarse diagnostic of the nominal system clock increment.

It is relevant for understanding:

- scheduler granularity
- lower-resolution timing behavior
- general host timing environment

## What it does **not** mean

It does **not** mean:

- that QPC has this resolution
- that your workload will be scheduled exactly at this interval
- that Excel timing results will always reflect this value directly

This is an environment indicator, not a guarantee.

---

## `QPC_Get_SystemTickInterval`

## Purpose

Returns the QPC tick interval in seconds per tick.

## Signature

```vb
Debug.Print cPM.QPC_Get_SystemTickInterval
```

## What it does

This property:

- fetches the true QPC frequency via `QPC_GetFrequencyHz`
- returns `(unknown)` if unavailable
- otherwise returns the reciprocal of the frequency

## Example

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

Debug.Print cPM.QPC_Get_SystemTickInterval

cPM.ResetEnvironment
Set cPM = Nothing
```

Typical output shape:

```text
QPC Tick interval is: 0.000000100
```

## What it means

This value is the nominal duration of one QPC tick, expressed in seconds.

It gives you a useful intuition for the **granularity of the QPC timebase**.

A smaller number means a finer nominal tick interval.

## Why this matters

If you are using method `5` as your main benchmark path, this property helps explain why it is generally the preferred backend for precise benchmark work.

---

## `QPC_FrequencyPerSecond`

## Purpose

Returns the QPC frequency as human-readable text.

## Signature

```vb
Debug.Print cPM.QPC_FrequencyPerSecond
```

## What it does

This property:

- fetches QPC frequency via `QPC_GetFrequencyHz`
- returns `(unknown)` if unavailable
- otherwise returns readable ticks-per-second text

## Example

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

Debug.Print cPM.QPC_FrequencyPerSecond

cPM.ResetEnvironment
Set cPM = Nothing
```

Typical output shape:

```text
QPC Tick frequency is: 10000000 ticks/second
```

## When to use it

Use this property when:

- you want readable QPC diagnostics
- you are documenting benchmark conditions
- you want to print frequency info to the Immediate window or logs

---

## `QPC_FrequencyPerSecond_Value`

## Purpose

Returns the QPC frequency as a numeric `Double`.

## Signature

```vb
Hz = cPM.QPC_FrequencyPerSecond_Value
```

## What it does

This property delegates directly to:

```vb
QPC_GetFrequencyHz()
```

and returns the true QPC frequency as a numeric value.

## Example

```vb
Dim cPM As cPerformanceManager
Dim Hz  As Double

Set cPM = New cPerformanceManager

Hz = cPM.QPC_FrequencyPerSecond_Value

Debug.Print Hz

cPM.ResetEnvironment
Set cPM = Nothing
```

## When to use it

Use this when you need:

- machine-readable frequency
- assertions in tests
- numerical comparisons
- external reporting
- calculations that should not rely on formatted text

---

## Human-readable vs numeric diagnostics

For several helpers, the class offers both readable and numeric surfaces.

### Use text properties when:

- you want Immediate-window output
- you are writing notes or documentation
- a human is the direct consumer of the result

### Use numeric properties/functions when:

- you need calculations
- you need assertions
- you want to compare values programmatically
- you want repeatable benchmark logic

Examples:

```vb
Debug.Print cPM.OverheadMeasurement_Text(5)
Debug.Print cPM.QPC_FrequencyPerSecond
```

versus:

```vb
OverheadS = cPM.OverheadMeasurement_Seconds(5, 1000)
Hz = cPM.QPC_FrequencyPerSecond_Value
```

---

## Full diagnostics example

This example prints the entire diagnostic surface in one place.

```vb
Option Explicit

Public Sub Example_DiagnosticsAndBenchmarkHelpers()

    Dim cPM          As cPerformanceManager
    Dim OverheadS    As Double

    Set cPM = New cPerformanceManager

    Debug.Print "System diagnostics"
    Debug.Print "------------------"
    Debug.Print cPM.Get_SystemTickInterval
    Debug.Print cPM.QPC_Get_SystemTickInterval
    Debug.Print cPM.QPC_FrequencyPerSecond
    Debug.Print "QPC frequency numeric = "; cPM.QPC_FrequencyPerSecond_Value

    Debug.Print
    Debug.Print "Benchmark helper diagnostics"
    Debug.Print "----------------------------"

    OverheadS = cPM.OverheadMeasurement_Seconds(5, 1000)

    Debug.Print "Numeric overhead = " & Format$(OverheadS, "0.000000000")
    Debug.Print cPM.OverheadMeasurement_Text(5)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Reading the results sensibly

These helpers are useful only if interpreted correctly.

### Good interpretation

- QPC usually provides the best benchmark-grade path.
- Overhead estimates help you judge whether a workload is too small.
- Tick/frequency diagnostics help explain timer granularity.
- Different timer methods can behave differently in the same host.

### Bad interpretation

- treating overhead as a fixed universal constant
- assuming system tick interval equals true benchmark precision
- assuming a readable diagnostic string is the best surface for calculations
- assuming tiny benchmark differences are always meaningful

---

## A practical benchmark workflow

A good practical sequence for careful benchmark work is:

1. inspect diagnostics
2. inspect QPC frequency/tick interval
3. estimate measurement overhead
4. choose method 5 unless you have a specific reason not to
5. benchmark the real workload
6. compare workload time against measurement overhead

Example:

```vb
Option Explicit

Public Sub Example_PracticalBenchmarkWorkflow()

    Dim cPM          As cPerformanceManager
    Dim OverheadS    As Double
    Dim WorkS        As Double

    Set cPM = New cPerformanceManager

    Debug.Print cPM.QPC_FrequencyPerSecond
    Debug.Print cPM.QPC_Get_SystemTickInterval

    OverheadS = cPM.OverheadMeasurement_Seconds(5, 1000)
    Debug.Print "Measurement overhead = " & Format$(OverheadS, "0.000000000")

    cPM.StartTimer 5

    Range("A1:A50000").Formula = "=ROW()"

    WorkS = cPM.ElapsedSeconds

    Debug.Print "Workload time        = " & Format$(WorkS, "0.000000000")
    Debug.Print "Work / Overhead ratio = " & Format$(WorkS / OverheadS, "0.000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

This gives more context than printing only one elapsed number.

---

## Common mistakes with diagnostics helpers

## 1. Using text helpers for calculations

Wrong:

```vb
If cPM.QPC_FrequencyPerSecond > 1000000 Then
```

Correct:

```vb
If cPM.QPC_FrequencyPerSecond_Value > 1000000# Then
```

## 2. Treating overhead as the workload itself

Wrong interpretation:

- “My operation takes 0.000000150 seconds, so it is definitely that fast.”

Better interpretation:

- “My measured result is very small, so I should compare it to measurement overhead and perhaps scale up the workload.”

## 3. Assuming system tick interval equals QPC granularity

Wrong assumption:

- `Get_SystemTickInterval` tells you QPC precision.

Correct understanding:

- `Get_SystemTickInterval` and QPC diagnostics describe different aspects of the timing environment.

---

## Recommended usage patterns

## For quick human diagnostics

```vb
Debug.Print cPM.Get_SystemTickInterval
Debug.Print cPM.QPC_Get_SystemTickInterval
Debug.Print cPM.QPC_FrequencyPerSecond
Debug.Print cPM.OverheadMeasurement_Text(5)
```

## For numeric benchmark logic

```vb
Dim OverheadS    As Double
Dim Hz           As Double

OverheadS = cPM.OverheadMeasurement_Seconds(5, 1000)
Hz = cPM.QPC_FrequencyPerSecond_Value
```

## For comparing timer methods

```vb
Dim iMethod As Integer

For iMethod = 1 To 6
    Debug.Print iMethod, _
                cPM.MethodName(iMethod), _
                cPM.OverheadMeasurement_Seconds(iMethod, 1000)
Next iMethod
```

---

## Reference summary

## Measurement overhead

### Numeric

```vb
cPM.OverheadMeasurement_Seconds([iMethod], [Iterations])
```

### Text

```vb
cPM.OverheadMeasurement_Text([iMethod])
```

## System / timer diagnostics

### Nominal system tick interval

```vb
cPM.Get_SystemTickInterval
```

### QPC tick interval

```vb
cPM.QPC_Get_SystemTickInterval
```

### QPC frequency as text

```vb
cPM.QPC_FrequencyPerSecond
```

### QPC frequency as numeric value

```vb
cPM.QPC_FrequencyPerSecond_Value
```
