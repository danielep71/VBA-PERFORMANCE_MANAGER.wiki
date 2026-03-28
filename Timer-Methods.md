# Timer Methods

This page explains the six timing backends supported by `cPerformanceManager`, what each one measures, when each one is appropriate, and what trade-offs you should understand before using them.

The class exposes multiple timing sources behind one session-bound API:

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`

What changes is the **backend** chosen through `iMethod`.

---

## Why timer methods matter

Not all clocks are equally useful for VBA timing.

Some are:

- high resolution
- monotonic
- good for benchmarking

Others are:

- coarse
- wall-clock based
- more suitable for diagnostics than for serious performance work

The purpose of `cPerformanceManager` is to let you choose the right timing source deliberately instead of relying blindly on `Timer()` or `Now()`.

---

## Method map

`cPerformanceManager` supports the following timing methods:

- `1 = Timer`
- `2 = GetTickCount / GetTickCount64`
- `3 = timeGetTime`
- `4 = timeGetSystemTime (MMTIME / TIME_MS)`
- `5 = QueryPerformanceCounter (QPC)`
- `6 = Now() * 86400`

In most cases, **method 5** is the preferred benchmark path.

---

## The most important distinction

There are really three conceptual families here:

### 1. VBA-native clocks

These are built into VBA:

- Method 1: `Timer`
- Method 6: `Now() * 86400`

These are easy to understand, but they are not the strongest benchmark sources.

### 2. Windows millisecond counters

These are API-backed counters:

- Method 2: `GetTickCount / GetTickCount64`
- Method 3: `timeGetTime`
- Method 4: `timeGetSystemTime`

These are more system-oriented and generally more robust than raw VBA wall-clock functions.

### 3. High-resolution performance counter

This is the premium timing source:

- Method 5: `QueryPerformanceCounter`

This is the class’s main benchmark-grade path.

---

## Session-bound behavior

Before looking at the methods one by one, remember one important design rule of the class:

A timing session is **method-bound**.

That means:

1. `StartTimer` selects the method
2. the session is bound to that method
3. later calls to `ElapsedSeconds` or `ElapsedTime` are validated against that active method

Example:

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StartTimer 5

Debug.Print cPM.ElapsedSeconds(5)   'Valid
'Debug.Print cPM.ElapsedSeconds(2)  'Invalid in strict mode

cPM.ResetEnvironment
Set cPM = Nothing
```

So the method decision is not cosmetic. It defines the timing session.

---

## Method 1 — `Timer`

### What it is

`Timer` is the built-in VBA function that returns **seconds since midnight**.

### What the class stores

For method 1, `cPerformanceManager` stores and compares values in seconds.

### Main characteristics

- very easy to understand
- built into VBA
- rolls over at midnight
- limited resolution compared with QPC
- not the best choice for serious benchmarking

### Strengths

- no external API concept to understand
- useful for quick ad hoc timing
- works as a familiar baseline for VBA users

### Weaknesses

- lower resolution than QPC
- midnight rollover must be handled
- not ideal for micro-benchmarks
- not the best clock for high-precision comparison work

### How the class handles it

The class corrects negative elapsed values by adding `86400` seconds when midnight rollover is detected.

### When to use it

Use method 1 when:

- you want a simple baseline
- you want a familiar VBA-native timing source
- you are doing rough timing rather than precision benchmarking

### When not to use it

Avoid method 1 when:

- you care about very small elapsed times
- you are comparing small code differences
- you want the strongest monotonic benchmark path

### Example

```vb
Public Sub Example_Method1_Timer()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 1

    Range("A1:A10000").Value = 1

    Debug.Print "Method : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Secs   : "; Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Method 2 — `GetTickCount / GetTickCount64`

### What it is

This method uses the Windows uptime counter:

- on Win64: `GetTickCount64`
- on 32-bit branches: `GetTickCount`

It measures **milliseconds since boot**.

### What the class stores

The class normalizes the value to **seconds**.

### Main characteristics

- monotonic uptime-style counter
- easy to use for elapsed-time measurement
- more system-oriented than `Timer`
- on 32-bit branches, rollover must be handled
- lower resolution than QPC

### Strengths

- practical general-purpose monotonic source
- strong fallback when QPC is unavailable
- conceptually straightforward for elapsed timing
- better suited to timing than `Now()`

### Weaknesses

- not as high-resolution as QPC
- 32-bit branch has rollover semantics
- not intended as the premium micro-benchmark path

### How the class handles it

On 32-bit, the class remaps signed `Long` values into the logical unsigned 32-bit range, then converts milliseconds to seconds.

If rollover occurs where applicable, the class corrects the elapsed calculation.

### When to use it

Use method 2 when:

- you want a robust monotonic source
- QPC is unavailable
- you want a practical system-uptime timing backend
- you do not require maximum timing precision

### When not to use it

Avoid method 2 when:

- QPC is available and high precision matters
- you are doing extremely fine benchmark comparisons

### Example

```vb
Public Sub Example_Method2_GetTickCount()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 2

    Application.Calculate

    Debug.Print "Method : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Secs   : "; Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Method 3 — `timeGetTime`

### What it is

This method uses the Windows multimedia timer function `timeGetTime`.

It behaves like a **millisecond counter** with 32-bit rollover semantics.

### What makes it special

This is the only backend in the class that may request:

```text
timeBeginPeriod(1)
```

to improve timer granularity.

### Main characteristics

- multimedia timer counter
- millisecond-based
- can benefit from 1 ms timer resolution request
- 32-bit rollover semantics
- system-wide timer-resolution side effects must be respected

### Strengths

- can be more useful than coarser clocks for some measurement cases
- explicitly supported by the class
- resolution behavior can be improved through timer-period activation

### Weaknesses

- not as elegant or preferred as QPC
- uses a timer-resolution mechanism with system-wide implications
- can increase power usage
- still has 32-bit millisecond-counter semantics

### How the class handles it

When needed, the class calls its internal resolution guard so that `timeBeginPeriod(1)` is requested once per instance and balanced later by `ResetEnvironment`.

The elapsed result is normalized to seconds.

### When to use it

Use method 3 when:

- you specifically want this multimedia timing path
- you are comparing backends
- you want a millisecond counter that can benefit from improved timer resolution

### When not to use it

Avoid method 3 when:

- method 5 already satisfies your needs
- you do not want timer-resolution side effects
- you are not intentionally testing this backend

### Important operational note

Because this method may activate 1 ms timer resolution, explicit cleanup matters even more here:

```vb
cPM.ResetEnvironment
```

### Example

```vb
Public Sub Example_Method3_timeGetTime()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 3

    Range("B1:B50000").Formula = "=ROW()"

    Debug.Print "Method : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Secs   : "; Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Method 4 — `timeGetSystemTime (MMTIME / TIME_MS)`

### What it is

This method uses `timeGetSystemTime` through an `MMTIME` structure configured to return milliseconds.

The class sets:

```text
wType = 1
```

so that `Units` is interpreted as milliseconds.

### Main characteristics

- millisecond-based Windows multimedia/system timing source
- treated as a 32-bit millisecond-counter source
- less commonly chosen than QPC
- useful mainly as an alternative backend supported by the class

### Strengths

- supported explicitly by the class
- useful for backend comparison and diagnostic work
- normalized to seconds consistently

### Weaknesses

- not the primary benchmark recommendation
- rollover-safe handling is needed
- less attractive than QPC for general use

### How the class handles it

The class keeps a reusable `MMTIME` instance and reads `m_Mmt.Units`.

If the API call fails:

- strict mode raises an error
- non-strict mode returns a deterministic fallback

### When to use it

Use method 4 when:

- you intentionally want to benchmark or inspect this backend
- you want to compare elapsed results across supported Windows timer sources
- you need this specific system-time-based method for analysis

### When not to use it

Avoid method 4 when:

- you just want the best general benchmark method
- QPC already covers your use case

### Example

```vb
Public Sub Example_Method4_timeGetSystemTime()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 4

    Worksheets(1).UsedRange.Calculate

    Debug.Print "Method : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Secs   : "; Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Method 5 — `QueryPerformanceCounter (QPC)`

### What it is

This method uses the Windows high-resolution performance counter:

- `QueryPerformanceCounter`
- `QueryPerformanceFrequency`

This is the class’s **default and recommended** benchmark backend.

### What the class stores

QPC ticks and frequency are stored as `Currency` for stable fixed-point handling in VBA, and elapsed seconds are computed from:

```text
(m_qpcEnd - m_qpcStart) / m_qpcFreq
```

### Main characteristics

- high resolution
- monotonic
- benchmark-grade
- best general choice for measurement
- default backend in the class API

### Strengths

- strongest timing source in the class
- appropriate for fine-grained benchmarking
- preferred default path
- stable design center of the whole class

### Weaknesses

- depends on QPC availability
- conceptually more advanced than simple VBA clocks
- raw tick values are not human-friendly without conversion

### How the class handles it

During initialization, the class queries the QPC frequency once and stores whether QPC is available.

If QPC is unavailable:

- strict mode raises
- non-strict mode falls back to method 2

### When to use it

Use method 5 when:

- you want the recommended method
- you care about benchmark quality
- you are measuring short or performance-sensitive code blocks
- you want the default design path of the class

### When not to use it

Only avoid method 5 when:

- QPC is unavailable in the current environment
- you are intentionally comparing other backends
- you want a simpler or more familiar timing source for teaching/demo purposes

### Example

```vb
Public Sub Example_Method5_QPC()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Range("A1:A10000").Value = 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Method : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Secs   : "; Format$(ElapsedS, "0.000000000")
    Debug.Print "Text   : "; cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Method 6 — `Now() * 86400`

### What it is

This method uses VBA `Now()` converted to seconds:

```text
Now() * 86400
```

### Main characteristics

- wall-clock based
- easy to understand
- useful for diagnostics
- not a recommended monotonic benchmark source

### Strengths

- conceptually simple
- useful for display-oriented or date-time-adjacent diagnostics
- gives a familiar wall-clock-flavored timing source

### Weaknesses

- not the preferred benchmark backend
- wall-clock semantics are less desirable for precision elapsed timing
- not intended as the primary performance-measurement path

### When to use it

Use method 6 when:

- you want a diagnostic wall-clock style timing source
- you are comparing all supported methods
- you want a simple, recognizable alternative for demonstration

### When not to use it

Avoid method 6 when:

- you want the best benchmark-quality elapsed-time source
- monotonicity and precision matter strongly

### Example

```vb
Public Sub Example_Method6_Now()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 6

    Application.CalculateFull

    Debug.Print "Method : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Secs   : "; Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Summary view of all methods

Here is the practical summary:

### Method 1 — `Timer`

- simple
- VBA-native
- rollover at midnight
- acceptable for rough timing
- not the preferred benchmark source

### Method 2 — `GetTickCount / GetTickCount64`

- monotonic uptime-style timing
- practical fallback
- more robust than wall-clock timing
- lower resolution than QPC

### Method 3 — `timeGetTime`

- millisecond multimedia timer
- can use 1 ms resolution request
- requires cleanup discipline
- niche compared with QPC

### Method 4 — `timeGetSystemTime`

- alternative system/multimedia millisecond source
- supported for completeness and comparison
- not the main recommended backend

### Method 5 — `QPC`

- default
- recommended
- high resolution
- benchmark-grade
- best first choice

### Method 6 — `Now() * 86400`

- wall-clock based
- useful for diagnostics
- not the preferred benchmark source

---

## Which method should you choose?

### Choose method 5 if you are unsure

If you do not have a specific reason to choose another backend, use:

```vb
cPM.StartTimer 5
```

That is the class’s natural default.

### Choose method 2 when you want a practical fallback

If QPC is unavailable, or you want a monotonic non-QPC source, method 2 is the next most practical general-purpose choice.

### Choose methods 1 or 6 mainly for comparison, teaching, or simple diagnostics

These are understandable and familiar, but they are not the strongest timing sources.

### Choose methods 3 or 4 only when you intentionally want those backends

These are useful and supported, but they are more specialized than method 5.

---

## Method selection examples

### Default recommended path

```vb
cPM.StartTimer 5
```

### Practical fallback-style path

```vb
cPM.StartTimer 2
```

### Simple VBA-native path

```vb
cPM.StartTimer 1
```

### Diagnostic wall-clock path

```vb
cPM.StartTimer 6
```

---

## Comparing methods directly

The class makes it easy to compare the same workload under different backends.

```vb
Option Explicit

Public Sub Example_CompareTimerMethods()

    Dim cPM         As cPerformanceManager
    Dim iMethod     As Integer

    Set cPM = New cPerformanceManager

    For iMethod = 1 To 6

        On Error Resume Next

        cPM.StartTimer iMethod
        Range("A1:A5000").Formula = "=ROW()"

        Debug.Print "Method ID   : "; iMethod
        Debug.Print "Method Name : "; cPM.MethodName(iMethod)
        Debug.Print "Elapsed     : "; Format$(cPM.ElapsedSeconds, "0.000000000")
        Debug.Print String$(60, "-")

        If Err.Number <> 0 Then
            Debug.Print "Method ID   : "; iMethod
            Debug.Print "Method Name : "; cPM.MethodName(iMethod)
            Debug.Print "Error       : "; Err.Number & " - " & Err.Description
            Debug.Print String$(60, "-")
            Err.Clear
        End If

        On Error GoTo 0

    Next iMethod

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

This is not meant to prove that one method is always “better” in every possible sense.  
It is meant to help you understand that different backends behave differently and that method 5 is generally the class’s premium path.

---

## About `AlignToNextTick`

`StartTimer` includes this optional argument:

```vb
cPM.StartTimer 5, True
```

This asks the class to align the start capture to the next observable tick.

### Why this exists

For some micro-benchmark scenarios, aligning to the next tick can reduce start-capture quantization jitter.

### Important trade-off

This alignment adds extra polling overhead.

So it should **not** be used casually in ordinary timing.

### Recommendation

Use `AlignToNextTick := True` only when:

- you know why you want it
- you are doing controlled benchmark work
- you accept the extra alignment overhead

For general timing, leave it as `False`.

---

## About strict mode and method choice

Method selection interacts with strict mode.

### Strict mode on

If strict mode is on:

- invalid methods raise errors
- unavailable QPC raises errors
- mismatched elapsed-method requests raise errors

### Strict mode off

If strict mode is off:

- invalid start methods fall back
- unavailable QPC can fall back to method 2
- mismatched elapsed requests can resolve to the active method

This means the same method request can behave differently depending on the strictness policy.

Example:

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

cPM.StrictMode = False
cPM.StartTimer 5

Debug.Print cPM.ElapsedSeconds(2)   'Falls back to active method in non-strict mode

cPM.ResetEnvironment
Set cPM = Nothing
```

---

## Practical recommendations

For real-world use, the following guidance is usually enough:

### Best default choice

Use:

```vb
cPM.StartTimer 5
```

### Best fallback choice

Use:

```vb
cPM.StartTimer 2
```

if QPC is unavailable or you deliberately want a simpler monotonic uptime-style counter.

### Best teaching/demo choices

Use:

- method 1 to explain VBA-native timing
- method 5 to explain best-practice timing

### Best comparison exercise

Run the same workload across methods 1 to 6 and compare outputs.

That helps users understand the reason the class exposes multiple backends instead of only one.

---

## Common misunderstandings

### “All methods are equivalent”

They are not.

They all produce elapsed-time results, but they differ in:

- underlying source
- precision characteristics
- rollover behavior
- suitability for benchmarking
- system semantics

### “Method 6 is just as good as method 5”

It is not the intended conclusion of the class design.

Method 6 is useful, but method 5 is the recommended benchmark path.

### “Method 3 is always better because it can request 1 ms resolution”

Not necessarily.

Method 3 has its own operational cost and side effects.  
It is a supported backend, not the universal winner.

### “If a method returns a number, it must be appropriate for micro-benchmarks”

Not true.

A method may function correctly while still being less appropriate than QPC for fine benchmark work.

---

## Minimal reference snippets

### Method 1

```vb
cPM.StartTimer 1
```

### Method 2

```vb
cPM.StartTimer 2
```

### Method 3

```vb
cPM.StartTimer 3
```

### Method 4

```vb
cPM.StartTimer 4
```

### Method 5

```vb
cPM.StartTimer 5
```

### Method 6

```vb
cPM.StartTimer 6
```

### With tick alignment

```vb
cPM.StartTimer 5, True
```

---

## Recommended first progression

If you are learning the class in order, a good progression is:

1. start with method 5
2. compare method 5 vs method 2
3. inspect method 1 and method 6 for conceptual contrast
4. explore methods 3 and 4 only after the core picture is clear

That gives you the right mental model without overcomplicating the first experience.

---

## What to do next

After understanding the timer methods, the natural next page is:

- **Core API**

That page should explain the main public surface in detail:

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`
- session binding
- cleanup pattern
- correct calling sequence
