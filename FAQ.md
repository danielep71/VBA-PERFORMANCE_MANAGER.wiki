# FAQ

This page answers common questions about `cPerformanceManager`.

It is written for practical use rather than internal architecture.
If you want to understand the design in more detail, see the **Architecture and Internal Design** page.

---

# What is `cPerformanceManager`?

`cPerformanceManager` is a VBA class for Windows that provides:

- multiple timing backends
- session-bound elapsed-time measurement
- numeric and formatted elapsed output
- diagnostics
- pause helpers
- optional shared Excel time-waster suppression for benchmark runs

It is designed primarily for **benchmarking and instrumentation** in Excel VBA.

---

# What is the recommended timing method?

Use **method 5**, which is:

- `QueryPerformanceCounter (QPC)`

This is also the default when you call:

```vb
cPM.StartTimer
```

In most benchmark scenarios, method `5` is the preferred choice.

---

# Why are there multiple timing methods?

Different timing sources have different trade-offs in terms of:

- resolution
- monotonic behavior
- rollover behavior
- platform/API characteristics
- diagnostic usefulness

The class provides several methods under a unified interface so you can:

- benchmark with the preferred backend
- compare backends
- diagnose timing behavior
- fall back when needed

---

# What do the method IDs mean?

The class uses this map:

- `1` = `Timer`
- `2` = `GetTickCount / GetTickCount64`
- `3` = `timeGetTime`
- `4` = `timeGetSystemTime`
- `5` = `QPC`
- `6` = `Now() * 86400`

You can also inspect these names using:

```vb
cPM.MethodName(Idx)
```

---

# Do I always need to specify a method?

No.

If you do this:

```vb
cPM.StartTimer
```

the class uses the default method, which is `5` (`QPC`).

That is the simplest and usually best starting point.

---

# What is the difference between `ElapsedSeconds` and `ElapsedTime`?

## `ElapsedSeconds`

Returns a numeric `Double`.

Use it when you want:

- a machine-readable value
- comparisons
- averages
- benchmark logic
- assertions

## `ElapsedTime`

Returns a formatted string.

Use it when you want:

- readable logging
- demo output
- quick diagnostics
- a one-line formatted duration

## Recommendation

For actual benchmark logic, prefer `ElapsedSeconds`.

For readable output, prefer `ElapsedTime`.

---

# What does “session-bound” mean?

It means:

- `StartTimer` establishes the active timing backend for the current session
- elapsed-time reads are expected to use that same backend

For example:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds
```

is valid.

But in strict mode:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

is invalid because it tries to read elapsed time using a different backend than the one that started the session.

---

# Why does the class reject mismatched methods?

Because mixing timing sources inside one logical measurement is invalid.

If the class did not prevent that, it would be easy to produce meaningless measurements accidentally.

The validation model protects against that kind of misuse.

---

# What is `StrictMode`?

`StrictMode` controls how the class responds to invalid or mismatched timing usage.

## In strict mode

The class raises errors for misuse such as:

- invalid method IDs
- calling elapsed-time before starting a session
- mismatching elapsed method vs active session method
- requesting QPC when unavailable

## In non-strict mode

The class may apply documented fallback behavior instead of failing fast.

## Which should I use?

For benchmarking, strict mode is usually the better choice.

---

# Is strict mode enabled by default?

Yes.

The class initializes with:

- `StrictMode = True`

That default supports safer benchmark behavior.

---

# What is `AlignToNextTick`?

`AlignToNextTick` is the optional second argument on `StartTimer`.

Example:

```vb
cPM.StartTimer 5, True
```

When enabled, the class tries to align the captured start point to the next observable counter increment.

## Why would I use it?

It can be useful in specialized micro-benchmark scenarios where start-edge quantization matters.

## Should I use it all the time?

No.

It adds polling overhead and is not the normal default path.

Use it intentionally, not automatically.

---

# What are `T1`, `T2`, and `ET`?

These are inspection/debug surfaces.

- `T1` = raw captured start value
- `T2` = raw captured end value
- `ET` = cached elapsed time in seconds

They are useful for:

- diagnostics
- unit tests
- regression tests
- internal state inspection

They are not the primary timing API.

---

# What is `ActiveMethodID`?

It returns the method currently bound to the active timing session.

It is useful for:

- diagnostics
- validation
- debug output
- tests

---

# What is `HasActiveSession`?

It returns whether a timing session has been established by `StartTimer`.

This is useful when:

- debugging session flow
- writing tests
- verifying state transitions

---

# What is `MethodName()` used for?

`MethodName()` maps a numeric method ID to its readable label.

Example:

```vb
Debug.Print cPM.MethodName(5)
```

returns:

```text
QPC
```

This is useful for:

- logs
- diagnostics
- demo output
- benchmark reports

---

# What is `Pause()` for?

`Pause()` is a utility that delays execution using one of several waiting mechanisms.

It is useful for:

- smoke tests
- demonstrations
- benchmark scaffolding
- controlled short delays

It is **not** the main purpose of the class, but it is a helpful supporting feature.

---

# Which `Pause()` method should I use?

That depends on what you need.

## Method 1

Uses `Sleep`.

Good when you want:

- simple blocking behavior
- low overhead
- no `DoEvents`

## Method 2

Uses `Timer + DoEvents`.

Good when you want:

- yielding behavior
- Excel/UI responsiveness

## Method 3

Uses `Application.Wait`.

Good when you want:

- simple coarse waiting
- Excel-managed wait behavior

## Else branch

Uses `Now + DoEvents`.

This is more of a fallback path and is not usually the first choice.

---

# What is TW suppression?

TW means “time-wasters” in the class’s benchmark context.

This refers to Excel behaviors that can add overhead or noise, such as:

- `ScreenUpdating`
- `EnableEvents`
- `DisplayAlerts`
- `Calculation`
- `Cursor`

The class can participate in a **shared suppression model** using:

- `TW_Turn_OFF`
- `TW_Turn_ON`

---

# Why is TW suppression shared?

Because those Excel settings are global to the application, not local to one class instance.

If each instance tried to manage them independently, overlapping use could corrupt the effective Excel state.

The shared-manager model avoids that.

---

# Do I need extra code to use TW suppression?

Yes.

If you use TW features, your project must include the shared TW manager module that provides procedures such as:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

Without that supporting module, the class will not compile.

---

# What does `ResetEnvironment` do?

`ResetEnvironment` explicitly releases environment changes made by the instance, including:

- `timeBeginPeriod(1)` requests, if active
- shared TW participation, if active

It is the primary explicit cleanup routine of the class.

---

# If `Class_Terminate` already cleans up, do I still need `ResetEnvironment`?

Yes.

`Class_Terminate` is only a fallback safety net.

Explicit cleanup is still better because it is:

- deterministic
- easier to reason about
- clearer in calling code
- safer in structured benchmark flows

Recommended pattern:

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

---

# Does the class work on Mac?

Not as intended for API-backed methods.

The class is designed primarily for **Windows-based Excel/VBA** environments.

The API-backed timing methods are Windows-specific.

---

# Does the class support both 32-bit and 64-bit Office?

Yes, that is the intent.

The code includes conditional compilation branches for:

- `VBA7` vs pre-`VBA7`
- `Win64` vs `Win32`

As long as the code is imported correctly and compiles in your host, those branches are meant to support common Windows Office environments.

---

# Why does method 2 behave differently on Win64?

Because on Win64/VBA7 the class uses:

- `GetTickCount64`

which is effectively non-rolling for practical benchmark use.

On 32-bit paths, method 2 uses:

- `GetTickCount`

which has 32-bit rollover behavior.

---

# Why does the class correct rollover for some methods?

Because some timing sources are effectively 32-bit millisecond counters.

Without rollover correction, elapsed-time calculations could become negative or invalid when the underlying counter wraps.

The class handles rollover centrally where appropriate.

---

# Why does the class use `Currency` for QPC?

Because `Currency` is a practical fixed-point 64-bit storage type in VBA and works well for:

- raw QPC ticks
- QPC frequency storage
- preserving stable fixed-point behavior in the raw counter path

The class then converts it appropriately for diagnostics and numeric calculations.

---

# What does `OverheadMeasurement_Seconds` measure?

It estimates the average near-empty cost of a minimal class timing cycle.

That means it is **not** just the raw timing API call.
It includes the cost of going through the class path.

This is useful when:

- benchmarking very small operations
- comparing timing backends
- calibrating expectations for wrapper overhead

---

# Should I subtract measurement overhead from every benchmark?

Not automatically.

Sometimes that can be useful for interpreting extremely tiny operations, but in many practical VBA benchmarks the more important concerns are:

- consistency
- repeated runs
- realistic workload size
- Excel-side noise
- clear benchmark scope

Use overhead data as a diagnostic aid, not as a universal correction rule.

---

# Why do I get an error if I call `ElapsedSeconds` before `StartTimer`?

Because elapsed-time measurement is session-bound.

A valid timing session starts only after `StartTimer`.

In strict mode, calling elapsed-time before that is treated as misuse and raises.

---

# Why does `MethodName(0)` return an empty string?

Because valid method IDs are only:

- `1` through `6`

Out-of-range values return `vbNullString` by design.

---

# Why are my benchmark results different across runs?

That is normal.

Even with a good timer backend, results can vary because of:

- Excel state
- recalculation state
- UI behavior
- workbook complexity
- system load
- cache effects
- OS scheduling

That is why repeated-run benchmarking is recommended.

---

# Should I always use TW suppression when benchmarking?

No.

Use TW suppression when the benchmark question calls for reducing Excel-side overhead and noise.

Do **not** assume it is automatically correct for every benchmark.

Sometimes the real workflow includes normal Excel behavior, and suppressing that would make the benchmark less representative.

---

# What is the safest usage pattern?

A strong default pattern is:

```vb
Option Explicit

Public Sub Example_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    'Do work.
        Range("A1:A10000").Value = 1

    Debug.Print cPM.ElapsedTime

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

This keeps cleanup explicit and safe.

---

# Can one instance be reused for multiple timing sessions?

Yes.

A single instance can be reused across multiple sessions by calling `StartTimer` again before each measurement block.

Each new `StartTimer` establishes a new timing session.

---

# What is the best first example to try?

Use the simplest QPC example:

```vb
Option Explicit

Public Sub Example_BasicTiming_DefaultQPC()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer
    Range("A1:A10000").Value = 1
    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

That is the best first working example for most users.

---

# Summary

The most important practical points are:

- use method `5` by default
- keep sessions method-consistent
- use `ElapsedSeconds` for logic
- use `ElapsedTime` for readable output
- keep `StrictMode = True` unless you intentionally want fallback behavior
- call `ResetEnvironment` explicitly
- use TW suppression only when appropriate
- repeat benchmark runs instead of trusting one measurement
