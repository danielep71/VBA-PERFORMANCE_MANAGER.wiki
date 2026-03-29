# Execution Control and Environment

This page explains the **execution-control** and **environment-management** members of `cPerformanceManager`.

These members are not the primary elapsed-time measurement API. Instead, they control:

- short pauses and waiting strategies
- explicit cleanup of environment changes made by the class
- safe object-lifecycle patterns when using timer resolution changes or shared TW participation

---

## What belongs to this page

This page focuses on:

- `Pause`
- `ResetEnvironment`

It also explains how these interact with:

- `Class_Terminate`
- timer-resolution state for method `3`
- shared TW participation
- safe cleanup patterns in real VBA procedures

---

## Why this part of the class matters

The core timing API answers:

- when a timing session starts
- how elapsed time is measured
- which timing backend is active

But real benchmark and automation code also needs operational support around the timing itself.

In practice, you often need to:

- pause execution in a controlled way
- ensure temporary environment changes are released deterministically
- avoid leaving Excel in an altered state after an error
- clean up timer-resolution requests and TW sessions explicitly

That is the role of the execution-control and environment surface.

---

## Overview

There are two main members here.

### 1. `Pause`

A small utility for delaying execution using one of several strategies.

### 2. `ResetEnvironment`

The explicit cleanup routine for environment changes made by the instance.

This is especially important because `cPerformanceManager` can modify or participate in environment-affecting behavior such as:

- `timeBeginPeriod(1)` / `timeEndPeriod(1)` lifecycle for method `3`
- shared TW suppression participation

---

# `Pause`

## Purpose

`Pause` delays execution for a requested duration using one of several waiting strategies.

## Signature

```vb
cPM.Pause dSeconds, [iMethod]
```

### Parameters

#### `dSeconds` As `Double`

Desired pause duration in seconds.

Behavior:

- `<= 0` → no-op
- `> 3600` → rejected as a no-op safeguard

#### `iMethod` As `Integer` (Optional)

Selects the pause mechanism.

Supported values:

- `1 = Sleep API`
- `2 = Timer + DoEvents loop`
- `3 = Application.Wait`
- `Else = Now + DoEvents loop`

Default:

```vb
1
```

---

## Why `Pause` exists

Although `cPerformanceManager` is primarily a timing class, there are many situations where benchmark or diagnostic code benefits from a small controlled pause.

Examples:

- inserting a gap between two benchmark passes
- demonstrating elapsed time behavior
- allowing the host environment to settle before a measurement
- building examples and regression tests that need short waits

The class centralizes these pause strategies so callers do not need to rewrite the same waiting logic everywhere.

---

## The four pause modes

## Method 1 — `Sleep`

```vb
cPM.Pause 0.25, 1
```

### Behavior

Uses the Windows `Sleep` API.

### Characteristics

- lowest overhead
- simple blocking wait
- no `DoEvents`
- millisecond-based API

### Good use cases

- short benchmark pauses
- lower-overhead waiting
- deterministic blocking behavior
- internal timing demonstrations

### Trade-offs

Because this path does not yield through `DoEvents`, it is not the most UI-friendly choice if you want Excel interaction during the wait.

---

## Method 2 — `Timer + DoEvents`

```vb
cPM.Pause 0.25, 2
```

### Behavior

Uses a loop based on `Timer`, while repeatedly calling `DoEvents`.

### Characteristics

- yields control to Excel/UI
- more responsive than `Sleep`
- coarser and more overhead-heavy than a pure blocking pause
- midnight-safe because it uses elapsed-delta logic rather than an absolute target

### Good use cases

- demonstrations where you want Excel to remain responsive
- examples that should continue processing messages
- pauses where host responsiveness matters more than minimal overhead

### Trade-offs

This approach introduces:

- more overhead
- more runtime noise
- possible re-entrancy side effects because `DoEvents` is involved

---

## Method 3 — `Application.Wait`

```vb
cPM.Pause 1, 3
```

### Behavior

Uses Excel’s `Application.Wait`.

### Characteristics

- simple and readable
- coarse-grained
- suitable for larger waits, not fine timing work
- Excel generally remains responsive at the application level, but VBA execution is blocked until the wait completes

### Good use cases

- simple whole-second or near-whole-second waits
- demonstrations
- coarse staging between larger operations

### Trade-offs

This is not appropriate for precision waiting or low-level benchmarking control.

---

## Else branch — `Now + DoEvents`

```vb
cPM.Pause 0.25, 99
```

### Behavior

Uses a `Now`-based loop with `DoEvents`.

### Characteristics

- yields to Excel/UI
- date/time based
- generally coarser and higher overhead than method `1`
- mostly a fallback path

### Good use cases

- last-resort or demonstration-oriented waiting
- situations where you explicitly want a `Now`-based yielding loop

### Trade-offs

This is not a preferred benchmark pause path.

---

## Example: basic pause usage

```vb
Option Explicit

Public Sub Example_Pause_Basic()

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

---

## Example: pause before a timing run

```vb
Option Explicit

Public Sub Example_Pause_BeforeTiming()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    Set cPM = New cPerformanceManager

    'Pause briefly before the measured workload.
    cPM.Pause 0.2, 1

    cPM.StartTimer 5

    Range("A1:A50000").Formula = "=ROW()"

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

This pattern can be useful in demonstrations and repeated benchmark harnesses where you want a short quiet gap between runs.

---

## Important notes about `Pause`

## 1. `Pause` is not a precision timing instrument

`Pause` is an execution utility, not a benchmark timer.

You should not interpret `Pause 0.25` as guaranteeing that the exact real-world delay was precisely `0.250000000` seconds.

The real pause duration depends on:

- selected method
- scheduler behavior
- Excel state
- background processes
- UI activity
- host timing granularity

---

## 2. Different pause methods serve different goals

Use:

- **method 1** when you want the simplest lower-overhead blocking pause
- **method 2** when you want responsiveness through `DoEvents`
- **method 3** when coarse waiting is acceptable
- **Else** only when a `Now`-based yielding fallback is acceptable

---

## 3. `Pause` does not start or stop a timing session

`Pause` is independent from `StartTimer`.

You can use it:

- before starting a timer
- during other workflows
- in examples or tests
- between benchmark runs

But it does not itself create a timing session.

---

# `ResetEnvironment`

## Purpose

`ResetEnvironment` explicitly restores environment changes made by the current `cPerformanceManager` instance.

## Signature

```vb
cPM.ResetEnvironment
```

## Why it exists

Some class behavior affects more than simple local variables.

In particular, the class may activate or participate in environment-affecting state such as:

- a successful `timeBeginPeriod(1)` request for method `3`
- an active shared TW session

These are not just timing values. They affect runtime state and should be released explicitly when the calling routine is done.

That is why `ResetEnvironment` is the main cleanup contract of the class.

---

## What `ResetEnvironment` cleans up

`ResetEnvironment` currently handles two categories of cleanup.

### 1. Timer-resolution cleanup

If the instance successfully enabled 1ms multimedia timer resolution, `ResetEnvironment`:

- calls `timeEndPeriod 1`
- clears the lifecycle flag

### 2. Shared TW cleanup

If the instance is actively participating in the shared TW manager, `ResetEnvironment`:

- ends this instance’s session via `PM_TW_EndSession`
- clears instance-level TW state

This makes `ResetEnvironment` the primary place where environment-affecting behavior is unwound.

---

## Why explicit cleanup matters

If you rely only on object termination, cleanup becomes less deterministic.

Explicit cleanup is better because:

- it happens exactly where you intend
- it makes benchmark procedures easier to reason about
- it reduces the chance of leaving shared state active accidentally
- it keeps lifecycle intent obvious in code review and documentation

---

## `ResetEnvironment` is designed to be idempotent

The routine is intentionally defensive.

If there is nothing to release:

- no timer-resolution request
- no active TW session

then `ResetEnvironment` simply does nothing for that part.

This means you can safely call it as part of a standard cleanup pattern without needing elaborate guards around every call.

---

## Basic cleanup example

```vb
Option Explicit

Public Sub Example_ResetEnvironment_Basic()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Range("A1:A10000").Value = 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

Even when a specific routine did not obviously use TW suppression or method `3`, this is still a good standard closing pattern.

---

## Example: cleanup after method 3 usage

Method `3` may activate `timeBeginPeriod(1)` through `EnsureTimerResolution1ms`.

That makes explicit cleanup especially important.

```vb
Option Explicit

Public Sub Example_ResetEnvironment_Method3()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 3

    cPM.Pause 0.05, 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    'Important because method 3 may have activated timeBeginPeriod(1).
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Example: cleanup after TW participation

```vb
Option Explicit

Public Sub Example_ResetEnvironment_TW()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    cPM.StartTimer 5

    Range("A1:A50000").Formula = "=ROW()"

    Debug.Print cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

Here `ResetEnvironment` is valuable because it handles both:

- possible timer-resolution cleanup
- TW session release

---

# Interaction with `Class_Terminate`

## What `Class_Terminate` does

Your class calls `ResetEnvironment` from `Class_Terminate` as a best-effort fallback.

That is useful as a safety net.

## Why that is not enough on its own

Relying only on `Class_Terminate` is weaker than explicit cleanup because:

- termination timing can be less obvious in larger procedures
- errors can interrupt the intended control flow
- deterministic cleanup is easier to reason about when written explicitly
- explicit cleanup communicates intent better to future maintainers

## Best practice

Treat `Class_Terminate` as:

- a fallback
- a safety net
- not the primary cleanup strategy

Treat `ResetEnvironment` as:

- the normal cleanup contract
- the routine you call deliberately at the end of work

---

# Safe usage patterns

## Recommended simple pattern

```vb
Dim cPM As cPerformanceManager

Set cPM = New cPerformanceManager

'Use cPM here.

cPM.ResetEnvironment
Set cPM = Nothing
```

This is suitable for short, straightforward procedures.

---

## Recommended robust pattern with error handling

This is the preferred pattern for production procedures, examples, and benchmark harnesses.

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

## Why this pattern is strong

It gives you:

- explicit initialization
- one cleanup exit point
- deterministic release of environment-affecting state
- resilience if runtime errors occur mid-procedure

---

## Recommended pattern for repeated benchmarks

If you benchmark several workloads in one routine, keep one instance and clean it once at the end unless you have a specific reason to isolate instances.

```vb
Option Explicit

Public Sub Example_RepeatedBenchmarkPattern()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double
    Dim i         As Long

    Set cPM = New cPerformanceManager

    For i = 1 To 5

        cPM.Pause 0.05, 1
        cPM.StartTimer 5

        Range("A1:A20000").Formula = "=ROW()"

        ElapsedS = cPM.ElapsedSeconds

        Debug.Print "Run " & i & ": " & Format$(ElapsedS, "0.000000000")

    Next i

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Common mistakes

## 1. Forgetting explicit cleanup

Wrong pattern:

```vb
Dim cPM As cPerformanceManager
Set cPM = New cPerformanceManager

cPM.StartTimer 3
Debug.Print cPM.ElapsedSeconds
```

Better:

```vb
Dim cPM As cPerformanceManager
Set cPM = New cPerformanceManager

cPM.StartTimer 3
Debug.Print cPM.ElapsedSeconds

cPM.ResetEnvironment
Set cPM = Nothing
```

This matters especially for method `3` and TW participation.

---

## 2. Treating `Pause` as part of the measured workload by accident

Be careful with procedure structure.

If you write:

```vb
cPM.StartTimer 5
cPM.Pause 0.25, 1
Debug.Print cPM.ElapsedSeconds
```

then the pause is part of what you measured.

That may be intentional in some demonstrations, but it is often not what you want in a benchmark.

If the pause is only preparation, place it before `StartTimer`.

---

## 3. Assuming `ResetEnvironment` resets timing state

`ResetEnvironment` is for **environment cleanup**, not for reinitializing the timing session model.

It handles cleanup such as:

- timer-resolution release
- TW session release

It does not exist to “clear all state as if the object were new.”

A new timing session is established by calling:

```vb
StartTimer
```

---

## 4. Using `Application.Wait` for precision waiting

`Application.Wait` is useful for coarse waits, but it is not appropriate for fine-grained benchmark staging.

Use it only when coarse behavior is acceptable.

---

# Practical guidance

## When to call `Pause`

Call `Pause` when you need a deliberate wait between steps, such as:

- separating repeated runs
- staging demonstrations
- letting the host environment settle
- creating readable examples

Do **not** treat it as a benchmark-grade timing primitive.

---

## When to call `ResetEnvironment`

Call `ResetEnvironment`:

- at the end of any routine that used the class
- especially after method `3`
- always after TW participation
- in `CleanExit` sections of error-handled procedures

---

## Minimal recommended habit

Even in simple procedures, this is a good standard habit:

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

It is clear, explicit, safe, and easy to audit.

---

# Full example: execution control and environment

```vb
Option Explicit

Public Sub Example_ExecutionControlAndEnvironment()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    'Pause briefly before the benchmark.
    cPM.Pause 0.2, 1

    'Optionally participate in shared TW suppression.
    cPM.TW_Turn_OFF

    'Start the timing session.
    cPM.StartTimer 5

    Range("A1:A50000").Formula = "=ROW()"

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")
    Debug.Print "Elapsed text   : " & cPM.ElapsedTime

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

This example shows the intended lifecycle clearly:

1. create instance
2. optionally pause
3. optionally adjust environment participation
4. run timing workflow
5. clean up explicitly

---

# Reference summary

## Pause execution

```vb
cPM.Pause dSeconds, [iMethod]
```

### Pause methods

- `1 = Sleep`
- `2 = Timer + DoEvents`
- `3 = Application.Wait`
- `Else = Now + DoEvents`

## Reset environment state

```vb
cPM.ResetEnvironment
```

Handles explicit cleanup for:

- timer-resolution lifecycle (`timeBeginPeriod` / `timeEndPeriod`)
- shared TW participation

