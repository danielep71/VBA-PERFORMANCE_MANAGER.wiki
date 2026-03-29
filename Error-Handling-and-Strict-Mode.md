# Error Handling and Strict Mode

This page explains how `cPerformanceManager` handles invalid usage, when it raises errors, and how the `StrictMode` property changes behavior.

This is one of the most important pages in the documentation because the class is designed not only to *measure time*, but also to *protect the caller from incorrect timing usage*.

---

## Why this page matters

A timing utility can fail in two very different ways:

1. it can fail because the environment does not support the requested backend
2. it can fail because the caller used the timing session incorrectly

`cPerformanceManager` explicitly addresses both cases.

It does this through:

- session validation
- method validation
- backend availability checks
- the `StrictMode` property

If you understand `StrictMode`, you understand how the class decides whether to:

- raise an error immediately
- coerce the request
- fall back to a safer method
- return a deterministic fallback value

---

# What `StrictMode` is

## Purpose

`StrictMode` controls whether the class should fail fast on invalid usage, or instead attempt to coerce/fallback where that is explicitly supported.

## Property

```vb
cPM.StrictMode
```

## Type

```vb
Boolean
```

## Default value

The class initializes `StrictMode` to:

```vb
True
```

That means a newly created `cPerformanceManager` instance is strict by default.

---

# Why strict mode exists

The purpose of strict mode is to catch timing mistakes early and loudly.

That is important because timing bugs are often subtle.

For example:

- reading elapsed time before starting a session
- starting a session with one method and reading elapsed time with another
- requesting an invalid method ID
- assuming QPC is available when it is not

Without validation, those mistakes could produce misleading benchmark results.

With strict mode enabled, they become explicit errors instead.

This makes the class safer for:

- regression tests
- benchmark harnesses
- instrumentation code
- reusable library code
- debugging sessions where correctness matters more than convenience

---

# When to use strict mode

Use:

```vb
cPM.StrictMode = True
```

when you want the class to enforce correctness aggressively.

This is usually the right choice for:

- development
- debugging
- regression testing
- benchmark validation
- shared code that should fail loudly when misused

---

# When non-strict mode may be useful

Use:

```vb
cPM.StrictMode = False
```

when you prefer a more forgiving behavior in selected cases.

This can be useful when:

- you want defensive fallback behavior
- you are writing exploratory or diagnostic code
- you want the class to recover from minor caller mistakes where that recovery is explicitly defined

However, non-strict mode is not “better.” It is simply more permissive.

For serious benchmark work, strict mode is usually preferable.

---

# What strict mode affects

In the current class design, strict mode directly affects these areas:

- `Method_NormalizeStart`
- `Method_ResolveElapsed`
- `Get_SystemTimeMs`

It therefore influences:

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`
- any helper paths that depend on those routines

---

# High-level behavior summary

## In strict mode

The class raises errors when:

- the requested method is invalid
- QPC is requested but unavailable
- elapsed time is requested before a session exists
- an explicit elapsed-time method does not match the active session method
- method resolution ends in an impossible state
- `timeGetSystemTime` fails when method 4 is used through the helper path

---

## In non-strict mode

The class tries to recover where recovery has been explicitly defined.

Examples:

- invalid `StartTimer` method values default to method 5
- method 5 falls back to method 2 if QPC is unavailable
- invalid explicit elapsed-time methods fall back to the active method
- explicit elapsed-time method mismatches fall back to the active method
- `Get_SystemTimeMs` returns `0` instead of raising when the API call fails

Non-strict mode does **not** mean “anything goes.”

It means the class uses documented fallback behavior in the places where fallback was intentionally implemented.

---

# The `StrictMode` property itself

## Read the current value

```vb
Debug.Print cPM.StrictMode
```

## Set strict mode explicitly

```vb
cPM.StrictMode = True
```

or:

```vb
cPM.StrictMode = False
```

---

## Example

```vb
Option Explicit

Public Sub Example_StrictMode_Property()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Print "Default StrictMode = "; cPM.StrictMode

    cPM.StrictMode = False
    Debug.Print "Updated StrictMode = "; cPM.StrictMode

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Expected result

You should normally see:

```text
Default StrictMode = True
Updated StrictMode = False
```

---

# Error sources in the class

The most important error-producing routines are described below.

---

# 1. `Method_NormalizeStart`

## Why it matters

This helper is called by `StartTimer`.

It validates the requested timing backend before a session is started.

## In strict mode

It raises when:

- the requested method is not in the valid range `1..6`
- method 5 is requested but QPC is unavailable

## In non-strict mode

It recovers by:

- defaulting invalid methods to `5`
- falling back from `5` to `2` when QPC is unavailable

---

## Example: invalid start method in strict mode

```vb
Option Explicit

Public Sub Example_InvalidStartMethod_Strict()

    Dim cPM As cPerformanceManager

    On Error GoTo HandleError

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True

    cPM.StartTimer 99

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

HandleError:
    Debug.Print "Error Number      = "; Err.Number
    Debug.Print "Error Description = "; Err.Description
    Resume CleanExit

End Sub
```

### Expected behavior

This should raise because `99` is not a valid method ID.

---

## Example: invalid start method in non-strict mode

```vb
Option Explicit

Public Sub Example_InvalidStartMethod_NonStrict()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager
    cPM.StrictMode = False

    cPM.StartTimer 99

    Debug.Print "ActiveMethodID = "; cPM.ActiveMethodID
    Debug.Print "MethodName     = "; cPM.MethodName(cPM.ActiveMethodID)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Expected behavior

The class should coerce the invalid method to a fallback method according to its normalization logic.

Under the documented logic, that means method `5`, unless QPC is unavailable, in which case it falls back to method `2`.

---

# 2. `Method_ResolveElapsed`

## Why it matters

This helper protects the timing session once it has been started.

It is called by `ElapsedSeconds`, and therefore indirectly by `ElapsedTime` too.

## What it validates

It checks that:

- a session has actually been started
- the requested elapsed-time method is valid
- the requested elapsed-time method matches the active session method

This is one of the most important correctness safeguards in the whole class.

---

## Strict-mode behavior

It raises when:

- `ElapsedSeconds()` is called before `StartTimer()`
- an invalid method ID is passed to `ElapsedSeconds(iMethod)`
- the explicit elapsed-time method does not match the active session method

---

## Non-strict behavior

It tries to recover by returning the active method when possible.

That means:

- invalid explicit elapsed methods may fall back to the active session method
- mismatched explicit methods may fall back to the active session method
- before-session behavior returns `0` as documented by the helper

---

# Example: calling `ElapsedSeconds` before `StartTimer`

## Strict mode

```vb
Option Explicit

Public Sub Example_ElapsedBeforeStart_Strict()

    Dim cPM As cPerformanceManager

    On Error GoTo HandleError

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True

    Debug.Print cPM.ElapsedSeconds

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

HandleError:
    Debug.Print "Error Number      = "; Err.Number
    Debug.Print "Error Description = "; Err.Description
    Resume CleanExit

End Sub
```

### Expected behavior

This should raise because no timing session exists yet.

---

## Non-strict mode

```vb
Option Explicit

Public Sub Example_ElapsedBeforeStart_NonStrict()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager
    cPM.StrictMode = False

    Debug.Print "ElapsedSeconds before StartTimer = "; cPM.ElapsedSeconds

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Important note

This is one of the cases where strict mode is usually preferable.

Even if non-strict mode avoids a hard failure path here, calling elapsed-time readers before a session exists is conceptually invalid timing usage.

---

# Example: mismatched method at elapsed-time read

This is one of the most important misuse cases to understand.

If you do this:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

you are mixing methods inside the same timing session.

The class is specifically designed to prevent that.

---

## Strict mode example

```vb
Option Explicit

Public Sub Example_MethodMismatch_Strict()

    Dim cPM As cPerformanceManager

    On Error GoTo HandleError

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True

    cPM.StartTimer 5
    cPM.Pause 0.05, 1

    Debug.Print cPM.ElapsedSeconds(2)

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

HandleError:
    Debug.Print "Error Number      = "; Err.Number
    Debug.Print "Error Description = "; Err.Description
    Resume CleanExit

End Sub
```

### Expected behavior

This should raise because the active session was started with method `5`, but elapsed time was requested explicitly using method `2`.

---

## Non-strict mode example

```vb
Option Explicit

Public Sub Example_MethodMismatch_NonStrict()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager
    cPM.StrictMode = False

    cPM.StartTimer 5
    cPM.Pause 0.05, 1

    Debug.Print "ElapsedSeconds(2) = "; cPM.ElapsedSeconds(2)
    Debug.Print "ActiveMethodID    = "; cPM.ActiveMethodID
    Debug.Print "MethodName        = "; cPM.MethodName(cPM.ActiveMethodID)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Expected behavior

The class should fall back to the active method rather than honoring the mismatched explicit method.

That is exactly the kind of permissive behavior non-strict mode allows.

---

# 3. `Get_SystemTimeMs`

## Why it matters

This helper underlies method 4 timing (`timeGetSystemTime` via `MMTIME`).

Unlike some of the pure wrapper helpers, this one checks the API return code.

## Strict mode behavior

If `timeGetSystemTime` fails, the helper raises.

## Non-strict behavior

If the API call fails, it returns `0`.

---

## Why this matters

Method 4 is ultimately API-backed behavior.

If the underlying API fails, strict mode treats that as a real error because the timing source cannot be trusted.

---

# Error numbers currently used by the class

Based on the current implementation, these are the explicit class-level error numbers.

> Note: these are custom offsets from `vbObjectError`.

| Offset | Source | Meaning |
|---:|---|---|
| `+1000` | `Method_NormalizeStart` | Invalid timer method passed to `StartTimer` |
| `+1001` | `Method_NormalizeStart` | QPC requested but unavailable |
| `+1002` | `Method_ResolveElapsed` | `ElapsedSeconds` called before `StartTimer` |
| `+1003` | `Method_ResolveElapsed` | Invalid explicit method passed to `ElapsedSeconds` |
| `+1004` | `Method_ResolveElapsed` | Explicit elapsed method does not match active session method |
| `+1005` | `ElapsedSeconds` | Defensive fallback: resolved method is invalid |
| `+1006` | `Get_SystemTimeMs` | `timeGetSystemTime` failed |

---

# Recommended way to think about these errors

The custom errors fall into three categories.

## Category 1: caller misuse

These are the most common:

- invalid start method
- invalid elapsed method
- elapsed read before session start
- method mismatch inside a session

These usually indicate a bug in calling code.

---

## Category 2: environment/backend availability

For example:

- QPC unavailable

This indicates that the requested timing backend cannot be used as requested.

---

## Category 3: defensive/internal safeguard

For example:

- “resolved method is invalid”

This should normally never happen unless there is an unexpected internal state or logic break.

If you ever see it, treat it seriously.

---

# How to write calling code safely

The cleanest pattern is:

1. create the instance
2. optionally set `StrictMode`
3. start timing
4. read elapsed time
5. always call `ResetEnvironment`
6. use a cleanup path with `On Error`

---

## Recommended safe pattern

```vb
Option Explicit

Public Sub Example_SafePattern_StrictMode()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True

    cPM.StartTimer 5

    Worksheets(1).UsedRange.Calculate

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "ElapsedSeconds = "; ElapsedS
    Debug.Print "ElapsedTime    = "; cPM.ElapsedTime

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

CleanFail:
    Debug.Print "Error Number      = "; Err.Number
    Debug.Print "Error Description = "; Err.Description
    Resume CleanExit

End Sub
```

---

# Why `ResetEnvironment` still matters in error paths

Even when strict mode raises correctly, the object may already have:

- requested timer-resolution changes
- started TW suppression participation

That is why cleanup should still happen in a `CleanExit` path.

The class also calls `ResetEnvironment` from `Class_Terminate`, but explicit cleanup is still the best practice.

---

# Strict mode and `ElapsedTime`

A very important point:

`ElapsedTime()` depends on `ElapsedSeconds()`.

So any strict-mode error that applies to `ElapsedSeconds()` also applies indirectly to `ElapsedTime()`.

For example, this is also invalid in strict mode:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedTime(2)
```

because method `2` does not match the active session method `5`.

---

# Common debugging scenarios

## Scenario 1: “My code raises before I get any timing output”

Check:

```vb
Debug.Print "StrictMode       = "; cPM.StrictMode
Debug.Print "HasActiveSession = "; cPM.HasActiveSession
Debug.Print "ActiveMethodID   = "; cPM.ActiveMethodID
```

Then inspect:

- whether `StartTimer()` was called
- whether the method ID is valid
- whether the explicit elapsed method matches the active method

---

## Scenario 2: “My non-strict code does not behave exactly as I requested”

That may be intentional.

In non-strict mode, the class may normalize or fall back.

Check:

```vb
Debug.Print "ActiveMethodID = "; cPM.ActiveMethodID
Debug.Print "MethodName     = "; cPM.MethodName(cPM.ActiveMethodID)
```

This tells you what backend the class actually ended up using.

---

## Scenario 3: “I want benchmark correctness, not convenience”

Use:

```vb
cPM.StrictMode = True
```

and treat any error as a signal that the benchmark harness should be corrected before trusting results.

---

# Practical comparison: strict vs non-strict

## Strict mode mindset

Strict mode says:

> “Do not let invalid timing usage pass silently.”

This is the right mindset when:

- correctness matters
- you are validating library behavior
- you want benchmark discipline
- you want bugs caught early

---

## Non-strict mode mindset

Non-strict mode says:

> “Recover where recovery has been deliberately defined.”

This is useful when:

- you prefer convenience over fail-fast behavior
- you are writing exploratory code
- you understand and accept the documented fallback rules

---

# Example: side-by-side strict vs non-strict behavior

```vb
Option Explicit

Public Sub Example_StrictVsNonStrict()

    Dim cPM As cPerformanceManager

    On Error GoTo StrictError

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True

    cPM.StartTimer 5
    Debug.Print "Strict call:"
    Debug.Print cPM.ElapsedSeconds(2)

CleanStrict:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If

    Set cPM = New cPerformanceManager
    cPM.StrictMode = False

    cPM.StartTimer 5
    Debug.Print "Non-strict call:"
    Debug.Print cPM.ElapsedSeconds(2)

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

StrictError:
    Debug.Print "Strict-mode error number      = "; Err.Number
    Debug.Print "Strict-mode error description = "; Err.Description
    Err.Clear
    Resume CleanStrict

End Sub
```

---

# What strict mode does **not** do

Strict mode does **not** automatically mean:

- every helper raises on every possible failure
- every environment issue becomes an exception
- every public member is guarded by identical rules

It only affects the places where strict/non-strict behavior has been deliberately coded.

So the right way to understand it is:

- strong in session validation
- explicit in method validation
- explicit in backend-availability handling where coded
- not a universal “raise on everything” switch

---

# Recommended policy for most users

For most users, the best policy is:

## During development and validation

```vb
cPM.StrictMode = True
```

## In production-style convenience code

Use non-strict mode only if you deliberately want the documented fallback behavior and you understand what that means for correctness.

---

# A good testing strategy

When testing your integration, run both kinds of tests:

## Positive-path tests

Verify that valid usage works:

- valid method IDs
- correct session lifecycle
- elapsed reads with matching methods
- cleanup paths

## Negative-path tests

Verify that invalid usage is caught:

- invalid start methods
- elapsed before start
- mismatched method at elapsed read
- invalid explicit elapsed method

That gives you confidence that the class behaves correctly not only when used properly, but also when used incorrectly.

---

# Minimal regression snippets for error handling

## Invalid start method

```vb
cPM.StrictMode = True
cPM.StartTimer 99
```

## Elapsed before start

```vb
cPM.StrictMode = True
Debug.Print cPM.ElapsedSeconds
```

## Method mismatch

```vb
cPM.StrictMode = True
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

## Non-strict fallback

```vb
cPM.StrictMode = False
cPM.StartTimer 99
Debug.Print cPM.ActiveMethodID
```

---

# Best practices summary

## Prefer strict mode when correctness matters

This is the most important recommendation.

## Always clean up in a `CleanExit` path

Call:

```vb
cPM.ResetEnvironment
```

even when errors occur.

## Use `MethodName()` and `ActiveMethodID` in debugging output

That makes error diagnosis much easier.

## Do not mix methods inside one timing session

A timing session is method-bound by design.

## Treat custom class errors as useful signals

They are not noise.
They are the class telling you that the timing contract was violated.

---

# Reference summary

## Enable strict mode

```vb
cPM.StrictMode = True
```

## Enable non-strict mode

```vb
cPM.StrictMode = False
```

## Read strict mode

```vb
Debug.Print cPM.StrictMode
```

## Common strict-mode error sources

- `Method_NormalizeStart`
- `Method_ResolveElapsed`
- `Get_SystemTimeMs`

## Most important strict-mode misuse cases

- invalid method ID
- elapsed read before start
- mismatched elapsed method
- unavailable requested backend
