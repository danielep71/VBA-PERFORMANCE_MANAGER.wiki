# State Inspection and Debugging

This page explains how to inspect the internal state of `cPerformanceManager` during and after a timing session.

These members are especially useful when you want to:

- verify that a session started correctly
- confirm which timing backend is active
- inspect raw timestamps
- compare formatted and numeric elapsed results
- debug method mismatches and session-lifecycle problems
- understand what the class has cached internally

This page focuses on the following public inspection surfaces:

- `HasActiveSession`
- `ActiveMethodID`
- `MethodName()`
- `T1`
- `T2`
- `ET`

It also shows how to use these members together in practical debugging patterns.

---

## Why this page matters

Most users interact with `cPerformanceManager` through the core timing API:

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`

That is enough for ordinary use.

However, when you are validating behavior, writing tests, or troubleshooting unexpected results, it is often helpful to inspect the class state directly.

That is the purpose of the state-inspection members.

They let you look at:

- whether a session exists
- which backend is bound to it
- what raw start value was captured
- what raw end value was captured
- what elapsed value was last computed

In other words, they turn the class from a black box into something you can inspect and verify.

---

# What belongs to this page

This page covers:

- session-state inspection
- method-state inspection
- raw timestamp inspection
- cached elapsed-value inspection
- debugging patterns based on those members

This page does **not** fully cover:

- strict mode semantics in depth
- TW suppression behavior
- benchmark methodology

Those topics belong to their own dedicated pages.

---

# The inspection model at a glance

The class internally keeps track of:

- whether a timer session is currently active
- which method that session is using
- the last captured start timestamp
- the last captured end timestamp
- the last computed elapsed time

You can inspect those through these members:

| Member | Type | Meaning |
|---|---:|---|
| `HasActiveSession` | `Boolean` | Whether `StartTimer()` has established an active timing session |
| `ActiveMethodID` | `Integer` | The currently bound method ID for the active session |
| `MethodName(Idx)` | `String` | Human-readable label for a method ID |
| `T1` | `Double` | Last raw start timestamp |
| `T2` | `Double` | Last raw end timestamp |
| `ET` | `Double` | Last computed elapsed time in seconds |

---

# `HasActiveSession`

## Purpose

Indicates whether a timing session has been established by `StartTimer()`.

## Signature

```vb
cPM.HasActiveSession
```

## Return type

```vb
Boolean
```

## Meaning

- `True` means `StartTimer()` has already created an active session
- `False` means no active session has been established yet

---

## Why this is useful

This is the first thing to inspect when timing behavior looks wrong.

For example, if `ElapsedSeconds()` raises an error in strict mode, a likely cause is that no session exists yet.

`HasActiveSession` gives you a quick way to confirm that.

---

## Example

```vb
Option Explicit

Public Sub Example_HasActiveSession()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Print "Before StartTimer: "; cPM.HasActiveSession

    cPM.StartTimer 5

    Debug.Print "After StartTimer : "; cPM.HasActiveSession

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Expected result

You should see something like:

```text
Before StartTimer: False
After StartTimer : True
```

---

## Important note

`HasActiveSession = True` means a session has been established.

It does **not** mean that elapsed time has already been computed.

That distinction matters because `T2` and `ET` are only updated when elapsed-time evaluation occurs.

---

# `ActiveMethodID`

## Purpose

Returns the method ID bound to the currently active timing session.

## Signature

```vb
cPM.ActiveMethodID
```

## Return type

```vb
Integer
```

## Meaning

The value is expected to be one of:

- `1` = `Timer`
- `2` = `GetTickCount`
- `3` = `timeGetTime`
- `4` = `timeGetSystemTime`
- `5` = `QPC`
- `6` = `Now()`

---

## Why this is useful

This property lets you confirm what backend is actually active after `StartTimer()`.

That is important because:

- the caller may have requested a method explicitly
- the class may have normalized the requested method
- a fallback may have happened in non-strict mode
- diagnostics should usually report both ID and method name

---

## Example

```vb
Option Explicit

Public Sub Example_ActiveMethodID()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Debug.Print "ActiveMethodID = "; cPM.ActiveMethodID

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Best practice

In diagnostic output, pair `ActiveMethodID` with `MethodName()`.

For example:

```vb
Debug.Print "Method ID   : "; cPM.ActiveMethodID
Debug.Print "Method Name : "; cPM.MethodName(cPM.ActiveMethodID)
```

That makes logs much easier to interpret.

---

# `MethodName()`

## Purpose

Maps a numeric timing-method ID to a readable backend label.

## Signature

```vb
cPM.MethodName(Idx)
```

## Parameter

### `Idx` As `Integer`

Method ID in the range `1` to `6`.

## Return type

```vb
String
```

## Behavior

- returns the matching method label when the ID is valid
- returns `vbNullString` when the ID is out of range

---

## Why this is useful

Method IDs are compact but not very readable in logs.

`MethodName()` makes debug output clearer and easier to scan, especially when you are comparing results across multiple methods.

---

## Example

```vb
Option Explicit

Public Sub Example_MethodName()

    Dim cPM As cPerformanceManager
    Dim i   As Integer

    Set cPM = New cPerformanceManager

    For i = 1 To 6
        Debug.Print i, cPM.MethodName(i)
    Next i

    Debug.Print "Invalid index result = [" & cPM.MethodName(99) & "]"

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Expected result

You should see readable mappings such as:

```text
1    Timer
2    GetTickCount
3    timeGetTime
4    timeGetSystemTime
5    QPC
6    Now()
```

The invalid index should return an empty string.

---

# `T1`

## Purpose

Returns the last captured raw start timestamp for the active or most recent timing session.

## Signature

```vb
cPM.T1
```

## Return type

```vb
Double
```

---

## What `T1` really means

`T1` is the raw start capture exactly as the class stored it.

It is **not** already an elapsed time.

It is the starting timestamp for the current or most recent session.

---

## Backend-dependent meaning of `T1`

The meaning of `T1` depends on the active timing method:

- Method 1: seconds since midnight
- Method 2: seconds since boot
- Method 3: seconds since boot
- Method 4: seconds from a millisecond source
- Method 5: raw QPC ticks stored as `CDbl(m_qpcStart)`
- Method 6: `Now() * 86400` as stored by the class

This is very important.

`T1` is intentionally a raw inspection surface, not a normalized “always comparable” value across all methods.

---

## Example

```vb
Option Explicit

Public Sub Example_T1()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Debug.Print "Method ID   : "; cPM.ActiveMethodID
    Debug.Print "Method Name : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "T1          : "; cPM.T1

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## When `T1` is most useful

Use `T1` when you want to confirm:

- that the start capture actually occurred
- that `StartTimer()` updated state
- that QPC is storing a large raw tick value as expected
- that aligned-start logic changed the capture point

---

# `T2`

## Purpose

Returns the last captured raw end timestamp for the most recent elapsed-time evaluation.

## Signature

```vb
cPM.T2
```

## Return type

```vb
Double
```

---

## What `T2` really means

`T2` is the raw end capture used when elapsed time was last evaluated.

It is updated when `ElapsedSeconds()` runs, and therefore also when `ElapsedTime()` runs.

If you have started a session but have not yet read elapsed time, `T2` may still be:

- `0`
- or a prior value
- or the reset value established by the class lifecycle

---

## Backend-dependent meaning of `T2`

Just like `T1`, the meaning depends on the timing method:

- methods 1, 2, 3, 4, 6 → stored in seconds
- method 5 → stored as raw QPC ticks coerced to `Double`

---

## Example

```vb
Option Explicit

Public Sub Example_T2()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Debug.Print "Before ElapsedSeconds"
    Debug.Print "T1 = "; cPM.T1
    Debug.Print "T2 = "; cPM.T2

    cPM.Pause 0.05, 1

    Debug.Print "ElapsedSeconds = "; cPM.ElapsedSeconds

    Debug.Print "After ElapsedSeconds"
    Debug.Print "T1 = "; cPM.T1
    Debug.Print "T2 = "; cPM.T2

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Expected interpretation

Before `ElapsedSeconds()` runs:

- `T1` should already reflect the start capture
- `T2` may still be reset or stale

After `ElapsedSeconds()` runs:

- `T2` should now reflect the end capture used for the elapsed calculation

---

# `ET`

## Purpose

Returns the last computed elapsed time in seconds.

## Signature

```vb
cPM.ET
```

## Return type

```vb
Double
```

---

## What `ET` really means

`ET` is a cached inspection surface for the last elapsed calculation.

It is **not** an independent timing engine.

It simply exposes the last value computed by `ElapsedSeconds()` and reused by `ElapsedTime()`.

---

## Why this is useful

`ET` is helpful when you want to inspect the last computed value without recomputing anything immediately.

This can be useful in:

- regression tests
- diagnostic printouts
- code that wants to inspect the cached numeric value after a formatted read
- debugging whether elapsed-time computation happened at all

---

## Example

```vb
Option Explicit

Public Sub Example_ET()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5
    cPM.Pause 0.05, 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "ElapsedSeconds return value = "; ElapsedS
    Debug.Print "ET cached value            = "; cPM.ET

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Expected result

The value returned by `ElapsedSeconds` and the value in `ET` should match for that most recent evaluation.

---

# Relationship between `T1`, `T2`, and `ET`

These three members are easiest to understand together:

- `T1` = raw start capture
- `T2` = raw end capture
- `ET` = computed elapsed seconds

So conceptually:

```text
StartTimer()     -> populates T1
ElapsedSeconds() -> populates T2 and ET
ElapsedTime()    -> also triggers elapsed evaluation and therefore updates T2 and ET
```

---

## Practical example

```vb
Option Explicit

Public Sub Example_T1_T2_ET_Together()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Debug.Print "Immediately after StartTimer"
    Debug.Print "T1 = "; cPM.T1
    Debug.Print "T2 = "; cPM.T2
    Debug.Print "ET = "; cPM.ET

    cPM.Pause 0.05, 1

    Debug.Print "ElapsedSeconds = "; cPM.ElapsedSeconds

    Debug.Print "After elapsed evaluation"
    Debug.Print "T1 = "; cPM.T1
    Debug.Print "T2 = "; cPM.T2
    Debug.Print "ET = "; cPM.ET

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# The most important debugging pattern

When something looks wrong, inspect the state in this order:

## 1. Check whether a session exists

```vb
Debug.Print cPM.HasActiveSession
```

If this is `False`, the timing problem may simply be that `StartTimer()` was never called.

---

## 2. Check which method is active

```vb
Debug.Print cPM.ActiveMethodID
Debug.Print cPM.MethodName(cPM.ActiveMethodID)
```

This confirms which backend is actually bound to the current session.

---

## 3. Check whether a start capture happened

```vb
Debug.Print cPM.T1
```

If `T1` still looks like a reset value, the session start may not have been established correctly.

---

## 4. Check whether elapsed evaluation happened

```vb
Debug.Print cPM.T2
Debug.Print cPM.ET
```

If these still look unchanged, you may not yet have called `ElapsedSeconds()` or `ElapsedTime()`.

---

# Practical debugging scenarios

## Scenario 1: “ElapsedSeconds raised an error”

Check:

```vb
Debug.Print "HasActiveSession = "; cPM.HasActiveSession
Debug.Print "ActiveMethodID   = "; cPM.ActiveMethodID
```

Likely causes include:

- `StartTimer()` was never called
- you called `ElapsedSeconds()` with a mismatched explicit method
- strict mode is enabled and validation failed

---

## Scenario 2: “I want to verify that QPC is really being used”

Check:

```vb
Debug.Print "Method ID   = "; cPM.ActiveMethodID
Debug.Print "Method Name = "; cPM.MethodName(cPM.ActiveMethodID)
Debug.Print "T1          = "; cPM.T1
```

When method 5 is active, `MethodName` should report `QPC`, and `T1` should look like a large raw tick value.

---

## Scenario 3: “I want to know whether elapsed time was already computed”

Check:

```vb
Debug.Print "T2 = "; cPM.T2
Debug.Print "ET = "; cPM.ET
```

If they are still at reset-like values, elapsed evaluation may not have happened yet.

---

## Scenario 4: “I want to compare raw and formatted timing surfaces”

```vb
Option Explicit

Public Sub Example_RawVsFormatted()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5
    cPM.Pause 0.05, 1

    Debug.Print "ElapsedSeconds = "; cPM.ElapsedSeconds
    Debug.Print "ET             = "; cPM.ET
    Debug.Print "ElapsedTime    = "; cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

This helps verify that:

- the numeric surface is sensible
- the cache is updated
- the formatted presentation is consistent with the numeric result

---

# Inspection example: one complete state dump

This is one of the best small diagnostic routines to keep in a test module.

```vb
Option Explicit

Public Sub Example_StateDump()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Print String$(70, "-")
    Debug.Print "Initial state"
    Debug.Print "HasActiveSession = "; cPM.HasActiveSession
    Debug.Print "ActiveMethodID   = "; cPM.ActiveMethodID
    Debug.Print "MethodName       = [" & cPM.MethodName(cPM.ActiveMethodID) & "]"
    Debug.Print "T1               = "; cPM.T1
    Debug.Print "T2               = "; cPM.T2
    Debug.Print "ET               = "; cPM.ET

    cPM.StartTimer 5

    Debug.Print String$(70, "-")
    Debug.Print "After StartTimer"
    Debug.Print "HasActiveSession = "; cPM.HasActiveSession
    Debug.Print "ActiveMethodID   = "; cPM.ActiveMethodID
    Debug.Print "MethodName       = "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "T1               = "; cPM.T1
    Debug.Print "T2               = "; cPM.T2
    Debug.Print "ET               = "; cPM.ET

    cPM.Pause 0.05, 1
    Call cPM.ElapsedSeconds

    Debug.Print String$(70, "-")
    Debug.Print "After ElapsedSeconds"
    Debug.Print "HasActiveSession = "; cPM.HasActiveSession
    Debug.Print "ActiveMethodID   = "; cPM.ActiveMethodID
    Debug.Print "MethodName       = "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "T1               = "; cPM.T1
    Debug.Print "T2               = "; cPM.T2
    Debug.Print "ET               = "; cPM.ET
    Debug.Print "ElapsedTime      = "; cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# A note about raw values

One of the most common mistakes is to treat `T1` or `T2` as if they always have the same physical meaning across all methods.

They do not.

For example:

- under method 5, `T1` and `T2` are raw QPC tick values
- under method 1, they are wall-clock-like seconds since midnight
- under methods 2, 3, and 4, they are seconds derived from counter-like sources

So when debugging raw timestamps, always inspect them together with:

- `ActiveMethodID`
- `MethodName()`

That gives the raw numbers the correct context.

---

# Common mistakes

## 1. Expecting `T2` to update immediately after `StartTimer()`

It does not.

`T2` is an end-capture surface, so it is updated only when elapsed time is evaluated.

---

## 2. Treating `ET` as a fresh calculation

`ET` is a cached value, not an independent measurement.

If you need a fresh numeric result, call:

```vb
cPM.ElapsedSeconds
```

---

## 3. Ignoring method context when reading `T1` and `T2`

Always pair raw timestamp inspection with:

```vb
cPM.ActiveMethodID
cPM.MethodName(cPM.ActiveMethodID)
```

---

## 4. Forgetting that strict mode can affect debugging flow

If strict mode is enabled, inspection-related debugging often happens alongside validation errors.

For example:

- calling `ElapsedSeconds()` before `StartTimer()`
- passing an explicit method that does not match the active one

This page focuses on state inspection, but those behaviors are explained more fully in the Strict Mode page.

---

# Recommended diagnostic pattern

For debugging or regression work, the safest pattern is:

```vb
Option Explicit

Public Sub Example_DebugPattern()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    Debug.Print "Before StartTimer"
    Debug.Print "HasActiveSession = "; cPM.HasActiveSession

    cPM.StartTimer 5

    Debug.Print "After StartTimer"
    Debug.Print "ActiveMethodID   = "; cPM.ActiveMethodID
    Debug.Print "MethodName       = "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "T1               = "; cPM.T1

    cPM.Pause 0.05, 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "After ElapsedSeconds"
    Debug.Print "T2               = "; cPM.T2
    Debug.Print "ET               = "; cPM.ET
    Debug.Print "ElapsedSeconds   = "; ElapsedS
    Debug.Print "ElapsedTime      = "; cPM.ElapsedTime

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

# Reference summary

## Check whether a session exists

```vb
cPM.HasActiveSession
```

## Check which method is active

```vb
cPM.ActiveMethodID
```

## Convert a method ID to a readable label

```vb
cPM.MethodName(Idx)
```

## Inspect the raw start capture

```vb
cPM.T1
```

## Inspect the raw end capture

```vb
cPM.T2
```

## Inspect the cached elapsed value

```vb
cPM.ET
```

