# Time-Wasters Suppression

This page explains how `cPerformanceManager` manages shared Excel **time-wasters suppression** for benchmark-oriented workflows.

In this class, “time-wasters” refers to Excel `Application` behaviors that often add noise, latency, or unnecessary overhead during performance measurements.

The class exposes a shared control surface for these settings so that multiple `cPerformanceManager` instances can coexist safely without corrupting Excel state.

---

## What belongs to this page

This page focuses on:

- `TW_Turn_OFF`
- `TW_Turn_ON`
- `TW_IsActive`
- `TW_ActiveSessionCount`
- `TW_Enum`

It also explains:

- what “time-wasters” means in this class
- why suppression must be shared rather than instance-local
- how exemption masks work
- how to use TW suppression safely in benchmarks

---

## Why time-wasters suppression exists

In Excel/VBA benchmarking, you often want to measure the cost of a workload itself, not the cost of surrounding host behaviors.

Several `Application` settings can materially affect timing results, for example:

- screen repainting
- event firing
- alert prompts
- recalculation mode changes
- cursor updates

If these remain enabled during a benchmark, the measured elapsed time may include host/UI overhead that is not part of the core operation you want to study.

That is why `cPerformanceManager` includes shared TW suppression support.

---

## What “time-wasters” means here

Within this class, TW stands for a small set of Excel `Application` settings that are often disabled temporarily during benchmarking.

These are represented by the public enum:

```vb
Public Enum TW_Enum
    None = 0
    ScreenUpdating = 1
    EnableEvents = 2
    DisplayAlerts = 4
    Calculation = 8
    Cursor = 16
End Enum
```

These enum values are used as a bitmask so the class can express:

- disable everything
- disable everything except selected items
- combine multiple exemptions in one call

---

# The key design idea: shared suppression

## Why suppression cannot be truly instance-local

Excel `Application` settings are global to the host, not scoped to a single VBA object.

That means if one object changes:

- `Application.ScreenUpdating`
- `Application.EnableEvents`
- `Application.DisplayAlerts`
- calculation behavior
- cursor behavior

the effect is visible across the whole Excel session.

Because of that, a class cannot safely “own” those settings independently in a naive way.

If two instances tried to manage those settings without coordination, they could interfere with each other.

Example problem:

1. instance A disables ScreenUpdating
2. instance B also disables ScreenUpdating
3. instance A finishes and restores ScreenUpdating
4. instance B is still active, but Excel has already been restored incorrectly

That is exactly the problem the shared TW model is designed to avoid.

---

## How `cPerformanceManager` solves this

The class does **not** directly manage the full TW state in isolation.

Instead, it participates in a **shared module-level TW manager** through procedures such as:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

Each `cPerformanceManager` instance registers its own participation using a per-instance key.

This allows the shared manager to:

- track all active TW sessions
- aggregate requested disable/exemption masks
- restore state only when it is actually safe to do so
- keep overlapping instances consistent

---

# `TW_Enum`

## Purpose

`TW_Enum` defines the bitmask flags used to exempt specific Excel settings from suppression.

## Members

```vb
None = 0
ScreenUpdating = 1
EnableEvents = 2
DisplayAlerts = 4
Calculation = 8
Cursor = 16
```

## Why a bitmask is used

A bitmask lets you combine multiple enum values in a single expression.

Example:

```vb
TW_Enum.ScreenUpdating Or TW_Enum.EnableEvents
```

This means:

- keep `ScreenUpdating` enabled
- keep `EnableEvents` enabled
- allow the other supported TW settings to be suppressed

---

## Example: no exemptions

```vb
cPM.TW_Turn_OFF
```

Meaning:

- suppress all supported TW settings

---

## Example: preserve two settings

```vb
cPM.TW_Turn_OFF TW_Enum.ScreenUpdating Or TW_Enum.EnableEvents
```

Meaning:

- keep `ScreenUpdating` ON
- keep `EnableEvents` ON
- suppress the rest where supported by the shared manager

---

# `TW_Turn_OFF`

## Purpose

Starts or updates this instance’s participation in shared time-wasters suppression.

## Signature

```vb
cPM.TW_Turn_OFF [Except]
```

### Parameter

#### `Except` As `TW_Enum` (Optional)

Bitmask of settings that this instance does **not** want disabled.

Default:

```vb
TW_Enum.None
```

That means “disable all supported TW settings.”

---

## What `TW_Turn_OFF` really does

Despite the name, the routine does **not** simply flip local flags inside the class.

Instead, it:

1. stores this instance’s exemption mask
2. registers or updates this instance in the shared TW manager
3. marks the instance as actively participating in shared suppression

So the real effect is:

- “this instance is now participating in shared TW suppression”
- “this instance wants these specific exemptions”

---

## Basic example: disable all supported time-wasters

```vb
Option Explicit

Public Sub Example_TimeWasters_Basic()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    'Disable all supported TW settings for this shared session.
    cPM.TW_Turn_OFF

    cPM.StartTimer 5

    Range("A1:A50000").Formula = "=ROW()"

    Debug.Print "Elapsed seconds with TW off: " & cPM.ElapsedSeconds

    cPM.TW_Turn_ON
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Example: disable most settings but keep some exceptions

```vb
Option Explicit

Public Sub Example_TimeWasters_WithExceptions()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    'Keep ScreenUpdating and EnableEvents ON.
    cPM.TW_Turn_OFF TW_Enum.ScreenUpdating Or TW_Enum.EnableEvents

    cPM.StartTimer 5

    Application.CalculateFull

    Debug.Print cPM.ElapsedTime

    cPM.TW_Turn_ON
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Example: update an already active TW session

`TW_Turn_OFF` is designed to be effectively idempotent at the instance level.

That means a second call updates the mask instead of creating a broken duplicate local state.

```vb
Option Explicit

Public Sub Example_TimeWasters_UpdateMask()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    'First: disable all supported settings.
    cPM.TW_Turn_OFF

    'Later: revise the effective exemptions for this instance.
    cPM.TW_Turn_OFF TW_Enum.ScreenUpdating Or TW_Enum.DisplayAlerts

    cPM.StartTimer 5
    Range("A1:A10000").Value = 1

    Debug.Print cPM.ElapsedSeconds

    cPM.TW_Turn_ON
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# `TW_Turn_ON`

## Purpose

Ends this instance’s participation in shared TW suppression.

## Signature

```vb
cPM.TW_Turn_ON
```

## What `TW_Turn_ON` really does

This routine does **not** directly “restore all Excel settings now” in a naive sense.

Instead, it:

1. checks whether this instance is active
2. removes this instance from the shared TW manager
3. clears this instance’s local TW state

The shared manager then decides the correct resulting effective Excel state based on whether other active TW participants still exist.

---

## Example: normal TW lifecycle

```vb
Option Explicit

Public Sub Example_TW_Lifecycle()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    Debug.Print "TW active for this instance: "; cPM.TW_IsActive

    cPM.StartTimer 5
    Range("A1:A20000").Formula = "=ROW()"
    Debug.Print cPM.ElapsedTime

    cPM.TW_Turn_ON
    Debug.Print "TW active for this instance: "; cPM.TW_IsActive

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## Idempotent behavior

If the instance is not active, `TW_Turn_ON` does nothing.

That means this is safe:

```vb
cPM.TW_Turn_ON
cPM.TW_Turn_ON
```

The second call is a no-op.

---

# `TW_IsActive`

## Purpose

Reports whether the current `cPerformanceManager` instance is actively participating in the shared TW suppression model.

## Signature

```vb
cPM.TW_IsActive
```

## Return type

```vb
Boolean
```

## Meaning

- `True` → this instance is currently registered in shared TW suppression
- `False` → this instance is not currently registered

---

# `TW_ActiveSessionCount`

## Purpose

Returns the total number of active shared TW sessions across all participating instances.

## Signature

```vb
cPM.TW_ActiveSessionCount
```

## Return type

```vb
Long
```

## Example

```vb
Option Explicit

Public Sub Example_TW_ActiveSessionCount()

    Dim cPM_A As cPerformanceManager
    Dim cPM_B As cPerformanceManager

    Set cPM_A = New cPerformanceManager
    Set cPM_B = New cPerformanceManager

    Debug.Print "Initial count: "; cPM_A.TW_ActiveSessionCount

    cPM_A.TW_Turn_OFF
    Debug.Print "After A starts: "; cPM_A.TW_ActiveSessionCount

    cPM_B.TW_Turn_OFF
    Debug.Print "After B starts: "; cPM_A.TW_ActiveSessionCount

    cPM_A.TW_Turn_ON
    Debug.Print "After A ends  : "; cPM_A.TW_ActiveSessionCount

    cPM_B.TW_Turn_ON
    Debug.Print "After B ends  : "; cPM_A.TW_ActiveSessionCount

    cPM_A.ResetEnvironment
    cPM_B.ResetEnvironment

    Set cPM_A = Nothing
    Set cPM_B = Nothing

End Sub
```

---

# Recommended benchmark pattern

```vb
Option Explicit

Public Sub Example_TimeWasters_Recommended()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    cPM.StartTimer 5

    Range("A1:A50000").Formula = "=ROW()"

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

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

# Interaction with `ResetEnvironment`

`ResetEnvironment` can also end this instance’s active TW session if one exists.

That means this is valid:

```vb
cPM.TW_Turn_OFF
'... do work ...
cPM.ResetEnvironment
```

In practice:

- `TW_Turn_ON` is the TW-specific teardown surface
- `ResetEnvironment` is the general cleanup surface that also handles TW teardown

---

# Interaction with overlapping instances

This is the most important conceptual point in the whole TW design.

## Example scenario

### Step 1

Instance A begins shared TW suppression:

```vb
cPM_A.TW_Turn_OFF
```

### Step 2

Instance B also begins shared TW suppression:

```vb
cPM_B.TW_Turn_OFF
```

### Step 3

Instance A ends its session:

```vb
cPM_A.TW_Turn_ON
```

At this point, Excel should **not necessarily** be restored fully, because instance B is still active.

### Step 4

Instance B ends its session:

```vb
cPM_B.TW_Turn_ON
```

Only now is full restoration potentially appropriate.

---

# Common mistakes

## 1. Assuming TW suppression is local to the object

It is not. The underlying Excel settings are global.

## 2. Forgetting supporting TW module import

If your class uses:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

then the corresponding supporting module must be present in the VBA project.

## 3. Forgetting cleanup

Better pattern:

```vb
Dim cPM As cPerformanceManager
Set cPM = New cPerformanceManager

cPM.TW_Turn_OFF
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds

cPM.ResetEnvironment
Set cPM = Nothing
```

## 4. Assuming `TW_Turn_ON` always restores everything immediately

It restores this instance’s participation, not necessarily the whole Excel environment immediately.

---

# Full example: TW suppression with exceptions and cleanup

```vb
Option Explicit

Public Sub Example_TimeWasters_Full()

    Dim cPM       As cPerformanceManager
    Dim ElapsedS  As Double

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    'Keep events enabled, suppress the rest where supported.
    cPM.TW_Turn_OFF TW_Enum.EnableEvents

    Debug.Print "TW active          : "; cPM.TW_IsActive
    Debug.Print "Global TW sessions : "; cPM.TW_ActiveSessionCount

    cPM.StartTimer 5

    Range("A1:A50000").Formula = "=ROW()"

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Method             : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Elapsed seconds    : "; Format$(ElapsedS, "0.000000000")
    Debug.Print "Elapsed text       : "; cPM.ElapsedTime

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

## Start or update shared TW suppression

```vb
cPM.TW_Turn_OFF [Except]
```

## End this instance’s shared TW participation

```vb
cPM.TW_Turn_ON
```

## Check whether this instance is active

```vb
cPM.TW_IsActive
```

## Check the global active shared-session count

```vb
cPM.TW_ActiveSessionCount
```

## Build exemption masks

```vb
TW_Enum.ScreenUpdating
TW_Enum.EnableEvents
TW_Enum.DisplayAlerts
TW_Enum.Calculation
TW_Enum.Cursor
```

Combine with:

```vb
Or
```

Example:

```vb
TW_Enum.ScreenUpdating Or TW_Enum.EnableEvents
```
