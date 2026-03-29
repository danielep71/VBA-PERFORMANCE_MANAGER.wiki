# Testing and Validation

This page explains how to test and validate `cPerformanceManager` after import.

The class exposes multiple timing backends, session-bound validation logic, diagnostics, pause helpers, and shared TW control through its required companion module.
A good validation approach therefore needs more than a single smoke test.

This page covers:

- what should be validated
- how to structure tests
- compile checks
- smoke tests
- functional tests
- regression tests
- strict-mode validation
- TW behavior checks
- practical test design guidance

---

# Testing goals

When testing `cPerformanceManager`, you usually want to answer five questions:

1. Does the project compile cleanly?
2. Does the class instantiate correctly?
3. Do the core timing paths behave sensibly?
4. Do invalid usage patterns fail or fall back as designed?
5. Do environment-management features clean up correctly?

Those five questions define the test surface.

---

# Start with a compile check

Before running any tests, make sure the project compiles.

## Compile steps

1. Open the VBA editor with `ALT + F11`.
2. Select the target VBA project.
3. Use **Debug > Compile VBAProject**.
4. Repeat until the compile command is disabled or no errors remain.

## What compile success means

Compile success tells you that:

- the class imports correctly
- the companion module imports correctly
- API declarations are structurally valid for your host
- required procedures and modules are present
- names are consistent
- there are no syntax-level issues remaining

## Common compile failures

Typical causes include:

- missing `M_cPM_TimeWasters.bas`
- missing shared TW manager procedures
- a manually edited declaration branch
- a renamed procedure that left stale references behind
- inconsistent comments versus code during refactoring

Compile first.
Runtime testing comes second.

---

# Recommended test layers

A good validation process usually progresses in layers.

## Layer 1: Smoke test

Verify that the class can be instantiated and can measure a simple elapsed interval.

## Layer 2: Core functional test

Verify that the principal members behave sensibly:

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`
- `ActiveMethodID`
- `HasActiveSession`
- `MethodName`

## Layer 3: Method coverage test

Verify that methods `1..6` all behave sensibly in your environment.

## Layer 4: Validation behavior test

Verify strict-mode and non-strict-mode behavior.

## Layer 5: Diagnostics test

Verify that diagnostic properties return sensible outputs.

## Layer 6: Shared TW test

Verify shared TW behavior, overlapping-session behavior, and explicit cleanup.

---

# Smoke test

The first runtime test should be as small as possible.

## Code

```vb
Option Explicit

Public Sub Test_Smoke_BasicTiming()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5
    cPM.Pause 0.05, 1
    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Smoke elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Expected result

You should see:

- no runtime error
- a positive elapsed time
- an elapsed time roughly consistent with the pause duration

This does **not** prove the class is fully validated.
It only proves the first timing path is alive.

---

# Core functional validation

Next, validate the most important session-bound surfaces.

## Code

```vb
Option Explicit

Public Sub Test_CoreAPI_BasicSession()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Assert cPM.HasActiveSession = False

    cPM.StartTimer 5

    Debug.Assert cPM.HasActiveSession = True
    Debug.Assert cPM.ActiveMethodID = 5
    Debug.Assert cPM.MethodName(cPM.ActiveMethodID) = "QPC"

    cPM.Pause 0.05, 1

    Debug.Assert cPM.ElapsedSeconds > 0#
    Debug.Assert cPM.T1 <> 0#
    Debug.Assert cPM.T2 <> 0#
    Debug.Assert cPM.ET >= 0#

    Debug.Print cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Validate all supported timer methods

You should verify that each available method can start and read elapsed time without obvious failure.

## Code

```vb
Option Explicit

Public Sub Test_AllMethods_Smoke()

    Dim cPM         As cPerformanceManager
    Dim iMethod     As Integer
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    For iMethod = 1 To 6

        cPM.StartTimer iMethod
        cPM.Pause 0.02, 1
        ElapsedS = cPM.ElapsedSeconds

        Debug.Assert ElapsedS >= 0#
        Debug.Print iMethod, cPM.MethodName(iMethod), Format$(ElapsedS, "0.000000000")

    Next iMethod

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Practical note

Method quality differs by backend.
This test checks liveliness and basic sanity, not identical precision characteristics.

---

# Strict-mode validation

You should verify that strict mode raises errors for invalid usage.

## Code

```vb
Option Explicit

Public Sub Test_StrictMode_MethodMismatch()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True

    cPM.StartTimer 5

    On Error Resume Next

    Debug.Print cPM.ElapsedSeconds(2)

    Debug.Assert Err.Number <> 0
    Debug.Print "Strict-mode error:", Err.Number, Err.Description

    Err.Clear
    On Error GoTo 0

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Also validate

- calling `ElapsedSeconds` before `StartTimer`
- invalid method IDs
- QPC request behavior when unavailable in your environment

---

# Non-strict-mode validation

In non-strict mode, invalid requests should fall back where documented.

## Code

```vb
Option Explicit

Public Sub Test_NonStrictMode_Fallback()

    Dim cPM As cPerformanceManager
    Dim ElapsedS As Double

    Set cPM = New cPerformanceManager
    cPM.StrictMode = False

    cPM.StartTimer 5
    cPM.Pause 0.02, 1

    ElapsedS = cPM.ElapsedSeconds(2)

    Debug.Assert ElapsedS >= 0#
    Debug.Print "Fallback elapsed:", Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Diagnostics validation

Verify that diagnostic members return sensible text or numeric values.

## Code

```vb
Option Explicit

Public Sub Test_Diagnostics()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Print cPM.Get_SystemTickInterval
    Debug.Print cPM.QPC_Get_SystemTickInterval
    Debug.Print cPM.QPC_FrequencyPerSecond
    Debug.Print cPM.QPC_FrequencyPerSecond_Value
    Debug.Print cPM.OverheadMeasurement_Text(5)

    Debug.Assert cPM.QPC_FrequencyPerSecond_Value >= 0#

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

# Shared TW validation

Shared TW control is part of the current project design and should be tested explicitly.

## What to verify

You want to verify that:

- TW activation marks the instance active
- shared-session counts increase and decrease correctly
- TW cleanup leaves the manager in a clean idle state
- overlapping instances behave coherently
- the final active session restores the baseline

## Single-instance TW test

```vb
Option Explicit

Public Sub Test_TW_SingleInstance()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Assert cPM.TW_IsActive = False
    Debug.Assert cPM.TW_ActiveSessionCount = 0

    cPM.TW_Turn_OFF

    Debug.Assert cPM.TW_IsActive = True
    Debug.Assert cPM.TW_ActiveSessionCount >= 1

    cPM.TW_Turn_ON

    Debug.Assert cPM.TW_IsActive = False
    Debug.Assert cPM.TW_ActiveSessionCount = 0

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## Overlapping-instance TW regression test

```vb
Option Explicit

Public Sub Test_TW_OverlappingInstances()

    Dim cPM1 As cPerformanceManager
    Dim cPM2 As cPerformanceManager

    Set cPM1 = New cPerformanceManager
    Set cPM2 = New cPerformanceManager

    cPM1.TW_Turn_OFF
    Debug.Assert cPM1.TW_IsActive = True
    Debug.Assert cPM1.TW_ActiveSessionCount = 1

    cPM2.TW_Turn_OFF TW_Enum.ScreenUpdating
    Debug.Assert cPM2.TW_IsActive = True
    Debug.Assert cPM2.TW_ActiveSessionCount = 2

    cPM1.TW_Turn_ON
    Debug.Assert cPM2.TW_ActiveSessionCount = 1

    cPM2.TW_Turn_ON
    Debug.Assert cPM2.TW_ActiveSessionCount = 0

    cPM1.ResetEnvironment
    cPM2.ResetEnvironment

    Set cPM1 = Nothing
    Set cPM2 = Nothing

End Sub
```

---

# Cleanup validation

The cleanup contract matters just as much as measurement correctness.

## Things to verify

- `ResetEnvironment` can be called repeatedly without breaking state
- `TW_Turn_ON` is safe when the instance is not active
- object teardown does not leave obvious residual TW state
- method `3` cleanup does not leave timer-resolution state unbalanced in ordinary flows

---

# Recommended regression set

A solid regression module should include tests for:

- basic instantiation
- default QPC timing
- all six timing methods
- `ElapsedTime` formatting path
- strict-mode error behavior
- non-strict fallback behavior
- state-inspection surfaces (`T1`, `T2`, `ET`)
- diagnostics members
- single-instance TW lifecycle
- overlapping TW sessions
- cleanup/idempotence patterns

---

# What success looks like

A healthy validation run means:

- the project compiles
- the class instantiates
- elapsed values are nonnegative and sensible
- strict mode rejects invalid usage
- non-strict mode falls back as documented
- shared TW behavior is coherent
- cleanup leaves the project in a stable state

That combination is much stronger than a simple “it ran once” check.
