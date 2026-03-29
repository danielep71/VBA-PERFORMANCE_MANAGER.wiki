# Testing and Validation

This page explains how to test and validate `cPerformanceManager` after import.

The class exposes multiple timing backends, session-bound validation logic, diagnostics, pause helpers, and optional shared TW control.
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
5. Do optional environment-management features clean up correctly?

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
- API declarations are structurally valid for your host
- required procedures and modules are present
- names are consistent
- there are no syntax-level issues remaining

## Common compile failures

Typical causes include:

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

## Layer 6: TW/environment test

Verify optional shared TW behavior and explicit cleanup.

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

## What this validates

- session starts correctly
- session state becomes active
- method ID is bound correctly
- method-name mapping works
- elapsed-time values are populated
- raw/cached inspection values update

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

        Debug.Print "Method " & iMethod & _
                    " - " & cPM.MethodName(iMethod) & _
                    " - " & Format$(ElapsedS, "0.000000000")

        Debug.Assert ElapsedS >= 0#

    Next iMethod

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- each method can enter a session
- elapsed time can be read
- the result is non-negative
- the method-name table is aligned with the numeric IDs

## Important note

“Works” here means “works sensibly enough to produce a non-negative elapsed value.”
This is a validation step, not a claim that all methods are equally good benchmarking choices.

---

# Validate session-bound enforcement in strict mode

Strict mode should raise when the class is misused.

## Code

```vb
Option Explicit

Public Sub Test_StrictMode_MismatchedMethodRaises()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True

    cPM.StartTimer 5

    On Error Resume Next
    Debug.Print cPM.ElapsedSeconds(2)

    Debug.Assert Err.Number <> 0

    If Err.Number <> 0 Then
        Debug.Print "Expected error: " & Err.Number & " - " & Err.Description
        Err.Clear
    End If

    On Error GoTo 0

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- strict mode is active
- explicit method mismatch is not silently accepted
- the class enforces session integrity

---

# Validate elapsed-before-start behavior

Calling `ElapsedSeconds` before `StartTimer` should be treated as invalid in strict mode.

## Code

```vb
Option Explicit

Public Sub Test_StrictMode_ElapsedBeforeStartRaises()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True

    On Error Resume Next
    Debug.Print cPM.ElapsedSeconds

    Debug.Assert Err.Number <> 0

    If Err.Number <> 0 Then
        Debug.Print "Expected error: " & Err.Number & " - " & Err.Description
        Err.Clear
    End If

    On Error GoTo 0

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- session-bound timing is enforced
- benchmark misuse fails fast in strict mode

---

# Validate non-strict fallback behavior

Non-strict mode should not behave exactly the same as strict mode.

It should use the documented fallback paths where defined.

## Code

```vb
Option Explicit

Public Sub Test_NonStrictMode_FallbackBehavior()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager
    cPM.StrictMode = False

    cPM.StartTimer 5
    cPM.Pause 0.02, 1

    ElapsedS = cPM.ElapsedSeconds(2)

    Debug.Assert ElapsedS >= 0#
    Debug.Print "Fallback elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- non-strict mode is actually in effect
- the class uses the documented fallback behavior instead of failing fast

---

# Validate method-name mapping

The name map is simple but important.
It supports diagnostics, reporting, and method visibility.

## Code

```vb
Option Explicit

Public Sub Test_MethodName_Map()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Assert cPM.MethodName(1) = "Timer"
    Debug.Assert cPM.MethodName(2) = "GetTickCount"
    Debug.Assert cPM.MethodName(3) = "timeGetTime"
    Debug.Assert cPM.MethodName(4) = "timeGetSystemTime"
    Debug.Assert cPM.MethodName(5) = "QPC"
    Debug.Assert cPM.MethodName(6) = "Now()"
    Debug.Assert cPM.MethodName(0) = vbNullString
    Debug.Assert cPM.MethodName(7) = vbNullString

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- the internal method-name table was initialized correctly
- out-of-range values are handled deterministically

---

# Validate diagnostics surfaces

The diagnostics members should return stable, sensible values.

## Code

```vb
Option Explicit

Public Sub Test_Diagnostics_Surfaces()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Print cPM.Get_SystemTickInterval
    Debug.Print cPM.QPC_Get_SystemTickInterval
    Debug.Print cPM.QPC_FrequencyPerSecond
    Debug.Print cPM.QPC_FrequencyPerSecond_Value

    Debug.Assert Len(cPM.Get_SystemTickInterval) > 0
    Debug.Assert Len(cPM.QPC_Get_SystemTickInterval) > 0
    Debug.Assert Len(cPM.QPC_FrequencyPerSecond) > 0
    Debug.Assert cPM.QPC_FrequencyPerSecond_Value >= 0#

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- text diagnostics are non-empty
- numeric diagnostics are sensible
- QPC frequency reporting is at least internally coherent

---

# Validate overhead helpers

The overhead helpers should return a usable value and a readable description.

## Code

```vb
Option Explicit

Public Sub Test_OverheadHelpers()

    Dim cPM         As cPerformanceManager
    Dim OverheadS   As Double

    Set cPM = New cPerformanceManager

    OverheadS = cPM.OverheadMeasurement_Seconds(5, 100)

    Debug.Assert OverheadS >= 0#
    Debug.Assert Len(cPM.OverheadMeasurement_Text(5)) > 0

    Debug.Print "Overhead seconds: " & Format$(OverheadS, "0.000000000")
    Debug.Print cPM.OverheadMeasurement_Text(5)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- numeric overhead measurement works
- text overhead reporting works
- method normalization succeeds on the chosen backend

---

# Validate pause behavior

You should verify that the pause helper works across its supported paths.

## Code

```vb
Option Explicit

Public Sub Test_Pause_Methods()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    'Method 1.
        cPM.StartTimer 5
        cPM.Pause 0.05, 1
        ElapsedS = cPM.ElapsedSeconds
        Debug.Assert ElapsedS > 0#
        Debug.Print "Pause method 1: " & Format$(ElapsedS, "0.000000000")

    'Method 2.
        cPM.StartTimer 5
        cPM.Pause 0.05, 2
        ElapsedS = cPM.ElapsedSeconds
        Debug.Assert ElapsedS > 0#
        Debug.Print "Pause method 2: " & Format$(ElapsedS, "0.000000000")

    'Method 3.
        cPM.StartTimer 5
        cPM.Pause 1, 3
        ElapsedS = cPM.ElapsedSeconds
        Debug.Assert ElapsedS > 0#
        Debug.Print "Pause method 3: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- each pause mode is callable
- measured elapsed time is broadly consistent with expected delay behavior

---

# Validate TW session state if TW support is installed

If the shared TW manager module is present, validate that instance and global TW state behave sensibly.

## Code

```vb
Option Explicit

Public Sub Test_TW_State_Basic()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    Debug.Assert cPM.TW_IsActive = False

    cPM.TW_Turn_OFF

    Debug.Assert cPM.TW_IsActive = True
    Debug.Assert cPM.TW_ActiveSessionCount >= 1

    cPM.TW_Turn_ON

    Debug.Assert cPM.TW_IsActive = False

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

## What this validates

- TW activation state is tracked
- shared session count can be queried
- TW teardown restores the instance state

---

# Validate TW multi-instance behavior if relevant

One of the design goals of TW support is safe shared participation across overlapping instances.

## Code

```vb
Option Explicit

Public Sub Test_TW_MultiInstance_Basic()

    Dim cPM1 As cPerformanceManager
    Dim cPM2 As cPerformanceManager

    Set cPM1 = New cPerformanceManager
    Set cPM2 = New cPerformanceManager

    cPM1.TW_Turn_OFF
    Debug.Assert cPM1.TW_IsActive = True
    Debug.Assert cPM1.TW_ActiveSessionCount >= 1

    cPM2.TW_Turn_OFF
    Debug.Assert cPM2.TW_IsActive = True
    Debug.Assert cPM2.TW_ActiveSessionCount >= 2

    cPM1.TW_Turn_ON
    Debug.Assert cPM1.TW_IsActive = False
    Debug.Assert cPM2.TW_IsActive = True

    cPM2.TW_Turn_ON
    Debug.Assert cPM2.TW_IsActive = False

    cPM1.ResetEnvironment
    cPM2.ResetEnvironment

    Set cPM1 = Nothing
    Set cPM2 = Nothing

End Sub
```

## What this validates

- two overlapping instances can coexist
- one instance can leave without corrupting the other instance’s participation
- TW state is shared-manager-based rather than naively instance-local

---

# Validate explicit cleanup

Explicit cleanup is important because the class may have altered timer resolution and/or TW participation.

## Code

```vb
Option Explicit

Public Sub Test_ResetEnvironment_IsSafe()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    cPM.StartTimer 3
    cPM.Pause 0.05, 1
    Debug.Print cPM.ElapsedSeconds

    cPM.ResetEnvironment

    Debug.Assert cPM.TW_IsActive = False

    Set cPM = Nothing

End Sub
```

## What this validates

- timer-resolution cleanup path is reachable
- TW cleanup path is reachable
- explicit cleanup can be called as intended

---

# Recommended regression-test structure

For an ongoing project, it is useful to keep a dedicated standard module such as:

```vb
mPerformanceManager_Tests
```

A practical structure is:

- smoke tests
- core session tests
- method coverage tests
- strict-mode tests
- non-strict-mode tests
- diagnostics tests
- TW tests
- cleanup tests

This makes it easier to rerun validation after:

- renaming members
- changing comments or declarations
- refactoring validation logic
- modifying TW support
- adjusting error behavior

---

# Recommended regression harness

You may want one entry point that runs all major tests.

## Code

```vb
Option Explicit

Public Sub Run_All_cPerformanceManager_Tests()

    Debug.Print String(70, "=")
    Debug.Print "RUNNING cPerformanceManager TESTS"
    Debug.Print String(70, "=")

    Test_Smoke_BasicTiming
    Test_CoreAPI_BasicSession
    Test_AllMethods_Smoke
    Test_StrictMode_MismatchedMethodRaises
    Test_StrictMode_ElapsedBeforeStartRaises
    Test_NonStrictMode_FallbackBehavior
    Test_MethodName_Map
    Test_Diagnostics_Surfaces
    Test_OverheadHelpers
    Test_Pause_Methods

    'Run these only if TW support is installed.
    Test_TW_State_Basic
    Test_TW_MultiInstance_Basic

    Test_ResetEnvironment_IsSafe

    Debug.Print String(70, "=")
    Debug.Print "ALL TESTS COMPLETED"
    Debug.Print String(70, "=")

End Sub
```

## Why this helps

It gives you:

- a quick regression routine after edits
- a repeatable validation workflow
- a practical pre-release checklist

---

# Manual validation checklist

Even if you use code-based tests, a short manual checklist is still valuable.

## Suggested checklist

- Project compiles with no errors
- Class instantiates correctly
- Default QPC timing works
- `ElapsedSeconds` returns positive values after a short pause
- `ElapsedTime` returns a readable formatted string
- All methods `1..6` run without obvious failure
- Strict mode raises on misuse
- Non-strict mode falls back as documented
- Diagnostics return non-empty/sensible values
- TW activation and deactivation work if TW support is installed
- `ResetEnvironment` leaves no active TW state for the instance

---

# What a good test result looks like

A good validation outcome does **not** mean:

- every timing method gives identical numbers
- every backend has equal quality
- every host environment behaves identically

A good validation outcome means:

- the class behaves consistently with its documented design
- method-bound validation works
- timing values are sensible
- diagnostics are usable
- cleanup is reliable
- optional shared TW behavior is coherent

---

# Common testing mistakes

## Mistake 1: relying on one smoke test only

A smoke test is necessary, but not sufficient.

## Mistake 2: interpreting timing variation as class failure

Small runtime variation is normal.
Validation should focus on sensible behavior, not bit-for-bit identical elapsed values.

## Mistake 3: forgetting strict-mode validation

Strict-mode enforcement is one of the design protections of the class.
It should be tested explicitly.

## Mistake 4: not testing cleanup

If timer-resolution requests or TW participation are in scope, cleanup is part of the feature set and must be validated too.

## Mistake 5: testing only the happy path

You should also test misuse and fallback behavior.

---

# When to rerun regression tests

You should rerun the regression set whenever you:

- rename procedures or properties
- change state variable names
- alter validation logic
- modify error behavior
- change API declarations
- change TW support integration
- refactor helper functions
- prepare a GitHub release

---

# Summary

A strong validation process for `cPerformanceManager` should cover:

- compile validity
- smoke timing
- core session behavior
- all timing methods
- strict-mode enforcement
- non-strict fallback
- diagnostics
- overhead helpers
- pause behavior
- TW behavior if installed
- cleanup reliability

The class is timing infrastructure.
Infrastructure deserves regression discipline.

