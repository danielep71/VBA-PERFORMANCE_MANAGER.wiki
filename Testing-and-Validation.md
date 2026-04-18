# Testing and Validation

This page explains how to test and validate `cPerformanceManager` after import.

The class exposes multiple timing backends, session-bound validation logic, diagnostics, pause helpers, and shared TW control through its required companion module.
A good validation approach therefore needs more than a single smoke test.

## Testing goals

When testing `cPerformanceManager`, you usually want to answer five questions:

1. Does the project compile cleanly?
2. Does the class instantiate correctly?
3. Do the core timing paths behave sensibly?
4. Do invalid usage patterns fail or fall back as designed?
5. Do environment-management features clean up correctly?

## Start with a compile check

Before running any tests, make sure the project compiles:

1. Open the VBA editor with `ALT + F11`.
2. Select the target VBA project.
3. Use `Debug > Compile VBAProject`.
4. Repeat until the compile command is disabled or no errors remain.

## Minimal smoke test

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

## Recommended regression layer

The current repo includes a regression harness:

```text
/test/M_cPM_TEST.bas
```

Use it when you want a broader validation pass after refactoring or release preparation.
