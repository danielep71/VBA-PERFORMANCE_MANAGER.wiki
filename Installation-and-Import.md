# Installation and Import

This page explains how to install `cPerformanceManager` into an Excel VBA project, what supporting code it depends on, and how to verify that the class is working correctly after import.

---

## Requirements

`cPerformanceManager` is designed for **VBA on Windows**.

### Minimum assumptions

- Microsoft Excel with VBA enabled
- Windows host environment
- Access to the VBA editor (`ALT + F11`)
- Permission to import class and standard modules into the VBA project

### Compatibility note

The class includes Windows API declarations and conditional compilation for:

- `VBA7` vs pre-`VBA7`
- `Win64` vs `Win32`

This means it is intended to work in common 32-bit and 64-bit Office environments on Windows, provided the code is imported exactly as supplied.

### Non-Windows note

On non-Windows hosts, the API-backed timing methods are not applicable. The class is therefore intended primarily for Windows-based Excel/VBA projects.

---

## Files to import

At minimum, import:

- `cPerformanceManager.cls`

Depending on how you use the class, you may also need one or more supporting standard modules.

### Required if you use TW control

If you use any of the following:

- `TW_Turn_OFF`
- `TW_Turn_ON`
- `TW_IsActive`
- `TW_ActiveSessionCount`
- `ResetEnvironment` for TW session cleanup

then you must also import the **shared TW manager module** that provides these procedures:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

Without that supporting module, the class will not compile.

### Optional helper modules

You may also import:

- a regression test module
- an examples/demo module
- any helper modules you use for documentation or benchmarking

These are optional for the class itself, but useful for validation and onboarding.

---

## Import steps in the VBA editor

### 1. Open the VBA editor

In Excel:

- press `ALT + F11`

### 2. Open the target workbook or add-in project

In the Project Explorer, select the VBA project where you want to install the class.

### 3. Import the class

Use:

- `File`
- `Import File...`

Then select:

- `cPerformanceManager.cls`

The class should appear under **Class Modules**.

### 4. Import required supporting modules

If your implementation uses shared TW control, import the corresponding standard module(s) that define:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

Those modules should appear under **Modules**.

### 5. Save the workbook

Save the workbook as a macro-enabled file type, for example:

- `.xlsm`
- `.xlam`

---

## Expected project structure

A typical project layout might look like this:

```text
VBAProject
│
├─ Microsoft Excel Objects
│   ├─ Sheet1
│   ├─ Sheet2
│   └─ ThisWorkbook
│
├─ Modules
│   ├─ mPerformanceManager_Tests
│   ├─ mPerformanceManager_Examples
│   └─ mPerformanceManager_TWManager
│
└─ Class Modules
    └─ cPerformanceManager
```

## Compile check

Before running anything, make sure the project compiles.

In the Visual Basic Editor:

1. Open the project that contains `cPerformanceManager`.
2. Go to **Debug > Compile VBAProject**.
3. Repeat until the **Compile** command is disabled or no errors remain.

If the project compiles successfully, the class is structurally valid in your environment.

### Common reasons compilation may fail

#### 1. Missing shared TW support procedures

If your class includes calls such as these:

```vb
PM_TW_BeginSession
PM_TW_EndSession
PM_TW_ActiveCount
```

then the corresponding standard module must also be present in the project.

If those procedures are missing, the project will not compile until you import that supporting module too.

#### 2. Wrong host platform

This class uses Windows APIs such as:

- `QueryPerformanceCounter`
- `GetTickCount`
- `timeGetTime`
- `timeGetSystemTime`

So API-backed methods are intended for **Windows only**.

#### 3. Broken conditional compilation or manual edits

If declarations were edited manually, verify:

- `PtrSafe` declarations are preserved for VBA7
- `LongLong` is only used in the correct compilation branch
- line continuations (`_`) are intact
- procedure names in comments and code still match

---

## First run: minimal numeric timing example

Create a **standard module** and paste the following code.

```vb
Option Explicit

Public Sub Demo_FirstRun_BasicTiming()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    On Error GoTo CleanFail

    'Start timing with the default method.
    'Default = 5 = QPC.
    cPM.StartTimer

    'Do some simple work.
    Range("A1:A10000").Value = 1

    'Read elapsed time in seconds.
    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")
    Debug.Print "Method used    : " & cPM.MethodName(cPM.ActiveMethodID)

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

### What this example does

This example demonstrates the smallest useful end-to-end timing flow:

1. Create an instance of the class.
2. Start the timer.
3. Perform some work.
4. Read elapsed seconds.
5. Print the result.
6. Clean up the instance safely.

---

## First run: formatted elapsed time example

This second example shows the display-oriented API.

```vb
Option Explicit

Public Sub Demo_FirstRun_ElapsedText()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    On Error GoTo CleanFail

    cPM.StartTimer 5

    'Do some work.
    Application.Calculate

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

### What this example does

This example uses the same timing session model, but instead of returning a raw number, it returns a formatted string such as:

```text
0:00:00 - 002 milliseconds - 153 microseconds - 400 nanoseconds
```

Use this when you want readable diagnostics in the Immediate Window, logs, or documentation.

---

## Expected result

When you run the first examples, you should see output in the **Immediate Window**.

Open it from the VBE with:

- `CTRL + G`

Typical output might look like this:

```text
Elapsed seconds: 0.002153400
Method used    : QPC
```

or:

```text
0:00:00 - 002 milliseconds - 153 microseconds - 400 nanoseconds
```

### Important note about exact values

The exact timing result will vary every time you run it.

That is normal.

Timing depends on many factors, including:

- workbook size
- Excel state
- CPU load
- background activity
- whether recalculation is pending
- whether screen updates or events are enabled

You should expect the **order of magnitude** to make sense, not identical repeated values.

---

## Understanding the active timing method

The class supports six timing methods.

| Method ID | Backend | Notes |
|---|---|---|
| 1 | `Timer` | Seconds since midnight; rolls over every 24 hours |
| 2 | `GetTickCount / GetTickCount64` | Uptime-based millisecond counter |
| 3 | `timeGetTime` | Multimedia timer counter |
| 4 | `timeGetSystemTime` | Millisecond source via `MMTIME` |
| 5 | `QPC` | Recommended high-resolution timing backend |
| 6 | `Now() * 86400` | Wall-clock timing, diagnostic use |

The default path is:

```vb
cPM.StartTimer
```

which means:

```vb
cPM.StartTimer 5
```

So unless you specify otherwise, the class uses **QueryPerformanceCounter (QPC)**.

---

## Example: selecting a specific timing backend

```vb
Option Explicit

Public Sub Demo_FirstRun_SpecificMethod()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    On Error GoTo CleanFail

    'Example: use method 2.
    cPM.StartTimer 2

    Range("B1:B5000").Value = 123

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Method ID      : " & cPM.ActiveMethodID
    Debug.Print "Method name    : " & cPM.MethodName(cPM.ActiveMethodID)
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

This helps verify that:

- the selected timing backend is being used
- method names resolve correctly
- the timing session is bound to the chosen backend

---

## Understanding session-bound timing

One of the most important design features of `cPerformanceManager` is that timing is **session-bound**.

That means:

- `StartTimer` chooses the active method
- later elapsed-time reads are expected to use that same method
- mismatches are validated by the class

### Valid usage

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds
```

### Also valid

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(5)
```

### Invalid in strict mode

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

That last call tries to read elapsed time with a different method than the one that started the session.

---

## Strict mode behavior

By default, the class starts in **strict mode**.

That means invalid usage raises explicit errors instead of silently falling back.

### Example

```vb
Option Explicit

Public Sub Demo_StrictMode_Behavior()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    On Error GoTo CleanFail

    cPM.StrictMode = True
    cPM.StartTimer 5

    On Error Resume Next

    Debug.Print cPM.ElapsedSeconds(2)

    If Err.Number <> 0 Then
        Debug.Print "Error number: " & Err.Number
        Debug.Print "Error text  : " & Err.Description
        Err.Clear
    End If

    On Error GoTo CleanFail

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

### Why this matters

Strict mode is useful because it catches mistakes early, especially when:

- benchmarking multiple blocks
- switching timing methods during development
- maintaining reusable performance instrumentation code

---

## State inspection example

The class exposes several inspection properties that are useful for diagnostics.

```vb
Option Explicit

Public Sub Demo_StateInspection()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    On Error GoTo CleanFail

    cPM.StartTimer 5

    Debug.Print "HasActiveSession = "; cPM.HasActiveSession
    Debug.Print "ActiveMethodID   = "; cPM.ActiveMethodID
    Debug.Print "MethodName       = "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "T1               = "; cPM.T1

    cPM.Pause 0.05, 1

    Debug.Print "ElapsedSeconds   = "; cPM.ElapsedSeconds
    Debug.Print "T2               = "; cPM.T2
    Debug.Print "ET               = "; cPM.ET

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

### What these properties mean

- `HasActiveSession` tells you whether `StartTimer` has established a valid timing session.
- `ActiveMethodID` tells you which timing backend is active.
- `MethodName(...)` converts that numeric method into a readable label.
- `T1` exposes the stored raw start timestamp.
- `T2` exposes the stored raw end timestamp.
- `ET` exposes the cached elapsed-seconds value.

These are primarily **inspection and debugging surfaces**.

---

## Diagnostic properties

The class also includes simple diagnostics for the underlying time sources.

```vb
Option Explicit

Public Sub Demo_Diagnostics()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    On Error GoTo CleanFail

    Debug.Print cPM.Get_SystemTickInterval
    Debug.Print cPM.QPC_Get_SystemTickInterval
    Debug.Print cPM.QPC_FrequencyPerSecond
    Debug.Print cPM.QPC_FrequencyPerSecond_Value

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

These are useful when you want to inspect:

- the nominal system clock increment
- the effective QPC tick interval
- the effective QPC frequency

---

## Recommended safe usage pattern

Even though the class uses `Class_Terminate` as a fallback, the preferred pattern is still to **clean up explicitly**.

Use this structure in real code:

```vb
Option Explicit

Public Sub Demo_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    'Do work here.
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

### Why this pattern is recommended

It guarantees that:

- timer-resolution requests are released properly
- shared TW participation is ended deterministically
- object cleanup happens even when runtime errors occur

---

## Troubleshooting

### Problem: `ElapsedSeconds` raises an error before timing starts

Cause:

You called `ElapsedSeconds` before `StartTimer`.

Fix:

Always establish a timing session first.

```vb
cPM.StartTimer
Debug.Print cPM.ElapsedSeconds
```

---

### Problem: explicit method mismatch error

Cause:

You started the session with one method and requested elapsed time with another.

Example:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

Fix:

Use the active method consistently.

---

### Problem: compile error related to TW procedures

Cause:

The class references shared TW manager procedures, but the supporting module is not present.

Fix:

Import the matching TW support module into the same VBA project.

---

### Problem: unexpected zero or unknown diagnostic value

Cause:

One of the underlying API calls may not be available, may have failed, or the host environment may not support the requested backend the way you expect.

Fix:

- verify you are on Windows
- compile again
- test method 5 first
- use `StrictMode = True` while validating behavior

---

## What this page proved

After completing this page, you should have verified that:

- the class imports successfully
- the project compiles successfully
- the default timer path works
- elapsed time can be read numerically and as text
- active-session properties behave as expected
- diagnostics print correctly
- explicit cleanup works correctly

---

## What to do next

Continue with the next wiki page for:

- benchmarking patterns
- timing-method comparison
- TW suppression usage
- best practices for reliable Excel performance measurements
