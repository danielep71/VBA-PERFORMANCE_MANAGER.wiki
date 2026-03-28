# Quick Start

This page gives you the **first working timing example** for `cPerformanceManager`.

The goal is not to explain every method or every feature yet.  
The goal is to get from **successful import** to **your first valid measurement** as quickly and safely as possible.

If you have already completed the installation/import steps and your project compiles, this page is the next step.

---

## What you will do on this page

You will:

- create a `cPerformanceManager` instance
- start a timer
- run a small piece of work
- read the elapsed time in seconds
- read the formatted elapsed time
- clean up correctly

By the end of this page, you will have a working baseline example you can reuse in your own workbook.

---

## Before you start

Make sure the following are already true:

- `cPerformanceManager.cls` is imported into the project
- the project compiles successfully
- you are working in Excel VBA on Windows
- you can open the Visual Basic Editor with `ALT + F11`

If you have not done that yet, complete the **Installation and Import** page first.

---

## The simplest mental model

At a high level, the class works like this:

1. Create the object
2. Call `StartTimer`
3. Execute the code you want to measure
4. Read `ElapsedSeconds` or `ElapsedTime`
5. Call `ResetEnvironment`
6. Release the object

That is the core usage pattern.

---

## First working example

Create a **standard module** and paste this code into it.

```vb
Option Explicit

Public Sub QuickStart_FirstTimingExample()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Range("A1:A10000").Value = 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Method        : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Elapsed (sec) : "; Format$(ElapsedS, "0.000000000")
    Debug.Print "Elapsed (txt) : "; cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## What this example does

Let us break the procedure into the logical steps.

### 1. Declare the variables

```vb
Dim cPM         As cPerformanceManager
Dim ElapsedS    As Double
```

- `cPM` is the timing object
- `ElapsedS` stores the numeric elapsed time in seconds

The class does the timing work; the `Double` variable is just where you store the result.

---

### 2. Create the timing object

```vb
Set cPM = New cPerformanceManager
```

This creates a new instance of the class.

At this point:

- the class initializes its internal state
- the method-name map is loaded
- QPC availability is checked
- the object is ready to begin a timing session

No timing has started yet.

---

### 3. Start the timer

```vb
cPM.StartTimer 5
```

This starts a timing session using method `5`.

Method `5` is:

```text
QPC = QueryPerformanceCounter
```

This is the recommended default method because it is the main **high-resolution monotonic timing source** exposed by the class.

At this point the class captures the start timestamp and binds the session to method 5.

That binding matters: later elapsed-time reads are validated against the active method.

---

### 4. Run the work you want to measure

```vb
Range("A1:A10000").Value = 1
```

This is the workload being measured.

In this case, the code fills cells `A1:A10000` with the value `1`.

You can replace this line later with your own workload, for example:

- formulas
- calculations
- range writes
- loops
- function calls
- worksheet operations
- report generation logic

Everything between `StartTimer` and `ElapsedSeconds` is part of the measured block.

---

### 5. Read the numeric elapsed time

```vb
ElapsedS = cPM.ElapsedSeconds
```

This reads the elapsed time in seconds as a `Double`.

This is the primary numeric measurement API.

Use it when you want:

- benchmark values
- numeric comparisons
- threshold checks
- logging in machine-readable form
- regression measurements

This is the best property for programmatic timing work.

---

### 6. Print diagnostic output

```vb
Debug.Print "Method        : "; cPM.MethodName(cPM.ActiveMethodID)
Debug.Print "Elapsed (sec) : "; Format$(ElapsedS, "0.000000000")
Debug.Print "Elapsed (txt) : "; cPM.ElapsedTime
```

These three lines print useful information to the **Immediate Window**.

They show:

- which timer backend was used
- the numeric elapsed time in seconds
- the formatted elapsed-time string

The output is diagnostic and human-readable.

---

### 7. Clean up

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

This is the recommended shutdown pattern.

`ResetEnvironment` is the explicit cleanup routine for the class.

For this simple example, it may appear unnecessary, but it is still the correct habit to use because:

- method 3 may request multimedia timer resolution
- TW suppression may be used in later examples
- explicit cleanup is better than relying only on object termination

Then:

```vb
Set cPM = Nothing
```

releases the object reference.

---

## How to run the example

### Step 1

Open the Visual Basic Editor:

```text
ALT + F11
```

### Step 2

Insert a standard module:

```text
Insert > Module
```

### Step 3

Paste the `QuickStart_FirstTimingExample` procedure into that module.

### Step 4

Place the cursor anywhere inside the procedure and press:

```text
F5
```

or run it from:

```text
Run > Run Sub/UserForm
```

### Step 5

Open the Immediate Window if it is not already visible:

```text
CTRL + G
```

---

## Expected output

The exact numbers will vary, but the output should look broadly like this:

```text
Method        : QPC
Elapsed (sec) : 0.012345678
Elapsed (txt) : 0:00:00 - 012 milliseconds - 345 microseconds - 678 nanoseconds
```

What matters is:

- the procedure runs successfully
- no compile error occurs
- no runtime error occurs
- the elapsed time is positive
- the method name is meaningful
- the formatted string looks coherent

---

## Why this is a good first example

This is a good first example because it uses the class in the cleanest possible way:

- one object
- one timer start
- one workload
- one elapsed-time read
- one explicit cleanup

It avoids:

- strict-mode edge cases
- TW suppression
- multi-instance interactions
- benchmark alignment
- method mismatch testing
- regression scaffolding

That makes it the right first verification step after installation.

---

## Understanding the two elapsed-time outputs

In the example, you use both:

- `ElapsedSeconds`
- `ElapsedTime`

They are related, but they are not the same thing.

### `ElapsedSeconds`

```vb
ElapsedS = cPM.ElapsedSeconds
```

This returns a `Double`.

Use it for:

- real measurements
- comparisons
- performance logging
- testing
- benchmark loops

### `ElapsedTime`

```vb
Debug.Print cPM.ElapsedTime
```

This returns a formatted string.

Use it for:

- human-readable inspection
- immediate window output
- logs intended for people
- quick manual diagnostics

A good rule is:

- use **`ElapsedSeconds`** for logic
- use **`ElapsedTime`** for presentation

---

## Why method 5 is used here

The example uses:

```vb
cPM.StartTimer 5
```

because method 5 is the recommended primary timing backend.

Method map:

- `1` = `Timer`
- `2` = `GetTickCount / GetTickCount64`
- `3` = `timeGetTime`
- `4` = `timeGetSystemTime`
- `5` = `QPC`
- `6` = `Now() * 86400`

For first use, method 5 is the best starting point because it is the most appropriate general benchmark path in this class design.

---

## Slightly shorter version

Once you understand the structure, you can also write a more compact version like this:

```vb
Option Explicit

Public Sub QuickStart_Minimal()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5
    Range("A1:A10000").Value = 1

    Debug.Print cPM.ElapsedSeconds
    Debug.Print cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

This version is perfectly fine, but the longer version is better for learning because it makes the steps explicit.

---

## Safe pattern for real work

When you start using the class in procedures that may raise errors, use a cleanup pattern like this:

```vb
Option Explicit

Public Sub QuickStart_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Range("A1:A10000").Value = 1

    Debug.Print "Elapsed (sec) : "; Format$(cPM.ElapsedSeconds, "0.000000000")
    Debug.Print "Elapsed (txt) : "; cPM.ElapsedTime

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

This is not necessary for every throwaway test, but it is the pattern you should prefer in production-style VBA procedures.

---

## Common beginner mistakes

### 1. Forgetting to call `StartTimer`

This is the most common mistake.

Wrong:

```vb
Debug.Print cPM.ElapsedSeconds
```

before calling:

```vb
cPM.StartTimer
```

A timing session must be started first.

---

### 2. Measuring the wrong block

Only code between:

```vb
cPM.StartTimer ...
```

and:

```vb
cPM.ElapsedSeconds
```

is being measured.

If setup code is above `StartTimer`, it is not included.  
If extra work is added before you read elapsed time, it is included.

Be intentional about the boundaries of the measured block.

---

### 3. Forgetting cleanup

Even if the example seems simple, keep using:

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

This builds the correct usage habit early.

---

### 4. Looking for output in the worksheet instead of the Immediate Window

The example prints with:

```vb
Debug.Print
```

That means the output goes to the **Immediate Window**, not to cells.

Open it with:

```text
CTRL + G
```

---

### 5. Expecting the same exact elapsed value every run

Timing values naturally vary due to:

- workbook state
- Excel state
- CPU scheduling
- calculation state
- UI load
- background activity

Small differences between runs are normal.

---

## Quick interpretation guide

When your example runs:

### Good sign

```text
Elapsed (sec) : 0.00...
```

with a positive number and no error.

### Also good sign

A formatted elapsed string that looks coherent, for example:

```text
0:00:00 - 005 milliseconds - 123 microseconds - 456 nanoseconds
```

### Warning sign

A runtime error before any output.

That usually means one of these:

- project did not compile cleanly
- class was not imported correctly
- companion module is missing
- code was run before installation was completed properly

---

## Quick self-check after the first run

After running the first example successfully, you should be able to answer “yes” to all of these:

- Did the procedure run without errors?
- Did `StartTimer 5` succeed?
- Did `ElapsedSeconds` return a positive value?
- Did `ElapsedTime` return a formatted string?
- Did `MethodName(cPM.ActiveMethodID)` return `QPC`?
- Did cleanup run successfully?

If yes, then the class is installed and functioning at a basic operational level.

---

## Recommended next experiments

After the first example works, try these small variations.

### Change the workload

Replace:

```vb
Range("A1:A10000").Value = 1
```

with something else, such as:

```vb
Application.Calculate
```

or:

```vb
Range("B1:B50000").Formula = "=ROW()"
```

### Print the active method explicitly

```vb
Debug.Print cPM.ActiveMethodID
Debug.Print cPM.MethodName(cPM.ActiveMethodID)
```

### Try another timing backend

For example:

```vb
cPM.StartTimer 2
```

or:

```vb
cPM.StartTimer 3
```

This lets you confirm that the class can operate across multiple timing sources.

---

## Boundary of this page

This page intentionally stops at the **first working timing example**.

It does **not** yet attempt to explain in depth:

- all timer methods
- strict-mode behavior
- benchmark alignment
- state inspection surfaces
- diagnostics helpers
- TW suppression
- multi-instance behavior
- regression testing

Those topics belong to the next documentation pages.
