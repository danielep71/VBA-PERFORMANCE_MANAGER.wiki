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