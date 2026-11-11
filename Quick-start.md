# ⚡ Quick Start

> **From import to a verified first measurement in five minutes.**

<div align="center">

[![Backend](https://img.shields.io/badge/Default-QPC-c2185b?style=flat-square)](Timer-Methods)
[![Statistics](https://img.shields.io/badge/Benchmarking-Median_·_P95-0f766e?style=flat-square)](Statistics-and-Measurement)
[![Cleanup](https://img.shields.io/badge/Cleanup-ResetEnvironment-2ea44f?style=flat-square)](Execution-Control-and-Environment)

</div>

---

## 1️⃣ Time a block of code

Paste this into a standard module:

```vb
Option Explicit

Public Sub QuickStart_FirstTiming()

    Dim cPM      As cPerformanceManager
    Dim ElapsedS As Double

    On Error GoTo CleanFail
    Set cPM = New cPerformanceManager

    cPM.StartTimer cPM_MethodQPC              'bind the default QPC backend

    Range("A1:A10000").Value = 1              'the workload

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Backend       : " & cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Elapsed (sec) : " & Format$(ElapsedS, "0.000000000")
    Debug.Print "Elapsed (txt) : " & cPM.ElapsedTime(, ElapsedS)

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

```text
Backend       : QPC
Elapsed (sec) : 0.021884300
Elapsed (txt) : 0:00:00 - 021 milliseconds - 884 microseconds - 300 nanoseconds
```

The output is illustrative. The nanosecond field is formatting precision, not a
claim that Excel or the workload was measured with nanosecond accuracy.

> [!TIP]
> Passing `ElapsedSeconds` into `ElapsedTime` formats the value you already measured instead of taking a **second** timing sample. Two bare calls would report two different numbers.

---

## 2️⃣ Benchmark properly

One measurement tells you what happened once. For anything you intend to act on, measure repeatedly.

```vb
Public Sub QuickStart_Benchmark()

    Dim cPM As cPerformanceManager
    Dim S() As Double
    Dim FailedReads As Long
    Dim Rejected As Long
    Dim LastFailure As cPM_ReadStatus

    On Error GoTo CleanFail
    Set cPM = New cPerformanceManager

    S = cPM.MeasureProcedure("MyWorkload", 20, 3, _
                             cPM_MethodQPC, FailedReads, LastFailure, Rejected)
    Debug.Print "Failed reads: " & FailedReads & "; rejected: " & Rejected & _
                "; last status: " & LastFailure
    If FailedReads = 0 And Rejected = 0 Then
        Debug.Print cPM.Stats_Text(S, "My workload")
    Else
        Debug.Print ">>> Incomplete measurement. Repeat before using the numbers."
    End If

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

Public Sub MyWorkload()                       'must be Public
    Range("A1:A10000").Value = 1
End Sub
```

```text
TIMING STATISTICS | My workload
Samples           : 20
Median            : 0.021455200 s
Min               : 0.020118700 s
P95               : 0.026883100 s
Max               : 0.031002400 s
Mean              : 0.022107400 s
StdDev            : 0.002884100 s
CoeffOfVariation  : 0.1305
```

This is example output; your vector is the evidence.

> [!IMPORTANT]
> Use the median as the headline, treat the minimum as the fastest **observed**
> run, and report sample count and spread. The mean is useful only alongside that
> context. See **[Statistics and Measurement](Statistics-and-Measurement)**.

---

## 3️⃣ Instrument a multi-phase workflow

```vb
cPM.StartTimer cPM_MethodQPC, False, "Import run"

LoadSourceData
cPM.Checkpoint "Load"

TransformRecords
cPM.Checkpoint "Transform", "22 400 rows"

WriteResults
cPM.Checkpoint "Write back"

Debug.Print cPM.ReportAsText
```

```text
CHECKPOINT REPORT | RunLabel=Import run
Seq | Checkpoint | DeltaSeconds | CumulativeSeconds | MethodName | Note
----+------------+--------------+-------------------+------------+------------
  1 | Load       |  1.204881200 |       1.204881200 | QPC        |
  2 | Transform  |  3.771003400 |       4.975884600 | QPC        | 22 400 rows
  3 | Write back |  0.918224100 |       5.894108700 | QPC        |
```

See **[Checkpoint and Reporting](Checkpoint-and-Reporting)**.

---

## 4️⃣ Make a slow macro faster

You do not have to be timing anything to use this.

```vb
cPM.TW_Turn_OFF                               'suppress Excel time-wasters
    '... heavy workbook automation ...
cPM.TW_Turn_ON                                'end this instance's suppression
```

Keep anything you still need:

```vb
cPM.TW_Turn_OFF Except:=TW_Enum.EnableEvents Or TW_Enum.Cursor
```

See **[Time-Waster Suppression](Time-Waster-Suppression)**.

---

## 🛡️ The pattern to memorise

```vb
Public Sub SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.StartTimer cPM_MethodQPC
        '... work ...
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

`ResetEnvironment` releases timer resolution and ends this instance's shared suppression session. `Class_Terminate` calls it as a fallback, but the explicit call is the contract.

---

## ➡️ Next steps

| If you want to… | Read |
|---|---|
| Understand the session model | **[Core API](Core-API)** |
| Choose a timing backend | **[Timer Methods](Timer-Methods)** |
| Benchmark rigorously | **[Statistics and Measurement](Statistics-and-Measurement)** · **[Benchmarking Guidance](Benchmarking-Guidance)** |
| Instrument phases | **[Checkpoint and Reporting](Checkpoint-and-Reporting)** |
| Speed up automation | **[Time-Waster Suppression](Time-Waster-Suppression)** |
| See more patterns | **[Examples and Usage Patterns](Examples-and-Usage-Patterns)** |
