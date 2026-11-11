# 💡 Examples and Usage Patterns

> **Practical patterns to adapt to your workbook and measurement question.**

<div align="center">

[![Patterns](https://img.shields.io/badge/Patterns-9-217346?style=flat-square)](#-index)
[![Cleanup](https://img.shields.io/badge/Production-Use_CleanExit-2ea44f?style=flat-square)](#-9-the-safe-cleanup-pattern)

</div>

---

> [!IMPORTANT]
> Patterns 1–8 keep the focal API call visible. In production, put the body
> inside the `CleanFail` / `CleanExit` lifecycle shown in pattern 9 so
> `ResetEnvironment` runs after both success and failure.

## 📑 Index

| # | Pattern |
|:-:|---|
| 1 | [Basic timing](#%EF%B8%8F-1-basic-timing) |
| 2 | [Number and string from one measurement](#-2-number-and-string-from-one-measurement) |
| 3 | [Benchmark with statistics](#-3-benchmark-with-statistics) |
| 4 | [Compare two implementations](#%EF%B8%8F-4-compare-two-implementations) |
| 5 | [Structured checkpoints](#-5-structured-checkpoints) |
| 6 | [Performance only, no timing](#-6-performance-only-no-timing) |
| 7 | [Benchmark with suppression](#-7-benchmark-with-suppression) |
| 8 | [Strict and non-strict behaviour](#%EF%B8%8F-8-strict-and-non-strict-behaviour) |
| 9 | [The safe cleanup pattern](#-9-the-safe-cleanup-pattern) |

---

## ⏱️ 1. Basic timing

```vb
Public Sub Example_BasicTiming()

    Dim cPM      As cPerformanceManager
    Dim ElapsedS As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer cPM_MethodQPC
    Range("A1:A10000").Value = 1
    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Elapsed: " & Format$(ElapsedS, "0.000000000") & " s"

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## 🔤 2. Number and string from one measurement

```vb
Public Sub Example_MeasureOnceFormatOnce()

    Dim cPM      As cPerformanceManager
    Dim ElapsedS As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer cPM_MethodQPC, False
    Application.Calculate
    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Seconds : " & Format$(ElapsedS, "0.000000000")
    Debug.Print "Readable: " & cPM.ElapsedTime(, ElapsedS)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

> [!TIP]
> Passing `ElapsedSecondsIn` formats the value you already have. Two bare `ElapsedTime` calls would take two **different** measurements.

---

## 📊 3. Benchmark with statistics

```vb
Public Sub Example_Benchmark()

    Dim cPM As cPerformanceManager
    Dim S() As Double
    Dim FailedReads As Long
    Dim Rejected As Long
    Dim LastFailure As cPM_ReadStatus

    Set cPM = New cPerformanceManager

    S = cPM.MeasureProcedure("Workload_WriteRange", 30, 3, _
                             cPM_MethodQPC, FailedReads, LastFailure, Rejected)

    'A negative count means the run ended before classifying anything, so
    'nothing was published and Err carried the diagnosis instead
    If FailedReads < 0 Then
        Debug.Print ">>> No evidence published for this run."
    Else
        Debug.Print "Failed reads=" & FailedReads & _
                    "; rejected for fallback=" & Rejected & _
                    "; last status=" & LastFailure
        If FailedReads <> 0 Or Rejected <> 0 Then
            'A shortened vector can come with zero failed reads
            Debug.Print ">>> Incomplete measurement. No summary drawn."
        Else
            Debug.Print cPM.Stats_Text(S, "Write 10k cells")
            If cPM.Stats_IsContaminated(S) Then
                Debug.Print ">>> High relative spread. Inspect conditions and repeat."
            End If
        End If
    End If

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub

Public Sub Workload_WriteRange()              'must be Public
    Range("A1:A10000").ClearContents
    Range("A1:A10000").Value = 1
End Sub
```

---

## ⚖️ 4. Compare two implementations

```vb
Public Sub Example_CompareApproaches()

    Dim cPM As cPerformanceManager
    Dim A() As Double, B() As Double
    Dim MedianA As Double, MedianB As Double
    Dim FailedA As Long, RejectedA As Long, StatusA As cPM_ReadStatus
    Dim FailedB As Long, RejectedB As Long, StatusB As cPM_ReadStatus

    Set cPM = New cPerformanceManager

    A = cPM.MeasureProcedure("Approach_CellByCell", 20, 3, cPM_MethodQPC, _
                             FailedA, StatusA, RejectedA)
    B = cPM.MeasureProcedure("Approach_BulkArray", 20, 3, cPM_MethodQPC, _
                             FailedB, StatusB, RejectedB)

    'Compare only complete evidence: no failed reads and no rejected cycles
    If FailedA <> 0 Or RejectedA <> 0 Or FailedB <> 0 Or RejectedB <> 0 Then
        Debug.Print ">>> Incomplete measurement. No conclusion drawn."
    ElseIf cPM.Stats_IsContaminated(A) Or cPM.Stats_IsContaminated(B) Then
        Debug.Print ">>> One or both runs are noisy. No conclusion drawn."
    Else
        Debug.Print cPM.Stats_Text(A, "Cell by cell")
        Debug.Print cPM.Stats_Text(B, "Bulk array")
        MedianA = cPM.Stats_Median(A)
        MedianB = cPM.Stats_Median(B)
        If MedianB > 0# Then
            Debug.Print "Median speedup: " & Format$(MedianA / MedianB, "0.00") & "x"
        Else
            Debug.Print "Median speedup unresolved: comparison median is zero."
        End If
    End If

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub

Public Sub Approach_CellByCell()
    Dim i As Long
    For i = 1 To 10000
        Cells(i, 1).Value = i
    Next i
End Sub

Public Sub Approach_BulkArray()
    Dim v() As Variant, i As Long
    ReDim v(1 To 10000, 1 To 1)
    For i = 1 To 10000
        v(i, 1) = i
    Next i
    Range("A1:A10000").Value = v
End Sub
```

> [!IMPORTANT]
> Compare **medians**, back to back in the same controlled Excel process, and
> inspect both vectors for spread first. `Stats_IsContaminated` is a heuristic,
> not mathematical proof that a result is valid or invalid.

---

## 🧱 5. Structured checkpoints

```vb
Public Sub Example_Checkpoints()

    Dim cPM As cPerformanceManager
    Dim Arr As Variant

    Set cPM = New cPerformanceManager

    cPM.StartTimer cPM_MethodQPC, False, "ImportWorkflow"

    Range("A1:A10000").Value = 1
    cPM.Checkpoint "LoadValues"

    Range("B1:B10000").Formula = "=ROW()"
    cPM.Checkpoint "WriteFormulas"

    Application.Calculate
    cPM.Checkpoint "Recalculate", "Full workbook calculation pass"

    Debug.Print cPM.ReportAsText

    Arr = cPM.ReportAsArray
    Worksheets(1).Range("D3").Resize(UBound(Arr, 1), UBound(Arr, 2)).Value = Arr

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

> [!NOTE]
> The run label goes in `StartTimer`. Setting it beforehand through `SetRunLabel` is discarded by the session reset.

---

## 🚀 6. Performance only, no timing

```vb
Public Sub Example_PerformanceOnly()

    Dim cPM As cPerformanceManager
    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF

    Range("A1:A50000").Formula = "=ROW()"
    Application.Calculate

    cPM.ResetEnvironment          'also ends the TW session
    Set cPM = Nothing

End Sub
```

Keep something live:

```vb
cPM.TW_Turn_OFF Except:=TW_Enum.ScreenUpdating Or TW_Enum.Cursor
```

---

## 🧹 7. Benchmark with suppression

```vb
Public Sub Example_BenchmarkSuppressed()

    Dim cPM As cPerformanceManager
    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    cPM.StartTimer cPM_MethodQPC

    Range("A1:A50000").Formula = "=ROW()"

    Debug.Print "Suppressed: " & Format$(cPM.ElapsedSeconds, "0.000000000")

    cPM.TW_Turn_ON
    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

> [!WARNING]
> Suppression is not automatically more correct. If the real user path repaints and fires events, suppressing them measures something nobody experiences.

---

## 🛡️ 8. Strict and non-strict behaviour

```vb
Public Sub Example_StrictMode()

    Dim cPM   As cPerformanceManager
    Dim Dummy As Double

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True
    cPM.StartTimer cPM_MethodQPC

    On Error Resume Next
    Dummy = cPM.ElapsedSeconds(cPM_MethodTickCount)   'mismatched backend

    If Err.Number <> 0 Then
        Debug.Print "Raised : " & Err.Number
        Debug.Print "Source : " & Err.Source
        Debug.Print "Text   : " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

Non-strict, for a diagnostic sweep across every backend:

```vb
Public Sub Example_NonStrictSweep()

    Dim cPM As cPerformanceManager
    Dim M   As cPM_TimerMethod
    Dim ElapsedS As Double
    Dim StartStatus As cPM_ReadStatus
    Dim ReadStatus As cPM_ReadStatus

    Set cPM = New cPerformanceManager
    cPM.StrictMode = False

    For M = cPM_MethodTimer To cPM_MethodNow
        cPM.StartTimer M
        StartStatus = cPM.LastReadStatus
        cPM.Pause 0.02, cPM_PauseSleep
        ElapsedS = cPM.ElapsedSeconds
        ReadStatus = cPM.LastReadStatus
        Debug.Print "requested=" & M & _
                    " actual=" & cPM.ActiveMethodID & _
                    " start=" & StartStatus & _
                    " read=" & ReadStatus & _
                    " seconds=" & Format$(ElapsedS, "0.000000000")
    Next M

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

> [!NOTE]
> `ActiveMethodID` reports what was actually bound — under non-strict mode a
> request may have been downgraded. Capture `LastReadStatus` immediately after
> `StartTimer`: a later elapsed read reports its own status. Do not combine
> samples from different actual backends into one benchmark vector.

---

## 🧯 9. The safe cleanup pattern

```vb
Public Sub Example_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    cPM.StartTimer cPM_MethodQPC, False, "Recalculation"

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

---

## ✅ If you remember one thing

```text
1. Set cPM = New cPerformanceManager
2. cPM.StartTimer cPM_MethodQPC
3. ... work ...
4. read ElapsedSeconds or ElapsedTime
5. cPM.ResetEnvironment          ← from a CleanExit label
6. Set cPM = Nothing
```

For sub-measurements, add `Checkpoint` and `ReportAsArray`.
For anything you will act on, use `MeasureProcedure` and read the **median**.

---

## See also

- **[Quick Start](Quick-start)** · **[Core API](Core-API)** · **[Statistics and Measurement](Statistics-and-Measurement)**
- **[Benchmarking Guidance](Benchmarking-Guidance)** · **[Checkpoint and Reporting](Checkpoint-and-Reporting)**
