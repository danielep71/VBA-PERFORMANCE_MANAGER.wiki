# 💡 Examples and Usage Patterns

> **Copy-paste patterns for the things people actually do.**

<div align="center">

[![Patterns](https://img.shields.io/badge/Patterns-9-217346?style=flat-square)](#-index)
[![Ready](https://img.shields.io/badge/Code-Copy_Paste_Ready-2ea44f?style=flat-square)](#-1-basic-timing)

</div>

---

## 📑 Index

| # | Pattern |
|:-:|---|
| 1 | [Basic timing](#-1-basic-timing) |
| 2 | [Number and string from one measurement](#-2-number-and-string-from-one-measurement) |
| 3 | [Benchmark with statistics](#-3-benchmark-with-statistics) |
| 4 | [Compare two implementations](#-4-compare-two-implementations) |
| 5 | [Structured checkpoints](#-5-structured-checkpoints) |
| 6 | [Performance only, no timing](#-6-performance-only-no-timing) |
| 7 | [Benchmark with suppression](#-7-benchmark-with-suppression) |
| 8 | [Strict and non-strict behaviour](#-8-strict-and-non-strict-behaviour) |
| 9 | [The safe cleanup pattern](#-9-the-safe-cleanup-pattern) |

---

## ⏱️ 1. Basic timing

```vb
Public Sub Example_BasicTiming()

    Dim cPM      As cPerformanceManager
    Dim ElapsedS As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5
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

    cPM.StartTimer 5, False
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

    Set cPM = New cPerformanceManager

    S = cPM.MeasureProcedure("Workload_WriteRange", 30, 3)
    Debug.Print cPM.Stats_Text(S, "Write 10k cells")

    If cPM.Stats_IsContaminated(S) Then
        Debug.Print ">>> High variance. Re-run on a quieter machine."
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

    Set cPM = New cPerformanceManager

    A = cPM.MeasureProcedure("Approach_CellByCell", 20, 3)
    B = cPM.MeasureProcedure("Approach_BulkArray", 20, 3)

    Debug.Print cPM.Stats_Text(A, "Cell by cell")
    Debug.Print cPM.Stats_Text(B, "Bulk array")

    Debug.Print "Median speedup: " & _
                Format$(cPM.Stats_Median(A) / cPM.Stats_Median(B), "0.00") & "x"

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
> Compare **medians**, back to back on the same machine, and check both vectors for contamination first.

---

## 🧱 5. Structured checkpoints

```vb
Public Sub Example_Checkpoints()

    Dim cPM As cPerformanceManager
    Dim Arr As Variant

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5, False, "ImportWorkflow"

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
    cPM.StartTimer 5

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
    cPM.StartTimer 5

    On Error Resume Next
    Dummy = cPM.ElapsedSeconds(2)          'mismatched backend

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
    Dim M   As Integer

    Set cPM = New cPerformanceManager
    cPM.StrictMode = False

    For M = 1 To 6
        cPM.StartTimer M
        cPM.Pause 0.02, 1
        Debug.Print cPM.MethodName(cPM.ActiveMethodID) & _
                    "  " & Format$(cPM.ElapsedSeconds, "0.000000000")
    Next M

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

> [!NOTE]
> `ActiveMethodID` reports what was actually bound — under non-strict mode a request may have been downgraded.

---

## 🧯 9. The safe cleanup pattern

```vb
Public Sub Example_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF
    cPM.StartTimer 5, False, "Recalculation"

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
2. cPM.StartTimer 5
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
