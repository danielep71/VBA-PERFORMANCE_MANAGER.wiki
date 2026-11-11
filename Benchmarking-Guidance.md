# 📈 Benchmarking Guidance

> **The class gives you a good timing surface. Good results still depend on how you design the benchmark.**

<div align="center">

[![Report](https://img.shields.io/badge/Report-Median_and_Min-0f766e?style=flat-square)](#-2-report-a-distribution-not-one-average)
[![Repeat](https://img.shields.io/badge/Never-Trust_One_Run-d73a49?style=flat-square)](#-1-never-conclude-from-a-single-run)
[![Backend](https://img.shields.io/badge/Backend-QPC-c2185b?style=flat-square)](Timer-Methods)

</div>

---

## 🥇 1. Never conclude from a single run

A single sample tells you what happened once. It cannot tell you whether the number is stable or whether the machine was busy.

```vb
Dim S() As Double
S = cPM.MeasureProcedure("MyWorkload", 30, 3)
Debug.Print cPM.Stats_Text(S)
```

The harness does the repetition, warm-up, and isolation and hands back every
retained successful sample. In non-strict mode, failed reads are excluded and
must be accounted for separately. See **[Statistics and Measurement](Statistics-and-Measurement)**.

---

## 🥈 2. Report a distribution, not one average

> [!IMPORTANT]
> Timing samples are commonly right-skewed because scheduling, calculation, and
> workbook state can add delay to individual runs.
>
> A delayed run can move the mean materially. Use the median as a robust headline,
> but retain the full vector and report spread so the summary remains auditable.

| Statistic | What it tells you |
|---|---|
| **Median** | The typical case. Your headline number |
| **Minimum** | The fastest observed run; useful as a lower-bound observation, not proof of intrinsic cost |
| **P95** | The tail. Compare against the median to see interference |
| **CV** | Relative spread when the mean is positive; a heuristic, not a pass/fail proof |
| Mean | Sensitive to delayed runs; report only with sample count and spread |

---

## 🥉 3. Check for contamination before believing anything

```vb
If cPM.Stats_IsContaminated(S) Then
    Debug.Print "High relative spread: inspect the run and repeat."
End If
```

| CV | Default interpretation used by the helper |
|---|---|
| < 0.05 | Low relative spread |
| 0.05 – 0.25 | Moderate relative spread |
| > 0.25 | Flagged by `Stats_IsContaminated`; inspect conditions and repeat |
| Undefined (mean not positive) | Also flagged; usually failed reads, not a fast operation |

These thresholds are project heuristics. Workload size, sample count, and the
decision being made still determine whether the evidence is sufficient.

---

## 🎯 4. Decide what you are actually measuring

Before writing any timing code, be explicit. These are all different benchmarks:

- the assignment into a range, alone
- assignment **plus** recalculation
- the full user-visible workflow including screen refresh
- raw VBA loop cost with no worksheet interaction
- worksheet interaction with Excel noise suppressed

> [!WARNING]
> **Suppression is not automatically "more correct".** If the real user path includes repainting and events, suppressing them measures something nobody experiences.
>
> Decide deliberately, and state which one your number represents.

---

## 🔥 5. Warm up

The first execution differs from later ones because of workbook state, cache effects, formula graph activity, one-time timer-resolution activation for backend 3, and object creation.

`MeasureProcedure` takes a warm-up count directly:

```vb
S = cPM.MeasureProcedure("MyWorkload", 30, 3)    'discards 3, measures 30
```

---

## 📏 6. Know your empty-cycle floor

```vb
Debug.Print cPM.Stats_Min(cPM.MeasureOverhead_Samples(1000, 10))
```

If your workload is at the same scale, instrument cost can dominate the result. Loop the work inside the measured procedure until it is comfortably above the floor, or report that the difference is unresolved at this measurement scale.

> [!NOTE]
> `MeasureProcedure` calls through `Application.Run`, which adds a dispatch cost to every sample. Measure it on your own machine rather than assuming a figure. The harness suits work measured in **milliseconds or longer**.
>
> Note that `MeasureOverhead_Samples` does **not** dispatch through `Application.Run`, so it is not a matched baseline. Use **`MeasureBaseline`** for that, and subtract medians:
>
> ```vb
> Net = cPM.Stats_Median(Work) - _
>       cPM.Stats_Median(cPM.MeasureBaseline("cPM_BaselineEmpty"))
> ```
>
> Baseline subtraction is an estimate, not a guarantee of an intrinsic cost.
> Near the floor it can be zero or negative; report that as unresolved rather
> than clamping it into a positive result.
>
> `MeasureBaseline` forwards `FailedReadsOut`, `LastFailureStatusOut` and
> `RejectedSamplesOut` from its delegated run, so check validity before
> subtracting: a baseline quietly degraded by failed reads or rejected for
> backend fallback is not a matched pair, however close the medians look.

---

## ⚖️ 7. Compare fairly

```vb
Dim A() As Double, B() As Double
Dim MedianA As Double, MedianB As Double

A = cPM.MeasureProcedure("Approach_LoopCells", 20, 3)
B = cPM.MeasureProcedure("Approach_ArrayBulk", 20, 3)

Debug.Print cPM.Stats_Text(A, "Loop over cells")
Debug.Print cPM.Stats_Text(B, "Bulk array")
MedianA = cPM.Stats_Median(A)
MedianB = cPM.Stats_Median(B)
If MedianB > 0# Then
    Debug.Print "Median speedup: " & Format$(MedianA / MedianB, "0.00") & "x"
Else
    Debug.Print "Median speedup unresolved: comparison median is zero."
End If
```

Rules:

1. **Same machine and controlled Excel process, back to back.** Not yesterday's number against today's.
2. **Reset state between runs.** Clear what the previous run wrote.
3. **Compare medians.**
4. **Check both for contamination.** Comparing a clean run against a noisy one is worse than comparing two noisy ones.

---

## 🧭 8. Use the right surface for the right job

| Need | Use |
|---|---|
| Numeric value for logic, comparison, aggregation | `ElapsedSeconds` |
| One human-readable line | `ElapsedTime` |
| Repeated measurement of a procedure | `MeasureProcedure` |
| Where time goes inside one run | `Checkpoint` + `ReportAsText` |
| Whether the result is trustworthy | `Stats_IsContaminated` |

> [!TIP]
> When you need both a number and a string, measure once and format that value:
> ```vb
> ElapsedS = cPM.ElapsedSeconds
> Debug.Print cPM.ElapsedTime(, ElapsedS)
> ```
> Two bare calls report two different measurements.

---

## 🧪 The recommended harness

```vb
Option Explicit

Public Sub Benchmark_RecommendedPattern()

    Dim cPM As cPerformanceManager
    Dim S() As Double
    Dim FailedReads As Long
    Dim Rejected As Long
    Dim LastFailure As cPM_ReadStatus

    On Error GoTo CleanFail
    Set cPM = New cPerformanceManager

    cPM.StrictMode = True
    S = cPM.MeasureProcedure("Workload_WriteRange", 20, 3, _
                             cPM_MethodQPC, FailedReads, LastFailure, Rejected)

    'A shortened vector can come with zero failed reads: check both counts
    Debug.Print "Failed reads: " & FailedReads & "; rejected: " & Rejected & _
                "; last status: " & LastFailure
    If FailedReads <> 0 Or Rejected <> 0 Then
        Debug.Print ">>> Incomplete measurement. Repeat before acting on it."
        GoTo CleanExit
    End If

    Debug.Print cPM.Stats_Text(S, "Write 10k cells")

    If cPM.Stats_IsContaminated(S) Then
        Debug.Print ">>> High relative spread. Inspect conditions and repeat."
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

Public Sub Workload_WriteRange()          'must be Public
    Range("A1:A10000").ClearContents
    Range("A1:A10000").Value = 1
End Sub
```

> [!NOTE]
> Before v1.2.0 this page recommended a hand-written loop accumulating best, worst, and average. `MeasureProcedure` replaces it — same idea, better statistics, and the raw samples come back.

---

## ✅ Checklist

- [ ] Repeated runs, not one
- [ ] Warm-up iterations discarded
- [ ] Full sample vector retained; median, minimum, P95, mean, and spread reported together
- [ ] Contamination checked
- [ ] Workload comfortably above the observed empty-cycle floor
- [ ] Suppression decision made deliberately and stated
- [ ] State reset between runs
- [ ] Comparisons made back to back on the same machine
- [ ] Exact source version or commit, Excel version/bitness, backend, and strict-mode policy recorded
- [ ] Failed-read count and last status recorded when the selected API exposes them

---

## See also

- **[Statistics and Measurement](Statistics-and-Measurement)** — the harness in detail
- **[Timer Methods](Timer-Methods)** — backend selection
- **[Time-Waster Suppression](Time-Waster-Suppression)** — when suppression helps
- **[Known Limitations](Known-Limitations)** — what cannot be measured cleanly
