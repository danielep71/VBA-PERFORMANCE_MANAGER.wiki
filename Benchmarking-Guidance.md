# 📈 Benchmarking Guidance

> **The class gives you a good timing surface. Good results still depend on how you design the benchmark.**

<div align="center">

[![Report](https://img.shields.io/badge/Report-Median_and_Min-0f766e?style=flat-square)](#-2-report-the-median-and-the-minimum)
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

The harness does the repetition, the warm-up, and the isolation for you, and hands back **every sample**. See **[Statistics and Measurement](Statistics-and-Measurement)**.

---

## 🥈 2. Report the median and the minimum

> [!IMPORTANT]
> Timing distributions are **right-skewed with fat tails**. Work has a floor but no ceiling, because the OS can interrupt at any moment.
>
> One preemption inflates the mean while barely moving the median. **The mean is the worst summary statistic for timing work.**

| Statistic | What it tells you |
|---|---|
| **Median** | The typical case. Your headline number |
| **Minimum** | The run least disturbed by scheduling — closest to true cost |
| **P95** | The tail. Compare against the median to see interference |
| **CV** | Whether the result is trustworthy at all |
| Mean | Report alongside spread, never alone |

---

## 🥉 3. Check for contamination before believing anything

```vb
If cPM.Stats_IsContaminated(S) Then
    Debug.Print "Re-run: variance too high to conclude anything."
End If
```

| CV | Verdict |
|---|---|
| < 0.05 | Clean. Trust the median |
| 0.05 – 0.25 | Normal for real workloads |
| > 0.25 | Contaminated. Close background work and re-run |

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

If your workload runs in less time than that, you are measuring the instrument. Either loop the work inside the measured procedure until it is comfortably above the floor, or accept that the number is noise.

> [!NOTE]
> `MeasureProcedure` calls through `Application.Run`, which adds a dispatch cost to every sample. Measure it on your own machine rather than assuming a figure. The harness suits work measured in **milliseconds or longer**.
>
> Note that `MeasureOverhead_Samples` does **not** dispatch through `Application.Run`, so it is not a matched baseline. For one, run `MeasureProcedure` against an empty `Public Sub` — a dedicated helper is tracked in [#7](https://github.com/danielep71/vba-performance_manager/issues/7).

---

## ⚖️ 7. Compare fairly

```vb
Dim A() As Double, B() As Double

A = cPM.MeasureProcedure("Approach_LoopCells", 20, 3)
B = cPM.MeasureProcedure("Approach_ArrayBulk", 20, 3)

Debug.Print cPM.Stats_Text(A, "Loop over cells")
Debug.Print cPM.Stats_Text(B, "Bulk array")
Debug.Print "Median speedup: " & _
            Format$(cPM.Stats_Median(A) / cPM.Stats_Median(B), "0.00") & "x"
```

Rules:

1. **Same machine, same session, back to back.** Not yesterday's number against today's.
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

    On Error GoTo CleanFail
    Set cPM = New cPerformanceManager

    S = cPM.MeasureProcedure("Workload_WriteRange", 20, 3)

    Debug.Print cPM.Stats_Text(S, "Write 10k cells")

    If cPM.Stats_IsContaminated(S) Then
        Debug.Print ">>> Result not trustworthy. Re-run on a quieter machine."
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
- [ ] Median and minimum reported, mean only with spread
- [ ] Contamination checked
- [ ] Workload comfortably above the observed empty-cycle floor
- [ ] Suppression decision made deliberately and stated
- [ ] State reset between runs
- [ ] Comparisons made back to back on the same machine

---

## See also

- **[Statistics and Measurement](Statistics-and-Measurement)** — the harness in detail
- **[Timer Methods](Timer-Methods)** — backend selection
- **[Time-Waster Suppression](Time-Waster-Suppression)** — when suppression helps
- **[Known Limitations](Known-Limitations)** — what cannot be measured cleanly
