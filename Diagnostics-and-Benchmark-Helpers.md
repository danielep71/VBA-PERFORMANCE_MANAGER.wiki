# 📉 Diagnostics and Benchmark Helpers

> **Understand the machine before you trust the measurement.**

<div align="center">

[![Helpers](https://img.shields.io/badge/Helpers-6-217346?style=flat-square)](#%EF%B8%8F-timer-environment-diagnostics)
[![Overhead](https://img.shields.io/badge/Overhead-Mean_and_Distribution-0f766e?style=flat-square)](#%EF%B8%8F-measurement-overhead)
[![Prefer](https://img.shields.io/badge/Prefer-Stats__Text-c2185b?style=flat-square)](Statistics-and-Measurement)

</div>

---

## 🎯 What these are for

These members are not the primary timing workflow. They are the **secondary analysis surface**: inspect timer characteristics, estimate measurement cost, and understand the environment your timings run in.

Run them once on a new machine before benchmarking anything small.

---

## ⏲️ Measurement overhead

### The distribution-aware route — preferred

```vb
Dim Overhead() As Double
Overhead = cPM.MeasureOverhead_Samples(1000, 10)

Debug.Print cPM.Stats_Text(Overhead, "QPC overhead")
Debug.Print "Observed empty-cycle floor: " & _
            Format$(cPM.Stats_Min(Overhead), "0.000000000") & " s"
```

> [!TIP]
> **The minimum is your observed empty-cycle floor**, not the clock's resolution. It contains the start read, the end read, class dispatch and loop overhead. A workload at or below this scale needs amplification before small differences can be interpreted responsibly.
>
> `QPC_Get_SystemTickInterval` is the reciprocal of the reported QPC frequency.
> It describes the counter's nominal period, not the effective resolution of a
> VBA benchmark or proof that every adjacent read advances by one tick.

### The legacy route — mean only

```vb
OverheadS = cPM.OverheadMeasurement_Seconds([iMethod], [Iterations])
Debug.Print cPM.OverheadMeasurement_Text([iMethod], [Iterations], [OverheadSecondsIn])
```

```text
Average measurement overhead - QPC - 0.000001842 seconds
```

The value above, and the diagnostic output below, are illustrative; measure the
target Excel build and machine rather than reusing them as expected values.

> [!WARNING]
> `OverheadMeasurement_Seconds` returns the **arithmetic mean and nothing else**. One scheduler preemption during the loop shifts it, and the caller cannot tell a clean run from a contaminated one.
>
> Retained for continuity. For new work prefer `Stats_Text(MeasureOverhead_Samples(...))`, which reports the same measurement with median, minimum, spread and a contamination signal.

> [!IMPORTANT]
> **Existing callers.** `OverheadMeasurement_Seconds` delegates to
> `MeasureOverhead_Samples` and averages only the retained vector, so a failed
> read no longer contributes a zero while still counting in the denominator. It
> previously always returned a `Double` and can now raise
> `ERR_CPM_MEASURE_NO_VALID_SAMPLES` when no cycle survives.
>
> `OverheadMeasurement_Text` traps that one condition and renders
> `undefined (<original description>)`, so an all-fallback run reads differently
> from an all-failed one. Every other error propagates unchanged.

Like `ElapsedTime`, `OverheadMeasurement_Text` accepts an already-measured value and formats it without re-measuring:

```vb
Debug.Print cPM.OverheadMeasurement_Text(5, 1000, OverheadS)
```

Both run on an **isolated worker instance**, so your own session and checkpoints are untouched. The caller's `LastReadStatus` is untouched for the same reason.

---

## 🖥️ Timer-environment diagnostics

| Member | Returns | Meaning |
|---|---|---|
| `QPC_FrequencyPerSecond` | `String` | QPC frequency as readable text |
| `QPC_FrequencyPerSecond_Value` | `Double` | QPC frequency in ticks/second, `0` if unavailable |
| `QPC_Get_SystemTickInterval` | `String` | Nominal QPC seconds per tick — the reciprocal of frequency |
| `Get_SystemTickInterval` | `String` | Nominal system clock increment in milliseconds |

```vb
Debug.Print cPM.QPC_FrequencyPerSecond
Debug.Print cPM.QPC_Get_SystemTickInterval
Debug.Print cPM.Get_SystemTickInterval
```

```text
QPC Tick frequency is: 10000000 ticks/second
QPC Tick interval is: 0.0000001
Tick Interval = 15.625 milliseconds
```

> [!NOTE]
> **These measure different things.** QPC frequency describes the high-resolution performance counter. `Get_SystemTickInterval` describes the nominal system clock increment from `GetSystemTimeAdjustment` — it affects the low-resolution backends and scheduler granularity, not QPC.
>
> A 15.625 ms system tick alongside a 10 MHz QPC is entirely normal.

All four diagnostic properties are non-raising. When the underlying information is unavailable they return `(unknown)`, or `0` for the numeric variant.

`MeasureOverhead_Samples` reports its own evidence through trailing optional
`FailedReadsOut`, `LastFailureStatusOut` and `RejectedSamplesOut`, counting
native read failures and backend rejections separately. A cycle whose requested
backend fell back is rejected rather than retained, so the returned vector is
backend-homogeneous.

> [!IMPORTANT]
> **Existing callers.** The counts read `-1` until the run reaches a publication
> point, so a negative value means no evidence was recorded rather than that
> nothing failed.

---

## 🧪 A full environment report

```vb
Option Explicit

Public Sub Example_EnvironmentReport()

    Dim cPM       As cPerformanceManager
    Dim Overhead() As Double

    Set cPM = New cPerformanceManager

    Debug.Print "=== TIMER ENVIRONMENT ==="
    Debug.Print cPM.QPC_FrequencyPerSecond
    Debug.Print cPM.QPC_Get_SystemTickInterval
    Debug.Print cPM.Get_SystemTickInterval

    Debug.Print vbCrLf & "=== BACKEND OVERHEAD ==="
    Overhead = cPM.MeasureOverhead_Samples(1000, 10, cPM_MethodQPC)
    Debug.Print cPM.Stats_Text(Overhead, "QPC")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## 📊 Comparing backends

```vb
Dim M As cPM_TimerMethod
Dim S() As Double

For M = cPM_MethodTimer To cPM_MethodNow
    S = cPM.MeasureOverhead_Samples(500, 10, M)
    Debug.Print cPM.MethodName(M) & _
                "  min=" & Format$(cPM.Stats_Min(S), "0.000000000") & _
                "  median=" & Format$(cPM.Stats_Median(S), "0.000000000")
Next M
```

This is the quickest way to see, on **your** hardware, why method 5 is the default.

> [!TIP]
> Each vector is backend-homogeneous: a cycle that falls back is rejected, never
> mixed in. Under the default strict mode an unavailable backend raises. Under
> `StrictMode = False`, pass the three evidence outputs and trap
> `ERR_CPM_MEASURE_NO_VALID_SAMPLES` before comparing rows.

---

## See also

- **[Statistics and Measurement](Statistics-and-Measurement)** — the harness and the `Stats_*` surface
- **[Timer Methods](Timer-Methods)** — backend characteristics
- **[Benchmarking Guidance](Benchmarking-Guidance)** — turning diagnostics into good measurements

---

## 📆 Changed in v1.4.0

This section records the changes **released in v1.4.0**, certified on the stated
64-bit Excel host. Real Office 32-bit execution remains unverified. See
**[published evidence](Testing-and-Validation#-what-the-published-evidence-proves)**.
Full change detail is in
**[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**.

- `OverheadMeasurement_Seconds` accumulated every endpoint read and divided by
  the requested iteration count, so a failed non-strict read was added as a zero
  while still counting in the denominator and a degraded host reported a faster
  figure. It now averages the retained vector and can raise ([#24](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/24)).
- `OverheadMeasurement_Text` propagated every error; it now renders the
  no-valid-sample condition as `undefined (...)` ([#24](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/24)).
- `MeasureOverhead_Samples` exposed no failure evidence and retained fallback
  cycles; it now reports three outputs and rejects fallback ([#28](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/28)).
