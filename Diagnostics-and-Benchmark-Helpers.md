# 📉 Diagnostics and Benchmark Helpers

> **Understand the machine before you trust the measurement.**

<div align="center">

[![Helpers](https://img.shields.io/badge/Helpers-6-217346?style=flat-square)](#-timer-environment-diagnostics)
[![Overhead](https://img.shields.io/badge/Overhead-Mean_and_Distribution-0f766e?style=flat-square)](#-measurement-overhead)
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
Debug.Print "Resolution floor: " & Format$(cPM.Stats_Min(Overhead), "0.000000000") & " s"
```

> [!TIP]
> **The minimum is your observed empty-cycle floor**, not the clock's resolution. It contains the start read, the end read, class dispatch and loop overhead. Intervals shorter than it cannot be measured meaningfully on that machine.
>
> For the clock's own granularity, read `QPC_Get_SystemTickInterval` separately.

### The legacy route — mean only

```vb
OverheadS = cPM.OverheadMeasurement_Seconds([iMethod], [Iterations])
Debug.Print cPM.OverheadMeasurement_Text([iMethod], [Iterations], [OverheadSecondsIn])
```

```text
Average measurement overhead - QPC - 0.000001842 seconds
```

> [!WARNING]
> `OverheadMeasurement_Seconds` returns the **arithmetic mean and nothing else**. One scheduler preemption during the loop shifts it, and the caller cannot tell a clean run from a contaminated one.
>
> Retained for continuity. For new work prefer `Stats_Text(MeasureOverhead_Samples(...))`, which reports the same measurement with median, minimum, spread and a contamination signal.

Like `ElapsedTime`, `OverheadMeasurement_Text` accepts an already-measured value and formats it without re-measuring:

```vb
Debug.Print cPM.OverheadMeasurement_Text(5, 1000, OverheadS)
```

Both run on an **isolated worker instance**, so your own session and checkpoints are untouched.

---

## 🖥️ Timer-environment diagnostics

| Member | Returns | Meaning |
|---|---|---|
| `QPC_FrequencyPerSecond` | `String` | QPC frequency as readable text |
| `QPC_FrequencyPerSecond_Value` | `Double` | QPC frequency in ticks/second, `0` if unavailable |
| `QPC_Get_SystemTickInterval` | `String` | QPC seconds per tick — the reciprocal |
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

All four are non-raising. When the underlying information is unavailable they return `(unknown)`, or `0` for the numeric variant.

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
    Overhead = cPM.MeasureOverhead_Samples(1000, 10, 5)
    Debug.Print cPM.Stats_Text(Overhead, "QPC")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

---

## 📊 Comparing backends

```vb
Dim M As Integer
Dim S() As Double

For M = 1 To 6
    S = cPM.MeasureOverhead_Samples(500, 10, M)
    Debug.Print cPM.MethodName(M) & _
                "  min=" & Format$(cPM.Stats_Min(S), "0.000000000") & _
                "  median=" & Format$(cPM.Stats_Median(S), "0.000000000")
Next M
```

This is the quickest way to see, on **your** hardware, why method 5 is the default.

> [!TIP]
> Run this under `StrictMode = False` if you want the sweep to continue on a machine where a backend is unavailable, rather than stopping at the first raise.

---

## See also

- **[Statistics and Measurement](Statistics-and-Measurement)** — the harness and the `Stats_*` surface
- **[Timer Methods](Timer-Methods)** — backend characteristics
- **[Benchmarking Guidance](Benchmarking-Guidance)** — turning diagnostics into good measurements
