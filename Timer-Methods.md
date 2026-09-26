# ⏰ Timer Methods

> **Six backends behind one session-bound interface. Use 5 unless you have a reason not to.**

<div align="center">

[![Backends](https://img.shields.io/badge/Backends-6-217346?style=flat-square)](#-the-six-backends)
[![Default](https://img.shields.io/badge/Default-QPC-c2185b?style=flat-square)](#-5--queryperformancecounter-recommended)
[![Rollover](https://img.shields.io/badge/Rollover-Handled-d97706?style=flat-square)](#-rollover-and-the-249-day-problem)

</div>

---

## 🧭 The six backends

| # | Backend | Practical characteristic | Monotonic | Rollover |
|:-:|---|---|:-:|---|
| **1** | `Timer` | Wall-clock, host-dependent coarse granularity | — | Every 24 h at midnight |
| **2** | `GetTickCount` / `GetTickCount64` | Millisecond units; effective granularity is host-dependent | ✅ | Win32 ≈49.7 days · Win64 none in practical sessions |
| **3** | `timeGetTime` | Millisecond counter; requests 1 ms timer resolution while held | ✅ | ≈49.7 days |
| **4** | `timeGetSystemTime` | Millisecond counter with validated `TIME_MS` format | ✅ | ≈49.7 days |
| **5** | **`QueryPerformanceCounter`** | **High-resolution; frequency is reported by the host** | ✅ | None in practical sessions |
| **6** | `Now() * 86400` | Wall-clock, roughly second-scale | — | — |

Select with the first argument to `StartTimer`:

```vb
cPM.StartTimer cPM_MethodQPC          'QPC — the default
```

---

## 🏛️ Three families

<table>
<tr><td width="33%" valign="top">

### 🕰️ VBA-native clocks

**Methods 1 and 6**

`Timer` and `Now()`. No API dependency, so conceptually portable — but coarse, and neither is monotonic.

Useful for teaching and comparison. Not a benchmark path.

</td><td width="33%" valign="top">

### 📟 Millisecond counters

**Methods 2, 3, 4**

Windows uptime and multimedia counters. Monotonic, millisecond-scale, and subject to 32-bit rollover on Win32.

Practical for medium-duration work.

</td><td width="33%" valign="top">

### ⚡ Performance counter

**Method 5**

`QueryPerformanceCounter`. Monotonic and high-resolution, and the recommended
backend for fine-grained benchmarking.

The default, and the path the class optimises.

</td></tr>
</table>

---

## ⚡ 5 — QueryPerformanceCounter (recommended)

```vb
cPM.StartTimer cPM_MethodQPC
```

QPC ticks and frequency are stored as `Currency`, which VBA represents with a
scaled 64-bit payload. The common scale cancels in the tick-delta/frequency
ratio before conversion to `Double`; the final floating-point result remains
subject to ordinary `Double` rounding.

Windows documents QPC as a high-resolution, monotonically nondecreasing
counter whose frequency is fixed at system boot. See
**[Acquiring high-resolution time stamps](https://learn.microsoft.com/en-us/windows/win32/sysinfo/acquiring-high-resolution-time-stamps)**.

Availability is checked once in `Class_Initialize`. If QPC is unavailable:

| Mode | Behaviour |
|---|---|
| Strict | Raises `ERR_CPM_QPC_UNAVAILABLE` |
| Non-strict | Falls back to method 2 |

> [!NOTE]
> Method 5 deliberately skips the negative-elapsed validation applied to the other backends. QPC is monotonic, and method 5 is the default hot path — the extra call is not justified there.

Inspect the backend with **[diagnostics](Diagnostics-and-Benchmark-Helpers)**:

```vb
Debug.Print cPM.QPC_FrequencyPerSecond          'ticks per second
Debug.Print cPM.QPC_Get_SystemTickInterval      'seconds per tick
```

---

## 🔁 Rollover and the 24.9-day problem

Backends 2, 3 and 4 are **32-bit millisecond counters** on Win32. VBA stores them in a signed `Long`, so once the counter passes 2³¹ ms — roughly **24.9 days of uptime** — the raw value reads as negative.

The class handles this in two stages:

| Helper | Role |
|---|---|
| `UInt32ToDouble` | Maps a signed `Long` back into the logical unsigned 0 – 4 294 967 295 range |
| `RolloverSeconds` | Supplies the correct wrap period per backend, in seconds |

On Win64, backend 2 uses `GetTickCount64` and `RolloverSeconds` returns **0** — there is no wrap to correct.

> [!IMPORTANT]
> This is the class of bug that only appears on machines with long uptime, which is precisely when nobody is testing. Both helpers are covered by dedicated boundary tests at 0, 2 147 483 647, the sign-bit boundary, and −1.

---

## 🛑 Backwards-moving clocks

After rollover correction, a negative elapsed time can only mean the timing source moved backwards. That makes the measurement **invalid**, not merely imprecise.

| Mode | Behaviour |
|---|---|
| Strict | Raises `ERR_CPM_NEGATIVE_ELAPSED` |
| Non-strict | Returns `0` with `cPM_ReadElapsedInvalid` |

Backends 1, 2, 3, 4 and 6 all route through `Elapsed_Validate`, but the check
can fire only where the preceding correction leaves a negative value:

| Backend | A negative raw delta… | Backward step detectable |
|---|---|:-:|
| 1 `Timer` | gains 86 400 s (midnight) | — |
| 2 on 32-bit Office · 3 · 4 | gains one 32-bit wrap (≈49.7 days) | — |
| 2 on 64-bit Office | is left unchanged (`RolloverSeconds` = 0) | ✅ |
| 6 `Now` | is left unchanged | ✅ |

On a wrap-corrected backend, a backward step of δ is reported as the wrap period
minus δ: modular arithmetic cannot tell it from a genuine wrap. Backends 2–4 are
uptime counters, so this is a boundary of the arithmetic rather than an expected
event. Backend 5 skips the check because QPC is monotonic.

---

## 🎯 `AlignToNextTick`

```vb
cPM.StartTimer cPM_MethodQPC, True
```

Polls until the counter advances, so the session starts on a fresh tick rather than partway through one.

> [!WARNING]
> Alignment is a **tight polling loop**. It is bounded by a finite spin guard (`CPM_ALIGN_MAX_SPINS`), and exceeding that guard raises `ERR_CPM_ALIGN_TICK_TIMEOUT` in strict mode. Use it only for deliberate micro-benchmarks; the polling cost is real.

Method 6 cannot be meaningfully aligned at this granularity and returns immediately.

---

## 🔒 Session binding

Once `StartTimer` binds a backend, every elapsed read is validated against it:

```vb
cPM.StartTimer cPM_MethodQPC                'bind QPC
Debug.Print cPM.ElapsedSeconds(cPM_MethodTickCount)   'strict mode: raises
```

| Mode | Behaviour on mismatch |
|---|---|
| Strict | Raises `ERR_CPM_METHOD_MISMATCH` |
| Non-strict | Silently uses the session's backend |

This makes the most common VBA timing bug — measuring with one clock and reading with another — structurally impossible.

---

## 📊 Choosing

| Situation | Backend |
|---|---|
| Anything you plan to draw conclusions from | **5** |
| QPC unavailable | **2** |
| Millisecond work, want 1 ms timer resolution | **3** |
| Comparing backends, teaching, diagnostics | **1** and **6** |
| Compatibility, teaching, or wall-clock comparison | **6** |

> [!TIP]
> Before benchmarking anything small, establish your observed empty-cycle floor:
> ```vb
> Debug.Print cPM.Stats_Min(cPM.MeasureOverhead_Samples(1000, 10))
> ```
> When the workload is at or below that scale, instrument cost can dominate;
> amplify the workload before interpreting small differences.

---

## See also

- **[Core API](Core-API)** — the session model
- **[Statistics and Measurement](Statistics-and-Measurement)** — repeated measurement
- **[Diagnostics and Benchmark Helpers](Diagnostics-and-Benchmark-Helpers)** — frequency and tick interval
- **[Strict Mode and Error Behavior](Strict-Mode-and-Error-Behavior)** — the failure contracts
