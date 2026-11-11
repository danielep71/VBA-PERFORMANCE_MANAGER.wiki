# 🛡️ Strict Mode and Error Behavior

> **The class does not merely read clocks. It validates that you are using the session coherently.**

<div align="center">

[![Default](https://img.shields.io/badge/Default-True-2ea44f?style=flat-square)](#%EF%B8%8F-the-property)
[![Scope](https://img.shields.io/badge/Scope-Per_Instance-00599C?style=flat-square)](#-scope-and-inheritance)
[![Reference](https://img.shields.io/badge/Full_Reference-Error_Numbers-d97706?style=flat-square)](Error-Handling-and-Strict-Mode)

</div>

---

> [!NOTE]
> This page is the **quick reference**. For the complete error-number table, the failure categories, and handling patterns, see **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)**.

---

## 🎚️ The property

```vb
cPM.StrictMode = True      'default
Debug.Print cPM.StrictMode
```

A public `Boolean` with both `Get` and `Let`. It can be changed at any time, including mid-session.

| Value | Meaning |
|:-:|---|
| `True` | **Fail fast.** Invalid usage raises immediately |
| `False` | **Fall back.** Documented recovery where one is defined |

---

## ⚖️ At a glance

| Condition | Strict | Non-strict |
|---|---|---|
| Invalid `StartTimer` method | 🔴 Raises | 🟡 Falls back to 5 |
| QPC unavailable | 🔴 Raises | 🟡 Falls back to 2 |
| Elapsed read before `StartTimer` | 🔴 Raises | 🟡 Returns 0; status stays OK |
| Read method ≠ session method | 🔴 Raises | 🟡 Uses session method |
| Negative elapsed after correction | 🔴 Raises | 🟡 Clamps to 0 |
| QPC read failure | 🔴 Raises | 🟡 Returns 0 |
| `timeGetSystemTime` failure | 🔴 Raises | 🟡 Returns 0 |
| Alignment spin guard exceeded | 🔴 Raises | 🟡 Current timestamp |

---

## 🧱 What `StrictMode` does *not* control

Contract violations always raise, regardless of the setting, because no fallback would be meaningful:

- `Checkpoint` called before `StartTimer`
- `SetRunLabel` called after the first checkpoint of the session
- statistics requested for an empty sample vector
- a percentile outside 0–100
- a blank procedure name passed to `MeasureProcedure`
- a blank baseline procedure name
- an undefined coefficient of variation or negative CV threshold
- a timing vector containing negative or non-finite observations (on `main` for v1.4.1, also any above 1E+15 s)
- a blank instance key in the shared TW manager
- an exhausted shared instance-key space (on `main` for v1.4.1)

> [!IMPORTANT]
> There is no sensible fallback for "compute the median of nothing". These are programming errors, not environment conditions.

---

## 🔗 Scope and inheritance

`StrictMode` is **per instance**. Two objects can hold different policies simultaneously.

The measurement harness propagates it: `MeasureProcedure`, its
`MeasureBaseline` delegate, and `MeasureOverhead_Samples` create an isolated
worker and mirror the caller's policy onto it, so a strict caller gets a strict
measurement.

> [!IMPORTANT]
> A non-strict start fallback no longer contaminates a harness vector: the cycle
> is rejected and counted in `RejectedSamplesOut`, so every retained element used
> the requested backend.
>
> The cost is samples. On a host that cannot start the requested backend, a
> non-strict run returns a shorter vector, or raises
> `ERR_CPM_MEASURE_NO_VALID_SAMPLES` when nothing survives, and a rejected cycle
> does not dispatch the workload. Strict mode fails fast instead.

---

## 💡 Recommendation

> [!TIP]
> **Keep strict mode on.** It is the default for a reason.
>
> A silent `0` is worse than a raised error: it looks like a measurement, propagates into averages and comparisons, and is discovered — if at all — long after the cause.

Reach for non-strict mode only when you genuinely want the documented fallback, for example a diagnostic sweep across all six backends on a machine where QPC may be absent:

```vb
Dim M As cPM_TimerMethod
Dim ElapsedS As Double
Dim StartStatus As cPM_ReadStatus
Dim ReadStatus As cPM_ReadStatus

cPM.StrictMode = False
For M = cPM_MethodTimer To cPM_MethodNow
    cPM.StartTimer M               'a defined fallback may keep the sweep running
    StartStatus = cPM.LastReadStatus
    cPM.Pause 0.01, cPM_PauseSleep
    ElapsedS = cPM.ElapsedSeconds
    ReadStatus = cPM.LastReadStatus
    Debug.Print "requested=" & M, _
                "actual=" & cPM.ActiveMethodID, _
                "start=" & StartStatus, _
                "read=" & ReadStatus, ElapsedS
Next M
```

`ActiveMethodID` reports what was actually bound. Capture the status immediately
after `StartTimer`, because `ElapsedSeconds` resets it to describe the elapsed
read. This sweep is diagnostic output, not a backend-homogeneous benchmark.

---

## See also

- **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)** — full error-number reference
- **[Timer Methods](Timer-Methods)** — backend availability and fallbacks
- **[Core API](Core-API)** — the session model
