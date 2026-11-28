# 🚨 Error Handling and Strict Mode

> **Every error number raised by the component is a named constant — no bare `vbObjectError` offset appears anywhere in the code.**

<div align="center">

[![Constants](https://img.shields.io/badge/Error_Values-31_Named-217346?style=flat-square)](#-complete-error-number-reference)
[![Magic numbers](https://img.shields.io/badge/Magic_Numbers-Zero-2ea44f?style=flat-square)](#-complete-error-number-reference)
[![Default](https://img.shields.io/badge/StrictMode-True_by_default-d97706?style=flat-square)](#%EF%B8%8F-what-strictmode-controls)

</div>

---

## 🎯 Why this page matters

A timing utility can fail in two very different ways:

1. **The environment cannot do what was asked** — QPC unavailable, an API call failed.
2. **The caller used the session incorrectly** — reading before starting, mixing backends, labelling too late.

`cPerformanceManager` addresses both explicitly, through session validation, backend availability checks, the `StrictMode` property, and contract validation on the checkpoint surface.

> [!NOTE]
> v1.2.0 removed bare error offsets from shipped source. v1.3.0 exposes the
> complete named set through `cPM_Error` and `cPM_TWError`: 24 class errors and
> 6 companion-module errors. v1.4.1 adds a seventh companion-module error,
> `ERR_TW_KEY_SPACE_EXHAUSTED`, for 31 in all.

---

## 🎚️ What `StrictMode` controls

```vb
cPM.StrictMode = True     'default
```

`StrictMode` decides whether the class **fails fast** or **falls back** where a fallback has been explicitly defined.

It governs fallback policy for timer start/read operations, alignment,
multimedia timer-resolution acquisition/release, and a Calculation request that
cannot be honored by the shared TimeWasters manager. It does not turn contract
violations into usable results.

---

## ⚖️ Strict versus non-strict

| Condition | Strict | Non-strict |
|---|---|---|
| Invalid method passed to `StartTimer` | Raises | Falls back to **5** |
| QPC requested but unavailable | Raises | Falls back to **2** |
| `ElapsedSeconds` before `StartTimer` | Raises | Returns `0`; `LastReadStatus` stays `cPM_ReadOK` |
| Invalid explicit elapsed method | Raises | Uses the session method |
| Explicit method ≠ session method | Raises | Uses the session method |
| Resolved method impossible | Raises | Returns `0` |
| Negative elapsed after rollover correction | Raises after publishing status | Returns `0` with `cPM_ReadElapsedInvalid` |
| QPC read failure | Raises after publishing status | Returns `0` with `cPM_ReadQpcFailed` |
| `timeGetSystemTime` failure or wrong format | Raises after publishing status | Returns `0` with the corresponding status |
| `timeBeginPeriod(1)` failure | Raises | Continues without 1 ms resolution |
| `timeEndPeriod(1)` failure | Raises **after** TW cleanup | Does not raise; the request remains marked for a later cleanup retry |
| Tick alignment exceeds the spin guard | Raises | Returns a current timestamp |

> [!IMPORTANT]
> Non-strict mode does not make errors disappear — it substitutes a **documented** fallback. A returned `0` is not a measurement; it is the absence of one.

---

## 🧱 Contract errors outside `StrictMode`

Checkpoint and statistics validation is **not** governed by `StrictMode`. These always raise, because there is no meaningful fallback:

| Condition | Constant |
|---|---|
| `Checkpoint` before `StartTimer` | `ERR_CPM_CHECKPOINT_NO_SESSION` |
| `SetRunLabel` after the first checkpoint of the session | `ERR_CPM_RUNLABEL_AFTER_CAPTURE` |
| Statistics requested for an empty or uninitialised vector | `ERR_CPM_STATS_NO_SAMPLES` |
| Percentile outside 0–100 | `ERR_CPM_STATS_BAD_PERCENTILE` |
| Blank procedure name in `MeasureProcedure` | `ERR_CPM_MEASURE_BLANK_PROC` |
| Undefined coefficient of variation | `ERR_CPM_STATS_UNDEFINED_CV` |
| Negative contamination threshold | `ERR_CPM_STATS_BAD_CV_THRESHOLD` |
| Blank procedure name in `MeasureBaseline` | `ERR_CPM_MEASURE_NO_BASELINE` |
| No measured harness sample retained | `ERR_CPM_MEASURE_NO_VALID_SAMPLES` |
| Negative or non-finite timing observation (from v1.4.1: negative, NaN, or above 1E+15 s) | `ERR_CPM_STATS_OUT_OF_DOMAIN` |
| Blank instance key in the shared TW manager | `ERR_TW_BEGIN_BLANK_KEY` · `ERR_TW_END_BLANK_KEY` · `ERR_TW_ISACTIVE_BLANK_KEY` |
| Shared instance-key space exhausted after 1E+15 keys (from v1.4.1) | `ERR_TW_KEY_SPACE_EXHAUSTED` |
| `Nothing` passed to `cPM_Report_WriteToRange` | `ERR_TW_REPORT_NO_INSTANCE` · `ERR_TW_REPORT_NO_TARGET` |

---

## 📋 Complete error number reference

All offsets are relative to `vbObjectError`.

### `cPerformanceManager`

| Offset | Constant | Raised when |
|---:|---|---|
| `+1000` | `ERR_CPM_INVALID_START_METHOD` | Invalid method passed to `StartTimer` |
| `+1001` | `ERR_CPM_QPC_UNAVAILABLE` | QPC requested but unavailable |
| `+1002` | `ERR_CPM_NO_ACTIVE_SESSION` | Elapsed read before `StartTimer` |
| `+1003` | `ERR_CPM_INVALID_ELAPSED_METHOD` | Invalid explicit method on an elapsed read |
| `+1004` | `ERR_CPM_METHOD_MISMATCH` | Explicit method ≠ session method on an elapsed read; also raised defensively by the measurement harnesses when a start transaction reports success but binds a different backend — distinguish the two by `Err.Source` |
| `+1005` | `ERR_CPM_RESOLVED_METHOD_INVALID` | Defensive: resolved method impossible |
| `+1007` | `ERR_CPM_QPC_READ_FAILED` | `QueryPerformanceCounter` failed |
| `+1008` | `ERR_CPM_TIMEBEGINPERIOD_FAILED` | `timeBeginPeriod(1)` failed |
| `+1009` | `ERR_CPM_TIMEENDPERIOD_FAILED` | `timeEndPeriod(1)` failed |
| `+1010` | `ERR_CPM_ALIGN_TICK_TIMEOUT` | Tick alignment exceeded the spin guard |
| `+1011` | `ERR_CPM_TIMEGETSYSTEMTIME_FAILED` | `timeGetSystemTime` failed |
| `+1012` | `ERR_CPM_TIMEGETSYSTEMTIME_FORMAT` | `timeGetSystemTime` returned a non-`TIME_MS` format |
| `+1013` | `ERR_CPM_NEGATIVE_ELAPSED` | Elapsed negative after rollover correction |
| `+1014` | `ERR_CPM_START_CAPTURE_FAILED` | Defensive: neither requested nor fallback backend supplied a valid start |
| `+1020` | `ERR_CPM_CHECKPOINT_NO_SESSION` | `Checkpoint` before `StartTimer` |
| `+1021` | `ERR_CPM_RUNLABEL_AFTER_CAPTURE` | Run label set after capture began |
| `+1030` | `ERR_CPM_STATS_NO_SAMPLES` | Statistics on an empty vector |
| `+1031` | `ERR_CPM_STATS_BAD_PERCENTILE` | Percentile outside 0–100 |
| `+1032` | `ERR_CPM_MEASURE_BLANK_PROC` | Blank procedure name |
| `+1033` | `ERR_CPM_STATS_UNDEFINED_CV` | Coefficient of variation requested for a non-positive mean |
| `+1034` | `ERR_CPM_STATS_BAD_CV_THRESHOLD` | Negative contamination threshold |
| `+1035` | `ERR_CPM_MEASURE_NO_BASELINE` | Blank procedure name passed to `MeasureBaseline` |
| `+1036` | `ERR_CPM_MEASURE_NO_VALID_SAMPLES` | No measured sample was retained: every cycle either failed to read or was rejected for backend fallback. The description names which |
| `+1037` | `ERR_CPM_STATS_OUT_OF_DOMAIN` | Sample vector contains a negative or non-finite value. From v1.4.1: a negative value, NaN, or a value above 1E+15 seconds |

### `M_cPM_TimeWasters`

| Offset | Constant | Raised when |
|---:|---|---|
| `+2200` | `ERR_TW_BEGIN_BLANK_KEY` | Blank key passed to `PM_TW_BeginSession` |
| `+2201` | `ERR_TW_END_BLANK_KEY` | Blank key passed to `PM_TW_EndSession` |
| `+2202` | `ERR_TW_ISACTIVE_BLANK_KEY` | Blank key passed to `PM_TW_IsInstanceActive` |
| `+2203` | `ERR_TW_CALCULATION_UNAVAILABLE` | Calculation suppression requested but no baseline could be captured |
| `+2204` | `ERR_TW_KEY_SPACE_EXHAUSTED` | From v1.4.1: the shared instance-key counter has issued 1E+15 keys; it never wraps |
| `+2600` | `ERR_TW_REPORT_NO_INSTANCE` | `Nothing` instance passed to the report writer |
| `+2601` | `ERR_TW_REPORT_NO_TARGET` | `Nothing` target range passed to the report writer |

> [!NOTE]
> These are exposed as the public `cPM_Error` and `cPM_TWError` enums, so a
> caller can trap `ERR_CPM_STATS_UNDEFINED_CV` by name rather than by offset.
>
> The numbering leaves deliberate gaps between groups — `10xx` core, `102x` checkpoints, `103x` statistics, `22xx` TW sessions, `26xx` report output — so a new error can be added to any group without disturbing the others.

---

## 🗂️ Three categories of failure

<table>
<tr><td width="33%" valign="top">

### 🐛 Caller misuse

Invalid method, elapsed before start, method mismatch, checkpoint before start, late run label.

**Almost always a bug in calling code.** Strict mode surfaces it immediately.

</td><td width="33%" valign="top">

### 🖥️ Environment

QPC unavailable, `timeGetSystemTime` failed, `timeBeginPeriod` refused, negative elapsed.

**The machine cannot do what was asked.** Fall back deliberately or fail.

</td><td width="33%" valign="top">

### 🛡️ Defensive

`ERR_CPM_RESOLVED_METHOD_INVALID`.

**Should never fire.** If it does, internal state is inconsistent and it is worth reporting as an issue.

</td></tr>
</table>

---

## 🧯 Handling errors in practice

```vb
Public Sub Example_ErrorHandling()

    Dim cPM  As cPerformanceManager
    Dim Dummy As Double

    Set cPM = New cPerformanceManager
    cPM.StrictMode = True
    cPM.StartTimer cPM_MethodQPC

    On Error Resume Next
    Dummy = cPM.ElapsedSeconds(cPM_MethodTickCount)   'mismatched backend

    If Err.Number <> 0 Then
        Debug.Print "Number : " & Err.Number
        Debug.Print "Source : " & Err.Source
        Debug.Print "Text   : " & Err.Description
        Err.Clear
    End If
    On Error GoTo 0

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

Every component-raised error carries a `Source` naming the class/module and
operation. An error raised by a procedure invoked through `Application.Run`
retains that procedure's own error identity after worker cleanup.

---

## ✅ Recommended policy

- **Develop and test in strict mode.** It exposes mistakes at the point of misuse rather than as a wrong number later.
- **Use non-strict only deliberately**, when you understand what the fallback means for correctness.
- **Always clean up through a `CleanExit` path**, so `ResetEnvironment` runs whether or not an error fired.
- **Treat component errors as evidence, not noise.** Preserve number, source,
  description, `LastReadStatus`, active backend, and cleanup outcome before
  deciding whether a retry or fallback is valid.

---

## See also

- **[Strict Mode and Error Behavior](Strict-Mode-and-Error-Behavior)** — condensed summary
- **[Core API](Core-API)** — the session model these rules protect
- **[Known Limitations](Known-Limitations)** — documented boundaries
- **[Testing and Validation](Testing-and-Validation)** — how the error paths are verified
