# 📘 Core API

> **A timing operation is a session, not a pair of clock reads.**

<div align="center">

[![Members](https://img.shields.io/badge/Public_Members-44-217346?style=flat-square)](#-full-public-surface)
[![Model](https://img.shields.io/badge/Model-Session_Bound-00599C?style=flat-square)](#-the-session-model)
[![Version](https://img.shields.io/badge/Release-1.4.0-6f42c1?style=flat-square)](Version-History)

</div>

---

## 🎛️ Named values

Backends, pause strategies and error numbers are all selectable by name. The
values are the same, so `StartTimer 5` and `StartTimer cPM_MethodQPC` are
identical.

| Enum | Covers |
|---|---|
| `cPM_TimerMethod` | `cPM_MethodSession` (0) through `cPM_MethodNow` (6) |
| `cPM_PauseMethod` | `cPM_PauseSleep` (1) through `cPM_PauseNowLoop` (4) |
| `cPM_ReadStatus` | `cPM_ReadOK` and the five non-OK conditions |
| `cPM_Error` · `cPM_TWError` | Every error number this component raises |

> [!IMPORTANT]
> `cPM_TimerMethod` and `cPM_PauseMethod` share the numbers 1–4 and mean
> entirely different things. Their names improve IntelliSense and reviewability,
> but VBA still accepts compatible numeric values; the enum types do not replace
> runtime normalization and validation.

### `cPM_ReadStatus`

A returned zero means nothing on its own. The status is what qualifies it.

| Value | Meaning |
|---|---|
| `cPM_ReadOK` | The value is a real measurement |
| `cPM_ReadQpcFailed` | `QueryPerformanceCounter` failed |
| `cPM_ReadSystemTimeFailed` | `timeGetSystemTime` failed |
| `cPM_ReadSystemTimeFormatInvalid` | `timeGetSystemTime` returned an unexpected format |
| `cPM_ReadFallbackToMethod2` | The requested backend was unreadable; backend 2 was bound |
| `cPM_ReadElapsedInvalid` | Elapsed arithmetic was invalid; non-strict mode returned `0` |

One exception: a non-strict read before the first `StartTimer` returns `0` with
`cPM_ReadOK` — see **[Known Limitations](Known-Limitations#-a-non-strict-read-before-starttimer-reports-cpm_readok)**.

`cPM_ReadFallbackToMethod2` is not a failure. The session is valid and the
measurement usable — it records that the requested backend was coerced, so the
coercion is visible rather than silent.

The name says *read* because most failures are native read failures, but
`cPM_ReadElapsedInvalid` covers the arithmetic validation that follows a
successful read. Both make the returned zero meaningless in the same way, so
they share one channel.

---

## 🔒 The session model

`cPerformanceManager` binds a backend when the session starts and validates every elapsed read against it.

```text
1. StartTimer          bind a backend, clear checkpoint state
2. ... workload ...
3. ElapsedSeconds      read, validated against the bound backend
4. Checkpoint          optional sub-measurements
5. ReportAsArray/Text  optional export
6. ResetEnvironment    release environment changes
```

The session stores the active backend, the start timestamp, whether a session is live, and the checkpoint state. That is what makes it impossible to start with one clock and read with another.

> [!NOTE]
> `StartTimer` is **transactional**. Every timestamp is captured into locals
> first, and timer/checkpoint state is committed only after a valid start exists.
> A failed strict read preserves the previous session while publishing the new
> failure through `LastReadStatus` before it raises.

---

## ⏱️ The three core members

### `StartTimer`

```vb
cPM.StartTimer [iMethod], [AlignToNextTick], [RunLabel]
```

| Argument | Default | Meaning |
|---|:-:|---|
| `iMethod` | `cPM_MethodQPC` (`5`) | Timing backend — see **[Timer Methods](Timer-Methods)** |
| `AlignToNextTick` | `False` | Wait for the next observable tick before capturing the start |
| `RunLabel` | `""` | **New in 1.2.0.** Labels the run atomically |

> [!IMPORTANT]
> **Starting a session clears the run label.** A label set through `SetRunLabel` *before* `StartTimer` is silently discarded.
>
> Either pass it here — `cPM.StartTimer cPM_MethodQPC, False, "Baseline"` — or call `SetRunLabel` **after** `StartTimer`.

### `ElapsedSeconds`

```vb
ElapsedS = cPM.ElapsedSeconds([iMethod])
```

The canonical numeric surface and the low-overhead primitive. Returns a `Double` in seconds.

Passing `iMethod` validates it against the session; omitting it (or passing `0`) uses the session's backend.

Updates the cached end state (`T2` and `ET`) only after a successful read. `T1`
was established by `StartTimer`.

### `ElapsedTime`

```vb
Debug.Print cPM.ElapsedTime([iMethod], [ElapsedSecondsIn])
```

The presentation companion. Two modes:

| Called | Behaviour |
|---|---|
| `cPM.ElapsedTime` | **Measures**, then formats |
| `cPM.ElapsedTime(, ElapsedS)` | Formats the supplied value — **no second sample** |

```text
0:00:02 - 431 milliseconds - 908 microseconds - 200 nanoseconds
```

> [!TIP]
> When you need both the number and the string, measure once and format that value. Two bare calls report two different measurements.

> [!NOTE]
> Released v1.4.0 splits whole seconds through `Long`, so a supplied value above
> 2,147,483,647 seconds (about 68 years) raises an overflow. On `main` for v1.4.1,
> unreleased ([#30](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/30)), any value from 0 to 1E+15 seconds formats exactly, hours
> never wrap at 24, negatives clamp to 0 and larger values to 1E+15.

> [!NOTE]
> Nanosecond display precision is presentational. It does not imply measurement resolution at that scale.

---

## 🧬 Full public surface

<details open>
<summary><strong>⏱️ Core timing</strong></summary>

<br>

| Member | Signature |
|---|---|
| `StartTimer` | `(Optional iMethod As cPM_TimerMethod = cPM_MethodQPC, Optional AlignToNextTick As Boolean = False, Optional RunLabel As String)` |
| `ElapsedSeconds` | `(Optional iMethod As cPM_TimerMethod = cPM_MethodSession) As Double` |
| `ElapsedTime` | `(Optional iMethod As cPM_TimerMethod = cPM_MethodSession, Optional ElapsedSecondsIn) As String` |

</details>

<details>
<summary><strong>📊 Measurement and statistics</strong></summary>

<br>

| Member | Returns |
|---|---|
| `MeasureProcedure(ProcedureName, [Iterations], [WarmupIterations], [iMethod], [FailedReadsOut], [LastFailureStatusOut], [RejectedSamplesOut])` | `Double()` |
| `MeasureBaseline(EmptyProcedureName, [Iterations], [WarmupIterations], [iMethod], [FailedReadsOut], [LastFailureStatusOut], [RejectedSamplesOut])` | `Double()` |
| `MeasureOverhead_Samples([Iterations], [WarmupIterations], [iMethod], [FailedReadsOut], [LastFailureStatusOut], [RejectedSamplesOut])` | `Double()` |
| `Stats_Median` · `Stats_Min` · `Stats_Max` · `Stats_Mean` | `Double` |
| `Stats_Percentile(Samples, Percent)` · `Stats_StdDev` · `Stats_CoefficientOfVariation` | `Double` |
| `Stats_IsContaminated(Samples, [CvThreshold])` | `Boolean` |
| `Stats_Count(Samples)` | `Long` |
| `Stats_Text(Samples, [Caption])` | `String` |

Parameter names match the source, so they are valid named arguments.

> [!IMPORTANT]
> **Existing callers.** All three evidence outputs are optional and trailing, so
> every v1.3.0 call shape still compiles. Two behaviours differ: a measured
> cycle whose requested backend fell back is rejected rather than retained, and
> the counts read `-1` until the run reaches a publication point. See
> **[Statistics and Measurement](Statistics-and-Measurement)**.

Full detail: **[Statistics and Measurement](Statistics-and-Measurement)**.

</details>

<details>
<summary><strong>🧱 Checkpoints and reporting</strong></summary>

<br>

| Member | Signature |
|---|---|
| `Checkpoint` | `(CheckpointName As String, Optional NoteText As String)` |
| `CheckpointCount` | `As Long` |
| `SetRunLabel` | `(RunLabel As String)` |
| `RunLabel` | `As String` |
| `ClearCheckpoints` | `()` |
| `ReportAsArray` | `As Variant` |
| `ReportAsText` | `As String` |

Full detail: **[Checkpoint and Reporting](Checkpoint-and-Reporting)**.

</details>

<details>
<summary><strong>🔎 Session and state inspection</strong></summary>

<br>

| Member | Type | Meaning |
|---|---|---|
| `T1` | `Double` (get) | Raw start timestamp |
| `T2` | `Double` (get) | Raw end timestamp |
| `ET` | `Double` (get) | Last computed elapsed seconds |
| `ActiveMethodID` | `cPM_TimerMethod` (get) | Backend bound to the session |
| `HasActiveSession` | `Boolean` (get) | Whether a session is live |
| `MethodName(Idx)` | `String` (get) | Readable backend label; `""` outside 1–6 |
| `StrictMode` | `Boolean` (**get/let**) | Error policy |
| `LastReadStatus` | `cPM_ReadStatus` (get) | Outcome of the most recent attempt to obtain an elapsed value |

Full detail: **[State Inspection and Debugging](State-Inspection-and-Debugging)**.

</details>

<details>
<summary><strong>📉 Diagnostics</strong></summary>

<br>

| Member | Returns |
|---|---|
| `OverheadMeasurement_Seconds([iMethod], [Iterations])` | `Double` — mean only |
| `OverheadMeasurement_Text([iMethod], [Iterations], [OverheadSecondsIn])` | `String` |
| `QPC_FrequencyPerSecond` · `QPC_FrequencyPerSecond_Value` | `String` · `Double` |
| `QPC_Get_SystemTickInterval` · `Get_SystemTickInterval` | `String` |

> [!IMPORTANT]
> **Existing callers.** These signatures are unchanged, but
> `OverheadMeasurement_Seconds` derives its mean from retained samples only and
> can raise `ERR_CPM_MEASURE_NO_VALID_SAMPLES` where it previously always
> returned a `Double`. `OverheadMeasurement_Text` renders that one condition as
> `undefined (...)` and propagates every other error.

Full detail: **[Diagnostics and Benchmark Helpers](Diagnostics-and-Benchmark-Helpers)**.

</details>

<details>
<summary><strong>🧭 Execution control and environment</strong></summary>

<br>

| Member | Signature |
|---|---|
| `Pause` | `(dSeconds As Double, Optional iMethod As cPM_PauseMethod = cPM_PauseSleep)` |
| `ResetEnvironment` | `()` |
| `TW_Turn_OFF` | `(Optional Except As TW_Enum = TW_Enum.None)` |
| `TW_Turn_ON` | `()` |
| `TW_IsActive` | `As Boolean` |
| `TW_ActiveSessionCount` | `As Long` |
| `TW_CalculationExempted` | `As Boolean` |

Full detail: **[Execution Control and Environment](Execution-Control-and-Environment)** · **[Time-Waster Suppression](Time-Waster-Suppression)**.

</details>

---

## ⚠️ Behaviour change in 1.2.0

> [!IMPORTANT]
> **`Checkpoint` no longer overwrites the cached `T2` and `ET`.**
>
> It previously measured through `Me.ElapsedSeconds`, which cached its result and silently replaced any explicit measurement you were still holding. It now uses a non-mutating reader.

```vb
cPM.StartTimer cPM_MethodQPC
    '... work ...
ExplicitET = cPM.ElapsedSeconds     'cached in ET

cPM.Checkpoint "Phase 1"
cPM.Checkpoint "Phase 2"

Debug.Print cPM.ET                  '1.2.0: still ExplicitET
                                    '1.1.0: overwritten by the last checkpoint
```

If you relied on the old behaviour, read the checkpoint's cumulative value from `ReportAsArray` instead — it was a side effect, never a documented contract.

---

## 🛡️ The recommended pattern

```vb
Option Explicit

Public Sub Example_CoreAPI_SafePattern()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager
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

Three rules:

1. **Always** route cleanup through a `CleanExit` label.
2. **Always** call `ResetEnvironment` — `Class_Terminate` is a fallback, not the contract.
3. **Never** mix backends within one session.

---

## See also

- **[Timer Methods](Timer-Methods)** — choosing a backend
- **[Statistics and Measurement](Statistics-and-Measurement)** — repeated measurement
- **[Checkpoint and Reporting](Checkpoint-and-Reporting)** — structured instrumentation
- **[Strict Mode and Error Behavior](Strict-Mode-and-Error-Behavior)** — failure contracts
- **[Architecture and Internal Design](Architecture-and-Internal-Design)** — how it works inside

---

## 📆 Changed in v1.4.0

This page documents the **released v1.4.0 contract**, certified on the stated
64-bit Excel host. Real Office 32-bit execution remains unverified. See
**[published evidence](Testing-and-Validation#-what-the-published-evidence-proves)**.
Full change detail is in
**[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**.

- All three harness members gain trailing optional evidence outputs; no public
  member is added or removed, and the total remains 44
  ([#23](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/23), [#27](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/27), [#28](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/28)).
- Measurement vectors are backend-homogeneous; fallback cycles are rejected
  ([#23](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/23)).
- `OverheadMeasurement_Seconds` derives its mean from retained samples and can
  raise; `OverheadMeasurement_Text` degrades for that condition only
  ([#24](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/24)).
- Workbook qualification escapes apostrophes ([#25](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/25)).
- Enum documentation corrected to state VBA `Long` semantics ([#26](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/26)).
