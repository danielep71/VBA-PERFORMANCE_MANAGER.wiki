# 📘 Core API

> **A timing operation is a session, not a pair of clock reads.**

<div align="center">

[![Members](https://img.shields.io/badge/Public_Members-41-217346?style=flat-square)](#-full-public-surface)
[![Model](https://img.shields.io/badge/Model-Session_Bound-00599C?style=flat-square)](#-the-session-model)
[![Version](https://img.shields.io/badge/Version-1.2.0-4c1d95?style=flat-square)](Version-History)

</div>

---

## 🎛️ Named values

Backends, pause strategies and error numbers are all selectable by name. The
values are unchanged, so `StartTimer 5` and `StartTimer cPM_MethodQPC` are
identical.

| Enum | Covers |
|---|---|
| `cPM_TimerMethod` | `cPM_MethodSession` (0) through `cPM_MethodNow` (6) |
| `cPM_PauseMethod` | `cPM_PauseSleep` (1) through `cPM_PauseNowLoop` (4) |
| `cPM_ReadStatus` | `cPM_ReadOK` and the five non-OK conditions |
| `cPM_Error` · `cPM_TWError` | Every error number this component raises |

> [!IMPORTANT]
> `cPM_TimerMethod` and `cPM_PauseMethod` share the numbers 1–4 and mean
> entirely different things. Separate types make `cPM.Pause 0.5,
> cPM_MethodTimeGetTime` a **compile error** rather than a silent wrong choice.

### `cPM_ReadStatus`

A returned zero means nothing on its own. The status is what qualifies it.

| Value | Meaning |
|---|---|
| `cPM_ReadOK` | The value is a real measurement |
| `cPM_ReadQpcFailed` | `QueryPerformanceCounter` failed |
| `cPM_ReadSystemTimeFailed` | `timeGetSystemTime` failed |
| `cPM_ReadSystemTimeFormatInvalid` | `timeGetSystemTime` returned an unexpected format |
| `cPM_ReadFallbackToMethod2` | The requested backend was unreadable; backend 2 was bound |
| `cPM_ReadElapsedInvalid` | The timing source moved backwards; the value was clamped |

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
> `StartTimer` is **transactional**. Every timestamp is captured into locals first, and class state is committed only after all fallible operations succeed. A failed QPC read under strict mode leaves the previous session completely untouched.

---

## ⏱️ The three core members

### `StartTimer`

```vb
cPM.StartTimer [iMethod], [AlignToNextTick], [RunLabel]
```

| Argument | Default | Meaning |
|---|:-:|---|
| `iMethod` | `5` | Timing backend — see **[Timer Methods](Timer-Methods)** |
| `AlignToNextTick` | `False` | Wait for the next observable tick before capturing the start |
| `RunLabel` | `""` | **New in 1.2.0.** Labels the run atomically |

> [!IMPORTANT]
> **Starting a session clears the run label.** A label set through `SetRunLabel` *before* `StartTimer` is silently discarded.
>
> Either pass it here — `cPM.StartTimer 5, False, "Baseline"` — or call `SetRunLabel` **after** `StartTimer`.

### `ElapsedSeconds`

```vb
ElapsedS = cPM.ElapsedSeconds([iMethod])
```

The canonical numeric surface and the low-overhead primitive. Returns a `Double` in seconds.

Passing `iMethod` validates it against the session; omitting it (or passing `0`) uses the session's backend.

Caches `T1`, `T2` and `ET` as a side effect.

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
> Nanosecond display precision is presentational. It does not imply measurement resolution at that scale.

---

## 🧬 Full public surface

<details open>
<summary><strong>⏱️ Core timing</strong></summary>

<br>

| Member | Signature |
|---|---|
| `StartTimer` | `(Optional iMethod As Integer = 5, Optional AlignToNextTick As Boolean = False, Optional RunLabel As String)` |
| `ElapsedSeconds` | `(Optional iMethod As Integer = 0) As Double` |
| `ElapsedTime` | `(Optional iMethod As Integer = 0, Optional ElapsedSecondsIn) As String` |

</details>

<details>
<summary><strong>📊 Measurement and statistics</strong></summary>

<br>

| Member | Returns |
|---|---|
| `MeasureProcedure(Name, [Iterations], [Warmup], [Method], [FailedReadsOut], [LastFailureStatusOut])` | `Double()` |
| `MeasureBaseline(EmptyProcName, [Iterations], [Warmup], [Method])` | `Double()` |
| `MeasureOverhead_Samples([Iterations], [Warmup], [Method])` | `Double()` |
| `Stats_Median` · `Stats_Min` · `Stats_Max` · `Stats_Mean` | `Double` |
| `Stats_Percentile(S, Percent)` · `Stats_StdDev` · `Stats_CoefficientOfVariation` | `Double` |
| `Stats_IsContaminated(S, [Threshold])` | `Boolean` |
| `Stats_Count(S)` | `Long` |
| `Stats_Text(S, [Caption])` | `String` |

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
| `ActiveMethodID` | `Integer` (get) | Backend bound to the session |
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
| `OverheadMeasurement_Seconds([Method], [Iterations])` | `Double` — mean only |
| `OverheadMeasurement_Text([Method], [Iterations], [In])` | `String` |
| `QPC_FrequencyPerSecond` · `QPC_FrequencyPerSecond_Value` | `String` · `Double` |
| `QPC_Get_SystemTickInterval` · `Get_SystemTickInterval` | `String` |

Full detail: **[Diagnostics and Benchmark Helpers](Diagnostics-and-Benchmark-Helpers)**.

</details>

<details>
<summary><strong>🧭 Execution control and environment</strong></summary>

<br>

| Member | Signature |
|---|---|
| `Pause` | `(dSeconds As Double, Optional iMethod As Integer = 1)` |
| `ResetEnvironment` | `()` |
| `TW_Turn_OFF` | `(Optional Except As TW_Enum = TW_Enum.None)` |
| `TW_Turn_ON` | `()` |
| `TW_IsActive` | `As Boolean` |
| `TW_ActiveSessionCount` | `As Long` |

Full detail: **[Execution Control and Environment](Execution-Control-and-Environment)** · **[Time-Waster Suppression](Time-Waster-Suppression)**.

</details>

---

## ⚠️ Behaviour change in 1.2.0

> [!IMPORTANT]
> **`Checkpoint` no longer overwrites the cached `T2` and `ET`.**
>
> It previously measured through `Me.ElapsedSeconds`, which cached its result and silently replaced any explicit measurement you were still holding. It now uses a non-mutating reader.

```vb
cPM.StartTimer 5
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
