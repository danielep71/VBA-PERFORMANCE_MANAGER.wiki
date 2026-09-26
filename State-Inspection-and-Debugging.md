# 🔎 State Inspection and Debugging

> **The supported diagnostic view of timing, cache, status, and shared-scope state.**

<div align="center">

[![Surfaces](https://img.shields.io/badge/Inspection_Surfaces-13-217346?style=flat-square)](#-the-surfaces)
[![Read only](https://img.shields.io/badge/Mostly-Read_Only-00599C?style=flat-square)](#-the-surfaces)
[![Changed](https://img.shields.io/badge/1.2.0-T2_·_ET_Semantics-d97706?style=flat-square)](#%EF%B8%8F-behaviour-change-in-120)

</div>

---

## 🧭 The surfaces

| Member | Type | Meaning |
|---|---|---|
| `HasActiveSession` | `Boolean` | Whether `StartTimer` has established a session |
| `ActiveMethodID` | `cPM_TimerMethod` | Backend bound to the session; `cPM_MethodSession` (`0`) before the first `StartTimer` |
| `MethodName(Idx)` | `String` | Readable backend label; `""` outside the six concrete backends |
| `T1` | `Double` | Last raw start timestamp |
| `T2` | `Double` | Last raw end timestamp |
| `ET` | `Double` | Last computed elapsed seconds |
| `RunLabel` | `String` | Current session run label |
| `CheckpointCount` | `Long` | Checkpoints captured in the current session |
| `StrictMode` | `Boolean` | Whether contract and read failures raise; defaults to `True` |
| `LastReadStatus` | `cPM_ReadStatus` | Outcome of this instance's latest relevant timing operation |
| `TW_IsActive` | `Boolean` | Whether this instance owns a suppression session |
| `TW_ActiveSessionCount` | `Long` | Number of shared suppression sessions |
| `TW_CalculationExempted` | `Boolean` | Whether any active request currently exempts calculation |

All are read-only except `StrictMode`, which also has a `Let`.

> [!TIP]
> `MethodName` never raises on a bad index — it returns an empty string. That makes `cPM.MethodName(cPM.ActiveMethodID)` safe to call even before a session starts.

---

## 📐 What `T1` and `T2` actually contain

The **meaning depends on the bound backend**:

| Backend | `T1` / `T2` hold |
|---|---|
| 1 `Timer` | Seconds since midnight |
| 2 `GetTickCount` | Seconds since boot |
| 3 `timeGetTime` | Seconds since boot |
| 4 `timeGetSystemTime` | Seconds from a millisecond source |
| 5 `QPC` | The class's internal `Currency`-backed counter representation, exposed as `Double` |
| 6 `Now` | `Now() * 86400` |

> [!WARNING]
> For backend 5, `T1` and `T2` are implementation-level diagnostics, not a
> public raw-tick contract. The WinAPI counter is stored in VBA `Currency`, whose
> fixed-point scale is visible after `CDbl`; dividing their difference by the
> public true-Hz value would therefore be wrong. Use `ElapsedSeconds`, where the
> identical `Currency` scale cancels between the counter delta and frequency.

---

## ⚠️ Behaviour change in 1.2.0

> [!IMPORTANT]
> **`Checkpoint` no longer updates `T2` and `ET`.**
>
> It previously measured through `Me.ElapsedSeconds`, which cached and therefore overwrote any explicit measurement you were still holding.

What updates the cache now:

| Call | Updates `T2` / `ET`? |
|---|:-:|
| `ElapsedSeconds` | ✅ |
| `ElapsedTime` with no `ElapsedSecondsIn` | ✅ (measures internally) |
| `ElapsedTime(, ElapsedS)` | — (formats only) |
| `Checkpoint` | — **changed in 1.2.0** |
| `Pause` | — (uses locals) |
| `MeasureProcedure` · `MeasureBaseline` · `MeasureOverhead_Samples` | — (isolated worker) |

```vb
cPM.StartTimer cPM_MethodQPC
    '... work ...
ExplicitET = cPM.ElapsedSeconds

cPM.Checkpoint "Phase 1"

Debug.Print cPM.ET        '1.2.0: still ExplicitET
```

To read a checkpoint's cumulative time, take it from `ReportAsArray` column 8 — that has always been the documented route.

---

## 🧪 A full state dump

```vb
Option Explicit

Public Sub Example_StateDump()

    Dim cPM As cPerformanceManager
    Set cPM = New cPerformanceManager

    Debug.Print "--- before StartTimer ---"
    Dump cPM

    cPM.StartTimer cPM_MethodQPC, False, "Run A"
    cPM.Pause 0.05, cPM_PauseSleep
    cPM.Checkpoint "Phase 1"

    Debug.Print "ElapsedSeconds   = " & cPM.ElapsedSeconds

    Debug.Print "--- after measurement ---"
    Dump cPM
    Debug.Print "ElapsedTime      = " & cPM.ElapsedTime(, cPM.ET)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub

Private Sub Dump(ByVal cPM As cPerformanceManager)
    Debug.Print "HasActiveSession = " & cPM.HasActiveSession
    Debug.Print "ActiveMethodID   = " & cPM.ActiveMethodID
    Debug.Print "MethodName       = [" & cPM.MethodName(cPM.ActiveMethodID) & "]"
    Debug.Print "StrictMode       = " & cPM.StrictMode
    Debug.Print "T1               = " & cPM.T1
    Debug.Print "T2               = " & cPM.T2
    Debug.Print "ET               = " & cPM.ET
    Debug.Print "RunLabel         = [" & cPM.RunLabel & "]"
    Debug.Print "CheckpointCount  = " & cPM.CheckpointCount
    Debug.Print "LastReadStatus   = " & cPM.LastReadStatus
    Debug.Print "TW_IsActive      = " & cPM.TW_IsActive
    Debug.Print "TW_SessionCount  = " & cPM.TW_ActiveSessionCount
    Debug.Print "TW_CalcExempted  = " & cPM.TW_CalculationExempted
End Sub
```

> [!NOTE]
> `LastReadStatus` belongs to the caller instance. The measurement harness uses
> an isolated worker, so all three harness members report worker failures through
> `FailedReadsOut`, `LastFailureStatusOut` and `RejectedSamplesOut`; they
> deliberately do not overwrite the caller's status.
>
> `LastReadStatus` is also per-operation and reset by each read, so a start
> fallback is gone once `ElapsedSeconds` runs. `ActiveMethodID` is the durable
> backend indicator: compare it against the backend you requested.

---

## 🩺 Debugging a suspect measurement

| Symptom | Check |
|---|---|
| Elapsed is `0` | `HasActiveSession` — and whether `StrictMode` is `False`, masking a raise |
| Elapsed is implausibly large | `ActiveMethodID` — a fallback may have bound a different backend |
| Elapsed returned `0` in non-strict mode | Read `LastReadStatus` immediately after the call; non-OK means no measurement was obtained. Before the first `StartTimer` it stays OK, so check `HasActiveSession` too |
| Elapsed differs between two reads | Each bare `ElapsedTime` measures again. Pass `ElapsedSecondsIn` |
| `ET` is not what you expected | Something re-measured. Check the table above |
| Excel still suppressed after a run | `TW_ActiveSessionCount`; use `PM_TW_EndAllSessions` only while the shared baseline still exists, otherwise restart Excel |
| Run label vanished | It was set **before** `StartTimer`, or `ClearCheckpoints` cleared it. Pass it to `StartTimer`, or set it again after the clear |

---

## See also

- **[Core API](Core-API)** — the session model
- **[Timer Methods](Timer-Methods)** — what each backend's raw timestamps mean
- **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)** — why a `0` may be a masked error
