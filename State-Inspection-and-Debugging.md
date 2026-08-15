# 🔎 State Inspection and Debugging

> **Everything the session knows about itself, exposed for diagnostics.**

<div align="center">

[![Surfaces](https://img.shields.io/badge/Inspection_Surfaces-8-217346?style=flat-square)](#-the-surfaces)
[![Read only](https://img.shields.io/badge/Mostly-Read_Only-00599C?style=flat-square)](#-the-surfaces)
[![Changed](https://img.shields.io/badge/1.2.0-T2_·_ET_Semantics-d97706?style=flat-square)](#%EF%B8%8F-behaviour-change-in-120)

</div>

---

## 🧭 The surfaces

| Member | Type | Meaning |
|---|---|---|
| `HasActiveSession` | `Boolean` | Whether `StartTimer` has established a session |
| `ActiveMethodID` | `Integer` | Backend bound to the session; `0` before the first `StartTimer` |
| `MethodName(Idx)` | `String` | Readable backend label; `""` outside 1–6 |
| `T1` | `Double` | Last raw start timestamp |
| `T2` | `Double` | Last raw end timestamp |
| `ET` | `Double` | Last computed elapsed seconds |
| `RunLabel` | `String` | Current session run label |
| `CheckpointCount` | `Long` | Checkpoints captured in the current session |

All are read-only. `StrictMode` is the only inspection-adjacent member with a `Let`.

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
| 5 `QPC` | **Raw QPC ticks**, as `CDbl` |
| 6 `Now` | `Now() * 86400` |

> [!WARNING]
> For backend 5, `T2 - T1` is a **tick** count, not seconds. Dividing by `QPC_FrequencyPerSecond_Value` converts it. Use `ElapsedSeconds` rather than doing this yourself.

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
| `MeasureProcedure` · `MeasureOverhead_Samples` | — (isolated worker) |

```vb
cPM.StartTimer 5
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

    cPM.StartTimer 5, False, "Run A"
    cPM.Pause 0.05, 1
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
    Debug.Print "TW_IsActive      = " & cPM.TW_IsActive
    Debug.Print "TW_SessionCount  = " & cPM.TW_ActiveSessionCount
End Sub
```

---

## 🩺 Debugging a suspect measurement

| Symptom | Check |
|---|---|
| Elapsed is `0` | `HasActiveSession` — and whether `StrictMode` is `False`, masking a raise |
| Elapsed is implausibly large | `ActiveMethodID` — a fallback may have bound a different backend |
| Elapsed differs between two reads | Each bare `ElapsedTime` measures again. Pass `ElapsedSecondsIn` |
| `ET` is not what you expected | Something re-measured. Check the table above |
| Excel still frozen after a run | `TW_ActiveSessionCount` — then `PM_TW_EndAllSessions` |
| Run label vanished | It was set **before** `StartTimer`. Pass it to `StartTimer` instead |

---

## See also

- **[Core API](Core-API)** — the session model
- **[Timer Methods](Timer-Methods)** — what each backend's raw timestamps mean
- **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)** — why a `0` may be a masked error
