# 🧹 Time-Waster Suppression

> **Excel's Application settings are global to the process. Suppressing them naively from two places corrupts state for both.**

<div align="center">

[![Flags](https://img.shields.io/badge/Flags-5-217346?style=flat-square)](#-the-five-flags)
[![Model](https://img.shields.io/badge/Model-Reference_Counted-00599C?style=flat-square)](#-the-shared-scope-model)
[![Restore](https://img.shields.io/badge/Restore-Exactly_Once-2ea44f?style=flat-square)](#-the-shared-scope-model)

</div>

---

## 💡 This is not only for benchmarks

"Time-wasters" are Excel `Application` behaviours that add latency during heavy work.

Suppressing them is useful in **two** situations:

| Situation | Why |
|---|---|
| 🧪 **Benchmarking** | Removes Excel-side noise so you measure the workload, not the repaint |
| 🚀 **Ordinary automation** | Makes a slow macro genuinely faster, with no timing involved at all |

You never have to call `StartTimer` to use this.

---

## 🚩 The five flags

```vb
Public Enum TW_Enum
    None           = 0
    ScreenUpdating = 1
    EnableEvents   = 2
    DisplayAlerts  = 4
    Calculation    = 8
    Cursor         = 16
End Enum
```

| Flag | Suppressed value | Cost it removes |
|---|---|---|
| `ScreenUpdating` | `False` | Screen repainting |
| `EnableEvents` | `False` | Event handler firing |
| `DisplayAlerts` | `False` | Modal alert prompts |
| `Calculation` | `xlCalculationManual` | Recalculation churn |
| `Cursor` | `xlWait` | Cursor state changes |

The values are a **bitmask**, so exemptions combine with `Or`.

> [!NOTE]
> `Cursor` is set to `xlWait` rather than left alone, to force a deterministic cursor state for the duration and avoid ordinary cursor churn during a run.

---

## 🔄 The shared scope model

Because these settings are process-global, the class does **not** manage them directly. It registers with a shared, reference-counted manager in `M_cPM_TimeWasters`.

```text
1. First active session      →  captures the original Application baseline
2. Each instance registers   →  its own disable-mask
3. Effective state           =  OR of every active instance's mask
4. Last session ends         →  restores the original baseline, exactly once
```

That coordinates overlapping instances under the documented single-threaded,
stable-workbook-set model:

```vb
Set A = New cPerformanceManager
Set B = New cPerformanceManager

A.TW_Turn_OFF Except:=TW_Enum.ScreenUpdating   'A wants the screen live
B.TW_Turn_OFF                                   'B wants everything suppressed

'Effective state = union of both requests

A.TW_Turn_ON     'B's request still holds — nothing is restored yet
B.TW_Turn_ON     'last one out: original baseline restored
```

> [!IMPORTANT]
> `TW_Turn_ON` does **not** mean "restore everything now". It means "this instance no longer participates". The shared manager recomputes the correct resulting state from whoever remains.

---

## 🎛️ The members

### `TW_Turn_OFF`

```vb
cPM.TW_Turn_OFF                                          'suppress everything
cPM.TW_Turn_OFF Except:=TW_Enum.ScreenUpdating           'keep the screen live
cPM.TW_Turn_OFF Except:=TW_Enum.EnableEvents Or TW_Enum.Calculation
```

Instance-idempotent: the first call registers, later calls **update** this instance's mask.

Local state is committed only after registration succeeds, so a failed call cannot leave the instance reporting a mask it never applied.

### `TW_Turn_ON`

```vb
cPM.TW_Turn_ON
```

Deregisters this instance. Safe to call when not active — it is a no-op.

### `TW_IsActive` · `TW_ActiveSessionCount` · `TW_CalculationExempted`

```vb
Debug.Print cPM.TW_IsActive              'this instance
Debug.Print cPM.TW_ActiveSessionCount    'across all instances
Debug.Print cPM.TW_CalculationExempted   'Calculation could not be controlled
```

---

## 🧯 Recovery

> [!WARNING]
> A hard **`End`** statement clears module globals without running `Class_Terminate`, which can leave Excel visibly suppressed with no session left to end.

```vb
PM_TW_EndAllSessions
```

Restores the baseline if it is still captured and clears shared bookkeeping.
Keep it reachable while developing.

> [!CAUTION]
> A hard `End` or project reset can erase the stored baseline itself. If
> ownership or the prior Application state is uncertain, save work, close all
> Excel windows, confirm `EXCEL.EXE` exits, and restart Excel instead of
> guessing what to restore.

---

## 🔑 A note on instance keys

Each instance receives its shared-TW key from a module-level counter, **not** from `ObjPtr`.

> [!NOTE]
> VBA reuses heap addresses aggressively. An address-based key meant a session left behind by a destroyed instance could be silently inherited by an unrelated instance later allocated at the same address.
>
> The counter and the session store share a module-global lifetime, so a project reset clears both together and a key can never be reissued while a stale registration survives. Fixed in v1.2.0.

From v1.4.1 ([#35](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/35)), the counter is a `Double`, exact up to 1E+15 keys, and beyond that it raises `ERR_TW_KEY_SPACE_EXHAUSTED` instead of wrapping, because a live instance can hold a cached key. v1.4.0 and earlier keep a `Long` counter, which overflows after 2,147,483,647 keys.

---

## 📋 Practical examples

### Performance only — no timing

```vb
Public Sub Example_PerformanceOnly()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail
    Set cPM = New cPerformanceManager

    cPM.TW_Turn_OFF

    Range("A1:A50000").Formula = "=ROW()"
    Application.Calculate

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment      'ends the TW session too
        Set cPM = Nothing
    End If
    Exit Sub

CleanFail:
    Debug.Print "Error " & Err.Number & " - " & Err.Description
    Resume CleanExit

End Sub
```

### Benchmarking with suppression

```vb
cPM.TW_Turn_OFF
cPM.StartTimer cPM_MethodQPC

Range("A1:A50000").Formula = "=ROW()"

Debug.Print cPM.ElapsedSeconds

cPM.TW_Turn_ON
```

> [!TIP]
> **Do not assume suppression is always "more correct".** If the real user path includes screen updates and events, suppressing them measures something the user never experiences. Decide deliberately which one you are benchmarking. See **[Benchmarking Guidance](Benchmarking-Guidance)**.

---

## 🖥️ Workbook-less hosts

`Application.Calculation` cannot be read or written when no workbook is open.
Both capture and apply paths guard on `Workbooks.Count`.

- in non-strict mode, Calculation is exempted and
  `TW_CalculationExempted=True` makes that visible;
- if any active participant requires strict handling, a Calculation request
  that cannot be honored raises `ERR_TW_CALCULATION_UNAVAILABLE`;
- the workbook-less baseline is not evidence of a previously observed mode.

> [!WARNING]
> From v1.4.1 ([#33](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/33)), the exemption lasts
> for the rest of the shared scope: an exempt scope never reads, writes or
> restores Calculation, and final teardown clears the exemption. In v1.4.0 and
> earlier, the recorded exemption is not a reliable scope-wide guard: later
> manager operations can re-enter Calculation handling.
> Keep the workbook set stable and close the scope before lifecycle changes.
> See [Known Limitations](Known-Limitations#-calculation-control-requires-a-stable-workbook-set).

---

## See also

- **[Execution Control and Environment](Execution-Control-and-Environment)** — `ResetEnvironment` and cleanup
- **[Benchmarking Guidance](Benchmarking-Guidance)** — when suppression helps and when it misleads
- **[Architecture and Internal Design](Architecture-and-Internal-Design)** — how the shared manager works
