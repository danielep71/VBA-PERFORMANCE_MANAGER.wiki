# 🧭 Execution Control and Environment

> **Waiting, and cleaning up after yourself.**

<div align="center">

[![Pause](https://img.shields.io/badge/Pause-4_Strategies-217346?style=flat-square)](#-pause)
[![Cap](https://img.shields.io/badge/Pause_Cap-3600_s-d97706?style=flat-square)](#-pause)
[![Cleanup](https://img.shields.io/badge/Cleanup-ResetEnvironment-2ea44f?style=flat-square)](#-resetenvironment)

</div>

---

## ⏸️ `Pause`

```vb
cPM.Pause dSeconds, [iMethod]
```

| Strategy | Mechanism | Yields to UI | Use when |
|:-:|---|:-:|---|
| **1** | `Sleep` API | — | Lowest overhead. The default |
| **2** | `Timer` + `DoEvents` loop | ✅ | Excel must stay responsive |
| **3** | `Application.Wait` + `Timer` guard | ✅ | Coarse waits of a second or more |
| **4** | `Now` + `DoEvents` loop + `Timer` guard | ✅ | Date-flavoured waiting |

> [!WARNING]
> **`Pause`'s `iMethod` is not the `StartTimer` backend numbering.** They share the numbers 1–4 and mean entirely different things. `cPM.Pause 0.5, 3` selects `Application.Wait`, not `timeGetTime`.

### Boundaries

| Input | Behaviour |
|---|---|
| `dSeconds <= 0` | No-op, returns immediately |
| `dSeconds > 3600` | Rejected, returns immediately |

The 3 600-second cap exists to stop a mistyped argument blocking Excel for hours.

### Why methods 3 and 4 carry a guard loop

`Application.Wait` and `Now` are second-granular. On their own they routinely **undershoot** a fractional request. Both strategies therefore apply the coarse wait first and then finish with a `Timer`-based guard loop, so the total pause never comes in short.

> [!NOTE]
> Method 2 is midnight-safe. It measures an elapsed delta rather than comparing `Timer` against an absolute target, so a pause spanning midnight still completes correctly.

`Pause` uses local variables throughout and **does not disturb** the cached `T1`, `T2` or `ET`.

> [!IMPORTANT]
> `Pause` is a utility, not a precision scheduler. Sub-millisecond waits are not achievable through any of these strategies.

---

## 🧹 `ResetEnvironment`

```vb
cPM.ResetEnvironment
```

The explicit cleanup contract. It:

1. releases 1 ms multimedia timer resolution if this instance requested it;
2. ends this instance's shared time-waster session if one is active;
3. raises in strict mode if the timer-resolution release failed.

Order matters. **TW cleanup happens before any strict-mode raise**, so a failed `timeEndPeriod` can never leave Excel suppressed.

`ResetEnvironment` is idempotent — calling it twice, or on an instance that changed nothing, is safe.

### Why the explicit call matters

`Class_Terminate` calls `ResetEnvironment` as a safety net, but:

> [!WARNING]
> A hard **`End`** statement clears module globals **without** running `Class_Terminate`. Excel can be left with `ScreenUpdating = False` and no active session to end.
>
> Recover with:
> ```vb
> PM_TW_EndAllSessions
> ```

`Class_Terminate` also cannot raise, so any failure inside it is necessarily invisible. That is why the explicit call is the contract and the terminator is only the fallback.

---

## 🛡️ The lifecycle pattern

```vb
Public Sub Example_Lifecycle()

    Dim cPM As cPerformanceManager

    On Error GoTo CleanFail

    Set cPM = New cPerformanceManager
    cPM.TW_Turn_OFF

    '... work ...

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment          'releases timer resolution AND the TW session
        Set cPM = Nothing
    End If
    Exit Sub

CleanFail:
    Debug.Print "Error " & Err.Number & " - " & Err.Description
    Resume CleanExit

End Sub
```

`ResetEnvironment` covers both concerns, so an explicit `TW_Turn_ON` is not required before it — though calling it is harmless and idempotent.

---

## See also

- **[Time-Waster Suppression](Time-Waster-Suppression)** — the shared scope model
- **[Timer Methods](Timer-Methods)** — where 1 ms timer resolution comes from
- **[Known Limitations](Known-Limitations)** — what `Pause` cannot do
