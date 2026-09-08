# 🧭 Execution Control and Environment

> **Waiting, and cleaning up after yourself.**

<div align="center">

[![Pause](https://img.shields.io/badge/Pause-4_Strategies-217346?style=flat-square)](#%EF%B8%8F-pause)
[![Cap](https://img.shields.io/badge/Pause_Cap-3600_s-d97706?style=flat-square)](#%EF%B8%8F-pause)
[![Cleanup](https://img.shields.io/badge/Cleanup-ResetEnvironment-2ea44f?style=flat-square)](#-resetenvironment)

</div>

---

## ⏸️ `Pause`

```vb
cPM.Pause dSeconds, [iMethod]
```

| Strategy | Mechanism | Excel responsiveness | Use when |
|:-:|---|:-:|---|
| **1** | `Sleep` API | Blocked | Lowest overhead. The default |
| **2** | `Timer` + `DoEvents` loop | ✅ | Excel must stay responsive |
| **3** | `Application.Wait` + `Timer` guard | Blocked during coarse wait; guard yields | Coarse waits of a second or more |
| **4** | `Now` + `DoEvents` loop + `Timer` guard | ✅ | Date-flavoured waiting |

> [!WARNING]
> **`Pause`'s `iMethod` is not the `StartTimer` backend numbering.** They share the numbers 1–4 and mean entirely different things. `cPM.Pause 0.5, 3` selects `Application.Wait`, not `timeGetTime`.

### Boundaries

| Input | Behaviour |
|---|---|
| `dSeconds <= 0` | No-op, returns immediately |
| `dSeconds > 3600` | Rejected, returns immediately |
| Numeric `iMethod` other than 1–3 | Uses strategy 4 (`Now` loop), matching the implementation's `Case Else` |

The 3 600-second cap exists to stop a mistyped argument blocking Excel for hours.

### Why methods 3 and 4 carry a guard loop

The class treats `Application.Wait` and `Now` as coarse, second-scale paths. It
uses a `Timer`-based guard loop for the remainder so a fractional request is not
accepted merely because the coarse stage returned early.

Microsoft notes that `Application.Wait` suspends Excel activity while background
processes such as printing and recalculation may continue. See
**[Application.Wait](https://learn.microsoft.com/en-us/office/vba/api/excel.application.wait)**.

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

1. balances a prior `timeBeginPeriod(1)` request if this instance made one;
2. ends this instance's shared time-waster session if one is active;
3. raises in strict mode if the timer-resolution release failed.

Order matters. A `timeEndPeriod` failure is recorded, the TW cleanup call is made,
and only then does strict mode raise for the timer-resolution failure. That
failure therefore cannot pre-empt the TW cleanup attempt; a separate TW cleanup
error remains a separate failure surface.

`ResetEnvironment` is idempotent — calling it twice, or on an instance that changed nothing, is safe.

### Why the explicit call matters

`Class_Terminate` calls `ResetEnvironment` as a safety net, but:

> [!WARNING]
> A hard **`End`** statement clears module globals **without** running `Class_Terminate`. Excel can be left with `ScreenUpdating = False` and no active session to end.
>
> If the shared baseline is still present, recover with:
> ```vb
> PM_TW_EndAllSessions
> ```

If a hard reset erased the baseline or ownership is uncertain, restart Excel
after saving work; do not guess the original Application settings.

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
