# 🏗️ Architecture and Internal Design

> **Why a timing class is stateful, and what that state buys you.**

<div align="center">

[![Layers](https://img.shields.io/badge/Internal_Layers-11-217346?style=flat-square)](#-internal-layers)
[![Dispatch](https://img.shields.io/badge/Backend_Dispatch-Single_Site-00599C?style=flat-square)](#%EF%B8%8F-single-site-backend-dispatch)
[![Errors](https://img.shields.io/badge/Named_Errors-30-0f766e?style=flat-square)](#-error-number-allocation)

</div>

---

## 🎯 Design goals

1. One public interface over multiple timing backends.
2. **Session integrity** — start and read stay backend-consistent.
3. Both numeric and human-readable output, without double measurement.
4. Excel environment control that survives overlapping instances.
5. Explicit, deterministic cleanup.
6. Structured checkpoint capture within a session.
7. Enough internal visibility for diagnostics and regression testing.

---

## 🧱 Internal layers

| Layer | Responsibility |
|---|---|
| Lifecycle | `Class_Initialize`, `Class_Terminate` |
| Core timing API | `StartTimer`, `ElapsedSeconds`, `ElapsedTime` |
| Measurement and statistics | `MeasureProcedure`, `MeasureBaseline`, `MeasureOverhead_Samples`, `Stats_*` |
| Session and state inspection | Cached endpoints, active backend, strict/read status, checkpoint and TW diagnostics |
| Diagnostics | Overhead, QPC frequency, tick interval |
| Execution control | `Pause`, `ResetEnvironment` |
| Shared TW control | `TW_Turn_OFF`, `TW_Turn_ON`, and state |
| Checkpoints and reporting | `Checkpoint`, `ReportAsArray`, `ReportAsText` |
| Session and validation helpers | `Method_NormalizeStart`, `Method_ResolveElapsed`, `Elapsed_Validate` |
| Timing source helpers | Backend readers, `UInt32ToDouble`, `RolloverSeconds` |
| Checkpoint and statistics helpers | Capacity growth, sorting, validation |

---

## 🔒 Why the class is stateful

A stateless wrapper could not offer:

- **session binding** — the backend must be remembered to be validated
- **validation-aware reads** — mismatch detection needs to know what was started
- **cache exposure** — `T1`, `T2`, `ET` for diagnostics
- **deterministic cleanup** — knowing whether *this* instance requested timer resolution
- **per-instance TW tracking** — the shared manager needs a stable identity
- **checkpoint accumulation** — rows belong to a run

The state is what turns a timer wrapper into a session manager.

---

## 💳 Transactional session start

`StartTimer` captures every timestamp into **locals** first:

```vb
NewMethod   = Method_NormalizeStart(iMethod)
NewT1       = ...                       'can raise
NewQpcStart = ...                       'can raise

'only now does class state change
m_ActiveMethodID = NewMethod
m_HasActiveSession = True
m_T1 = NewT1
```

A failed strict read leaves the previous timer/checkpoint session intact and
publishes the failed attempt through `LastReadStatus`. There is no half-started
replacement session.

---

## 🎛️ Single-site backend dispatch

Before v1.2.0, elapsed-time dispatch was duplicated across several procedures — adding a backend meant editing all of them.

All elapsed arithmetic now lives in one private reader, `Elapsed_ComputeSeconds`:

| Caller | Behaviour |
|---|---|
| `ElapsedSeconds` | Resolves the method, delegates, **caches** `T2` / `ET` |
| `Checkpoint` | Resolves the method, delegates, **does not cache** |

That separation is what lets `Checkpoint` measure without clobbering an explicit measurement the caller still holds.

> [!NOTE]
> `ElapsedSeconds` pre-seeds the reader's endpoint outputs from the cached values and commits `T2`, `ET` and the QPC endpoint only when the reader reports `cPM_ReadOK`, so a failed read leaves the cache exactly as it was.

---

## 💰 Currency arithmetic for QPC

QPC ticks and frequency are stored as `Currency`, which VBA holds as a scaled 64-bit integer:

```vb
Seconds = CDbl((QpcNow - m_qpcStart) / m_qpcFreq)     'Elapsed_ComputeSeconds
```

Because the tick delta and frequency carry the same scale, it cancels in the
ratio. The final `Double` remains subject to normal floating-point rounding.

> [!NOTE]
> `QPC_GetFrequencyHz` — used only by the diagnostic properties — multiplies by 10 000 to undo the scaling and report a true frequency. `ElapsedSeconds` deliberately does not use it: there the scaling must remain in place to cancel.

---

## 🔁 Rollover and validation

Two helpers guard the counter arithmetic:

| Helper | Role |
|---|---|
| `UInt32ToDouble` | Maps a signed `Long` holding an unsigned DWORD into 0 – 4 294 967 295 |
| `RolloverSeconds` | Wrap period per backend; **0** for Win64 backend 2 |

`Elapsed_Validate` is applied to backends 1, 2, 3, 4 and 6 after correction. It raises in strict mode and otherwise returns `0` with `cPM_ReadElapsedInvalid`. It can fire only where correction leaves a negative value: Win64 backend 2, where `RolloverSeconds` returns 0, and backend 6. For backends 1, 3, 4 and Win32 backend 2, every negative delta is folded into one wrap, so a backward step is indistinguishable from a wrap. Backend 5 skips the check: QPC is monotonic and it is the default hot path.

---

## 🤝 The shared TW manager

Application settings are process-global, so the class delegates to a reference-counted manager in `M_cPM_TimeWasters`:

```text
Dictionary:  instance key  →  disable-mask
Baseline:    captured when the first session begins
Effective:   OR of every active mask
Restore:     when the last session ends, exactly once
```

### Rollback on failure

`PM_TW_BeginSession` captures the original `Err` into locals, then performs a
best-effort rollback: it re-inserts the old mask or removes the newly added key
and attempts to reapply the prior aggregate. It finally re-raises the captured
original error, so a rollback-side error does not replace the initiating cause.

### Instance keys

Keys come from a module-level counter, not `ObjPtr`.

> [!IMPORTANT]
> VBA reuses heap addresses. An address-based key allowed a session left behind by a destroyed instance to be silently inherited by an unrelated instance at the same address.
>
> The counter and the session store share a module-global lifetime, so a project reset clears both together — a key can never be reissued while a stale registration survives.

On `main` for v1.4.1, unreleased ([#35](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/35)): the counter is a `Double`, exact up to 1E+15 keys, and beyond that it raises `ERR_TW_KEY_SPACE_EXHAUSTED` instead of wrapping, because a live instance can hold a cached key. Released v1.4.0 keeps a `Long` counter, which overflows after 2,147,483,647 keys.

---

## 📈 Checkpoint storage

Storage starts at capacity 1 and **doubles**, keeping the amortised cost of `ReDim Preserve` low. Rows are a private `Type` holding sequence, name, note, delta, cumulative, method metadata and run label.

`Checkpoint_ClearState` is the single definition of a clean baseline, called by `Class_Initialize`, `StartTimer` and `ClearCheckpoints` alike.

---

## 🔓 Visibility choices

| Visibility | Used for |
|---|---|
| `Public` | The documented class API — 44 unique members |
| `Friend` | Arithmetic helpers and one-shot fault-injection seams used by the in-project regression suite |
| `Private` | Everything else |

`Friend` is the deliberate middle ground: arithmetic and failure paths can be
tested without becoming a cross-project consumer API.

---

## 🔢 Error number allocation

| Range | Group |
|---|---|
| `+1000` – `+1014` | Core timing and environment |
| `+1020` – `+1021` | Checkpoint contracts |
| `+1030` – `+1037` | Statistics and harness |
| `+2200` – `+2204` | Shared TW sessions (`+2204` on `main` for v1.4.1) |
| `+2600` – `+2601` | Report output |

Gaps between groups are intentional, so a new error can join any group without disturbing the others. All are named constants, so no bare `vbObjectError` offset appears anywhere in the code. They are exposed as the public `cPM_Error` and `cPM_TWError` enums, so callers can trap a specific condition by name rather than by a magic offset.

Timing backends and pause strategies are likewise named — `cPM_TimerMethod` and
`cPM_PauseMethod`. The two share the numbers 1–4 and mean entirely different
things. The enum names improve IntelliSense and reviewability, while runtime
normalization remains necessary because VBA accepts compatible numeric values.

---

## 📝 Documentation as structure

The exported source uses structured procedure headers to record purpose,
inputs/returns, behavior, error policy, dependencies, limitations, and update
history where those details are material.

> [!NOTE]
> Documentation can drift even when code compiles. The hosted linter checks
> version stamps, callable wiring, source/error naming, native API call sites,
> and frozen release history; Excel execution evidence is
> still a separate control.

---

## See also

- **[Core API](Core-API)** — the public surface these internals support
- **[Timer Methods](Timer-Methods)** — backend characteristics
- **[Time-Waster Suppression](Time-Waster-Suppression)** — the shared manager from outside
- **[Testing and Validation](Testing-and-Validation)** — what protects these guarantees
