# ⚠️ Known Limitations

> **Documented boundaries. Everything here is a deliberate trade-off, not an oversight.**

<div align="center">

[![Platform](https://img.shields.io/badge/Platform-Windows_Only-d73a49?style=flat-square)](#-windows-only)
[![Floor](https://img.shields.io/badge/Small_Workloads-Hard-d97706?style=flat-square)](#-very-small-workloads-remain-hard)
[![Pause](https://img.shields.io/badge/Pause-Not_a_Scheduler-8A2BE2?style=flat-square)](#-pause-is-a-utility-not-a-scheduler)

</div>

---

## 🪟 Windows only

Backends 2–5 depend on Windows APIs — `kernel32` and `winmm`. Backends 1 (`Timer`) and 6 (`Now`) are conceptually portable, but the class as a whole targets **Excel on Windows**.

Conditional compilation handles 32-bit and 64-bit Office. There is no macOS path.

---

## 🕰️ Backend 1 cannot detect a backward clock adjustment

For backend 1 (`Timer`), every negative raw delta is treated as midnight rollover
and has 24 hours added.

A backward wall-clock adjustment during the day is therefore indistinguishable
from midnight, and can be reported as a duration close to 24 hours.

> [!TIP]
> Use backend 5 where this matters. QPC is monotonic and is unaffected by wall-clock
> adjustments entirely.

Backends 2, 3, 4 and 6 do detect backward movement, through `Elapsed_Validate`.

---

## 🔁 Rollover correction handles a single wrap

Backends 2, 3 and 4 correct one 32-bit millisecond wrap by a single addition.

A session spanning more than one full wrap — roughly 49.7 days — cannot be
recovered that way, and the reported duration will be short by a whole multiple
of the wrap period.

In practice this requires a timing session left open for months. It is documented
rather than fixed because the correct answer is to use backend 5.

---

## 🧮 Calculation control requires a stable workbook set

`Application.Calculation` cannot be read or written when no workbook is open.

If a suppression scope begins with no workbook, the baseline is **unknown** — a
distinct state from "the baseline was Automatic". The manager will not guess:

- the flag is exempted for the life of the scope;
- `TW_CalculationExempted` reports the exemption;
- a strict participant causes `TW_Turn_OFF` to raise.

No lazy capture occurs if a workbook opens mid-scope, because that would apply a
baseline the scope never observed, and nothing reapplies aggregate state on
workbook lifecycle events.

---

## 🧪 32-bit Office is not execution-certified

The component compiles and runs on both bitnesses through `VBA7` / `Win64`
conditional compilation, but a test run certifies only the bitness it ran on.

The arithmetic is shared. The signed-to-unsigned reinterpretation that the
32-bit tick-count path needs is `UInt32ToDouble`, verified at all four boundary
values on whichever bitness the suite runs. What remains bitness-specific is the
declaration binding, the API return itself, and the `RolloverSeconds` constant
for backend 2.

> [!NOTE]
> This is a materially smaller untested surface than the whole branch, but it is
> not zero. Treat 32-bit as **supported by construction and by shared
> arithmetic, not execution-certified**, until a release states otherwise in its
> provenance block.

The pre-VBA7 branch targets Office 2007 and earlier and is retained for
completeness rather than because any supported host reaches it.

---

## 🎚️ Backends are not equally suitable

All six are supported; only one is a benchmark path.

| Backend | Suitable for benchmarking |
|---|---|
| 5 QPC | ✅ The default and recommendation |
| 2, 3, 4 | 🟡 Millisecond-scale work only |
| 1, 6 | ❌ Comparison, teaching, diagnostics |

See **[Timer Methods](Timer-Methods)**.

---

## 🔬 Very small workloads remain hard

Even with a good timing class, tiny workloads are difficult to measure because the cost is comparable to:

- VBA call overhead
- loop overhead
- class member-call overhead
- Excel object-model overhead
- OS scheduler noise

> [!TIP]
> Establish your floor first:
> ```vb
> Debug.Print cPM.Stats_Min(cPM.MeasureOverhead_Samples(1000, 10))
> ```
> If the workload runs faster than that, loop it inside the measured procedure until it is comfortably above.

---

## 🔌 `Application.Run` overhead in the harness

`MeasureProcedure` calls its target through `Application.Run`, which adds a dispatch cost to every sample. The figure varies by Excel version, bitness and load — measure it rather than assuming one.

Consequences:

- suits work measured in **milliseconds or longer**
- the target must be a **`Public Sub` in a standard module** — not a class method, not `Private`, not in an `Option Private Module` module
- for sub-millisecond work, subtract a dispatch-matched baseline obtained from `MeasureBaseline`, **not** from `MeasureOverhead_Samples`, which never dispatches

> [!NOTE]
> An unqualified procedure name is resolved against the workbook hosting the
> class, not the active workbook. To measure a procedure elsewhere, pass a
> qualified name such as `'Other.xlsm'!Proc`.

> [!CAUTION]
> `MeasureProcedure` executes the name it is given. A name taken from an
> untrusted source is arbitrary code execution inside your project. Pass
> literals, or names your own code controls.

---

## 📊 Statistics are descriptive, not inferential

The `Stats_*` surface summarises a sample. It does not perform hypothesis tests.

`Stats_IsContaminated` is a **heuristic** on the coefficient of variation. It flags runs worth repeating; it does not prove a result is wrong, and a clean CV does not prove a result is right.

Nearest-rank percentiles mean `Stats_Percentile` returns an actually observed value rather than an interpolated one — precise, but granular on small samples.

---

## 🌍 Results are environment-sensitive

Timings vary with workbook state, calculation mode, system load, Excel version, power profile, and whether other applications are running.

> [!IMPORTANT]
> A benchmark number is only meaningful **relative to another number measured the same way on the same machine in the same session**. Absolute figures do not transfer between machines.

---

## ⏸️ `Pause` is a utility, not a scheduler

Useful for demos, tests, and simple waits. Not a precision timer.

- sub-millisecond waits are not achievable
- methods 3 and 4 issue no coarse wait at all for requests under roughly two
  seconds, so that they can guarantee never to overshoot. For short pauses they
  behave like method 2
- methods 2–4 call `DoEvents`, so other code can run during the pause
- capped at **3 600 seconds**; larger requests return immediately as a no-op
- `iMethod` here is a **pause strategy**, unrelated to the `StartTimer` backend numbering

---

## 🔧 `timeBeginPeriod(1)` affects the whole system

Backend 3 requests 1 ms multimedia timer resolution. That is a **system-wide** setting while held, and it can increase power consumption.

It is released by `ResetEnvironment`, with `Class_Terminate` as a fallback.

> [!WARNING]
> A hard **`End`** statement bypasses `Class_Terminate`, so the request may not be released until the Excel process exits.

---

## 🛑 Hard `End` bypasses cleanup

`End` clears module globals without running terminators. Excel can be left with `ScreenUpdating = False` and no session to end.

```vb
PM_TW_EndAllSessions
```

is the documented recovery. Keep it reachable while developing.

> [!NOTE]
> `Class_Terminate` cannot raise, so any failure inside it is necessarily silent. This is a VBA constraint, not a design choice — which is why the explicit `ResetEnvironment` call is the contract.

---

## 🧩 The companion module is mandatory

`M_cPM_TimeWasters` is required, not optional. The class calls `PM_TW_BeginSession`, `PM_TW_EndSession`, `PM_TW_ActiveCount` and `PM_TW_NewInstanceKey`. Importing the class alone will not compile.

The **module must be imported first**.

---

## 🧪 The test suite needs the demo module

`M_cPM_Test` depends on `M_DEMO_BUILDER` for its worksheet and status-bar helpers. A test suite depending on presentation code is architecturally backwards; it is documented rather than fixed in 1.2.0.

---

## 🔒 Checkpoint state is session-bound

Checkpoints and the run label belong to the current session. A new `StartTimer` clears them **by design**. Export before starting the next run.

The run label must be set through `StartTimer` or **after** it — a label set beforehand is discarded by the reset.

---

## 📝 `ReportAsText` is developer-facing

Intended for the Immediate Window and quick diagnostics. Its format is not a stable contract and may change between versions. Use `ReportAsArray` for anything machine-readable.

The same applies to `OverheadMeasurement_Text` and `Stats_Text`.

---

## 🔢 Nanosecond display is presentational

`ElapsedTime` formats down to nanoseconds. That is **display precision**, not measurement resolution. No backend resolves to nanoseconds; QPC is typically 100 ns per tick.

---

## 🧵 Single-threaded assumptions

VBA is single-threaded, and the shared TW manager assumes it. `DoEvents` or Application events could in principle re-enter, but no locking is provided because VBA offers no mechanism for it.

---

## See also

- **[Timer Methods](Timer-Methods)** — resolution and rollover per backend
- **[Benchmarking Guidance](Benchmarking-Guidance)** — working within these limits
- **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)** — what raises and what falls back
- **[Version History](Version-History)** — what has changed
