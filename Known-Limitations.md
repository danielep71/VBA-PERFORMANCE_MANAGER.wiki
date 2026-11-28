# ⚠️ Known Limitations

> **Documented boundaries, certification limits, and open correctness gaps in the current release.**

<div align="center">

[![Platform](https://img.shields.io/badge/Platform-Windows_Only-d73a49?style=flat-square)](#-windows-only)
[![Floor](https://img.shields.io/badge/Small_Workloads-Hard-d97706?style=flat-square)](#-very-small-workloads-remain-hard)
[![Pause](https://img.shields.io/badge/Pause-Not_a_Scheduler-8A2BE2?style=flat-square)](#%EF%B8%8F-pause-is-a-utility-not-a-scheduler)

</div>

---

## 🪟 Windows only

Backends 2–5 depend on Windows APIs — `kernel32` and `winmm`. Backends 1 (`Timer`) and 6 (`Now`) are conceptually portable, but the class as a whole targets **Excel on Windows**.

Conditional compilation handles 32-bit and 64-bit Office. There is no macOS path.

---

## 🕰️ Wrap-corrected backends cannot detect a backward step

For backend 1 (`Timer`), every negative raw delta is treated as midnight rollover
and has 24 hours added. A backward wall-clock adjustment during the day is
therefore indistinguishable from midnight, and can be reported as a duration
close to 24 hours.

Backends 3 and 4, and backend 2 on 32-bit Office, behave the same way: every
negative raw delta receives one 32-bit wrap (≈49.7 days), so `Elapsed_Validate`
never sees a negative value there. These are uptime counters, so a backward step
is not an expected event — but one would be reported as the wrap period minus the
step, not rejected.

Only backend 2 on 64-bit Office and backend 6 can surface a backward step through
`Elapsed_Validate`. See **[Timer Methods](Timer-Methods#-backwards-moving-clocks)**.

> [!TIP]
> Use backend 5 where this matters. QPC is monotonic and is unaffected by wall-clock
> adjustments entirely.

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

- the manager records a Calculation exemption;
- `TW_CalculationExempted` reports the exemption;
- a strict participant causes `TW_Turn_OFF` to raise.

**Fixed in v1.4.1 — [#33](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/33):**
the exemption now lasts for the rest of the shared scope. An exempt scope never
reads, writes or restores Calculation, and final teardown clears the exemption;
regression cases 81–85 cover it. In v1.4.0 and earlier, the apply guard does not
check the recorded exemption flag, so a later manager operation can re-enter
Calculation handling; do not treat the flag as proof on those releases. In every
release, keep the workbook set stable and end the scope explicitly before
changing host lifecycle.

---

## 🧪 32-bit Office is not execution-certified

The source contains both bitness paths through `VBA7` / `Win64` conditional
compilation, but a test run certifies only the bitness it ran on.

The arithmetic is shared. The signed-to-unsigned reinterpretation that the
32-bit tick-count path needs is `UInt32ToDouble`, verified at all four boundary
values on whichever bitness the suite runs. What remains bitness-specific is the
declaration binding, the API return itself, and the `RolloverSeconds` constant
for backend 2.

> [!NOTE]
> This is a materially smaller untested surface than the whole branch, but it is
> not zero. The source retains **32-bit compatibility branches, not real
> 32-bit execution certification**. v1.4.0 shipped certified on 64-bit only, and v1.4.1's execution evidence is 64-bit only;
> [#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29) remains
> open for real-host evidence. Shared arithmetic is not a substitute for it.

v1.4.1 retains pre-VBA7 legacy 32-bit, VBA7 Win32 and VBA7 Win64 source compatibility. It imposes no new Office 2010/VBA7 minimum and removes no retained family. Pre-VBA7 is best-effort and execution-unverified; no numeric oldest Office release is certified, and not every older version is promised. Only the exact Excel builds and source SHAs in the execution evidence are certified.

A qualified contributor can certify an older host by importing the exact candidate into a clean workbook, compiling, running the full suite and applicable native backend paths, and recording SHA, Excel build, runtime family, Office bitness, assertions, failures and completion/cleanup. VBA7 32-bit evidence does not certify pre-VBA7. #29 remains contributor-dependent v1.5.0 work; it was not a v1.4.1 blocker. Any future removal requires an explicit compatibility/versioning decision outside this patch.

The #34 source documentation records this policy in README requirements and RELEASING legacy-host evidence.

---

## 🎚️ Backends are not equally suitable

All six are implemented; only one is the default benchmark path.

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
> If the workload is comparable to that observed floor, loop it inside the
> measured procedure until the aggregate is comfortably above it.

---

## 🔌 `Application.Run` overhead in the harness

`MeasureProcedure` calls its target through `Application.Run`, which adds a dispatch cost to every sample. The figure varies by Excel version, bitness and load — measure it rather than assuming one.

Consequences:

- suits work measured in **milliseconds or longer**
- the target must be a **`Public Sub` in a standard module** — not a class method, not `Private`, not in an `Option Private Module` module
- for very small work, amplify the operation inside the target procedure;
  `MeasureBaseline` can estimate matched dispatch cost, but subtraction near the
  observed floor can be zero or negative and does not create extra resolution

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
> Benchmark comparisons are strongest when measured with the same source SHA,
> workload state, host, bitness, backend, and procedure. Absolute figures can
> still be reported, but they do not transfer between environments without that
> context.

---

## ⏸️ `Pause` is a utility, not a scheduler

Useful for demos, tests, and simple waits. Not a precision timer.

- sub-millisecond waits are not achievable
- method 3 avoids `Application.Wait` when less than roughly two seconds of
  budget remains and finishes with the `Timer`/`DoEvents` guard
- method 4 bounds its coarse `Now` loop with the same elapsed-time guard
- methods 2–4 call `DoEvents`, so other code can run during the pause
- scheduling and re-entrant work can still cause overshoot; no strategy is a
  precision deadline guarantee
- capped at **3 600 seconds**; larger requests return immediately as a no-op
- `iMethod` here is a **pause strategy**, unrelated to the `StartTimer` backend numbering

---

## 🔧 `timeBeginPeriod(1)` is version- and process-sensitive

Backend 3 requests 1 ms multimedia timer resolution. On Windows versions before
Windows 10 2004, this affected the global timer-resolution setting. On newer
Windows versions, the effect is primarily scoped to requesting processes; on
Windows 11, a fully occluded/minimized/invisible window-owning process is not
guaranteed the requested resolution. Higher resolution can still increase
scheduler activity and power use. See Microsoft's
[`timeBeginPeriod`](https://learn.microsoft.com/en-us/windows/win32/api/timeapi/nf-timeapi-timebeginperiod)
documentation.

It is released by `ResetEnvironment`, with `Class_Terminate` as a fallback.

> [!WARNING]
> A hard **`End`** statement bypasses `Class_Terminate`, so the request may not be released until the Excel process exits.

---

## 🛑 Hard `End` bypasses cleanup

`End` clears module globals without running terminators. Excel can be left with
`ScreenUpdating = False` and no reliable ownership/baseline record.

```vb
PM_TW_EndAllSessions
```

can restore and clear shared state **only while the captured baseline still
exists**. After a hard project reset has erased that baseline, save work, close
all Excel windows, confirm `EXCEL.EXE` exits, and restart Excel rather than
guessing the prior Application state.

> [!NOTE]
> `Class_Terminate` cannot raise, so any failure inside it is necessarily silent. This is a VBA constraint, not a design choice — which is why the explicit `ResetEnvironment` call is the contract.

---

## 🧩 The companion module is mandatory

`M_cPM_TimeWasters` is required, not optional. The class calls `PM_TW_BeginSession`, `PM_TW_EndSession`, `PM_TW_ActiveCount` and `PM_TW_NewInstanceKey`. Importing the class alone will not compile.

The **module must be imported first**.

---

## 🧪 The test suite needs the demo module

`M_cPM_Test` depends on `M_DEMO_BUILDER` for worksheet, fast-mode, button, and
status-bar helpers. Importing the test module alone does not compile.

---

## 🔒 Checkpoint state is session-bound

Checkpoints and the run label belong to the current session. A new `StartTimer` clears them **by design**, and so does `ClearCheckpoints` — including the label. Export before starting the next run.

The run label must be set through `StartTimer` or **after** it — a label set beforehand is discarded by the reset. After `ClearCheckpoints`, set it again if the next rows need one.

---

## 🟡 A non-strict read before `StartTimer` reports `cPM_ReadOK`

In non-strict mode, `ElapsedSeconds` called before the instance's first
`StartTimer` returns `0` and leaves `LastReadStatus` at `cPM_ReadOK`; a measuring
`ElapsedTime` formats that same zero. No read-status value means "no session",
so the status channel cannot qualify this particular zero.

Check `HasActiveSession` before trusting a non-strict zero. An instance lacks a
session only until its first successful `StartTimer`; nothing ends one afterwards.
Strict mode raises `ERR_CPM_NO_ACTIVE_SESSION` instead.

---

## 📝 `ReportAsText` is developer-facing

Intended for the Immediate Window and quick diagnostics. Its format is not a stable contract and may change between versions. Use `ReportAsArray` for anything machine-readable.

The same applies to `OverheadMeasurement_Text` and `Stats_Text`.

---

## 🔢 Nanosecond display is presentational

`ElapsedTime` formats down to nanoseconds. That is **display precision**, not a
resolution or accuracy claim. QPC frequency is environment-specific; inspect
`QPC_FrequencyPerSecond_Value` and the observed timing floor rather than
assuming a fixed tick interval.

---

## 🧵 Single-threaded assumptions

The shared TW manager assumes ordinary single-threaded VBA execution. `DoEvents`
and Application events can re-enter VBA; the manager does not provide a
reentrancy/locking protocol, so callers must avoid mutating the same shared
scope from re-entrant code.

---

## 🧪 Backend homogeneity is enforced, and costs samples

A non-strict worker can still fall back to backend 2 when an individual start
read fails. That cycle is now **rejected** rather than retained, and counted in
`RejectedSamplesOut`, so every returned element was measured on the requested
backend.

The limitation that remains is the cost. On a host that cannot start the
requested backend, a non-strict run returns a shorter vector, or raises
`ERR_CPM_MEASURE_NO_VALID_SAMPLES` when nothing survives. A rejected cycle also
does not dispatch the workload, so a procedure with side effects executes fewer
times than requested.

Use `StrictMode=True` for evidence-bearing benchmarks: it fails fast rather than
silently shortening the vector.

---

## 📡 Harness failure evidence is opt-in

All three harness members expose `FailedReadsOut`, `LastFailureStatusOut` and
`RejectedSamplesOut`. The isolated worker is destroyed before the vector is
returned, so the caller's own `LastReadStatus` does not describe those reads —
these outputs are the only route to that evidence.

They are optional, and that is the limitation: a caller who omits them cannot
distinguish a clean run from one degraded by read failures or backend
rejections. Pass them for any measurement you will act on.

A negative count means the run ended before classifying anything, so nothing was
published and `Err` carries the diagnosis. It does not mean nothing failed.

---

## See also

- **[Timer Methods](Timer-Methods)** — resolution and rollover per backend
- **[Benchmarking Guidance](Benchmarking-Guidance)** — working within these limits
- **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)** — what raises and what falls back
- **[Version History](Version-History)** — what has changed

---

## 📆 Changed in v1.4.0

This section records the changes **released in v1.4.0**, certified on the stated
64-bit Excel host. Real Office 32-bit execution remains unverified. See
**[published evidence](Testing-and-Validation#-what-the-published-evidence-proves)**.
Full change detail is in
**[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**.

Limitations resolved since v1.3.0:

- non-strict vectors could mix backends after a start fallback ([#23](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/23));
- `MeasureBaseline` and `MeasureOverhead_Samples` exposed no failure evidence
  ([#27](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/27), [#28](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/28));
- workbook qualification did not escape apostrophes ([#25](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/25));
- `OverheadMeasurement_Seconds` averaged failed reads as zeros ([#24](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/24));
- enum documentation overclaimed compile-time type safety ([#26](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/26)).
