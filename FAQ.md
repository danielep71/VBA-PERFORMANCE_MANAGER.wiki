# ❓ FAQ

<div align="center">

[![Version](https://img.shields.io/badge/Version-1.4.1-4c1d95?style=flat-square)](Version-History)
[![Files](https://img.shields.io/badge/Files-2_Required-217346?style=flat-square)](Installation-and-Import)
[![Backend](https://img.shields.io/badge/Use-Method_5-c2185b?style=flat-square)](Timer-Methods)

</div>

---

## 🧩 Getting started

<details open>
<summary><strong>What is <code>cPerformanceManager</code>?</strong></summary>

<br>

A session-bound timing and execution-control class for Excel VBA on Windows. It provides six timing backends behind one validated interface, a repeated-measurement harness with statistics, structured checkpoints, diagnostics, pause helpers, and shared suppression of expensive Excel behaviour.

</details>

<details>
<summary><strong>Do I need a companion module?</strong></summary>

<br>

**Yes.** `M_cPM_TimeWasters` is required, and must be imported **before** the class — the class calls `PM_TW_NewInstanceKey` from it.

</details>

<details>
<summary><strong>Do I need to add a reference?</strong></summary>

<br>

No. `Scripting.Dictionary` is late-bound through `CreateObject` specifically so the component stays reference-free. No add-in, installer, DLL or COM component either.

</details>

<details>
<summary><strong>Which timing method should I use?</strong></summary>

<br>

**`cPM_MethodQPC` (method 5) — `QueryPerformanceCounter`.** It is the default
and recommended high-resolution monotonic backend. Effective measurement
resolution still includes the counter, VBA/Excel call path, and host conditions;
the formatted nanosecond field is not a nanosecond-accuracy guarantee.

</details>

---

## ⏱️ Measuring

<details>
<summary><strong>What is the difference between <code>ElapsedSeconds</code> and <code>ElapsedTime</code>?</strong></summary>

<br>

`ElapsedSeconds` returns a `Double` — use it for logic, comparison and aggregation. `ElapsedTime` returns a formatted string — use it for display.

When you need both, measure once and format that value:

```vb
ElapsedS = cPM.ElapsedSeconds
Debug.Print cPM.ElapsedTime(, ElapsedS)
```

Two bare calls report two different measurements.

</details>

<details>
<summary><strong>Why do I get different numbers each run?</strong></summary>

<br>

Because that is what timing is actually like. Workbook state, calculation mode, system load and OS scheduling all vary.

That is the reason for the harness — measure repeatedly and read the distribution:

```vb
S = cPM.MeasureProcedure("MyWorkload", 30, 3)
Debug.Print cPM.Stats_Text(S)
```

</details>

<details>
<summary><strong>Should I report the average?</strong></summary>

<br>

Do not report it alone. Use the **median** as the headline, retain the minimum as
the fastest observed run, and include sample count and spread (for example P95,
standard deviation, and CV).

Timing samples are commonly right-skewed, so delayed runs can move the mean
materially. The minimum is not proof of a workload's intrinsic cost, and CV is a
quality heuristic rather than a certification. See **[Statistics and Measurement](Statistics-and-Measurement)**.

</details>

<details>
<summary><strong>Why must <code>MeasureProcedure</code>'s target be Public?</strong></summary>

<br>

That is the harness contract: its target must be a `Public Sub` in a standard
module, accessible to `Application.Run`. Class methods, `Private` procedures,
and procedures hidden by `Option Private Module` are unsupported targets.

</details>

<details>
<summary><strong>My workload is too fast to measure. What now?</strong></summary>

<br>

Find your floor:

```vb
Debug.Print cPM.Stats_Min(cPM.MeasureOverhead_Samples(1000, 10))
```

If the workload is faster, loop it inside the measured procedure until it is comfortably above, then divide.

</details>

---

## 🧹 Time-wasters

<details>
<summary><strong>What is TW suppression?</strong></summary>

<br>

Temporarily suppressing Excel `Application` behaviours that add latency: `ScreenUpdating`, `EnableEvents`, `DisplayAlerts`, `Calculation` and `Cursor`.

Useful both for cleaner benchmarks **and** for making ordinary automation faster.

</details>

<details>
<summary><strong>Can I use the class without measuring anything?</strong></summary>

<br>

**Yes** — that is a supported use case. TW suppression, pause helpers, diagnostics and structured cleanup all work without ever calling `StartTimer`.

```vb
cPM.TW_Turn_OFF
    '... heavy automation ...
cPM.TW_Turn_ON
```

</details>

<details>
<summary><strong>Two instances both suppressed. Who wins?</strong></summary>

<br>

Neither — under the documented lifecycle, the effective state is the **union**
of every active instance's request, and the captured baseline is restored only
when the **last** session ends. A hard VBA reset can erase that shared ownership
state, so explicit cleanup remains part of the contract.

</details>

<details>
<summary><strong>Excel is frozen after a crash. How do I recover?</strong></summary>

<br>

A hard `End` clears globals without running `Class_Terminate`. If the shared
baseline and sessions still exist, end them deliberately:

```vb
PM_TW_EndAllSessions
```

If the reset erased that baseline—or you cannot establish what the original
Application settings were—save work and restart Excel. Do not guess the state
that should be restored.

</details>

---

## 🧱 Checkpoints

<details>
<summary><strong>What are checkpoints?</strong></summary>

<br>

Named sub-measurements inside one session. Each records delta seconds since the previous checkpoint and cumulative seconds since `StartTimer`, exportable via `ReportAsArray` or `ReportAsText`.

</details>

<details>
<summary><strong>My run label disappeared. Why?</strong></summary>

<br>

You set it **before** `StartTimer`, or called `ClearCheckpoints`. Both clear it.

```vb
cPM.StartTimer cPM_MethodQPC, False, "My run"     'preferred
cPM.SetRunLabel "My run"              'also fine — after StartTimer
```

</details>

<details>
<summary><strong>Why did <code>ET</code> stop changing after a checkpoint?</strong></summary>

<br>

That is the 1.2.0 fix. `Checkpoint` no longer overwrites the cached `T2` and `ET`, so an explicit measurement survives. Read a checkpoint's cumulative time from `ReportAsArray` column 8.

</details>

---

## 🛡️ Errors and cleanup

<details>
<summary><strong>Why did the harness fail but <code>LastReadStatus</code> did not change?</strong></summary>

<br>

The harness times on an isolated worker. The caller's `LastReadStatus` describes
the caller's own latest read, not that worker. All three harness members — `MeasureProcedure`,
`MeasureBaseline` and `MeasureOverhead_Samples` — expose worker evidence through
`FailedReadsOut`, `LastFailureStatusOut` and `RejectedSamplesOut`. A negative
count means the run ended before classifying anything, so nothing was published
and `Err` carries the diagnosis.

</details>

<details>
<summary><strong>When do I need <code>ResetEnvironment</code>?</strong></summary>

<br>

**Always**, and preferably from a `CleanExit` label so it runs whether or not an error fired. It releases timer resolution and ends this instance's TW session. `Class_Terminate` calls it as a fallback, but the explicit call is the contract.

</details>

<details>
<summary><strong>Should I turn off strict mode?</strong></summary>

<br>

Rarely. A silent `0` is worse than a raised error — it looks like a measurement and propagates into your conclusions. Use non-strict only when you deliberately want the documented fallback.

</details>

<details>
<summary><strong>Is <code>Pause</code> a precision scheduler?</strong></summary>

<br>

No. It is a utility for demos, tests and simple waits. Sub-millisecond waits are not achievable, and methods 2–4 call `DoEvents` so other code can run during the pause.

</details>

---

## 🔄 Versions

<details>
<summary><strong>What changes matter when upgrading to 1.4.1?</strong></summary>

<br>

Replace both files from the same tag, module first. v1.4.1 is a patch release
with no public API removal. Statistics now reject timing observations above
1E+15 seconds with `ERR_CPM_STATS_OUT_OF_DOMAIN`, `ElapsedTime` formats values
up to that bound instead of overflowing, and the new
`ERR_TW_KEY_SPACE_EXHAUSTED` is raised only after 1E+15 instance keys. A
Calculation exemption now lasts for the whole shared scope. From v1.4.1 the
project is licensed under Apache 2.0, and the workbook ships in a ZIP with
`LICENSE` and `NOTICE`. See **[Version History](Version-History#-version-141)**.

</details>

<details>
<summary><strong>What changes matter when upgrading to 1.4.0?</strong></summary>

<br>

Import the companion module before the class, keep strict mode enabled for
benchmark evidence, and treat the new read-status and measurement-failure
outputs as part of the result. All three harnesses now expose failed-read,
last-failure-status and rejection evidence; a negative count means evidence was
not published. Start-fallback cycles are rejected, and a rejected measured
procedure cycle does not dispatch the workload. The legacy overhead numeric
helper can raise when nothing survives; its text helper renders that condition
as `undefined (...)`. Earlier 1.2.0 behavior changes still apply:
`Checkpoint` no longer updates `T2` / `ET`. Review the
**[upgrade notes](Installation-and-Import#-upgrading-safely)**.

</details>

<details>
<summary><strong>Where is the demo workbook?</strong></summary>

<br>

Attached to the **[Releases](https://github.com/danielep71/vba-performance_manager/releases)**, not versioned in the repository — binary Excel files do not diff, so every update would store a full copy.

From v1.4.1, download `VBA-Performance-Manager-v1.4.1.zip` from the
**[v1.4.1 release page](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.1)**. It holds the workbook, `LICENSE` and `NOTICE`;
verify its hashes and retain those files together as described in
[Installation and Import](Installation-and-Import). The published v1.4.0
workbook remains a standalone historical asset.

</details>

---

## See also

- **[Installation and Import](Installation-and-Import)** · **[Quick Start](Quick-start)** · **[Core API](Core-API)**
- **[Statistics and Measurement](Statistics-and-Measurement)** · **[Known Limitations](Known-Limitations)**
