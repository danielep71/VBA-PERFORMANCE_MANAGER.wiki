# ❓ FAQ

<div align="center">

[![Version](https://img.shields.io/badge/Version-1.2.0-4c1d95?style=flat-square)](Version-History)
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

**Method 5 — `QueryPerformanceCounter`.** It is the default, the only sub-microsecond backend, and the path the class optimises. Use another only when you have a specific reason.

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

**No.** Report the **median** and the **minimum**.

Timing distributions are right-skewed — one scheduler interruption inflates the mean while barely moving the median. The mean is the worst summary statistic for timing work. See **[Statistics and Measurement](Statistics-and-Measurement)**.

</details>

<details>
<summary><strong>Why must <code>MeasureProcedure</code>'s target be Public?</strong></summary>

<br>

It calls through `Application.Run`, which reaches only Public procedures in standard modules — not class methods, not `Private`, not anything in an `Option Private Module` module.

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

Neither — the effective state is the **union** of every active instance's request, and the original baseline is restored only when the **last** session ends. Overlapping instances cannot corrupt each other.

</details>

<details>
<summary><strong>Excel is frozen after a crash. How do I recover?</strong></summary>

<br>

```vb
PM_TW_EndAllSessions
```

A hard `End` clears globals without running `Class_Terminate`, which can leave Excel suppressed with no session to end. This is the documented recovery.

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

You set it **before** `StartTimer`, which clears it.

```vb
cPM.StartTimer 5, False, "My run"     'preferred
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
<summary><strong>Is 1.2.0 backwards compatible?</strong></summary>

<br>

Yes. Existing code works unchanged. Two things to know: the module must now be imported first, and `Checkpoint` no longer updates `T2` / `ET`. See the **[upgrade notes](Version-History)**.

</details>

<details>
<summary><strong>Where is the demo workbook?</strong></summary>

<br>

Attached to the **[Releases](https://github.com/danielep71/vba-performance_manager/releases)**, not versioned in the repository — binary Excel files do not diff, so every update would store a full copy.

</details>

---

## See also

- **[Installation and Import](Installation-and-Import)** · **[Quick Start](Quick-start)** · **[Core API](Core-API)**
- **[Statistics and Measurement](Statistics-and-Measurement)** · **[Known Limitations](Known-Limitations)**
