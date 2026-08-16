# 🧪 Testing and Validation

> **69 cases · 468 assertions · one entry point.**

<div align="center">

[![Cases](https://img.shields.io/badge/Cases-69-217346?style=flat-square)](#-what-the-suite-covers)
[![Assertions](https://img.shields.io/badge/Assertions-468-d97706?style=flat-square)](#-what-the-suite-covers)
[![Helpers](https://img.shields.io/badge/Assertion_Helpers-8-00599C?style=flat-square)](#-the-assertion-library)
[![Log](https://img.shields.io/badge/Output-Worksheet_Log-0f766e?style=flat-square)](#-output)

</div>

---

## 🚀 Running the suite

```vb
Run_cPerformanceManager_RegressionSuite
```

That is the single public entry point. It forces a clean TW baseline, resets counters, builds the log worksheet, runs every case in order, and prints the summary.

---

## 📦 What you need to import

| Module | Path | Why |
|---|---|---|
| `M_cPM_Test` | `test/M_cPM_Test.bas` | The suite |
| `M_DEMO_BUILDER` | `demo/M_DEMO_BUILDER.bas` | **Required** — presentation helpers |

> [!WARNING]
> The suite depends on `M_DEMO_BUILDER` for `DEMO_Build_DemoTemplate`, `DEMO_Begin_FastMode`, `DEMO_End_FastMode`, `Demo_SB_SetProgress`, `Btn_Click` and the `tDemoFastModeState` type. Importing the suite alone will not compile.

> [!IMPORTANT]
> Three class members are declared `Friend` rather than `Private` so their arithmetic can be tested directly: `UInt32ToDouble`, `Elapsed_Validate` and `RolloverSeconds`. `Friend` keeps them invisible outside the project.

---

## ✅ Start with a compile check

1. <kbd>Alt</kbd> + <kbd>F11</kbd>
2. **Debug → Compile VBAProject**
3. Repeat until the command greys out

A clean compile catches import-order mistakes before any test runs.

---

## 🔥 Minimal smoke test

```vb
Public Sub Test_Smoke_BasicTiming()

    Dim cPM      As cPerformanceManager
    Dim ElapsedS As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5
    cPM.Pause 0.05, 1
    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Smoke elapsed: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

Expect roughly 0.05 s. Anything wildly different means the backend is not doing what you think.

---

## 🗂️ What the suite covers

<details open>
<summary><strong>Core timing</strong></summary>

<br>

- constructor and default state
- valid and invalid `MethodName` indices
- `StartTimer` session-state transitions across **all six backends**
- `ElapsedSeconds` and `ElapsedTime` across all backends
- formatting an already measured value without a second sample
- aligned-start timing across all backends
- raw and cached accessors after a QPC measurement
- backend 4 `timeGetSystemTime` low-level behaviour

</details>

<details>
<summary><strong>Arithmetic — the long-uptime bugs</strong></summary>

<br>

- `UInt32ToDouble` at **0**, **2 147 483 647**, the **sign-bit boundary**, and **−1**
- monotonicity across the sign-bit boundary
- `RolloverSeconds` for all six backends, with the Win64 branch handled by conditional compilation
- out-of-range method identifiers returning 0 rather than raising

> These guard the failure mode that only appears after ~24.9 days of uptime — precisely when nobody is testing.

</details>

<details>
<summary><strong>Error contracts</strong></summary>

<br>

- strict-mode raises: elapsed before start, method mismatch, invalid start method
- non-strict fallbacks: invalid start method, elapsed-method mismatch
- `Elapsed_Validate` pass-through, non-strict clamp, strict raise
- blank-key validation in the shared TW manager

</details>

<details>
<summary><strong>Checkpoints and reporting</strong></summary>

<br>

- `Checkpoint` before `StartTimer` raises
- `SetRunLabel` accepted before, rejected after the first checkpoint
- default naming when the supplied name is blank
- `CheckpointCount`, `ReportAsArray`, `ReportAsText`, empty-report cases
- delta and cumulative semantics
- `ClearCheckpoints`, then reuse of the same session
- `StartTimer` clearing checkpoint state
- **capacity growth**: 1 000 checkpoints, every exported row verified for sequence, label, and monotonic cumulative across ~10 `ReDim Preserve` cycles
- **`Checkpoint` preserving the cached `ET`**

</details>

<details>
<summary><strong>Environment and lifecycle</strong></summary>

<br>

- `Pause` methods 1–4 plus no-op boundary behaviour
- single-instance and overlapping multi-instance TW lifecycle
- `TW_Turn_ON` when inactive
- `ResetEnvironment` idempotence
- **`Class_Terminate`** releasing a shared TW session with all five Application flags restored
- **instance-key reuse**: 75 create/destroy cycles asserting exact session accounting

</details>

<details>
<summary><strong>Statistics and measurement</strong></summary>

<br>

- every statistic against a hand-computed 1–10 vector: median 5.5, StdDev 3.0276503541, CV 0.5504818826
- order independence, and proof the caller's array is never reordered
- percentile bounds at rank 0, 50 and 100
- single-sample behaviour
- empty-vector and invalid-percentile raises
- harness sample counts, all-positive samples, blank-name rejection
- the harness leaving the caller's `ET` and run label untouched

</details>

---

## 🔬 The assertion library

| Helper | Checks |
|---|---|
| `Test_Assert_ApproxDouble` | Equality within a tolerance |
| `Test_Assert_InRangeDouble` | Value within bounds |
| `Test_Assert_NonNegativeDouble` | Value ≥ 0 |
| `Test_Assert_True` | Boolean condition |
| `Test_Assert_EqualLong` · `EqualBoolean` · `EqualString` | Exact equality |
| `Test_Assert_ContainsString` | Substring presence |

Each case is wrapped by `Case_Begin` / `Case_Finalize`, with `RecordUnexpectedError` capturing anything raised outside an expected path. Every case cleans up through a `CleanExit` label whether or not it failed.

---

## 📊 Output

Results go to a dedicated worksheet log — `REGRESSION_cPM` — and a summary to the Immediate Window:

- per-case pass/fail with assertion counts
- failure detail for anything that did not pass
- suite totals

Progress appears in the status bar as the run proceeds.

> [!NOTE]
> The capacity-growth case captures 1 000 checkpoints and the instance-key case cycles 75 objects, so expect the full run to take a few seconds.

---

## ⏱️ A note on timing-sensitive cases

`Test_Pause_*` and `Test_ElapsedSeconds_*` assert against wall-clock behaviour and use generous ranges. On a heavily loaded machine they can still flake.

> [!TIP]
> If one fails, re-run before investigating. A genuine regression fails consistently; scheduler noise does not.

---

## 🔁 Recommended workflow

1. Compile the project
2. Run the smoke test
3. Run the full regression suite
4. Read the Immediate Window summary
5. Inspect the worksheet log for any failure detail

Run the full suite after any refactor, before any release, and after importing a new version.

---

## See also

- **[Installation and Import](Installation-and-Import)** — getting the modules in
- **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)** — the contracts under test
- **[Architecture and Internal Design](Architecture-and-Internal-Design)** — what the tests protect
