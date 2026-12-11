# 🧪 Testing and Validation

<!-- release-state -->
Latest release: v1.4.1
Release status: published
Development static checks: 32
Execution evidence: 64-bit only
32-bit follow-up: #29, v1.5.0, contributor-dependent
<!-- /release-state -->

v1.4.1's 31 static checks are the earlier 25 rules plus the six release-state rules of #50. The source pin is updated only after a wiki revision is published and verified. Earlier dated counts below remain historical. The development gate adds a 32nd check, #211's review of repository references and maintainer wording.

> **Published v1.4.1: 93 cases · 861 assertions · 0 failures · 64-bit Excel.** The certification record is in [`EVIDENCE.md`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/docs/releases/v1.4.1/EVIDENCE.md).
>
> **Published v1.4.0: 80 cases · 643 assertions · 0 failures · 64-bit Excel.**

<div align="center">

[![Cases](https://img.shields.io/badge/Cases-93-217346?style=flat-square)](#%EF%B8%8F-what-the-suite-covers)
[![Assertions](https://img.shields.io/badge/v1.4.1_Assertions-861-2ea44f?style=flat-square)](#%EF%B8%8F-what-the-suite-covers)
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
> `Friend` is used for two test surfaces: arithmetic helpers
> (`UInt32ToDouble`, `Elapsed_Validate`, and `RolloverSeconds`) and deterministic
> one-shot fault-injection seams for QPC, system-time, invalid-format, negative
> elapsed, and worker-read failures. `Friend` keeps them inside the VBA project;
> they are not part of the supported consumer facade.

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

    On Error GoTo CleanFail
    Set cPM = New cPerformanceManager

    cPM.StartTimer cPM_MethodQPC
    cPM.Pause 0.05, cPM_PauseSleep
    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Smoke elapsed: " & Format$(ElapsedS, "0.000000000")

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

CleanFail:
    Debug.Print "Error " & Err.Number & " - " & Err.Description
    Resume CleanExit

End Sub
```

On an otherwise responsive host, expect a value near or above 0.05 s. If it is
far outside expectation, inspect `ActiveMethodID`, `LastReadStatus`, host load,
and timer diagnostics before concluding that the backend is defective.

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
- `ElapsedTime` across and beyond the `Long` boundary, up to the 1E+15 s domain (from v1.4.1)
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
- failed QPC and `timeGetSystemTime` start/end reads, invalid `MMTIME` format,
  checkpoint read failure, and `LastReadStatus` after a strict raise
- blank-key validation in the shared TW manager
- next-tick alignment: loop-read failure and spin-guard timeout for QPC and method 4, strict and non-strict (from v1.4.1)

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
- Calculation baseline validity, deliberate exemption, overlapping requests,
  and the rule against inventing a synthetic baseline
- `ResetEnvironment` idempotence
- TW instance keys past the `Long` boundary and at exhaustion (from v1.4.1)
- the demo buttons' fallback action (from v1.4.1)
- **`Class_Terminate`** releasing a shared TW session with all five Application flags restored
- **instance-key reuse**: 75 create/destroy cycles asserting exact session accounting

</details>

<details>
<summary><strong>Statistics and measurement</strong></summary>

<br>

- every statistic against a hand-computed 1–10 vector: median 5.5, StdDev 3.0276503541, CV 0.5504818826
- order independence, and proof the caller's array is never reordered
- percentile bounds at rank 0, 50 and 100
- single-sample behaviour, supported-domain validation, and non-finite/negative rejection
- the 1E+15 s domain bound and the former `[0, 1E+200]` overflow (from v1.4.1)
- empty-vector, invalid-percentile, undefined-CV, and bad-threshold behaviour
- fail-safe contamination and text output when CV is undefined
- harness sample counts, all-positive samples, blank-name rejection, and
  deterministic workbook-qualified target resolution
- failed worker-read reporting and exclusion from measured vectors
- dispatch-matched `MeasureBaseline`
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

## 🧾 What the published evidence proves

Three distinct things, kept separate on purpose.

**Latest release — v1.4.1.** Released 28 November 2026 at
`189668851754ec10e4c86d02f2e12b16739a54a5`: **93 cases, 861 assertions,
0 failures**, on Microsoft Excel **64-bit**, build 16.0.20527.20194, with the
four measurement usage examples also passing. The static result is **31/31**.
The full certification record (runner records, workbook build and smoke test,
and the deviations) is in
[`docs/releases/v1.4.1/EVIDENCE.md`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/docs/releases/v1.4.1/EVIDENCE.md)
and on the **[release page](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.1)**.
The workbook is published only inside `VBA-Performance-Manager-v1.4.1.zip`,
together with `LICENSE` and `NOTICE`, beside `release-manifest.json` (#72).

| Published asset | SHA-256 |
|---|---|
| `VBA-Performance-Manager-v1.4.1.zip` | `0411b6e167cb4e9556b8ddd11adce462f2120fb83399ecb3b5f39a2fed8f29ec` |
| `release-manifest.json` | `02d893480d0f7d98c590ef05359533415d8f41abbf041eebd3cd6b00e941c9d9` |
| `PERFORMANCE MANAGER.xlsm` (in the package) | `60f999e65f86f4dfbd976eab66326424f5f07b8d05deda07458ac1b3ec02778c` |

**Previous published evidence — v1.4.0.** Released 31 August 2026 at
`a5390b4c6ca56ebbd87eca121b5167ee5dc09963`: **80 cases, 643 assertions,
0 failures**, on Microsoft 365 Excel **64-bit**, Version 2607,
Build 16.0.20228.20188. The retained static result is **12/12**.
See the **[release and provenance](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.0)**.

| Published asset | SHA-256 |
|---|---|
| `PERFORMANCE.MANAGER.xlsm` | `4b2c4c4bedc31f70ab6dc48c8e0a0f7ab34db0412182e95b1fa7ad4220704fc5` |
| `release-manifest.json` | `c5d5438d937b5e67351cd111d0bf405ce8b08ad564c5b8e1961a77984ea7eb2e` |

On 16 November 2026 the workbook was re-issued without the document metadata
of the machine it was saved on (#191); the VBA project and every other part are
byte-identical, and the manifest changed only in the workbook digest. The
originally published digests were `5eddd647…` and `d13567b4…`.

The manifest names the workbook `PERFORMANCE MANAGER.xlsm`; GitHub's uploaded
asset uses dots. The matching digest establishes file identity, not an automated
source-to-workbook build. Tagged source is authoritative; packaging is manual.

**Earlier published evidence — v1.3.0.** Its historical release record remains
**72 cases, 511 assertions, 0 failures** on 64-bit Excel. It is not the current
suite or certification baseline.

**Increment evidence on the way to v1.4.1.** The dated runs below preceded the
release and are not its certification. As verified on 28 October 2026, `main` at `b32d7af` and `release/v1.4.1`
at `c42c19b` each passed **16 static checks**, including strict-provenance
fixtures, two compile-safety checks and immutable workflow pins. As verified
on 3 November 2026, `main` at `cac3a4c` (PR #100) and `release/v1.4.1` at
`83bc8d2` pass **25 static checks**:

- check 14 compares the tracked VBA components, read from git, with the role
  files and the release-provenance hash list (#82);
- check 18 accepts a tracked binary only as a UserForm companion or through a
  SHA-256 allowlist entry (#84);
- check 19 resolves the relative links and anchors in tracked Markdown (#85);
- checks 20–24 apply per-component source rules in each modelled compilation
  profile: `VB_Name`, ASCII, `Option Explicit`, no `Option Base`, tabs,
  trailing white space or open literals; `PtrSafe` on every `Declare` under
  VBA7 and only there; explicit visibility; no public name in two standard
  modules; and the layout of `tools/vba_format.py`, whose `--check` fails
  without writing (#83);
- check 25 keeps the README's version, regression and static-check facts in
  rendered blocks. Source-derived facts are kept apart from the tag-bound
  certified evidence in `tools/certified-evidence.json`, which is never
  rewritten (#89).

That numbering is the 3 November gate. In v1.4.1 the six release-state
checks of #50 (#130) take positions 25–30 and the README-facts check is check 31;
[`tools/gate_checks.py`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/tools/gate_checks.py) holds the current list.

CI on that branch also runs Ruff, strict mypy, actionlint, unittest discovery
over `tools/` (#81) and the workflow hardening tests (#80). Dependabot, a
weekly external-link check and an OpenSSF Scorecard workflow for the default
branch were added with #85. The published
v1.4.0 result above remains 12/12.
Work was tracked in the [v1.4.1 milestone](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/milestone/4); its release evidence is in
[`docs/releases/v1.4.1/EVIDENCE.md`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/docs/releases/v1.4.1/EVIDENCE.md); the former implementation plan was
retired by #90. PRs #67, #79 and #100 have integrated the tooling into `main`.
As verified on 8 November 2026, #33's sticky Calculation exemption and lifecycle coverage reached main through #106 and #117. The later timer rollback and printer-delay corrections reached main through #118 and #123. As verified on 11 November 2026, #44, #30, #35, #73 and #32 reached main through #148 as `beb7e69`. The integrated source run on `3d61981`, whose tree is identical, passed 93 cases and 861 assertions with zero failures and completed cleanup on Excel 16.0.20430.20180, 64-bit. This is increment evidence, not final v1.4.1 release certification.
#77's measurement examples and the local Excel tools of #138 and #11 reached main through #151 as `8e1f012`. Its VBA is byte-identical to `307c703`, which passed 93 cases and 861 assertions, ran all four measurement examples with zero failed reads and rejected samples, and passed workbook Sync and Export on the same Excel host. The tools are described in [`docs/LOCAL_EXCEL_TOOLS.md`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/docs/LOCAL_EXCEL_TOOLS.md); `tools/Invoke-ExcelBatch.ps1` runs several commits from one manifest; review a pull request's whole diff, `tools/` included, before batching its head, because its code runs with your user's rights. The documentation audit of every tracked Markdown file (#159–#161) reached main through #162 as `0715216`; it is documentation only. The [release procedure](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/RELEASING.md) now states the release-state order: publish the wiki, pin it, update the README claims, then tag.
These are source/repository checks: they do not launch Excel, compile VBA, or
execute this suite. Follow the current protected-main review workflow and
record new execution evidence against the actual candidate SHA.

**32-bit boundary.** Real Office 32-bit execution is still unverified.
[#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29) remains
open in v1.5.0 and contributor-dependent; it was not a v1.4.1 release gate. Shared arithmetic tests do not certify native 32-bit binding.

---

## ⏱️ A note on timing-sensitive cases

`Test_Pause_*` and `Test_ElapsedSeconds_*` assert against wall-clock behaviour and use generous ranges. On a heavily loaded machine they can still flake.

> [!TIP]
> Preserve the failing row and environment details, then repeat once under the
> same conditions. A pass on retry is evidence of timing sensitivity, not proof
> that the first failure was meaningless; repeated failures warrant investigation.

---

## 🔁 Recommended workflow

1. Compile the project
2. Run the smoke test
3. Run the full regression suite
4. Record the exact source SHA, Excel version/build, and bitness
5. Read the Immediate Window summary
6. Inspect and retain the worksheet log for any failure detail

Run the full suite after any refactor, before any release, and after importing a new version.

---

## See also

- **[Installation and Import](Installation-and-Import)** — getting the modules in
- **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)** — the contracts under test
- **[Architecture and Internal Design](Architecture-and-Internal-Design)** — what the tests protect
