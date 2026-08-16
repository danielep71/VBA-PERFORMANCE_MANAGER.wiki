# 📜 Version History

Published release history of `cPerformanceManager`.

The project follows [Semantic Versioning](https://semver.org/). The full technical record lives in **[CHANGELOG.md](https://github.com/danielep71/vba-performance_manager/blob/main/CHANGELOG.md)**.


<div align="center">

[![Current](https://img.shields.io/badge/Current-1.2.0-4c1d95?style=flat-square)](#-version-120)
[![SemVer](https://img.shields.io/badge/Versioning-SemVer-00599C?style=flat-square)](#versioning-policy)
[![Releases](https://img.shields.io/badge/Downloads-Releases-2ea44f?style=flat-square)](https://github.com/danielep71/vba-performance_manager/releases)

</div>

---

<div align="center">

| Version | Date | Theme |
|:---:|:---:|---|
| **[1.3.0](#-version-130)** | Unreleased | Static analysis gate · named values · honest statistics |
| **[1.2.0](#-version-120)** | 2026-08-14 | Correctness hardening · measurement harness · statistics |
| **[1.1.0](#-version-110)** | 2026-04-18 | Structured checkpoints and reporting |
| **[1.0.0](#-version-100)** | 2026-03-28 | Initial public release |

</div>

---

## 🧭 Version 1.3.0

**Status:** Unreleased — merged to `main`

### Summary

Version 1.3.0 turns process discipline into enforcement, names every value the
API takes, and corrects a statistic that could certify a failed measurement as
clean.

### ✨ Added

| Area | Addition |
|---|---|
| CI | `tools/vba_lint.py` — twelve static checks over the exported sources, run on every push and required by branch protection. Six correspond to defects that actually reached this repository |
| Harness | `MeasureBaseline` — an empty procedure through the same dispatch path, so its median can legitimately be subtracted |
| Harness | `FailedReadsOut` and `LastFailureStatusOut` on `MeasureProcedure`, surfacing the worker's read outcome |
| Named values | `cPM_TimerMethod`, `cPM_PauseMethod`, `cPM_Error`, `cPM_TWError` |
| Errors | `ERR_CPM_STATS_UNDEFINED_CV`, `ERR_CPM_STATS_BAD_CV_THRESHOLD`, `ERR_CPM_MEASURE_NO_BASELINE` |
| Release | `tools/release_provenance.py` and `RELEASING.md` |
| Project | Issue and pull request templates |
| Testing | Suite grows from 63 to **72 cases**, 511 assertions |

### 🔄 Changed

- **`Stats_CoefficientOfVariation` now raises when the sample mean is not
  strictly positive.** Earlier releases returned zero. For non-negative timing
  data a zero mean means every observation was zero — what a run of failed
  non-strict reads produces — and returning zero made `Stats_IsContaminated`
  report that run as perfectly stable.
- **`Stats_IsContaminated` fails safe.** A sample set whose validity cannot be
  established is reported as contaminated rather than clean.
- **`MeasureProcedure` qualifies an unqualified name with `ThisWorkbook`.**
  `Application.Run` previously resolved against the active workbook.
- **`ReportAsText` emits an aligned table**, with column widths sized from the
  data.
- **`Pause` methods 3 and 4 no longer overshoot** by up to a second.

### 🛠️ Fixed

- `Stats_IsContaminated` rejects a negative `CvThreshold`, which previously
  reported every sample set as contaminated.
- The checkpoint usage example set its run label before `StartTimer`, which
  clears it, so the shipped example produced an unlabelled report.

### ⚠️ Upgrade notes

`Stats_CoefficientOfVariation` raising where it previously returned zero is a
behavioral change. It ships in a minor release because the old return value was
not a useful contract — it was an incorrect answer for an undefined quantity
that could certify a failed measurement as clean.

`MeasureProcedure`'s resolution change affects callers who relied on an
unqualified name resolving to the active workbook. Pass a qualified name such as
`'Other.xlsm'!Proc` to measure elsewhere.

---

## 🚀 Version 1.2.0

**Release date:** 2026-08-14
**Status:** Current documented public baseline

### Summary

Version 1.2.0 fixes four correctness defects, adds a distribution-aware measurement harness, and removes every magic error number from the codebase.

The headline addition is that benchmarking now returns **the full sample vector**, with statistics that report the median and minimum rather than the mean alone.

### ✨ Added

| Area | Addition |
|---|---|
| Harness | `MeasureProcedure` — runs a named `Public Sub` N times, returns every per-run elapsed value |
| Harness | `MeasureOverhead_Samples` — per-cycle backend overhead; its minimum is the observed empty-cycle floor |
| Statistics | `Stats_Median`, `Stats_Min`, `Stats_Max`, `Stats_Percentile`, `Stats_Mean`, `Stats_StdDev`, `Stats_CoefficientOfVariation`, `Stats_Count`, `Stats_Text` |
| Statistics | `Stats_IsContaminated` — explicit warning when variance says a result should not be trusted |
| API | Optional `RunLabel` argument on `StartTimer`, making run labelling atomic |
| Internals | `PM_TW_NewInstanceKey` and `Elapsed_Validate` |
| Testing | 11 new regression cases — suite grows from 41 to 52, running 288 assertions |

### 🛠️ Fixed

- **Shared-TW instance keys no longer derive from `ObjPtr(Me)`.** VBA reuses heap addresses, so a session left behind by a destroyed instance could be silently inherited by an unrelated instance allocated at the same address.
- **`TW_Turn_OFF` commits its exemption mask only after registration succeeds.** A failed registration previously left the instance reporting a mask it had never applied.
- **Negative elapsed times no longer pass through silently.** On Win64 backend 2 the rollover correction adds zero, so a backwards-moving clock produced a negative duration. Strict mode now raises; non-strict clamps to zero.
- **`Application.Calculation` access is guarded on `Workbooks.Count`.** Both the baseline capture and the apply path raised in a workbook-less host.
- **Error sources naming modules that never existed** — `M_cPM_ReportHelpers` in the TW module, `M_cPM_RegressionTests` in the test module — corrected.

### 🔄 Changed

- Backend dispatch consolidated into a single private reader. Behaviour unchanged.
- **`Checkpoint` no longer overwrites the cached `T2` and `ET`.** An explicit measurement now survives any number of subsequent checkpoints.
- All 19 inline `vbObjectError` literals replaced by named constants.
- `UInt32ToDouble`, `Elapsed_Validate` and `RolloverSeconds` are `Friend` rather than `Private`, so their arithmetic can be tested directly.
- The demo workbook is now distributed as a **Release asset** rather than versioned in the repository.

### 🗑️ Removed

- `QPC_TryGetNextTimestampTick` — roughly 100 lines of dead code, never called, and a near-duplicate of `QPC_Get_NextTimestampTick`.

### ⚠️ Upgrade notes

Version 1.2.0 is **backwards compatible**. Existing code continues to work unchanged.

Two things to be aware of:

1. **Import order matters.** The class now calls `PM_TW_NewInstanceKey`, so `M_cPM_TIMEWASTERS.bas` must be imported before `cPerformanceManager.cls`.
2. **`Checkpoint` no longer updates `T2` / `ET`.** If you relied on the previous behaviour — reading `ET` after a checkpoint to get the checkpoint's cumulative time — read the value from `ReportAsArray` instead. This was a side effect rather than a documented contract.

---

## 🧱 Version 1.1.0

**Release date:** 2026-04-18

### Summary

Version 1.1.0 added structured checkpoint capture and the reporting surfaces built on it.

### Added

- structured checkpoint capture with delta and cumulative timings
- per-session run labels via `SetRunLabel`
- `CheckpointCount` and `ClearCheckpoints`
- `ReportAsArray` and `ReportAsText`
- `cPM_Report_WriteToRange` for direct worksheet output
- expanded regression coverage for checkpoint and reporting behaviour

### Changed

- documentation refresh across README and wiki pages

---

## 🌱 Version 1.0.0

**Release date:** 2026-03-28

### Summary

Initial public release, establishing the session-bound timing model that the component is built around.

### Added

- session-bound timing with six selectable backends
- validation-aware elapsed-time reads bound to the session backend
- formatted elapsed-time output, including formatting an already measured value without a second sample
- structured diagnostics for QPC frequency and system tick interval
- benchmark-overhead estimation helpers
- `Pause` with four selectable strategies
- explicit cleanup through `ResetEnvironment`, with `Class_Terminate` as the safety net
- shared time-waster suppression through the required companion module
- demo, usage-example, and regression-test modules

---

## Versioning policy

| Change | Bump |
|---|---|
| New members, new optional arguments, additive behaviour | **Minor** |
| Renamed or removed public members, changed defaults, altered output formats | **Major** |
| Corrections that do not change the documented public surface | **Patch** |

Behaviour that was a side effect rather than a documented contract may change in a minor release. Where that happens it is called out explicitly in the upgrade notes, as with `Checkpoint` in 1.2.0.

---

## See also

- **[CHANGELOG.md](https://github.com/danielep71/vba-performance_manager/blob/main/CHANGELOG.md)** — full technical record
- **[Releases](https://github.com/danielep71/vba-performance_manager/releases)** — tagged downloads and the demo workbook
- **[Known Limitations](Known-Limitations)** — documented boundaries
