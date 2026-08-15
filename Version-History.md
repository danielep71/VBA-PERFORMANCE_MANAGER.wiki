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
| **[1.2.0](#-version-120)** | 2026-08-14 | Correctness hardening · measurement harness · statistics |
| **[1.1.0](#-version-110)** | 2026-04-18 | Structured checkpoints and reporting |
| **[1.0.0](#-version-100)** | 2026-03-28 | Initial public release |

</div>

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
