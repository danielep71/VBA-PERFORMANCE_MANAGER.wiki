# 📜 Version History

<!-- release-state -->
Latest release: v1.4.1
Release status: published
Development static checks: 32
Execution evidence: 64-bit only
32-bit follow-up: #29, v1.5.0, contributor-dependent
<!-- /release-state -->

v1.4.1's 31 static checks are the earlier 25-check gate plus #50's six release-state rules. Dated counts below describe their historical checkpoints; the published certification of earlier releases is unchanged. The development gate adds a 32nd check, #211's review of repository references and maintainer wording.

Release history for VBA Performance Manager. Work after v1.4.1 is recorded under
`[Unreleased]` in the changelog.

The authoritative technical record is
**[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**.
This page is a navigable summary, not a second release ledger.

<div align="center">

[![Current](https://img.shields.io/badge/Current-1.4.1-6f42c1?style=flat-square)](#-version-141)
[![SemVer](https://img.shields.io/badge/Versioning-SemVer-00599C?style=flat-square)](#versioning-policy)
[![Releases](https://img.shields.io/badge/Downloads-Releases-2ea44f?style=flat-square)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases)

</div>

---

| Version | Date | Status | Theme |
|:---:|:---:|---|---|
| **[1.4.1](#-version-141)** | 2026-11-28 | Current | Boundary hardening · failure paths · release assurance |
| **[1.4.0](#-version-140)** | 2026-08-31 | Superseded | Measurement integrity · backend-homogeneous samples |
| **[1.3.0](#-version-130)** | 2026-08-16 | Superseded | Evidence · named values · honest measurement failures |
| **[1.2.0](#-version-120)** | 2026-08-16 | Superseded | Correctness hardening · measurement vectors · statistics |
| **[1.1.0](#-version-110)** | 2026-04-19 | Superseded | Structured checkpoints and reporting |
| **[1.0.0](#-version-100)** | 2026-04-18 | Superseded | Initial public release |

---

## 🧭 Version 1.4.1

**Release date:** 2026-11-28 (the tagged changelog section carries the planned date, 2026-11-30)

**Theme: boundary hardening, failure paths and release assurance.**

v1.4.1 is a patch release on v1.4.0. It removes overflows at the edges of the
supported numeric domains, makes a failed aligned start release what it
acquired, keeps a Calculation exemption for the whole shared scope, ships the
workbook in a package that carries its licence, and extends the static and
local-Excel assurance around the source. The public API is unchanged apart from
one new named error, and the project is relicensed to Apache 2.0.

| | |
|---|---|
| Status | **Published, latest release** |
| Certification | 93 cases · 861 assertions · 0 failures on Microsoft Excel 16.0.20527.20194, 64-bit, at `189668851754ec10e4c86d02f2e12b16739a54a5`; 31/31 static checks. Record: [`docs/releases/v1.4.1/EVIDENCE.md`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/docs/releases/v1.4.1/EVIDENCE.md) |
| Assets | [`VBA-Performance-Manager-v1.4.1.zip` (workbook, `LICENSE`, `NOTICE`) and provenance manifest](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.1) |
| Licence | Apache License 2.0; v1.4.0 and earlier remain available under MIT |
| Architecture boundary | 32-bit source branches retained; real 32-bit execution unverified (#29, v1.5.0, contributor-dependent) |

### 🛠️ Behavior that differs from v1.4.0

| Area | v1.4.0 | v1.4.1 |
|---|---|---|
| `ElapsedTime` range | A supplied value above 2,147,483,647 seconds raises a VBA overflow | 0 to 1E+15 seconds formatted exactly; values outside are clamped to that range (#30) |
| Statistics domain | Values up to 1E+300 accepted, so a large value can overflow `Stats_StdDev` | Values above 1E+15 seconds raise `ERR_CPM_STATS_OUT_OF_DOMAIN` (#32) |
| TW instance keys | The shared key seed overflows after 2,147,483,647 keys | Counts exactly to 1E+15 keys, then raises the new `ERR_TW_KEY_SPACE_EXHAUSTED` (`vbObjectError + 2204`) (#35) |
| Aligned method-3 start | A strict alignment timeout leaves the 1 ms timer period requested | The period that attempt acquired is released before the original error is re-raised (#31) |
| Calculation exemption | Once a workbook reappears, a later begin, update or end can force Calculation back to Manual, and teardown can restore a stale baseline | The exemption lasts for the rest of the shared scope; an exempt scope never reads, writes or restores Calculation (#33) |
| Demo buttons (demo module only) | A button built without an action macro raises Excel's "Cannot run the macro" | A fallback shows a message naming the button and changes no state (#73) |

### ✨ Distribution and assurance

- The workbook is published only inside `VBA-Performance-Manager-v1.4.1.zip`,
  with the tagged `LICENSE` and `NOTICE`; release provenance accepts only that
  package and records each member's SHA-256 (#72). The demo workbook is built
  from the checked-out source by a script and gains a **Run Benchmark** action (#47).
- The regression suite grows from 80 to 93 cases, covering the fixes above,
  next-tick alignment failure branches (#44), Pause method 3's coarse wait
  (#74), worker fault-seam isolation (#75) and documented strict error codes
  (#76). The measurement examples withhold statistics when a read failed or a
  sample was rejected (#77).
- The static gate grows from 12 to 31 checks, among them compile safety (#45),
  immutable action pins (#46), the tracked component inventory (#82), binary
  review (#84), Markdown links (#85), per-component VBA source rules (#83),
  README facts (#89) and the release-state rules that tie README and this wiki
  to the tags (#50). Static checks do not replace Excel execution.
- A local Excel runner and supervised certification launchers run the suite in
  desktop Excel from an exact, clean checkout (#11, #115, #138).
- The retained Office/VBA source families and what is certified for older hosts
  are set by the Office/VBA support policy (#34); see
  [Installation and Import](Installation-and-Import#officevba-support-policy).

Increment runs made while v1.4.1 was assembled, such as 93 cases, 861
assertions and 0 failures at `3d61981` on 11 November 2026, are listed in the
evidence record. They are increment evidence, not the release certification.

### ⚠️ Upgrade notes

- Import `M_cPM_TIMEWASTERS.bas` and `cPerformanceManager.cls` from the same
  tag, module first, then recompile.
- Code that passes timing observations above 1E+15 seconds to the statistics
  functions now receives `ERR_CPM_STATS_OUT_OF_DOMAIN` instead of a result or an
  overflow.
- Download the ZIP package, not a bare workbook, and keep `LICENSE` and
  `NOTICE` with the workbook if you redistribute it.

> [!IMPORTANT]
> The authoritative ledger is **[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**. This summary
> lists what matters to callers; the changelog's 1.4.1 section has every entry.

---

## 🧭 Version 1.4.0

**Release date:** 2026-08-31

**Theme: measurement integrity and executable assurance.**

Released v1.4.0 makes measurement results homogeneous, diagnosable and
honest. Repeated-measurement vectors now contain only samples taken on the
backend the caller requested; failures and backend rejections are counted
separately and exposed on every harness member; the legacy overhead mean is
derived from validated samples; and workbook qualification handles apostrophes.
It also carries the governance, installation, security and release-assurance
work started earlier on the line.

| | |
|---|---|
| Status | **Published; superseded by v1.4.1** |
| Tag target | `a5390b4c6ca56ebbd87eca121b5167ee5dc09963` |
| Certification | 80 cases · 643 assertions · 0 failures; Microsoft 365 Excel 64-bit Version 2607 Build 16.0.20228.20188; 12 static checks |
| Assets | [Workbook and provenance manifest](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.0) |
| Architecture boundary | 32-bit source branches retained; real 32-bit execution unverified (#29) |

> [!IMPORTANT]
> The authoritative ledger is **[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**. This page deliberately
> does not reproduce its Added/Changed/Removed lists: two copies of the same
> record drift, and the changelog is the one that ships with the source.

---

## 🧭 Version 1.3.0

**Release date:** 2026-08-16

**Regression evidence:** 72 cases, 511 assertions, 0 failures on Excel for
Microsoft 365 64-bit; tag target
[`cbc7ccd8`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/commit/cbc7ccd8b9ea4988ad325b0dd4019d423c640798)

Version 1.3.0 made timing failures observable, strengthened the measurement
harness, exposed named public values, and introduced enforceable static and
release evidence.

### ✨ Added

- `cPM_TimerMethod`, `cPM_PauseMethod`, `cPM_ReadStatus`, `cPM_Error`, and
  `cPM_TWError` enums;
- `MeasureBaseline`, using the same `Application.Run` dispatch path as
  `MeasureProcedure`;
- `FailedReadsOut` and `LastFailureStatusOut` on `MeasureProcedure`;
- `cPM_ReadElapsedInvalid` and named errors through
  `ERR_CPM_STATS_OUT_OF_DOMAIN`;
- hosted static analysis, machine-readable lint output, release provenance,
  maintainer release guidance, issue templates, and a pull request template.

### 🔄 Changed

- `Stats_CoefficientOfVariation` raises when the mean is not strictly positive;
- `Stats_IsContaminated` treats undefined validity as suspect rather than clean;
- failed non-strict harness reads are excluded instead of stored as zero;
- unqualified measurement targets are qualified with `ThisWorkbook`;
- elapsed-read status is published before a strict-mode raise;
- timing statistics accept finite, non-negative observation vectors only.

### ⚠️ Upgrade notes

- Callers that handled a zero coefficient of variation must now handle
  `ERR_CPM_STATS_UNDEFINED_CV`.
- An unqualified `MeasureProcedure` target resolves to the workbook hosting the
  component, not whichever workbook is active. Use an explicit trusted
  qualification to target another workbook.
- `Stats_Count(Samples)` may be lower than requested iterations because invalid
  endpoint reads are excluded. Inspect `FailedReadsOut` and
  `LastFailureStatusOut`.

> [!NOTE]
> The v1.3.0 release introduced the 12-check static baseline. Historical gate
> counts do not describe current branch-protection requirements; follow the
> live repository review policy and [release procedure](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/RELEASING.md).

---

## 🚀 Version 1.2.0

**Release date:** 2026-08-16

**Regression evidence:** 63 cases, 431 assertions, 0 failures

Version 1.2.0 introduced the full measurement vector and statistics surface,
and hardened timing, checkpoint, shared-state, and rollover behavior.

### ✨ Added

- `MeasureProcedure` and `MeasureOverhead_Samples`;
- median, percentile, mean, standard deviation, coefficient-of-variation,
  contamination, count, and formatted statistics helpers;
- `LastReadStatus` and the initial `cPM_ReadStatus` values;
- optional `RunLabel` on `StartTimer`;
- fault-injection seams and 22 additional regression cases.

### 🛠️ Fixed and changed

- shared TimeWasters keys no longer derive from `ObjPtr(Me)`;
- TimeWasters registration commits local state only after shared registration;
- negative elapsed values no longer pass through silently;
- workbook-less Calculation access is guarded and made observable;
- `Checkpoint` no longer overwrites cached `T2` and `ET`;
- unsigned 32-bit and rollover arithmetic became directly testable;
- obsolete duplicated QPC alignment code was removed.

### ⚠️ Upgrade notes

1. Import `M_cPM_TIMEWASTERS.bas` before `cPerformanceManager.cls`.
2. Read checkpoint cumulative values from `ReportAsArray` column 8 rather than
   relying on the former `ET` side effect.

---

## 🧱 Version 1.1.0

**Release date:** 2026-04-19

- structured checkpoints with delta and cumulative timings;
- per-session run labels;
- checkpoint clearing/counting and array/text reports;
- worksheet report output through `cPM_Report_WriteToRange`;
- expanded checkpoint/reporting regression coverage.

---

## 🌱 Version 1.0.0

**Release date:** 2026-04-18

Initial public release: six session-bound timing backends, numeric and formatted
elapsed output, QPC/system diagnostics, overhead helpers, four pause strategies,
explicit cleanup, shared Excel-state suppression, demos, and regression source.

---

## Versioning policy

- **Patch:** backward-compatible bug fixes.
- **Minor:** backward-compatible functionality.
- **Major:** incompatible public API or behavior changes.

A correctness fix may change defective behavior without automatically requiring
a major release. The documented contract, caller impact, migration path, and
regression risk must still be explicit.

---

## See also

- **[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)** — authoritative technical record
- **[Releases](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases)** — tagged source and assets
- **[Installation and Import](Installation-and-Import)** — safe upgrades
- **[Known Limitations](Known-Limitations)** — current boundaries
