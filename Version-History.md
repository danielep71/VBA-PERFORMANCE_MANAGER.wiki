# 📜 Version History

<!-- release-state -->
Latest release: v1.4.0
Release status: published
Development static checks: 31
Execution evidence: 64-bit only
32-bit follow-up: #29, v1.5.0, contributor-dependent
<!-- /release-state -->

The 31 development checks are the earlier 25-check gate plus #50's six release-state rules, on `main` since #130. Dated counts below describe their historical checkpoints; published v1.4.0 certification is unchanged.

Release history and current development status for VBA Performance Manager.

The authoritative technical record is
**[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**.
This page is a navigable summary, not a second release ledger.

<div align="center">

[![Current](https://img.shields.io/badge/Current-1.4.0-6f42c1?style=flat-square)](#-version-140)
[![Development](https://img.shields.io/badge/Development-1.4.1_Unreleased-d97706?style=flat-square)](#-unreleased--targeting-v141)
[![SemVer](https://img.shields.io/badge/Versioning-SemVer-00599C?style=flat-square)](#versioning-policy)
[![Releases](https://img.shields.io/badge/Downloads-Releases-2ea44f?style=flat-square)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases)

</div>

---

| Version | Date | Status | Theme |
|:---:|:---:|---|---|
| **[Unreleased](#-unreleased--targeting-v141)** | — | Development | Boundary hardening · failure paths · release assurance |
| **[1.4.0](#-version-140)** | 2026-08-31 | Current | Measurement integrity · backend-homogeneous samples |
| **[1.3.0](#-version-130)** | 2026-08-16 | Superseded | Evidence · named values · honest measurement failures |
| **[1.2.0](#-version-120)** | 2026-08-16 | Superseded | Correctness hardening · measurement vectors · statistics |
| **[1.1.0](#-version-110)** | 2026-04-19 | Superseded | Structured checkpoints and reporting |
| **[1.0.0](#-version-100)** | 2026-04-18 | Superseded | Initial public release |

---

## 🧭 Unreleased — targeting v1.4.1

**Theme: boundary hardening and contract definition.**

The [milestone](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/milestone/4)
owns numerical boundaries, timer-period rollback, sticky Calculation exemption,
deterministic failure/lifecycle coverage, compile-safety controls, immutable
action pins, documentation consistency and a rebuilt demo. These are milestone scope, not claims about the released runtime. Real Office 32-bit certification
remains contributor-dependent under #29 in v1.5.0; the official add-in is deferred to v1.5.0.

As verified on 28 October 2026, #49/#51/#45/#46 and the #69–#71 tooling
follow-ups are integrated into `main` through PRs #67 and #79. Current `main`
and `release/v1.4.1` had **16 static checks**; retained v1.4.0 evidence remains
**12/12**. As verified on 3 November 2026, `release/v1.4.1` has **25**, adding
the tracked VBA component inventory (#82), the tracked-binary review (#84), the
Markdown link check (#85), five VBA source-rule and layout checks (#83) and the
README facts check (#89). PR #100 brought them to `main` as `cac3a4c`, which also
had 25 at that checkpoint. #33's runtime change was withdrawn for that merge. As verified on 8 November 2026, its implementation and lifecycle coverage subsequently reached main through #106 and #117; the timer rollback and printer-delay corrections followed through #118 and #123. As verified on 11 November 2026, PR #148 brought #44, #30, #35, #73 and #32 to main as `beb7e69`, after an integrated Excel run of 93 cases, 861 assertions and 0 failures. PR #151 followed as `8e1f012` with #77's measurement examples, which now require zero failed reads and zero rejected samples, and the local Excel tools of #138 and #11. A documentation audit (#159–#161) followed through #162 as `0715216`: it corrected README, INSTALLATION, CONTRIBUTING, RELEASING, SECURITY, the CHANGELOG and `docs/`, and added a "Changed in v1.4.1 (unreleased)" summary to the README. #72's ZIP packaging/tooling is implemented, while the actual package,
hashes and extracted-workbook smoke test remain pending. These additions are
not a new Excel certification. Current status lives in the issues of the
[v1.4.1 milestone](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/milestone/4), and the release evidence in
[`docs/releases/v1.4.1/EVIDENCE.md`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/release/v1.4.1/docs/releases/v1.4.1/EVIDENCE.md); the former implementation plan was
retired by #90.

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
| Status | **Published, latest release** |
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
