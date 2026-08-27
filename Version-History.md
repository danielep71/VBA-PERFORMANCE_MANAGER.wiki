# 📜 Version History

Release history and current development status for VBA Performance Manager.

The authoritative technical record is
**[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**.
This page is a navigable summary, not a second release ledger.

<div align="center">

[![Current](https://img.shields.io/badge/Current-1.3.0-6f42c1?style=flat-square)](#-version-130)
[![Development](https://img.shields.io/badge/Development-1.4.0_Unreleased-d97706?style=flat-square)](#-unreleased--targeting-v140)
[![SemVer](https://img.shields.io/badge/Versioning-SemVer-00599C?style=flat-square)](#versioning-policy)
[![Releases](https://img.shields.io/badge/Downloads-Releases-2ea44f?style=flat-square)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases)

</div>

---

| Version | Date | Status | Theme |
|:---:|:---:|---|---|
| **[Unreleased](#-unreleased--targeting-v140)** | — | Development | Governance · installation · security · release assurance |
| **[1.3.0](#-version-130)** | 2026-08-16 | Current | Evidence · named values · honest measurement failures |
| **[1.2.0](#-version-120)** | 2026-08-16 | Superseded | Correctness hardening · measurement vectors · statistics |
| **[1.1.0](#-version-110)** | 2026-04-19 | Superseded | Structured checkpoints and reporting |
| **[1.0.0](#-version-100)** | 2026-04-18 | Superseded | Initial public release |

---

## 🧭 Unreleased — targeting v1.4.0

The completed work on `release/v1.4.0` currently changes repository quality and
assurance, not the production VBA runtime or public API.

### Added

- deterministic `.gitattributes` and `.editorconfig` policies;
- canonical `INSTALLATION.md` with upgrade, validation, recovery, and removal;
- repository-specific `CODE_OF_CONDUCT.md` and `SECURITY.md`.

### Changed

- the root README is now a verified, source-first project contract;
- `RELEASING.md` binds static, Excel, workbook, tag, and provenance evidence to
  the exact release SHA;
- pull requests and bug/feature reports now request compatibility, bitness,
  cleanup, failure-surface, regression, and exact-SHA evidence;
- `.gitignore` protects authoritative source while excluding generated Office
  packages, local evidence, caches, secrets, and signing material;
- exported VBA test source has deterministic CRLF working-tree normalization,
  with no semantic test change.

### Removed

- obsolete root-level `tag-1.2.0.txt`; the tag, release, changelog, repository
  history, and provenance remain the release record.

> [!IMPORTANT]
> This Unreleased section does **not** claim v1.4.0 runtime behavior or Excel
> certification. Add those only after corresponding source changes and real
> execution evidence exist.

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
> The hosted workflow runs 12 static checks on pushes and pull requests. The
> live branch rules protect against deletion and non-fast-forward updates but
> do **not** currently make that workflow or a pull request mandatory. The
> release procedure imposes stricter evidence requirements than branch rules.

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
