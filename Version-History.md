# Version History

This page records the published version history of `cPerformanceManager`.

It is intentionally conservative.
Only changes that are explicitly supported by the current documented class and companion-module state are listed here.

If you later publish additional GitHub releases, expand this page incrementally rather than inventing undocumented past history.

---

# Versioning approach

The current documented release baseline is:

- **Version: 1.0**
- **Updated: 2026-03-28**

This page treats that as the first formal public baseline for the documented GitHub project.

Earlier internal drafts, refactors, and unpublished iterations may have existed, but they are not described here as formal public releases unless you explicitly decide to document them later.

---

# Version 1.0

**Release date:** 2026-03-28  
**Status:** Current documented public baseline

## Summary

Version 1.0 represents the current documented form of `cPerformanceManager` with:

- a session-bound timing model
- multiple timing backends
- validation-aware elapsed-time reads
- structured diagnostics
- benchmark-support helpers
- explicit cleanup semantics
- shared TW participation support through a required companion module
- GitHub-oriented documentation and wiki organization

## Main characteristics

### Core timing surface

The class provides a stable public timing API built around:

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`

### Session-bound validation model

Timing is method-bound per session.

This means:

- `StartTimer` establishes the active method
- later elapsed reads are validated against that same method
- invalid or mismatched usage is handled through strict/non-strict behavior

### Multiple timing backends

The class supports the following documented method map:

- `1 = Timer`
- `2 = GetTickCount / GetTickCount64`
- `3 = timeGetTime`
- `4 = timeGetSystemTime`
- `5 = QueryPerformanceCounter (QPC)`
- `6 = Now() * 86400`

### Preferred benchmark path

Method `5` (`QPC`) is the documented default and recommended primary benchmark backend.

### Diagnostics and benchmark helpers

Version 1.0 includes documented diagnostic and helper surfaces such as:

- `OverheadMeasurement_Seconds`
- `OverheadMeasurement_Text`
- `Get_SystemTickInterval`
- `QPC_Get_SystemTickInterval`
- `QPC_FrequencyPerSecond`
- `QPC_FrequencyPerSecond_Value`

### Execution-control support

Version 1.0 includes:

- `Pause`
- `ResetEnvironment`

### Shared TW participation

Version 1.0 includes shared Excel time-waster suppression support through:

- `TW_Turn_OFF`
- `TW_Turn_ON`
- `TW_IsActive`
- `TW_ActiveSessionCount`

These operate together with the required companion module:

- `M_cPM_TimeWasters.bas`

### Required companion module

Version 1.0 formally publishes the design in which the class and the TW manager standard module are part of one documented package.

The companion module exposes the shared procedures:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

### State-inspection surfaces

Version 1.0 exposes internal state for diagnostics and regression validation through:

- `T1`
- `T2`
- `ET`
- `ActiveMethodID`
- `HasActiveSession`
- `MethodName`
- `StrictMode`

### Internal organization

The class is organized into documented sections such as:

- lifecycle
- core timing API
- state inspection
- diagnostics
- execution control
- shared TW control
- validation helpers
- timing source helpers
- timing capture / alignment helpers

This organization supports maintainability and GitHub-friendly documentation.

---

## Design direction reflected in version 1.0

Version 1.0 reflects a design that is more than a simple timer wrapper.

Its documented direction includes:

- benchmark support rather than only raw timing
- explicit environment cleanup
- method-consistent elapsed validation
- multi-backend timing under one interface
- coordinated shared Excel-state suppression
- a structured internal architecture suitable for documentation and regression testing

---

## Documentation status in version 1.0

Version 1.0 is the baseline around which the GitHub documentation set is being organized, including pages such as:

- Installation and Import
- Quick Start
- Timer Methods
- Core API
- Diagnostics and Benchmark Helpers
- Execution Control and Environment
- Time-Waster Suppression
- State Inspection and Debugging
- Error Handling and Strict Mode
- Examples and Usage Patterns
- Benchmarking Guidance
- Testing and Validation
- Architecture and Internal Design
- FAQ
- Known Limitations
- Version History

---

# Pre-publication evolution

Earlier internal development almost certainly included incremental refactoring and naming cleanup before the current documented release baseline.

However, those changes are **not** currently recorded here as formal public versions.

## Why this section is intentionally limited

A good version-history page should be accurate.
If earlier internal revisions were not published with clear release boundaries, it is better to avoid inventing a retrospective changelog.

---

# How to maintain this page going forward

For future releases, add a new section at the top using a structure like this:

```md
# Version 1.1

**Release date:** YYYY-MM-DD  
**Status:** Current release

## Summary

Short description of what changed.

## Added

- New feature
- New property
- New helper

## Changed

- Renamed member
- Refined behavior
- Improved documentation

## Fixed

- Bug fix
- Validation fix
- Cleanup fix

## Notes

Anything important for users upgrading from the previous version.
```

---

# Current baseline summary

The current public documentation baseline is:

- **Version 1.0**
- **Release date: 2026-03-28**
- **Status: current documented baseline**
