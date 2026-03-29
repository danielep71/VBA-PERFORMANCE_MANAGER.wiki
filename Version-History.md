# Version History

This page records the published version history of `cPerformanceManager`.

It is intentionally conservative.
Only changes that are explicitly supported by the current documented class state are listed here.

If you later publish additional GitHub releases, expand this page incrementally rather than inventing undocumented past history.

---

# Versioning approach

The class header currently documents:

- **Version: 2.0**
- **Updated: 2026-03-28**

This page treats that as the current formal release baseline.

Earlier internal drafts, refactors, and unpublished iterations may have existed, but they are not described here as formal public releases unless you explicitly decide to document them later.

---

# Version 2.0

**Release date:** 2026-03-28  
**Status:** Current documented public baseline

## Summary

Version 2.0 represents the current documented form of `cPerformanceManager` with:

- a session-bound timing model
- multiple timing backends
- validation-aware elapsed-time reads
- structured diagnostics
- benchmark-support helpers
- explicit cleanup semantics
- shared TW participation support
- expanded documentation and wiki-oriented organization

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

Version 2.0 includes documented diagnostic and helper surfaces such as:

- `OverheadMeasurement_Seconds`
- `OverheadMeasurement_Text`
- `Get_SystemTickInterval`
- `QPC_Get_SystemTickInterval`
- `QPC_FrequencyPerSecond`
- `QPC_FrequencyPerSecond_Value`

### Execution-control support

Version 2.0 includes:

- `Pause`
- `ResetEnvironment`

### Shared TW participation

Version 2.0 includes shared Excel time-waster suppression support through:

- `TW_Turn_OFF`
- `TW_Turn_ON`
- `TW_IsActive`
- `TW_ActiveSessionCount`

These rely on the supporting shared TW manager module.

### State inspection surfaces

Version 2.0 exposes internal state for diagnostics and regression validation through:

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

## Design direction reflected in version 2.0

Version 2.0 reflects a design that is more than a simple timer wrapper.

Its documented direction includes:

- benchmark support rather than only raw timing
- explicit environment cleanup
- method-consistent elapsed validation
- multi-backend timing under one interface
- a structured internal architecture suitable for documentation and regression testing

---

## Documentation status in version 2.0

Version 2.0 is the baseline around which the GitHub documentation set is being organized, including pages such as:

- Installation and Import
- Quick Start
- Timer Methods
- Core API
- Diagnostics and Benchmark Helpers
- Execution Control and Environment
- Time-Wasters Suppression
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
# Version 2.1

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

Any important release notes or migration guidance.
```

This will keep the history clean and release-oriented.

---

# Suggested future release categories

When you publish future versions, organize changes under categories such as:

- **Added**
- **Changed**
- **Fixed**
- **Deprecated**
- **Documentation**
- **Internal refactor**

That makes the changelog easier to maintain and easier for users to scan.

---

# Suggested tag alignment

If you create GitHub releases, it is a good idea to align:

- the class header version
- the GitHub release tag
- the Version History page
- the README release language

For example:

- class header: `VERSION: 2.1`
- Git tag: `v2.1`
- release title: `cPerformanceManager v2.1`
- wiki page entry: `Version 2.1`

That keeps the project history coherent.

---

# Summary

At present, the documented formal baseline is:

- **Version 2.0**
- **Updated 2026-03-28**

This page intentionally records that version conservatively and avoids inventing undocumented historical releases.

Future public releases should be added incrementally with clear tags, dates, and categorized changes.
