# Version History

This page records the published version history of `cPerformanceManager`.

It is intentionally conservative.
Only changes that are explicitly supported by the current documented class state are listed here.

If you later publish additional GitHub releases, expand this page incrementally rather than inventing undocumented past history.

---

# Versioning approach

The class header currently documents:

- **Version: 1.0**
- **Updated: 2026-03-28**

This page treats that as the current formal release baseline.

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

These rely on the supporting shared TW manager module.

### State inspection surfaces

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
- a structured internal architecture suitable for documentation and regression testing
