# Architecture and Internal Design

This page explains how `cPerformanceManager` is structured internally and why it is designed the way it is.

The class is more than a thin timer wrapper.
It is a **session-bound timing manager** with:

- multiple timing backends
- validation-aware elapsed-time reads
- optional Excel environment suppression
- diagnostic surfaces
- explicit cleanup behavior

This page focuses on internal structure, responsibilities, and design rationale.

---

# Design goals

The class is designed around a few core goals:

1. Provide a **single public timing interface** over multiple timing backends.
2. Enforce **session integrity** so start and elapsed reads stay method-consistent.
3. Expose both **numeric** and **human-readable** elapsed-time outputs.
4. Support **benchmark-oriented Excel environment suppression** through shared TW management.
5. Keep cleanup **explicit and deterministic**.
6. Preserve sufficient internal visibility for diagnostics and regression testing.

---

# High-level architecture

At a high level, the class is organized into these internal layers:

- **Lifecycle**
- **Core timing API**
- **Session / state inspection**
- **Diagnostics / benchmark helpers**
- **Execution control / environment**
- **Shared time-waster control**
- **Session / validation helpers**
- **Timing source helpers**
- **Timing capture / alignment helpers**

This is not accidental.
The structure mirrors how the class is meant to be used.

---

# Layer 1: Lifecycle

The lifecycle layer is responsible for object startup and teardown.

## Main members

- `Class_Initialize`
- `Class_Terminate`

## Responsibilities

### `Class_Initialize`

This routine:

- probes QPC availability
- initializes the reusable `MMTIME` structure
- loads the method-name table
- resets all core state flags
- establishes deterministic defaults

### `Class_Terminate`

This routine:

- calls `ResetEnvironment`
- acts as a final safety net
- suppresses teardown errors intentionally

## Why lifecycle matters

The class uses stateful timing sessions and may also request:

- 1ms multimedia timer resolution
- shared TW suppression participation

That means object creation and object destruction must be treated as meaningful stages, not just boilerplate.

---

# Layer 2: Core timing API

This is the operational center of the class.

## Main members

- `StartTimer`
- `ElapsedSeconds`
- `ElapsedTime`

## Responsibilities

### `StartTimer`

`StartTimer`:

- normalizes and validates the requested method
- binds that method to the current session
- clears prior elapsed/end caches
- captures the start timestamp
- optionally aligns to the next observable tick

### `ElapsedSeconds`

`ElapsedSeconds`:

- resolves which method must be used
- enforces session-bound method consistency
- reads the correct backend
- applies rollover correction where needed
- caches and returns the elapsed numeric result

### `ElapsedTime`

`ElapsedTime`:

- delegates numeric timing to `ElapsedSeconds`
- formats the result into a human-readable duration string

## Why this layer is separate

The class deliberately separates:

- **session start**
- **numeric read**
- **presentation read**

That keeps the measurement path disciplined while still supporting readable output.

---

# Session-bound design

One of the most important internal design decisions is that timing is **session-bound**.

This means:

- `StartTimer` establishes the active timing backend
- later elapsed reads are expected to use that same backend
- mismatched elapsed reads are treated as misuse

## Why this matters

Without session binding, it would be easy to write invalid timing code such as:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

That would mix two unrelated timing sources in one logical measurement.

The class prevents that through validation helpers.

---

# Layer 3: Session / state inspection

The class exposes several internal values for visibility and testing.

## Main members

- `T1`
- `T2`
- `ET`
- `ActiveMethodID`
- `HasActiveSession`
- `MethodName`
- `StrictMode`

## Why these exist

These members provide:

- inspection
- diagnostics
- regression-test visibility
- state validation during development

They are not the primary timing interface, but they are valuable for understanding and validating the class.

## Design philosophy

The class is intentionally not a “black box.”
It provides enough inspection surfaces to support trustworthy benchmarking and maintenance.

---

# Layer 4: Diagnostics / benchmark helpers

These members support analysis of the timing system itself.

## Main members

- `OverheadMeasurement_Seconds`
- `OverheadMeasurement_Text`
- `Get_SystemTickInterval`
- `QPC_Get_SystemTickInterval`
- `QPC_FrequencyPerSecond`
- `QPC_FrequencyPerSecond_Value`

## Responsibilities

These members help answer questions such as:

- what is the approximate timing-wrapper overhead?
- what is the nominal system tick interval?
- what is the QPC frequency?
- what is the implied QPC tick interval?

## Why they are separate from the core timing API

These are not needed to time business logic.
They exist to support:

- diagnostics
- environment inspection
- benchmark methodology
- documentation

That is why they are grouped separately.

---

# Layer 5: Execution control / environment

This layer contains utilities that are not timing reads themselves, but that support timing workflows.

## Main members

- `Pause`
- `ResetEnvironment`

## `Pause`

`Pause` provides a controlled delay surface with several wait strategies.

It exists because pause behavior is often useful in:

- smoke tests
- demonstrations
- simple timing validation
- controlled benchmark scaffolding

## `ResetEnvironment`

`ResetEnvironment` is one of the most important routines in the class.

It is responsible for explicitly releasing:

- timer-resolution changes
- shared TW participation

## Why explicit cleanup is central

The class may alter environment-related state indirectly while supporting timing or benchmarking.

That means cleanup is not optional in design terms, even if `Class_Terminate` exists as a fallback.

---

# Layer 6: Shared time-waster control

This layer handles benchmark-support behavior related to Excel application settings.

## Main members

- `TW_Turn_OFF`
- `TW_Turn_ON`
- `TW_IsActive`
- `TW_ActiveSessionCount`

## Design choice: shared manager model

The class does **not** attempt to manage global Excel state independently inside each instance.

Instead, it delegates to a shared module-level manager.

## Why this matters

Excel settings such as these are global:

- `ScreenUpdating`
- `EnableEvents`
- `DisplayAlerts`
- `Calculation`
- `Cursor`

If each instance tried to toggle them independently, overlapping usage could corrupt application state.

The shared-manager model avoids that by:

- registering instance participation
- aggregating masks across active instances
- restoring or recomputing effective state safely

## Internal tracking inside the class

The class still keeps instance-local TW state:

- `m_TW_Active`
- `m_Except`

That local state does **not** replace the shared manager.
It simply tracks this instance’s participation.

---

# Layer 7: Session / validation helpers

These helpers are key to the class’s correctness model.

## Main members

- `Method_NormalizeStart`
- `Method_ResolveElapsed`
- `TW_InstanceKey`

## `Method_NormalizeStart`

This helper is responsible for:

- validating method range
- validating QPC availability
- applying strict vs non-strict behavior
- returning a start-safe method ID

## `Method_ResolveElapsed`

This helper is responsible for:

- verifying that a session exists
- resolving method `0` to the active session method
- rejecting invalid explicit methods
- rejecting explicit method mismatches

This is one of the most important correctness helpers in the whole class.

## `TW_InstanceKey`

This helper gives the shared TW manager a stable per-instance identity based on `ObjPtr(Me)`.

That identity is used only for live in-memory participation tracking.

---

# Layer 8: Timing source helpers

This layer isolates the mechanics of reading or interpreting specific timing sources.

## Main members

- `QPC_GetFrequencyHz`
- `Get_TickCountSeconds`
- `Get_SystemTimeMs`
- `RolloverSeconds`

## Why these helpers exist

The timing backends are not uniform.

Some differences include:

- different source units
- different rollover behavior
- different API signatures
- different platform branches
- different error semantics

These helpers centralize that complexity so that the public timing API stays cleaner.

## Example responsibilities

### `QPC_GetFrequencyHz`

Converts stored `Currency` QPC frequency into true ticks-per-second.

### `Get_TickCountSeconds`

Reads uptime timing safely across:

- Win64 (`GetTickCount64`)
- Win32/pre-VBA7 (`GetTickCount` with unsigned correction)

### `Get_SystemTimeMs`

Reads `timeGetSystemTime` through the reusable `MMTIME` structure and applies strict/non-strict failure behavior.

### `RolloverSeconds`

Returns the correct rollover period for backends that need centralized rollover correction.

---

# Layer 9: Timing capture / alignment helpers

This layer supports timestamp capture and optional tick alignment.

## Main members

- `EnsureTimerResolution1ms`
- `Get_CurrentTimestampSeconds`
- `Get_NextTimestampSeconds`
- `QPC_Get_NextTimestampSeconds`

## Why these helpers matter

Different timing sources need different capture logic.
The class centralizes that logic here instead of duplicating it in `StartTimer`.

### `EnsureTimerResolution1ms`

Used for method `3` to request 1ms multimedia timer resolution exactly once per instance.

### `Get_CurrentTimestampSeconds`

Provides a unified seconds-based capture surface for non-QPC methods.

### `Get_NextTimestampSeconds`

Provides aligned-start support for non-QPC methods by waiting until the selected counter advances.

### `QPC_Get_NextTimestampSeconds`

Provides aligned-start support specifically for QPC.

---

# Why QPC is stored as `Currency`

This is a key internal design decision.

## Stored members

- `m_qpcStart`
- `m_qpcEnd`
- `m_qpcFreq`

## Why `Currency` was chosen

The class uses `Currency` because it is a practical fixed-point 64-bit storage type in VBA and works well for:

- counter values
- frequencies
- stable fixed-point handling in API patterns like these

This avoids some of the risk and awkwardness of premature floating-point conversion in the raw counter path.

## Important internal consequence

Because QPC values are stored in `Currency`, the class later exposes numeric diagnostics by undoing the `Currency` scaling explicitly in `QPC_GetFrequencyHz`.

---

# Why only one reusable `MMTIME` instance is stored

The class stores:

- `m_Mmt As MMTIME`

instead of creating a new structure on every call.

## Reasons

This supports:

- lower repeated setup cost
- deterministic configuration
- consistent `wType = 1` usage
- cleaner method-4 capture paths

This is a small but reasonable optimization and consistency choice.

---

# Error-handling model

The class does not use one universal error policy everywhere.

Instead, error behavior depends on responsibility.

## Strict vs non-strict timing validation

The public timing behavior depends partly on:

- `m_StrictMode`

Validation helpers either:

- raise in strict mode
- fall back in non-strict mode

## Explicit cleanup

`ResetEnvironment` is intended to be an explicit cleanup contract and therefore raises normally.

## Destructor path

`Class_Terminate` suppresses teardown errors because teardown should not destabilize object destruction.

## Diagnostics

Many diagnostics return stable fallback values rather than raising.

## Why this mixed model makes sense

Different routines serve different purposes:

- correctness enforcement
- cleanup
- diagnostics
- convenience
- lifecycle safety

A uniform error policy would be less appropriate than a responsibility-based one.

---

# Internal state model

The internal state can be thought of in groups.

## Session state

- `m_ActiveMethodID`
- `m_HasActiveSession`
- `m_T1`
- `m_T2`
- `m_ET`

## Backend capability state

- `m_QpcAvailable`
- `m_qpcFreq`

## Backend-specific capture state

- `m_qpcStart`
- `m_qpcEnd`
- `m_Mmt`

## Environment state

- `m_TimePeriodOn`

## TW participation state

- `m_TW_Active`
- `m_Except`

This grouping is useful when reasoning about the class or maintaining it.

---

# Why the class is not stateless

The class could have been designed as a looser stateless wrapper around timing calls, but it was intentionally not built that way.

## Reasons

A stateful design makes it possible to support:

- session binding
- validation-aware elapsed reads
- internal diagnostics
- cache/inspection exposure
- deterministic environment cleanup
- per-instance TW participation tracking

In other words, state is not incidental here.
It is part of the design contract.

---

# Why the public surface mixes timing and benchmark support

The class combines:

- timing
- environment suppression
- pause helpers
- diagnostics

This is a deliberate design choice.

## Rationale

The class is not just a raw timer.
It is a **performance manager** for benchmark-oriented VBA workflows.

That means it supports the broader measurement context, not just timestamp capture.

---

# Relationship with supporting modules

The class is self-contained for timing logic, but not for all benchmark support.

## External dependency for TW support

If you use TW features, the project must also include procedures such as:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

## Architectural implication

This means TW support is architecturally **collaborative**, not purely internal to the class.

That is appropriate because TW management deals with global Excel state and shared multi-instance coordination.

---

# Maintenance implications

Because the class is layered, refactoring is safest when done within the existing conceptual boundaries.

## Safe maintenance approach

When modifying the class:

- keep lifecycle logic in the lifecycle layer
- keep validation logic in the validation-helper layer
- keep source-specific code in timing-source helpers
- keep capture alignment logic in timing-capture helpers
- keep cleanup explicit

## Why this matters

Crossing those boundaries carelessly can make the class harder to reason about and more fragile under regression.

---

# Summary

`cPerformanceManager` is best understood as a structured timing subsystem with benchmark-support behavior.

Its internal architecture is built around:

- session-bound timing
- multiple backend abstraction
- validation-aware elapsed reads
- backend-specific helper isolation
- explicit environment cleanup
- shared Excel TW coordination
- visible inspection surfaces for diagnostics and testing

This internal structure is one of the reasons the class is more robust than a simple “start time / stop time” wrapper.
