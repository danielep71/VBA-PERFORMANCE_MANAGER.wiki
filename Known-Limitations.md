# Known Limitations

This page documents the main limitations, boundaries, and caveats of `cPerformanceManager`.

These are not necessarily flaws.
Many are simply natural consequences of:

- VBA itself
- Excel behavior
- Windows timing APIs
- benchmark methodology
- deliberate design choices

Understanding these limitations helps you use the class correctly and interpret results responsibly.

---

# Windows-oriented design

The class is designed primarily for **Windows-based Excel/VBA** environments.

## Practical limitation

API-backed timing methods depend on Windows APIs such as:

- `QueryPerformanceCounter`
- `GetTickCount`
- `timeGetTime`
- `timeGetSystemTime`

## Consequence

The class is not intended to be a fully cross-platform timing abstraction.

On non-Windows hosts, the Windows API-backed timing methods are not applicable.

---

# Not all timing methods are equally suitable for benchmarking

The class exposes multiple timing methods, but that does **not** mean they all offer the same quality.

## Practical limitation

Some methods are mainly useful for:

- compatibility
- comparison
- diagnostics
- fallback behavior

while method `5` is the preferred benchmark path.

## Consequence

Users should not assume that all methods are equally appropriate for precise measurement.

---

# `ElapsedTime` is presentation-oriented, not measurement-oriented

`ElapsedTime` is useful, but it is not the primary benchmark output surface.

## Limitation

It:

- performs string formatting
- decomposes fractional output into display groups
- is intentionally heavier than a numeric read

## Consequence

Use `ElapsedSeconds` for benchmark logic and numeric comparisons.
Use `ElapsedTime` for readable output only.

---

# Very small benchmarks are still difficult

Even with a good timing class, extremely tiny workloads remain hard to benchmark cleanly.

## Why

Because measured cost may be comparable to:

- VBA call overhead
- loop overhead
- class wrapper overhead
- Excel object-model overhead
- scheduler noise

## Consequence

The class improves timing discipline, but it does not eliminate the fundamental difficulty of measuring extremely small operations.

For tiny benchmarks, repeated work inside one measured block is still recommended.

---

# Benchmark results are environment-sensitive

The class measures elapsed time correctly within its design, but real benchmark outcomes still depend on the host environment.

## Sources of variation

Results may vary due to:

- workbook state
- recalculation state
- volatile formulas
- external links
- screen activity
- event handlers
- system load
- cache effects
- Excel version differences

## Consequence

The class cannot make benchmark results universally identical or universally comparable across environments.

---

# `Pause` is a utility, not a precision scheduler

`Pause` is useful for demos, tests, and simple waits, but it is not a substitute for a high-precision real-time scheduling system.

## Limitation

Different pause methods have different characteristics:

- some block
- some yield
- some are coarse
- some depend on Excel or Date-based behavior

## Consequence

`Pause` should be treated as a convenience and validation helper, not as a guarantee of exact delay behavior.

---

# `timeBeginPeriod(1)` is system-affecting

Method `3` support may request 1ms multimedia timer resolution through `timeBeginPeriod(1)`.

## Limitation

That request affects system timer resolution more broadly than just this class instance.

It can also affect:

- power usage
- timer behavior elsewhere in the environment

## Consequence

This is one reason why the class:

- enables it only when needed
- tracks it carefully
- releases it via `ResetEnvironment`
- uses `Class_Terminate` as a fallback safety net

This is a legitimate trade-off, not a bug, but it is still a limitation.

---

# TW suppression depends on external shared support

The class does not provide TW suppression in total isolation.

## Limitation

If you use:

- `TW_Turn_OFF`
- `TW_Turn_ON`
- `TW_IsActive`
- `TW_ActiveSessionCount`

you also need the shared TW support procedures such as:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

## Consequence

TW behavior is not available unless the supporting module is present.

The class will not compile if those references exist but the corresponding procedures are missing.

---

# TW suppression is benchmark support, not truth by default

TW suppression can reduce Excel-side interference, but it also changes the effective runtime environment.

## Limitation

A benchmark with TW suppression may no longer represent the ordinary end-user execution context.

## Consequence

Users must decide whether they want to measure:

- real-world normal Excel behavior
- or a more controlled benchmark environment

The class supports both, but it cannot decide which is “correct” for a given use case.

---

# `Now()` and `Timer()` are not benchmark-grade defaults

Methods `1` and `6` exist, but they are not the recommended primary benchmark path.

## Limitation

### Method 1: `Timer`

- rolls over at midnight
- has limited resolution relative to high-resolution counters

### Method 6: `Now() * 86400`

- is wall-clock based
- is not the preferred monotonic benchmark source

## Consequence

These methods are best understood as compatibility or diagnostic paths rather than the primary timing method.

---

# Method 2 behaves differently across platform branches

Method `2` uses different underlying APIs depending on the host branch.

## Limitation

On Win64/VBA7 it uses:

- `GetTickCount64`

On 32-bit paths it uses:

- `GetTickCount`

with unsigned correction and rollover considerations.

## Consequence

Method `2` is still usable, but its rollover characteristics are not identical across all branches.

---

# Method 3 and method 4 still have millisecond-counter semantics

Methods `3` and `4` are not equivalent to QPC.

## Limitation

They still behave like millisecond-counter sources with rollover semantics that must be handled accordingly.

## Consequence

They are valid timing backends within the class, but users should not mistake them for a perfect substitute for the QPC path.

---

# `QPC_Get_NextTimestampSeconds` returns raw aligned QPC ticks

Despite the name, this helper returns the aligned QPC counter tick as stored in `Currency`, not a fully converted seconds value.

## Consequence

That is internally consistent with how the class stores QPC raw values, but it is worth understanding conceptually when reading the codebase.

This is not a public-facing problem in normal use, because the public session logic handles it correctly.

---

# Diagnostic strings are informative, not guaranteed specifications

Text-returning diagnostics such as:

- `Get_SystemTickInterval`
- `QPC_Get_SystemTickInterval`
- `QPC_FrequencyPerSecond`
- `OverheadMeasurement_Text`

are useful, but they are not intended to be formal machine contracts.

## Consequence

For logic and assertions, prefer numeric surfaces where available.

---

# The class cannot prove benchmark fairness

The class can enforce session correctness.
It cannot enforce benchmark fairness.

## Limitation

It cannot automatically detect whether:

- two compared implementations are doing exactly the same logical work
- workbook state was kept identical across runs
- the benchmark target is representative
- test inputs are realistic
- setup cost contaminated the timed block

## Consequence

Good benchmark design still depends on the caller.

---

# `Class_Terminate` is a fallback, not a deterministic lifecycle tool

The class uses `Class_Terminate` to call `ResetEnvironment`, but that does not remove the need for explicit cleanup.

## Limitation

Destructor-driven cleanup is inherently less explicit and less deterministic from the caller’s perspective than structured cleanup.

## Consequence

Users should still call:

```vb
cPM.ResetEnvironment
Set cPM = Nothing
```

rather than relying only on object teardown.

---

# The class is not thread-aware in a broader concurrency sense

Excel VBA is not a general multithreaded application model for user code in the way some other platforms are.

## Limitation

The class is built for the ordinary Excel VBA execution model, not for a more advanced concurrent or parallel execution architecture.

## Consequence

The class does not attempt to solve concurrency models beyond the shared TW participation pattern.

---

# Inspection surfaces expose internal state, not abstract truth

Properties like:

- `T1`
- `T2`
- `ET`

are useful, but they are direct state exposures.

## Limitation

Their meaning depends on:

- the active timing method
- when elapsed was last evaluated
- whether a session was reset or restarted

## Consequence

These are excellent diagnostic surfaces, but they should not be mistaken for independent canonical timing APIs.

---

# Timing accuracy is limited by the underlying source and host

Even when the class logic is correct, the practical measurement quality still depends on:

- the underlying timing source
- the operating environment
- Excel/VBA execution characteristics

## Consequence

The class improves timing quality and benchmark structure, but it does not create perfect precision beyond what the platform can support.

---

# Version history before formal publication may be incomplete

The class currently exposes a published version marker, but earlier internal iterations may not have been maintained as a formal public changelog.

## Consequence

The project can maintain accurate release history going forward, but earlier internal evolution may not always map neatly into formal public version history entries.

---

# Summary

The most important limitations to keep in mind are:

- the class is Windows-oriented
- not all timing methods are equally benchmark-worthy
- very small benchmarks remain inherently difficult
- benchmark results remain environment-sensitive
- TW suppression requires supporting shared code
- TW-suppressed results are not always representative of normal Excel use
- `Pause` is a utility, not a precision scheduling primitive
- explicit cleanup is still necessary
- the class can enforce timing correctness, but not benchmark fairness

These limitations do not reduce the usefulness of the class.
They simply define the boundaries within which it should be used responsibly.
