# FAQ

This page answers common questions about `cPerformanceManager`.

It is written for practical use rather than internal architecture.
If you want to understand the design in more detail, see the **Architecture and Internal Design** page.

---

# What is `cPerformanceManager`?

`cPerformanceManager` is a VBA class for Windows that provides:

- multiple timing backends
- session-bound elapsed-time measurement
- numeric and formatted elapsed output
- diagnostics
- pause helpers
- shared Excel time-waster suppression for benchmark runs

It is designed primarily for **benchmarking and instrumentation** in Excel VBA.

---

# Do I need any companion module?

Yes.

The current documented class design requires the companion standard module:

- `M_cPM_TimeWasters.bas`

The class directly references shared TW manager procedures exposed by that module, so both files must be present in the same VBA project.

---

# What is the recommended timing method?

Use **method 5**, which is:

- `QueryPerformanceCounter (QPC)`

This is also the default when you call:

```vb
cPM.StartTimer
```

In most benchmark scenarios, method `5` is the preferred choice.

---

# Why are there multiple timing methods?

Different timing sources have different trade-offs in terms of:

- resolution
- monotonic behavior
- rollover behavior
- platform/API characteristics
- diagnostic usefulness

The class provides several methods under a unified interface so you can:

- benchmark with the preferred backend
- compare backends
- diagnose timing behavior
- fall back when needed

---

# What do the method IDs mean?

The class uses this map:

- `1` = `Timer`
- `2` = `GetTickCount / GetTickCount64`
- `3` = `timeGetTime`
- `4` = `timeGetSystemTime`
- `5` = `QPC`
- `6` = `Now() * 86400`

You can also inspect these names using:

```vb
cPM.MethodName(Idx)
```

---

# Do I always need to specify a method?

No.

If you do this:

```vb
cPM.StartTimer
```

the class uses the default method, which is `5` (`QPC`).

That is the simplest and usually best starting point.

---

# What is the difference between `ElapsedSeconds` and `ElapsedTime`?

## `ElapsedSeconds`

Returns a numeric `Double`.

Use it when you want:

- a machine-readable value
- comparisons
- averages
- benchmark logic
- assertions

## `ElapsedTime`

Returns a formatted string.

Use it when you want:

- readable logging
- demo output
- quick diagnostics
- a one-line formatted duration

## Recommendation

For actual benchmark logic, prefer `ElapsedSeconds`.

For readable output, prefer `ElapsedTime`.

---

# What does “session-bound” mean?

It means:

- `StartTimer` establishes the active timing backend for the current session
- elapsed-time reads are expected to use that same backend

For example:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds
```

is valid.

But in strict mode:

```vb
cPM.StartTimer 5
Debug.Print cPM.ElapsedSeconds(2)
```

is invalid because it tries to read elapsed time using a different backend than the one that started the session.

---

# Why does the class reject mismatched methods?

Because mixing timing sources inside one logical measurement is invalid.

If the class did not prevent that, it would be easy to produce meaningless measurements accidentally.

The validation model protects against that kind of misuse.

---

# What is `StrictMode`?

`StrictMode` controls how the class responds to invalid or mismatched timing usage.

## In strict mode

The class raises errors for misuse such as:

- invalid method IDs
- calling elapsed-time before starting a session
- mismatching elapsed method vs active session method
- requesting QPC when unavailable

## In non-strict mode

The class may apply documented fallback behavior instead of failing fast.

## Which should I use?

For benchmarking, strict mode is usually the better choice.

---

# Is strict mode enabled by default?

Yes.

The class initializes with:

- `StrictMode = True`

That default supports safer benchmark behavior.

---

# What is `AlignToNextTick`?

`AlignToNextTick` is the optional second argument on `StartTimer`.

Example:

```vb
cPM.StartTimer 5, True
```

When enabled, the class tries to align the captured start point to the next observable counter increment.

## Why would I use it?

It can be useful in specialized micro-benchmark scenarios where start-edge quantization matters.

## Should I use it all the time?

No.

It adds polling overhead and is not the normal default path.

Use it intentionally, not automatically.

---

# What are `T1`, `T2`, and `ET`?

These are inspection/debug surfaces.

- `T1` = raw captured start value
- `T2` = raw captured end value
- `ET` = cached elapsed time in seconds

They are useful for:

- diagnostics
- unit tests
- regression tests
- internal state inspection

They are not the primary timing API.

---

# What is `ActiveMethodID`?

It returns the method currently bound to the active timing session.

It is useful for:

- diagnostics
- validation
- debug output
- tests

---

# What is `HasActiveSession`?

It returns whether a timing session has been established by `StartTimer`.

Before `StartTimer`, it is `False`.
After `StartTimer`, it becomes `True`.

---

# What does `ResetEnvironment` actually do?

`ResetEnvironment` is the explicit cleanup routine.

It is responsible for restoring environment changes made by the instance, including:

- balancing timer-resolution changes when relevant
- ending the instance's shared TW participation when active

Call it explicitly when your timing/benchmark routine is finished.

---

# Do I still need `ResetEnvironment` if I did not use TW suppression?

Yes.

In ordinary cases it may have little or nothing visible to do, but it is still the correct cleanup contract for the class.

---

# What is TW suppression?

TW stands for “time wasters” in the benchmark-support sense.

The class can participate in shared suppression of Excel Application behaviors such as:

- `ScreenUpdating`
- `EnableEvents`
- `DisplayAlerts`
- `Calculation`
- `Cursor`

This is coordinated through the companion shared manager module so overlapping instances do not corrupt Excel state.

---

# Is TW suppression instance-local?

No.

The underlying Excel Application properties are global process state.

That is why the companion module exists: to coordinate overlapping requests safely and restore the original baseline only when the final active session ends.

---

# Is `Now()` a good benchmark method?

Usually no.

Method `6` exists mainly for diagnostics and comparison.
For actual benchmarking, method `5` (`QPC`) is the preferred path.

---

# Do the “nanoseconds” in `ElapsedTime` mean true nanosecond measurement?

No.

That part of the output is presentation precision derived from fractional elapsed seconds.

It is not a guarantee of true nanosecond hardware measurement resolution.

---

# What should I learn first?

A good learning order is:

1. **Installation and Import**
2. **Quick Start**
3. **Timer Methods**
4. **Core API**
5. **Examples and Usage Patterns**
6. **Testing and Validation**
