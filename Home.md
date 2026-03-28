# cPerformanceManager

`cPerformanceManager` is a high-precision timing and benchmark-support class for VBA on Windows.

It provides a single, session-bound timing interface over multiple timing backends, together with optional Excel environment controls that are useful when running repeatable benchmarks.

## What this class does

The class provides:

- multiple timing backends under one consistent interface
- low-overhead numeric elapsed-time measurement
- human-readable elapsed-time reporting
- diagnostic helpers for timer characteristics
- optional shared suppression of selected Excel “time wasters” during benchmark runs

## Why it exists

VBA's built-in timing options are often not ideal for accurate performance measurement:

- `Timer` rolls over at midnight and has limited resolution
- some benchmark scenarios require monotonic or higher-resolution clocks
- Excel application state can distort benchmark results unless handled carefully

`cPerformanceManager` centralizes those concerns into one reusable class.

## Main capabilities

### Session-bound timing
A timer session begins with `StartTimer` and all later elapsed-time reads are validated against that same timing backend.

### Multiple timing backends
The class supports:

1. `Timer`
2. `GetTickCount / GetTickCount64`
3. `timeGetTime`
4. `timeGetSystemTime`
5. `QueryPerformanceCounter (QPC)`
6. `Now() * 86400`

### Numeric and formatted elapsed time
Use:

- `ElapsedSeconds` for machine-readable numeric timing
- `ElapsedTime` for human-readable formatted output

### Diagnostics
The class includes helpers to inspect timer characteristics and estimate measurement overhead.

### Benchmark-oriented Excel controls
The class can temporarily suppress selected Excel application behaviors for cleaner benchmarks, using a shared scope model that remains safe across overlapping instances.

## Recommended default

For most benchmarking scenarios, use:

- method `5` (`QPC`)
- `ElapsedSeconds` for measurement
- `ElapsedTime` only for display/reporting

## Compatibility

This class is intended for **Windows VBA**.

API-backed timing methods depend on Windows APIs and appropriate `VBA7` / `Win64` conditional compilation support.

## Documentation map

- [[Installation-and-Import]]
- [[Quick-Start]]
- [[Timer-Methods]]
- [[Core-API]]
- [[Diagnostics-and-Benchmark-Helpers]]
- [[Execution-Control-and-Environment]]
- [[Time-Waster-Suppression]]
- [[Strict-Mode-and-Error-Behavior]]
- [[Usage-Examples]]
- [[Testing-and-Validation]]
- [[FAQ]]
- [[Version-History]]

## Design philosophy

This class is designed around a few principles:

- one class, one consistent timing interface
- explicit timer-session semantics
- deterministic cleanup of environment changes
- benchmark usefulness over cosmetic abstraction
- strong diagnostic visibility for advanced users
