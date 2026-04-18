# FAQ

This page answers common questions about `cPerformanceManager`.

## What is `cPerformanceManager`?

`cPerformanceManager` is a VBA class for Windows that provides:

- multiple timing backends
- session-bound elapsed-time measurement
- numeric and formatted elapsed output
- diagnostics
- pause helpers
- shared Excel time-waster suppression

It is designed for instrumentation, benchmarking, and performance-aware Excel/VBA execution control.

## Do I need any companion module?

Yes.

The current documented class design requires:

- `M_cPM_TIMEWASTERS.bas`

## What is the recommended timing method?

Use **method 5**, which is:

- `QueryPerformanceCounter (QPC)`

## What is the difference between `ElapsedSeconds` and `ElapsedTime`?

### `ElapsedSeconds`
Returns a numeric `Double`.

### `ElapsedTime`
Returns a formatted string.

Use the first for logic, the second for reporting.

## What is TW suppression?

TW stands for “time-wasters” in the performance-control sense.

The class can participate in shared suppression of Excel `Application` behaviors such as:

- `ScreenUpdating`
- `EnableEvents`
- `DisplayAlerts`
- `Calculation`
- `Cursor`

This is useful both for:

- cleaner benchmark runs
- faster ordinary workbook automation even when no elapsed time is being measured
