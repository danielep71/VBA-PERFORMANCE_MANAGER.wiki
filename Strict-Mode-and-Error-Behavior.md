# Strict Mode and Error Behavior

This page explains how `StrictMode` affects validation and how the class responds to invalid timing usage.

## Why this page matters

`cPerformanceManager` is intentionally **session-bound**.
That means the class does not merely read clocks.
It also validates whether the caller is using the timing session coherently.

`StrictMode` controls how the class reacts when that coherence is violated.

## `StrictMode`

`StrictMode` is a public Boolean property.

Default:

```vb
True
```

## In strict mode

The class raises errors for misuse such as:

- invalid method IDs passed to `StartTimer`
- requesting QPC when unavailable
- calling `ElapsedSeconds` before `StartTimer`
- passing an explicit elapsed method that does not match the active session

## In non-strict mode

The class attempts documented fallback/coercion behavior where supported.

## Recommendation

For benchmarking and regression work, strict mode is usually the safer choice because it exposes mistakes early.
