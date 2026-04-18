# Architecture and Internal Design

This page explains how `cPerformanceManager` is structured internally and why it is designed the way it is.

The class is more than a thin timer wrapper.
It is a **session-bound timing and execution-control component** with:

- multiple timing backends
- validation-aware elapsed-time reads
- optional Excel environment suppression
- diagnostic surfaces
- explicit cleanup behavior

## Design goals

The class is designed around a few core goals:

1. Provide a single public timing interface over multiple timing backends.
2. Enforce session integrity so start and elapsed reads stay method-consistent.
3. Expose both numeric and human-readable elapsed-time outputs.
4. Support Excel environment control through shared TW management.
5. Keep cleanup explicit and deterministic.
6. Preserve sufficient internal visibility for diagnostics and regression testing.

## High-level architecture

At a high level, the class is organized into these internal layers:

- Lifecycle
- Core timing API
- Session / state inspection
- Diagnostics / benchmark helpers
- Execution control / environment
- Shared time-waster control
- Session / validation helpers
- Timing source helpers
- Timing capture / alignment helpers

## Why the class is stateful

The class could have been designed as a looser stateless wrapper around timing calls, but it was intentionally not built that way.

A stateful design makes it possible to support:

- session binding
- validation-aware elapsed reads
- internal diagnostics
- cache / inspection exposure
- deterministic environment cleanup
- per-instance TW participation tracking

## Why the public surface mixes timing and execution control

The class combines:

- timing
- environment suppression
- pause helpers
- diagnostics

This is deliberate.
It is not just a raw timer.
It is a **performance manager** for benchmark-oriented and performance-aware VBA workflows.
