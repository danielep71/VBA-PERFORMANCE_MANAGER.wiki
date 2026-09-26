# 🧱 Checkpoint and Reporting

> **When one elapsed value is not enough: name the phases and get timings for each.**

<div align="center">

[![Columns](https://img.shields.io/badge/Report-8_Columns-217346?style=flat-square)](#-reportasarray)
[![Growth](https://img.shields.io/badge/Storage-Amortised_Doubling-00599C?style=flat-square)](#-storage-and-scale)
[![Scope](https://img.shields.io/badge/Scope-Session_Bound-d97706?style=flat-square)](#-session-scope)

</div>

---

## 🎯 Why this exists

Most real procedures are multi-phase — load, transform, recalculate, write back, export. A single elapsed value gives you the total and hides where the time went.

Checkpoints record, per phase:

- **delta** seconds since the previous checkpoint
- **cumulative** seconds since `StartTimer`

---

## 🔒 Session scope

Checkpoint state belongs to the **current timing session**:

| Action | Effect on checkpoint state |
|---|---|
| `StartTimer` | Cleared — a new session starts fresh |
| `ClearCheckpoints` | Cleared explicitly, run label included; session stays open |
| `Class_Initialize` | Cleared |

> [!NOTE]
> `ClearCheckpoints` does **not** end the timing session. Checkpoints captured afterwards are still measured from the original `StartTimer`, so cumulative values continue from where the clock actually is. The first delta after a clear is measured from `StartTimer` too, so it equals that row's cumulative value.

---

## 🏷️ Run labels

```vb
cPM.StartTimer cPM_MethodQPC, False, "ImportWorkflow"     'preferred — atomic
```

> [!WARNING]
> **`SetRunLabel` before `StartTimer` is silently discarded.** Starting a session clears the label.
>
> Either pass it to `StartTimer`, or call `SetRunLabel` **after** starting:
> ```vb
> cPM.StartTimer cPM_MethodQPC
> cPM.SetRunLabel "ImportWorkflow"    'works
> ```

The label must be set **before the first checkpoint**. Setting it afterwards raises `ERR_CPM_RUNLABEL_AFTER_CAPTURE`, so a single report can never contain rows under two different labels. `ClearCheckpoints` clears the label with the rows; set it again before the next checkpoint if you need one.

---

## 📍 `Checkpoint`

```vb
cPM.Checkpoint "LoadData"
cPM.Checkpoint "Recalculate", "Full workbook calculation pass"
```

Each row stores:

| Field | Source |
|---|---|
| Sequence number | Auto-incremented |
| Checkpoint name | Your label, or a generated fallback |
| Note | Optional second argument |
| Delta seconds | Since the previous checkpoint |
| Cumulative seconds | Since `StartTimer` |
| Method ID and name | The session's bound backend |
| Run label | The session's label |

A blank name generates `Checkpoint 1`, `Checkpoint 2`, and so on, so every row is identifiable.

Calling `Checkpoint` before `StartTimer` raises `ERR_CPM_CHECKPOINT_NO_SESSION`.

If the elapsed read fails, strict mode raises the read's error. Non-strict mode
captures **no row** and publishes the failure through `LastReadStatus`; compare
`CheckpointCount` before and after when that matters.

> [!IMPORTANT]
> **Since 1.2.0, `Checkpoint` no longer overwrites the cached `T2` and `ET`.** An explicit `ElapsedSeconds` result now survives any number of subsequent checkpoints. It also avoids the vtable cost of the previous `Me.ElapsedSeconds` call.

---

## 📤 `ReportAsArray`

```vb
Arr = cPM.ReportAsArray
```

A 1-based 2-D `Variant` array with a header row.

| Col | Header | Type |
|:-:|---|---|
| 1 | `RunLabel` | `String` |
| 2 | `Seq` | `Long` |
| 3 | `Checkpoint` | `String` |
| 4 | `Note` | `String` |
| 5 | `MethodID` | `cPM_TimerMethod` value (stored numerically in the `Variant` array) |
| 6 | `MethodName` | `String` |
| 7 | `DeltaSeconds` | `Double` |
| 8 | `CumulativeSeconds` | `Double` |

With no checkpoints it still returns a **header-only** array, so callers never need a special case.

Write it straight to a sheet:

```vb
Worksheets(1).Range("D3").Resize(UBound(Arr, 1), UBound(Arr, 2)).Value = Arr
```

Or use the helper, which also applies number formats and autofit:

```vb
cPM_Report_WriteToRange cPM, Worksheets(1).Range("D3"), True
```

> [!NOTE]
> `cPM_Report_WriteToRange` lives in `M_cPM_TimeWasters` and formats columns 7 and 8 through named constants. If you ever reorder `ReportAsArray`, update `PM_RPT_COL_DELTA` and `PM_RPT_COL_CUMULATIVE` to match.

---

## 📝 `ReportAsText`

```vb
Debug.Print cPM.ReportAsText
```

```text
CHECKPOINT REPORT | RunLabel=ImportWorkflow
Seq | Checkpoint    | DeltaSeconds | CumulativeSeconds | MethodName | Note
----+---------------+--------------+-------------------+------------+-------------------------------
  1 | LoadValues    |  0.204881200 |       0.204881200 | QPC        |
  2 | WriteFormulas |  0.771003400 |       0.975884600 | QPC        |
  3 | Recalculate   |  1.918224100 |       2.894108700 | QPC        | Full workbook calculation pass
```

Column widths are sized from the captured data and the numeric columns are
right-aligned so the decimals line up. Very long labels can still produce an
impractically wide developer report; use `ReportAsArray` when layout or downstream
parsing matters.

With no checkpoints:

```text
No checkpoints captured.
```

Developer-facing. Use `ReportAsArray` for anything machine-readable.

---

## 📈 Storage and scale

Storage starts at a capacity of one and **doubles**, so the amortised cost of `ReDim Preserve` stays low across long runs.

> [!TIP]
> The storage design is intended to grow without reallocating on every row. The
> regression suite captures **1 000** checkpoints in one session and verifies
> every exported row for sequence, label, and monotonic cumulative time across
> roughly ten growth boundaries. Treat larger runs as host- and memory-dependent,
> and prefer exporting data over building an unreadable text report.

That said, the useful limit is readability, not capacity. A report with 500 rows is data, not insight — name phases at a granularity you would actually act on.

---

## 💼 Complete example

```vb
Option Explicit

Public Sub Example_Checkpoints()

    Dim cPM As cPerformanceManager
    Dim Arr As Variant

    On Error GoTo CleanFail
    Set cPM = New cPerformanceManager

    cPM.StartTimer cPM_MethodQPC, False, "ImportWorkflow"

    Range("A1:A10000").Value = 1
    cPM.Checkpoint "LoadValues"

    Range("B1:B10000").Formula = "=ROW()"
    cPM.Checkpoint "WriteFormulas"

    Application.Calculate
    cPM.Checkpoint "Recalculate", "Full workbook calculation pass"

    Debug.Print cPM.ReportAsText

    Arr = cPM.ReportAsArray
    Worksheets(1).Range("D3").Resize(UBound(Arr, 1), UBound(Arr, 2)).Value = Arr

CleanExit:
    If Not cPM Is Nothing Then
        cPM.ResetEnvironment
        Set cPM = Nothing
    End If
    Exit Sub

CleanFail:
    Debug.Print "Error " & Err.Number & " - " & Err.Description
    Resume CleanExit

End Sub
```

---

## ✅ Good practice

- Set the run label **through `StartTimer`** — it removes the ordering trap entirely.
- Use short, stable checkpoint names. They become column values you will filter on.
- Put the variable detail in the **note**, not the name — row counts, file names, parameters.
- Treat checkpoint data as session-specific. Export before starting the next run.
- `ReportAsArray` for worksheets and exports, `ReportAsText` for the Immediate Window.

> [!TIP]
> Checkpoints tell you **where** time goes in one run. For **how much** a phase costs reliably, benchmark it with **[MeasureProcedure](Statistics-and-Measurement)** — one checkpointed run is still a sample of one.

---

## See also

- **[Core API](Core-API)** — the session model
- **[Statistics and Measurement](Statistics-and-Measurement)** — repeated measurement
- **[Error Handling and Strict Mode](Error-Handling-and-Strict-Mode)** — the contract errors
- **[Examples and Usage Patterns](Examples-and-Usage-Patterns)** — more worked patterns
