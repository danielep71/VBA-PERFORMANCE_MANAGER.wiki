# 🛠️ Installation and Import

> **Two files. No reference, no add-in, no installer.**

<div align="center">

[![Files](https://img.shields.io/badge/Files-2_Required-217346?style=flat-square)](#-required-files)
[![References](https://img.shields.io/badge/References-None-00599C?style=flat-square)](#-requirements)
[![Import order](https://img.shields.io/badge/Import_Order-Module_First-d97706?style=flat-square)](#%EF%B8%8F-import-order-matters)
[![Version](https://img.shields.io/badge/Release-1.4.1-6f42c1?style=flat-square)](Version-History)

</div>

---

## 📦 Required files

| # | File | Repository path |
|:-:|---|---|
| **1** | `M_cPM_TimeWasters` | `src/modules/M_cPM_TIMEWASTERS.bas` |
| **2** | `cPerformanceManager` | `src/classes/cPerformanceManager.cls` |

Both are required. The class will not compile without the module.

For the published runtime, take both files from **[tag v1.4.1](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/tree/v1.4.1)**,
not a mixture of release and development revisions. The prebuilt demo workbook
and the provenance manifest are **[release assets](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.1)**;
see [Testing and Validation](Testing-and-Validation#-what-the-published-evidence-proves)
and [`docs/releases/v1.4.1/EVIDENCE.md`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/docs/releases/v1.4.1/EVIDENCE.md)
for the exact source SHA and hashes.

From v1.4.1 the workbook is published only inside
`VBA-Performance-Manager-v1.4.1.zip`, which holds exactly
`PERFORMANCE MANAGER.xlsm`, `LICENSE` and `NOTICE` (#72). Compare the ZIP and
extracted-file hashes with the release provenance, and keep all three files
together when redistributing. v1.4.0 and earlier published the bare workbook
as `PERFORMANCE.MANAGER.xlsm` under the MIT licence; those assets and terms
remain unchanged.
See [release package verification](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/INSTALLATION.md#release-workbook-package).

For the full source-first deployment, verification, upgrade, recovery, and
removal procedure, use the canonical repository guide:
**[INSTALLATION.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/INSTALLATION.md)**.

---

## ⚠️ Import order matters

> [!WARNING]
> **Import the module first.**
>
> Since v1.2.0 the class calls `PM_TW_NewInstanceKey`, which lives in `M_cPM_TimeWasters`. Importing `cPerformanceManager.cls` on its own produces a compile error on a name the VBE cannot resolve.

If you already imported them in the wrong order, nothing is broken — just import the missing module and recompile.

---

## 🧰 Optional companion files

| File | Repository path | Purpose |
|---|---|---|
| `M_cPM_Test` | `test/M_cPM_Test.bas` | Full regression suite |
| `M_cPM_DEMO` | `demo/M_cPM_DEMO.bas` | Interactive demo |
| `M_cPM_USAGE_EXAMPLES` | `demo/M_cPM_USAGE_EXAMPLES.bas` | Worked examples |
| `M_DEMO_BUILDER` | `demo/M_DEMO_BUILDER.bas` | Worksheet and status-bar presentation helpers |

> [!IMPORTANT]
> **The test module depends on `M_DEMO_BUILDER`.** It calls `DEMO_Build_DemoTemplate`, `DEMO_Begin_FastMode`, `DEMO_End_FastMode`, `Demo_SB_SetProgress`, `Btn_Click` and the `tDemoFastModeState` type. Importing the suite without the builder will not compile.

---

## 🚀 Import steps

1. Open the target workbook, add-in, or VBA project.
2. Open the VBA Editor with <kbd>Alt</kbd> + <kbd>F11</kbd>.
3. Select the target VBA project in the Project Explorer.
4. **File → Import File…** → `src/modules/M_cPM_TIMEWASTERS.bas`
5. **File → Import File…** → `src/classes/cPerformanceManager.cls`
6. Optionally import the test and demo modules.
7. Save as a macro-enabled file — `.xlsm`, `.xlam`, or `.xlsb`.
8. **Debug → Compile VBAProject**

Repeat step 8 until the command greys out.

---

## 🧩 Requirements

| Requirement | Detail |
|---|---|
| Host | Microsoft Excel on **Windows** |
| Bitness | Source contains `VBA7` / `Win64` branches for 32-bit and 64-bit Office |
| References | **None.** `Scripting.Dictionary` is late-bound through `CreateObject` |
| External dependencies | **None.** No required add-in, installer, third-party DLL, or COM component |

> [!NOTE]
> No manual reference to *Microsoft Scripting Runtime* is needed. The shared session store is created by late binding specifically so the component stays reference-free.

> [!IMPORTANT]
> Source compatibility and execution certification are different claims. The
> v1.4.1 and v1.4.0 execution evidence is Excel for Microsoft 365 **64-bit**
> only. It is not real 32-bit or pre-VBA7 execution evidence.

### Office/VBA support policy

v1.4.1 retains pre-VBA7 legacy 32-bit, VBA7 Win32 and VBA7 Win64 source compatibility. It imposes no new Office 2010/VBA7 minimum and removes no retained family. Pre-VBA7 is best-effort and execution-unverified; no numeric oldest Office release is certified, and not every older version is promised. Only the exact Excel builds and source SHAs in the execution evidence are certified.

A qualified contributor can certify an older host by importing the exact candidate into a clean workbook, compiling, running the full suite and applicable native backend paths, and recording SHA, Excel build, runtime family, Office bitness, assertions, failures and completion/cleanup. VBA7 32-bit evidence does not certify pre-VBA7. #29 remains contributor-dependent v1.5.0 work; it was not a v1.4.1 blocker. Any future removal requires an explicit compatibility/versioning decision outside this patch.

The #34 source documentation records this policy in README requirements and RELEASING legacy-host evidence.

---

## ✅ Verifying the import

### Minimal check

```vb
Public Sub Verify_Import()

    Dim cPM As cPerformanceManager
    Set cPM = New cPerformanceManager

    Debug.Print "QPC frequency : " & cPM.QPC_FrequencyPerSecond
    Debug.Print "Backend       : " & cPM.MethodName(cPM_MethodQPC)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

If this prints the QPC diagnostic line and `QPC`, both files imported and the
project resolved the public enum. A reported `(unknown)` frequency means the
import worked but QPC was unavailable on that host; use the strict/non-strict
backend policy described in **[Timer Methods](Timer-Methods)**.

### Full validation

If you imported the regression suite:

```vb
Run_cPerformanceManager_RegressionSuite
```

Results are written to a dedicated worksheet log and summarised in the Immediate Window. See **[Testing and Validation](Testing-and-Validation)**.

> [!IMPORTANT]
> Require a complete run with zero failures and the expected case inventory for
> the exact source revision. The v1.4.1 suite invokes 93 cases; its certified
> counts are in [`EVIDENCE.md`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/docs/releases/v1.4.1/EVIDENCE.md). Published v1.4.0 evidence is 80 cases
> and 643 assertions; future suites may change. Do not accept a truncated zero-failure
> run or hard-code an older release's counts into future acceptance checks.

---

## 🔄 Upgrading safely

1. Record the exact release tag or commit SHA you are installing.
2. Back up the workbook and export any locally modified component files.
3. Remove the existing `cPerformanceManager` and `M_cPM_TimeWasters` from the
   target project; decline the export prompt only after preserving local edits.
4. Import the new module first, then the new class.
5. Run **Debug → Compile VBAProject**.
6. Run the smoke checks and, for controlled deployment, the regression suite.

Read the version-specific changes before upgrading. In particular, v1.2.0
stopped `Checkpoint` from overwriting cached `T2`/`ET`, while v1.3.0 changed
undefined coefficient-of-variation handling and made unqualified measurement
targets resolve against `ThisWorkbook`. v1.4.0 additionally rejects start-fallback
samples, uses negative evidence-publication sentinels, and lets the numeric
legacy overhead helper raise when no sample survives. Its text helper renders
only that expected condition as `undefined (...)`. v1.4.1 rejects statistics
observations above 1E+15 seconds with `ERR_CPM_STATS_OUT_OF_DOMAIN` and adds
`ERR_TW_KEY_SPACE_EXHAUSTED`. See **[Version History](Version-History)**
and the canonical **[CHANGELOG.md](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/blob/main/CHANGELOG.md)**.

---

## See also

- **[Quick Start](Quick-start)** — first measurement in five minutes
- **[Core API](Core-API)** — the session model
- **[Testing and Validation](Testing-and-Validation)** — the regression suite
- **[Known Limitations](Known-Limitations)** — documented boundaries
