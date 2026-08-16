# 🛠️ Installation and Import

> **Two files. No reference, no add-in, no installer.**

<div align="center">

[![Files](https://img.shields.io/badge/Files-2_Required-217346?style=flat-square)](#-required-files)
[![References](https://img.shields.io/badge/References-None-00599C?style=flat-square)](#-requirements)
[![Import order](https://img.shields.io/badge/Import_Order-Module_First-d97706?style=flat-square)](#-import-order-matters)
[![Version](https://img.shields.io/badge/Version-1.2.0-4c1d95?style=flat-square)](Version-History)

</div>

---

## 📦 Required files

| # | File | Repository path |
|:-:|---|---|
| **1** | `M_cPM_TimeWasters` | `src/modules/M_cPM_TIMEWASTERS.bas` |
| **2** | `cPerformanceManager` | `src/classes/cPerformanceManager.cls` |

Both are required. The class will not compile without the module.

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
| `M_cPM_Test` | `test/M_cPM_Test.bas` | Full regression suite — 69 cases, 468 assertions |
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
| Bitness | 32-bit and 64-bit, via `VBA7` / `Win64` conditional compilation |
| References | **None.** `Scripting.Dictionary` is late-bound through `CreateObject` |
| Dependencies | **None.** No add-in, installer, DLL, or COM component |

> [!NOTE]
> No manual reference to *Microsoft Scripting Runtime* is needed. The shared session store is created by late binding specifically so the component stays reference-free.

---

## ✅ Verifying the import

### Minimal check

```vb
Public Sub Verify_Import()

    Dim cPM As cPerformanceManager
    Set cPM = New cPerformanceManager

    Debug.Print "QPC frequency : " & cPM.QPC_FrequencyPerSecond
    Debug.Print "Backend       : " & cPM.MethodName(5)

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

If this prints a frequency and `QPC`, both files imported correctly.

### Full validation

If you imported the regression suite:

```vb
Run_cPerformanceManager_RegressionSuite
```

69 cases and 468 assertions, written to a dedicated worksheet log and summarised in the Immediate Window. See **[Testing and Validation](Testing-and-Validation)**.

---

## 🔄 Upgrading from 1.1.0

1. Remove the existing `cPerformanceManager` and `M_cPM_TimeWasters` from the project — right-click → **Remove**, and decline the export prompt.
2. Import the new module, then the new class.
3. Recompile.

Version 1.2.0 is backwards compatible; existing calling code needs no changes. See the **[upgrade notes](Version-History#%EF%B8%8F-upgrade-notes)** for the one behavioural change worth knowing about.

---

## See also

- **[Quick Start](Quick-start)** — first measurement in five minutes
- **[Core API](Core-API)** — the session model
- **[Testing and Validation](Testing-and-Validation)** — the regression suite
- **[Known Limitations](Known-Limitations)** — documented boundaries
