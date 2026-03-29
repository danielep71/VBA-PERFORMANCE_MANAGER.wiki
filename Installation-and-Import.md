# Installation and Import

This page explains how to install `cPerformanceManager` into an Excel VBA project, which files are required, and how to verify that the import was completed correctly.

This page is intentionally limited to **installation**, **project setup**, **module import**, and **compile verification**. Usage examples and API behavior are covered in later pages.

---

## Purpose of this page

Use this page when you want to:

- add `cPerformanceManager` to a workbook or add-in
- understand which files are required
- import the class and companion module correctly
- verify that the project compiles after import
- identify the most common setup mistakes early

---

## Requirements

`cPerformanceManager` is intended for **Excel VBA on Windows**.

### Minimum requirements

- Microsoft Excel with VBA enabled
- Access to the Visual Basic Editor (`ALT + F11`)
- Permission to import class modules and standard modules into the target VBA project
- A Windows environment for API-backed timing methods

### Compatibility

The class includes conditional compilation for:

- `VBA7` vs pre-`VBA7`
- `Win64` vs `Win32`

This means the code is designed to work in typical 32-bit and 64-bit Office environments on Windows, provided the code is imported as supplied.

### Non-Windows note

The class is primarily intended for **Windows-based Excel/VBA projects**.

Methods backed by Windows APIs are not applicable on non-Windows hosts. If the class is used outside Windows, only the non-API concepts such as `Timer()` / `Now()` remain conceptually portable, but that is not the primary target scenario for this project.

---

## Required files to import

For the current documented version, import **both** of the following:

- `cPerformanceManager.cls`
- `M_cPM_TimeWasters.bas`

### Why both files are required

The class directly references shared TW manager procedures exposed by the companion standard module.

Those procedures are:

```vb
PM_TW_BeginSession
PM_TW_EndSession
PM_TW_ActiveCount
```

Because those names are referenced directly by the class, the companion standard module is part of the current compile-time contract.

This means:

- the TW companion module is **not optional** for the published class
- both files must be present in the same VBA project
- if the companion module is missing, the project will not compile

---

## Optional companion files

You may also import optional support modules such as:

- regression test modules
- example/demo modules
- validation helpers

These are not required for the class to compile, but they are strongly recommended for onboarding and regression testing.

---

## Recommended file organization

A typical exported package may contain files such as:

- `cPerformanceManager.cls`
- `M_cPM_TimeWasters.bas`
- `M_cPM_RegressionTests.bas`
- `M_cPM_Examples.bas`

The important distinction is:

- `.cls` = class module
- `.bas` = standard module

---

## Import steps in the VBA editor

### 1. Open Excel

Open the workbook or add-in project where you want to install `cPerformanceManager`.

### 2. Open the Visual Basic Editor

Press:

```text
ALT + F11
```

This opens the VBA editor.

### 3. Select the target VBA project

In the **Project Explorer**, locate the workbook or add-in that will host the class.

Make sure you select the correct project before importing files.

### 4. Import the class module

In the VBA editor menu, choose:

```text
File > Import File...
```

Then select:

```text
cPerformanceManager.cls
```

After import, the class should appear under:

```text
Class Modules
```

with the name:

```text
cPerformanceManager
```

### 5. Import the required companion standard module

Again choose:

```text
File > Import File...
```

Then select:

```text
M_cPM_TimeWasters.bas
```

After import, that module should appear under:

```text
Modules
```

### 6. Import optional example or test modules

If you have companion modules for:

- regression tests
- usage examples
- demos

import them now as standard modules.

These are useful for validation immediately after installation.

### 7. Save the workbook in a macro-enabled format

Save the workbook or add-in in a VBA-capable file type, such as:

- `.xlsm`
- `.xlam`
- `.xlsb`

Do **not** save as `.xlsx`, because VBA code is not preserved there.

---

## Expected project structure

A typical project layout may look like this:

```text
VBAProject
│
├─ Microsoft Excel Objects
│   ├─ Sheet1
│   ├─ Sheet2
│   └─ ThisWorkbook
│
├─ Modules
│   ├─ M_cPM_TimeWasters
│   ├─ M_cPM_RegressionTests
│   └─ M_cPM_Examples
│
└─ Class Modules
    └─ cPerformanceManager
```

Your actual project may contain additional modules, but the important point is:

- `cPerformanceManager` belongs under **Class Modules**
- `M_cPM_TimeWasters` belongs under **Modules**
- optional tests/examples also belong under **Modules**

---

## Dependency summary

### Required

Import:

- `cPerformanceManager.cls`
- `M_cPM_TimeWasters.bas`

### Optional but recommended

Import:

- tests module
- examples module

---

## Compile check

Before running any code, verify that the project compiles cleanly.

In the Visual Basic Editor:

1. Select the target VBA project.
2. Go to:

```text
Debug > Compile VBAProject
```

3. Repeat until either:
   - the command is disabled, or
   - no compile errors remain

If the project compiles successfully, the installation is structurally valid in your environment.

---

## Common compile failures

Typical causes include:

- missing `M_cPM_TimeWasters.bas`
- renamed TW procedures that no longer match the class references
- a manually edited API declaration branch
- stale references left behind after refactoring
- importing only the class and forgetting the required companion module

---

## What a successful import looks like

A successful import typically means all of the following are true:

- `cPerformanceManager` appears under **Class Modules**
- `M_cPM_TimeWasters` appears under **Modules**
- `Debug > Compile VBAProject` completes without errors
- the project can create a new instance of `cPerformanceManager`
- simple test procedures run without missing-procedure or compile-time failures

