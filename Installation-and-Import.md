# Installation and Import

This page explains how to install `cPerformanceManager` into an Excel VBA project, which supporting modules it may depend on, and how to verify that the import was completed correctly.

This page is intentionally limited to **installation**, **project setup**, **module import**, and **compile verification**. Usage examples and API behavior are covered in later pages.

---

## Purpose of this page

Use this page when you want to:

- add `cPerformanceManager` to a workbook or add-in
- understand which files are required
- import the class into the VBA editor correctly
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

This means the code is designed to work in typical 32-bit and 64-bit Office environments on Windows, provided the code is imported as supplied and the required companion modules are also present when needed.

### Non-Windows note

The class is primarily intended for **Windows-based Excel/VBA projects**.

Methods backed by Windows APIs are not applicable on non-Windows hosts. If the class is used outside Windows, only the non-API concepts such as `Timer()` / `Now()` remain conceptually portable, but that is not the primary target scenario for this project.

---

## Files to import

At minimum, import:

- `cPerformanceManager.cls`

Depending on how you use the class, you may also need one or more supporting standard modules.

### Core timing only

If you only want:

- timer start/stop behavior
- elapsed-time reads
- diagnostics
- pause utilities
- QPC/system timing information

then the main required file is:

- `cPerformanceManager.cls`

### Shared TW control features

If you want to use any shared Excel “time-waster” control features such as:

- `TW_Turn_OFF`
- `TW_Turn_ON`
- `TW_IsActive`
- `TW_ActiveSessionCount`
- TW-related cleanup through `ResetEnvironment`

then you must also import the supporting **TW manager standard module** that provides the required procedures.

Those procedures are:

```vb
PM_TW_BeginSession
PM_TW_EndSession
PM_TW_ActiveCount
```

If those procedures are not present in the project, `cPerformanceManager` will not compile.

### Optional helper modules

You may also import optional companion modules such as:

- regression test modules
- demo/example modules
- validation helpers
- documentation/demo utilities

These are not required for the class itself, but they are strongly recommended during onboarding and validation.

---

## Before you import

Before importing the class, decide which setup you want.

### Minimal setup

Choose this when you only need timing and diagnostics.

Import:

- `cPerformanceManager.cls`

### Full setup

Choose this when you also want shared TW suppression behavior.

Import:

- `cPerformanceManager.cls`
- the supporting TW manager standard module

### Important note

Do not assume that TW-related procedures are embedded inside the class itself.  
The class is designed to cooperate with a **shared manager model** for Excel application-state suppression. That shared logic must exist in a standard module if you use the TW feature set.

---

## Recommended file organization

A typical exported package may contain files such as:

- `cPerformanceManager.cls`
- `M_cPM_TimeWasters.bas`
- `M_cPM_Test.bas`
- `M_cPM_Examples.bas`

The exact names may vary, but the important distinction is:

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

### 5. Import required supporting standard modules

If you use shared TW control, import the supporting module that contains:

```vb
PM_TW_BeginSession
PM_TW_EndSession
PM_TW_ActiveCount
```

That module should appear under:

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
│   ├─ M_cPM_Test
│   └─ M_cPM_Examples
│
└─ Class Modules
    └─ cPerformanceManager
```

Your actual project may contain additional modules, but the important point is:

- `cPerformanceManager` belongs under **Class Modules**
- TW manager and test/example helpers belong under **Modules**

---

## Dependency summary

### Required for core timing

Import:

- `cPerformanceManager.cls`

### Required for TW control

Import:

- `cPerformanceManager.cls`
- the supporting TW manager standard module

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

## What a successful import looks like

A successful import typically means all of the following are true:

- `cPerformanceManager` appears under **Class Modules**
- any required TW companion module appears under **Modules**
- `Debug > Compile VBAProject` completes without errors
- the project can create a new instance of `cPerformanceManager`
- simple test procedures run without missing-procedure or compile-time failures

---

## Common reasons compilation may fail

### 1. Missing TW manager procedures

If the class references any of the following:

```vb
PM_TW_BeginSession
PM_TW_EndSession
PM_TW_ActiveCount
```

then the corresponding standard module must also be imported.

If that supporting module is missing, the project will not compile.

### 2. Imported into the wrong project

If you have more than one workbook or add-in open, it is easy to import files into the wrong VBA project.

Always verify that:

- the correct workbook/add-in is selected in Project Explorer
- the imported class appears in the expected project

### 3. Saved in a non-macro format

If the workbook is saved as `.xlsx`, VBA code is not preserved.

Use a macro-enabled format such as:

- `.xlsm`
- `.xlam`
- `.xlsb`

### 4. Manual edits broke the declarations

If the class was manually edited before import or after import, check that:

- `PtrSafe` declarations are preserved in the `VBA7` branches
- `LongLong` is only used in the correct conditional compilation branch
- line continuations (`_`) are intact
- API declaration signatures were not changed accidentally
- procedure names still match all internal references

### 5. Wrong host platform

The class is intended for Windows-hosted VBA because it relies on Windows APIs such as:

- `QueryPerformanceCounter`
- `GetTickCount`
- `timeGetTime`
- `timeGetSystemTime`

If you attempt to use the full class in a non-Windows host, API-backed features are not applicable.

---

## First verification after import

After import and compile, perform a basic structural check.

### Confirm the class is visible

In Project Explorer, verify that you can see:

```text
Class Modules
    cPerformanceManager
```

### Confirm required support modules are visible

If using TW control, verify that the standard module containing the shared TW manager procedures is present under:

```text
Modules
```

### Confirm the project compiles

Use:

```text
Debug > Compile VBAProject
```

No compile errors should remain.

---

## Minimal smoke test after import

After the project compiles, you can run a minimal smoke test using a standard module.

Paste this into a temporary standard module:

```vb
Option Explicit

Public Sub SmokeTest_cPerformanceManager()

    Dim cPM As cPerformanceManager

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5
    cPM.Pause 0.05, 1

    Debug.Print "Method      : "; cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Elapsed (s) : "; Format$(cPM.ElapsedSeconds, "0.000000000")
    Debug.Print "Elapsed txt : "; cPM.ElapsedTime

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
```

### Expected result

The procedure should run without compile errors and should print something meaningful to the **Immediate Window**.

Open the Immediate Window with:

```text
CTRL + G
```

You should see output similar to:

```text
Method      : QPC
Elapsed (s) : 0.050123456
Elapsed txt : 0:00:00 - 050 milliseconds - 123 microseconds - 456 nanoseconds
```

The exact values will vary by machine and workload.

---

## Updating an existing installation

If an older version of `cPerformanceManager` is already present in the project, use a clean replacement process.

### Recommended update process

1. Export your existing class/module files as a backup.
2. Remove the old `cPerformanceManager` class from the project.
3. Remove any old companion modules you intend to replace.
4. Import the new `cPerformanceManager.cls`.
5. Import the updated companion modules, if applicable.
6. Re-compile the entire project.
7. Re-run your smoke test or regression tests.

### Why this is recommended

This avoids problems caused by:

- partial manual edits
- stale companion modules
- old procedure names that no longer match
- hidden compile inconsistencies across versions

---

## What not to do

Avoid these installation mistakes:

- importing the class into the wrong workbook project
- forgetting the TW manager module while trying to use TW methods
- saving the host workbook as `.xlsx`
- manually editing API declarations unless you know exactly why
- assuming a successful import is enough without performing a compile check

---

## Installation checklist

Use this as a final confirmation list.

- [ ] `cPerformanceManager.cls` imported
- [ ] required TW manager module imported, if TW features are used
- [ ] workbook saved as `.xlsm`, `.xlsb`, or `.xlam`
- [ ] project compiles successfully
- [ ] class appears under **Class Modules**
- [ ] smoke test runs successfully
- [ ] Immediate Window output looks reasonable

---

## What this page does not cover

This page covers only:

- installation
- import
- dependencies
- compile verification
- first structural validation

The following topics are covered on later pages:

- quick start usage
- timer methods
- core API behavior
- diagnostics and benchmarking helpers
- execution control and environment control
- TW suppression behavior
- strict mode and errors
- examples, testing, and validation

