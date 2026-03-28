# Installation and Import

This page explains how to install `cPerformanceManager` into an Excel VBA project, what supporting code it depends on, and how to verify that the class is working correctly after import.

---

## Requirements

`cPerformanceManager` is designed for **VBA on Windows**.

### Minimum assumptions

- Microsoft Excel with VBA enabled
- Windows host environment
- Access to the VBA editor (`ALT + F11`)
- Permission to import class and standard modules into the VBA project

### Compatibility note

The class includes Windows API declarations and conditional compilation for:

- `VBA7` vs pre-`VBA7`
- `Win64` vs `Win32`

This means it is intended to work in common 32-bit and 64-bit Office environments on Windows, provided the code is imported exactly as supplied.

### Non-Windows note

On non-Windows hosts, the API-backed timing methods are not applicable. The class is therefore intended primarily for Windows-based Excel/VBA projects.

---

## Files to import

At minimum, import:

- `cPerformanceManager.cls`

Depending on how you use the class, you may also need one or more supporting standard modules.

### Required if you use TW control

If you use any of the following:

- `TW_Turn_OFF`
- `TW_Turn_ON`
- `TW_IsActive`
- `TW_ActiveSessionCount`
- `ResetEnvironment` for TW session cleanup

then you must also import the **shared TW manager module** that provides these procedures:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

Without that supporting module, the class will not compile.

### Optional helper modules

You may also import:

- a regression test module
- an examples/demo module
- any helper modules you use for documentation or benchmarking

These are optional for the class itself, but useful for validation and onboarding.

---

## Import steps in the VBA editor

### 1. Open the VBA editor

In Excel:

- press `ALT + F11`

### 2. Open the target workbook or add-in project

In the Project Explorer, select the VBA project where you want to install the class.

### 3. Import the class

Use:

- `File`
- `Import File...`

Then select:

- `cPerformanceManager.cls`

The class should appear under **Class Modules**.

### 4. Import required supporting modules

If your implementation uses shared TW control, import the corresponding standard module(s) that define:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

Those modules should appear under **Modules**.

### 5. Save the workbook

Save the workbook as a macro-enabled file type, for example:

- `.xlsm`
- `.xlam`

---

## Expected project structure

A typical project layout might look like this:

```text
VBAProject
│
├─ Microsoft Excel Objects
│   ├─ Sheet1
│   ├─ Sheet2
│   └─ ThisWorkbook
│
├─ Modules
│   ├─ mPerformanceManager_Tests
│   ├─ mPerformanceManager_Examples
│   └─ mPerformanceManager_TWManager
│
└─ Class Modules
    └─ cPerformanceManager
```

## Compile check

After import, always run a compile check before using the class.

In the VBA editor:

- open the menu **Debug**
- click **Compile VBAProject**

### What success looks like

If the project compiles without errors, the class has been imported correctly at the syntax level.

### What common compile errors mean

#### “Sub or Function not defined”

This usually means one of the TW support procedures is missing, such as:

- `PM_TW_BeginSession`
- `PM_TW_EndSession`
- `PM_TW_ActiveCount`

#### API declaration errors

This usually means the class was modified incorrectly or imported incompletely.

#### Duplicate name errors

This usually means you already have another class or module member with the same name in the project.

---

## First smoke test

After the project compiles, run a small smoke test.

Create a standard module and paste this procedure:

```vb
Option Explicit

Public Sub SmokeTest_cPerformanceManager()

    Dim cPM         As cPerformanceManager
    Dim ElapsedS    As Double

    Set cPM = New cPerformanceManager

    cPM.StartTimer 5

    Range("A1:A1000").Value = 1

    ElapsedS = cPM.ElapsedSeconds

    Debug.Print "Method: " & cPM.MethodName(cPM.ActiveMethodID)
    Debug.Print "Elapsed seconds: " & Format$(ElapsedS, "0.000000000")

    cPM.ResetEnvironment
    Set cPM = Nothing

End Sub
