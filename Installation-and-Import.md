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

Before running anything, make sure the project compiles.

In the Visual Basic Editor:

1. Open the project that contains `cPerformanceManager`.
2. Go to **Debug > Compile VBAProject**.
3. Repeat until the **Compile** command is disabled or no errors remain.

If the project compiles successfully, the class is structurally valid in your environment.

### Common reasons compilation may fail

#### 1. Missing shared TW support procedures

If your class includes calls such as these:

```vb
PM_TW_BeginSession
PM_TW_EndSession
PM_TW_ActiveCount
```

then the corresponding standard module must also be present in the project.

If those procedures are missing, the project will not compile until you import that supporting module too.

#### 2. Wrong host platform

This class uses Windows APIs such as:

- `QueryPerformanceCounter`
- `GetTickCount`
- `timeGetTime`
- `timeGetSystemTime`

So API-backed methods are intended for **Windows only**.

#### 3. Broken conditional compilation or manual edits

If declarations were edited manually, verify:

- `PtrSafe` declarations are preserved for VBA7
- `LongLong` is only used in the correct compilation branch
- line continuations (`_`) are intact
- procedure names in comments and code still match
