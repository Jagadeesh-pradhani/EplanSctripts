# EPLAN Excel Automation – Modular Starter

## Requirements
- Windows, VS Code and Windows PowerShell
- Microsoft Excel installed (ExcelReader uses Excel COM automation)
- EPLAN 2025 Education and its script-loading workflow

## Build
1. Extract this folder and open `EPLAN_Excel_Automation` in VS Code.
2. Press `Ctrl + Shift + B` and choose **Build EPLAN script** if prompted.
3. The generated file is `dist\EPLAN_Main.cs`.

Alternatively, run `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\build.ps1` in the project folder.

## Run in EPLAN
Load only `dist\EPLAN_Main.cs`, then execute `ProjUpdateInfoFromExcel`.
Select the workbook containing `Project_Info`, with `Field` and `Value` headers.

## Existing tested property mappings
| Excel field | EPLAN property ID | Index |
|---|---:|---:|
| Project_Number | 10014 | 0 |
| Project_Name | 10011 | 0 |
| Machine_Number | 10901 | 6 |

## Add a module
1. Create a `.cs` file in the relevant folder.
2. Put its class inside `namespace EplanExcelAutomation { ... }`.
3. Add its relative path to `$sourceFiles` in `build.ps1`.
4. Call the new service from `Main.cs` when that stage is ready.
5. Press `Ctrl + Shift + B` again.

Edit source files, not `dist\EPLAN_Main.cs`; the generated file is overwritten on every build. The build concatenates source text; it does not compile C# or validate EPLAN actions. EPLAN compiles the generated script when you load it. The action updates the currently active project and does not automatically save it.
