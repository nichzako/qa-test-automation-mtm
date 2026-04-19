# Execution Matrix by Process

## Runner Entry Points

| Entry Point | Scope |
| --- | --- |
| `RunSmokePack` | รัน test smoke ทั้งชุดของ MVP |
| `RunT1ProcessPack` | รันเฉพาะ test pack ของ `T#1 Normal` |
| `RunSingleTestCase` | รัน test case เดี่ยวโดยรับ `Test Case ID` |
| `GenerateTestReport` | สรุปผลลง `RunSummary` |

## Current Mapping

| Process | Available Automation |
| --- | --- |
| `T#1 Normal` | prerequisite, market status, closing price skeleton, 1P login, result file, template checks |
| `T#2 Non-listed` | reusable flow placeholders พร้อมขยายต่อ |
| `T#3 SGD` | reusable source adapter placeholders พร้อมขยายต่อ |
| `T+1` | reusable email/reply placeholders พร้อมขยายต่อ |

## Suggested Run Order
1. เตรียม sheet `Config`, `TestData`, `TestResults`, `RunSummary`
2. import modules `.bas` ทั้งหมดเข้า VBA project
3. set references ที่จำเป็น เช่น `Microsoft Scripting Runtime`, `Outlook Object Library`
   `SeleniumVBA` is optional in the current project because the driver is created with `CreateObject("SeleniumVBA.WebDriver")`
4. run `InitializeTestWorkbook`
5. run `RunSmokePack`
6. review `TestResults` และ `RunSummary`
