# Refactor QA Test Automation — ตาม QA Review Report

## ภาพรวม

Refactor โค้ด VBA ตามจุดที่ควรปรับปรุง 10 ข้อจาก [qa_review_report.md](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/qa_review_report.md) โดย **ไม่กระทบ code เดิม** — ใช้ Git branching เพื่อแยก original กับ refactored code

---

## Git Strategy — รักษา Code เดิม

> [!IMPORTANT]
> เนื่องจากยังไม่มี commit ใด ๆ บน main จะ **commit code เดิมทั้งหมดลง `main` ก่อน** แล้วจึงสร้าง branch `refactor/qa-improvements` แยกออกมาทำงาน

```
main (เก็บ code เดิม ไม่แตะ)
  └── refactor/qa-improvements (ทำ refactor ทั้งหมดที่นี่)
```

---

## Proposed Changes — แบ่งตาม 10 ข้อ

### ข้อ 1: เพิ่ม Negative / Edge Cases

#### [NEW] [modTestCases_T1Negative.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/TestCases/modTestCases_T1Negative.bas)

สร้างไฟล์ test cases ใหม่ (ไม่แก้ `modTestCases_T1Smoke.bas`) ประกอบด้วย:

| Test Case ID | รายละเอียด |
|---|---|
| TC-PRE-NEG-001 | Shared folder เข้าไม่ได้ (config ชี้ path ผิด) |
| TC-MKT-NEG-001 | Market ไม่ปิดก่อน cutoff |
| TC-MKT-NEG-002 | Stock price หาไม่พบ (symbol ไม่มีอยู่) |
| TC-1P-NEG-001 | 1P login fail ครบ retry |
| TC-CAL-NEG-001 | Facility/account ไม่ตรงเงื่อนไข |
| TC-LTR-NEG-001 | Template ไม่พบ |

---

### ข้อ 2: ปรับ Test Runner เป็น Registry-Based

#### [MODIFY] [modTestRunner.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/TestCases/modTestRunner.bas)

- เพิ่ม **Test Registry** (`RegisterAllTestCases`) ที่กำหนด mapping ระหว่าง Test Case ID กับ Sub name ไว้ที่เดียว
- `RunSmokePack`, `RunSingleTestCase` จะอ้าง registry แทน hardcoded calls
- ใช้ `Application.Run` กับ registry-based lookup — เพิ่ม test case ใหม่แก้แค่จุดเดียว (registry)
- เพิ่ม `RunNegativePack` สำหรับ negative test cases ใหม่

```vba
' ตัวอย่าง concept
Private testRegistry As Object  ' Dictionary: testCaseID -> subName

Private Sub RegisterAllTestCases()
    Set testRegistry = CreateObject("Scripting.Dictionary")
    testRegistry.Add "TC-PRE-001", "TC_PRE_001"
    testRegistry.Add "TC-PRE-002", "TC_PRE_002"
    ' ... auto-extend ที่นี่ที่เดียว
End Sub
```

---

### ข้อ 3: สร้าง Assertion Framework

#### [NEW] [modAssertions.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modAssertions.bas)

สร้าง assertion helpers เพื่อลด boilerplate ใน test cases:

| Function | ใช้สำหรับ |
|---|---|
| `AssertTrue` | ตรวจเงื่อนไข boolean + auto-log |
| `AssertFalse` | ตรวจเงื่อนไขที่ต้องเป็น False |
| `AssertEquals` | เปรียบเทียบค่า expected vs actual |
| `AssertFileExists` | ตรวจไฟล์มีอยู่จริง |
| `AssertFolderExists` | ตรวจ folder มีอยู่จริง |

```vba
' ตัวอย่าง signature
Public Sub AssertTrue( _
    ByVal testCaseID As String, _
    ByVal condition As Boolean, _
    ByVal processName As String, _
    ByVal categoryName As String, _
    ByVal priorityName As String, _
    ByVal expected As String, _
    Optional ByVal actualOnFail As String = "", _
    Optional ByVal maskedEntity As String = "" _
)
```

---

### ข้อ 4: จัด TC-MKT-001

#### [MODIFY] [modTestCases_T1Smoke.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/TestCases/modTestCases_T1Smoke.bas)

- เพิ่ม `TC_MKT_001` — ตรวจ SET market status ว่าปิด/OffHour ก่อน fetch price
- ทำให้ numbering เป็น sequence ต่อเนื่องที่สมบูรณ์

---

### ข้อ 5: แก้ `CreateWebDriver` ให้ support หลาย browser

#### [MODIFY] [modTestUtilities.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modTestUtilities.bas)

```vba
' เปลี่ยนจาก
If browserName = "chrome" Then
    driver.StartChrome
Else
    driver.StartChrome    ' ทุก branch ใช้ Chrome
End If

' เป็น
Select Case browserName
    Case "chrome"
        driver.StartChrome
    Case "edge"
        driver.StartEdge
    Case "firefox"
        driver.StartFirefox
    Case Else
        ' Log warning แล้ว fallback เป็น Chrome
        LogTestResult "SYS-BROWSER", "System", "Config", "Medium", _
            "Browser=" & browserName, "Falling back to Chrome", RESULT_PASS, _
            "Unsupported browser '" & browserName & "', using Chrome"
        driver.StartChrome
End Select
```

---

### ข้อ 6: ปรับ Error Handling ใน `WaitForElement` และ `ExecuteScriptText`

#### [MODIFY] [modTestUtilities.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modTestUtilities.bas)

- `WaitForElement`: ตรวจ `Err.Number` หลัง `On Error Resume Next` — ถ้า error ไม่ใช่ "element not found" (เช่น session expired) ให้ exit loop ทันที
- `ExecuteScriptText`: เพิ่มการตรวจ `Err.Number` และ return empty string อย่าง explicit

```vba
' WaitForElement — improved
Do While DateDiff("s", startTime, Now) < timeoutSeconds
    On Error Resume Next
    Set foundEl = driver.FindElementByCss(locator)
    Dim lastErr As Long: lastErr = Err.Number
    Dim lastDesc As String: lastDesc = Err.Description
    On Error GoTo 0

    If Not foundEl Is Nothing Then
        WaitForElement = True
        Exit Function
    End If

    ' ถ้า error ไม่ใช่ element-not-found → หยุดทันที
    If lastErr <> 0 And lastErr <> 7 Then  ' 7 = typical element not found
        Exit Do
    End If
    DoEvents
    Application.Wait Now + TimeSerial(0, 0, 1)
Loop
```

---

### ข้อ 7: ปรับ `EnsureFolderExists` ให้รองรับ nested folders

#### [MODIFY] [modTestUtilities.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modTestUtilities.bas)

```vba
' เปลี่ยนจาก fso.CreateFolder เดี่ยว → recursive create
Public Sub EnsureFolderExists(ByVal folderPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(folderPath) Then
        ' recursive: สร้าง parent ก่อน
        EnsureFolderExists fso.GetParentFolderName(folderPath)
        fso.CreateFolder folderPath
    End If
End Sub
```

---

### ข้อ 8: เพิ่ม date filter ใน `VerifyEmailSent`

#### [MODIFY] [modTestUtilities.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modTestUtilities.bas)

- เพิ่ม parameter `Optional ByVal sinceDate As Date`
- ใช้ `Items.Restrict` filter `[SentOn] >= 'sinceDate'` แทนการ loop ทุก email
- default เป็นวันนี้ 00:00 เพื่อป้องกัน false positive จาก email เก่า

```vba
Public Function VerifyEmailSent( _
    ByVal subjectLine As String, _
    ByVal recipientAddress As String, _
    Optional ByVal sinceDate As Date = 0 _
) As Boolean
    ' ถ้าไม่ระบุ sinceDate ใช้วันนี้ 00:00
    If sinceDate = 0 Then sinceDate = Date

    ' ใช้ Restrict filter แทน loop ทั้ง folder
    Dim filter As String
    filter = "[SentOn] >= '" & Format$(sinceDate, "mm/dd/yyyy") & "'"
    Set filteredItems = items.Restrict(filter)
    ' ... then loop filteredItems only
End Function
```

---

### ข้อ 9: ปรับ `RetryAction` ให้ log แต่ละ attempt

#### [MODIFY] [modTestUtilities.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modTestUtilities.bas)

- เพิ่ม `Debug.Print` สำหรับแต่ละ attempt (attempt #, error description)
- validate ว่า actionName ไม่ใช่ empty string ก่อนเริ่ม retry
- log สรุปเมื่อ retry หมด max โดยไม่สำเร็จ

---

### ข้อ 10: Report Generation รองรับ historical runs

#### [MODIFY] [modReport.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modReport.bas)

- เปลี่ยนจาก overwrite `RunSummary` → **append row ใหม่** พร้อม RunID และ Timestamp
- เพิ่ม sheet header: `RunID | Timestamp | PassCount | FailCount | ErrorCount | TotalCases | PackName`
- ยัง update current summary row ด้วย (backward compatible) แต่เพิ่ม history section ด้านล่าง

#### [NEW] [SHEET_RUN_HISTORY](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modConstants.bas) constant

- เพิ่ม `Public Const SHEET_RUN_HISTORY As String = "RunHistory"` ใน modConstants.bas

---

## สรุปไฟล์ที่เปลี่ยน

| ไฟล์ | Action | กระทบ code เดิม? |
|---|:---:|:---:|
| `vba/Utilities/modAssertions.bas` | **NEW** | ❌ ไม่กระทบ |
| `vba/TestCases/modTestCases_T1Negative.bas` | **NEW** | ❌ ไม่กระทบ |
| `vba/Utilities/modTestUtilities.bas` | MODIFY | ⚠️ แก้ function signatures (backward compatible) |
| `vba/TestCases/modTestRunner.bas` | MODIFY | ⚠️ refactor เป็น registry-based |
| `vba/TestCases/modTestCases_T1Smoke.bas` | MODIFY | ⚠️ เพิ่ม TC-MKT-001 |
| `vba/Utilities/modReport.bas` | MODIFY | ⚠️ เพิ่ม history (ยังคง summary เดิม) |
| `vba/Utilities/modConstants.bas` | MODIFY | ⚠️ เพิ่ม constant ใหม่ |

> [!NOTE]  
> ไฟล์ที่ MODIFY ทุกไฟล์ **ยังคง backward compatible** — function signatures เดิมยังใช้ได้เหมือนเดิม เพิ่มแค่ optional parameters หรือ logic ภายใน
> Code เดิมถูกเก็บไว้ที่ `main` branch อย่างปลอดภัย

---

## Verification Plan

### Manual Verification
1. ตรวจ `main` branch ว่า code เดิมยังอยู่ครบไม่เปลี่ยน
2. ตรวจ `refactor/qa-improvements` branch ว่ามี changes ทั้ง 10 ข้อ
3. Review VBA syntax ทุกไฟล์ว่าถูกต้อง
4. ตรวจว่า Assertion helpers มี signatures ที่ consistent กับ `LogTestResult`
5. ตรวจว่า Test Runner registry ครอบคลุม test cases ทั้งหมด (เดิม + ใหม่)
