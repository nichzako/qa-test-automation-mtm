# QA Test Automation Review Report — MTM / T+1 Project

> [!NOTE]
> รายงานนี้วิเคราะห์โปรเจกต์ตาม best practices ของ QA Test Automation โดยอ้างอิงจาก **PLAN.md**, **TEST_AUTOMATION_PLAN.md**, code ใน **vba/Utilities** (4 ไฟล์) และ **vba/TestCases** (2 ไฟล์) รวมถึง **vba/BusinessFlows** และ **docs/** ที่อยู่ในโปรเจกต์

---

## สรุปภาพรวม (Executive Summary)

โปรเจกต์นี้มี foundation ที่ดีสำหรับ QA Test Automation ในบริบทของ **Excel VBA + SeleniumVBA** มี structured planning ชัดเจน มีการแยก module เป็นระบบ และมี data masking ตั้งแต่ต้น อย่างไรก็ตาม มีหลายจุดที่ยังไม่เข้ามาตรฐาน best practices เต็มที่ ดังรายละเอียดด้านล่าง

| ด้าน | เกรด | สรุป |
|---|:---:|---|
| Test Planning & Documentation | 🟢 A | มี plan ครบถ้วน, MVP-first approach ดี |
| Module Separation / Architecture | 🟢 A- | แยก Utilities / TestCases / BusinessFlows ชัด |
| Test Case Design & Coverage | 🟡 B | มี smoke cases ดี แต่ยังขาด negative cases ในโค้ดจริง |
| Logging & Reporting | 🟢 A- | มี centralized logging + report generation |
| Data Management | 🟢 A | ไม่ hardcode ลูกค้า, config-driven, masking |
| Error Handling | 🟡 B | มี ErrorHandler ทุก test case แต่ยังมีจุดอ่อน |
| Maintainability & Scalability | 🟡 B- | มี pattern ดี แต่จะ scale ยากเพราะ test runner เป็น hardcoded |
| Verification & Assertion | 🔴 C+ | ขาด assertion framework, เน้น pass/fail แบบ binary |

---

## ✅ สิ่งที่ทำได้ดี (Strengths)

### 1. Structured Planning & MVP-First Approach
- [PLAN.md](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/PLAN.md) ระบุ sprint roadmap ชัดเจน 5 sprints
- เลือก T#1 Normal เป็น template หลักก่อน แล้วค่อย extend — ลด risk ของ scope creep
- [TEST_AUTOMATION_PLAN.md](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/TEST_AUTOMATION_PLAN.md) ระบุ deliverables และ config keys ครบ

### 2. Clean Module Separation
```
vba/
├── Utilities/      → modConfig, modConstants, modReport, modTestUtilities
├── TestCases/      → modTestCases_T1Smoke, modTestRunner
├── BusinessFlows/  → modBusinessFlows
└── UI/             → modTemplateUI
```
- แยก concerns ระหว่าง **config/constants**, **utility functions**, **test cases**, และ **business flows** ชัดเจน
- ตรงกับหลัก **Separation of Concerns** ที่ดี

### 3. Centralized Logging (`LogTestResult`)
- ทุก test case ใช้ `LogTestResult` เดียวกัน — consistent format
- บันทึกครบ: Timestamp, TestCaseID, Process, Category, Priority, Result, Expected/Actual, Remark, MaskedEntity, ScreenshotPath, ExecutedBy
- ดีมากในแง่ **traceability** และ **auditability**

### 4. Data Masking & Security
- `MaskSensitiveText()` ถูก apply ใน `LogTestResult` ทั้ง remark และ maskedEntity
- มี `CONFIDENTIAL_MASK` constant — ป้องกัน data leakage ใน report
- สอดคล้องกับ banking environment ที่ต้องระวังเรื่อง PII

### 5. Config-Driven Architecture
- [modConfig.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modConfig.bas) อ่านค่าจาก Config sheet → ไม่ hardcode path/URL ใน code
- มี `GetConfigValue`, `GetConfigNumber`, `GetCustomerMasterPath` เป็น accessor ชัดเจน
- มี default values สำหรับกรณี config ขาด

### 6. Test Case Documentation Headers
- ทุก test case มี comment block ระบุ: Test Case ID, Name, Process, Category, Priority, Precondition, Expected Result
- จัด format สม่ำเสมอ — ดีสำหรับ code review และ onboarding

---

## ⚠️ จุดที่ควรปรับปรุง (Areas for Improvement)

### 1. ❌ ยังไม่มี Negative / Edge Case ใน Code จริง
**Best Practice**: Test suite ควรมี negative cases อย่างน้อยเท่ากับ happy path

PLAN.md ระบุ negative cases ไว้ครบ (เช่น shared folder ไม่ได้, market ไม่ปิด, 1P login fail ครบ retry) แต่ใน [modTestCases_T1Smoke.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/TestCases/modTestCases_T1Smoke.bas) **มีแต่ happy-path smoke cases เท่านั้น**

| Plan ระบุ | Code ที่มี |
|---|---|
| shared folder เข้าไม่ได้ | ❌ ไม่มี |
| market ไม่ปิดก่อน cutoff | ❌ ไม่มี |
| stock price หาไม่พบ | ❌ ไม่มี |
| 1P login fail ครบ retry | ❌ ไม่มี |
| facility/account ไม่ตรงเงื่อนไข | ❌ ไม่มี |
| template ไม่พบ | ❌ ไม่มี |

### 2. ❌ Test Runner เป็น Hardcoded — Scale ยาก
**Best Practice**: Test runner ควรค้นหา test cases แบบ dynamic (discovery-based) หรืออย่างน้อยใช้ data-driven approach

ปัจจุบัน [modTestRunner.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/TestCases/modTestRunner.bas) hardcode ทุก test case call:
```vba
' RunSmokePack เรียก test ทีละตัว
TC_PRE_001
TC_PRE_002
TC_MKT_002
...
```
และ `RunSingleTestCase` ใช้ `Select Case` ที่ต้อง maintain manually:
```vba
Select Case UCase$(Trim$(testCaseID))
    Case "TC-PRE-001"
        TC_PRE_001
    Case "TC-PRE-002"
        TC_PRE_002
    ...
```
เมื่อเพิ่ม test case ต้องแก้ทั้ง 2 ที่ — ผิดหลัก **Open-Closed Principle**

### 3. ❌ ขาด Assertion Framework / Helper
**Best Practice**: ควรมี assertion utilities เช่น `AssertEquals`, `AssertTrue`, `AssertFileExists` เพื่อลด boilerplate

ปัจจุบันทุก test case ต้องเขียน if/else + `LogTestResult` ด้วยตัวเอง ทำให้ code ซ้ำมาก:
```vba
If passed Then
    LogTestResult "TC-PRE-001", PROCESS_T1, CATEGORY_PRE, "High", "expected", "actual", RESULT_PASS
Else
    LogTestResult "TC-PRE-001", PROCESS_T1, CATEGORY_PRE, "High", "expected", failureReason, RESULT_FAIL, failureReason
End If
```
ควรมี helper ที่ลด pattern นี้ เช่น:
```vba
Sub AssertTrue(testCaseID, condition, process, category, priority, expected, actualOnFail)
```

### 4. ❌ ขาด Test Case ID: TC-MKT-001
- Test cases ระบุเป็น TC-MKT-002 ถึง TC-MKT-006 แต่ไม่มี **TC-MKT-001**
- ไม่ชัดว่าตั้งใจข้ามหรือหายไป — ผิดหลัก **consistent numbering convention**

### 5. ⚠️ `CreateWebDriver` ไม่ support browser อื่นจริง
ใน [modTestUtilities.bas](file:///c:/Users/Nichchan%20Prakhunt/Documents/New%20project/vba/Utilities/modTestUtilities.bas#L175-L190):
```vba
If browserName = "chrome" Then
    driver.StartChrome
Else
    driver.StartChrome    ' <-- ทุก branch ใช้ Chrome
End If
```
ถ้า config ระบุ browser อื่น (เช่น Edge) จะ fallback เป็น Chrome โดยไม่แจ้ง — ควร log warning หรือ raise error

### 6. ⚠️ Error Handling ใน `WaitForElement` และ `ExecuteScriptText`
```vba
On Error Resume Next
If Not driver.FindElementByCss(locator) Is Nothing Then ...
On Error GoTo 0
```
- `On Error Resume Next` ซ่อน error ทุกประเภท ไม่ใช่แค่ "element not found"
- ถ้า driver crash หรือ session หมดอายุ จะ loop ไม่รู้จบจนหมด timeout
- ควรตรวจ `Err.Number` ก่อน clear

### 7. ⚠️ `EnsureFolderExists` ไม่รองรับ nested folders
```vba
Public Sub EnsureFolderExists(ByVal folderPath As String)
    If Not fso.FolderExists(folderPath) Then
        fso.CreateFolder folderPath    ' <-- ไม่ทำ recursive create
    End If
End Sub
```
ถ้า path มีหลายระดับที่ยังไม่มี (เช่น `C:\MTM\Screenshots\2026\`) จะ error

### 8. ⚠️ `VerifyEmailSent` ไม่มี date filter
```vba
For Each item In items
    If InStr(1, item.Subject, subjectLine, vbTextCompare) > 0 Then
        If InStr(1, item.To, recipientAddress, vbTextCompare) > 0 Then
```
- scan **ทุก email** ใน Sent folder — performance ไม่ดี
- อาจ match email เก่าที่ส่งเมื่อสัปดาห์ก่อน → **false positive**
- ควรเพิ่ม filter วันที่ หรืออย่างน้อยจำกัด scan range

### 9. ⚠️ `RetryAction` ใช้ `worker.Run actionName` — เป็น late-binding
- ไม่มี validation ว่า actionName มีอยู่จริงหรือไม่
- ถ้าพิมพ์ชื่อผิดจะ retry ครบ `maxRetries` โดยทุก attempt fail ด้วย error เดิม
- ควร log แต่ละ attempt

### 10. ⚠️ Report Generation ไม่รองรับ historical runs
`GenerateTestReport` เขียนทับ `RunSummary` ทุกครั้ง (บรรทัดที่ 2-5 ตายตัว):
```vba
wsSummary.Cells(2, 2).Value = passCount
wsSummary.Cells(3, 2).Value = failCount
...
```
ไม่มี run history — ทำให้ไม่สามารถ compare ผลข้ามรอบได้

---

## 📋 Checklist ตาม QA Test Automation Best Practices

| # | Best Practice | สถานะ | หมายเหตุ |
|---|---|:---:|---|
| 1 | Test cases มี unique ID ที่ traceable | ✅ | TC-XXX-NNN format |
| 2 | Test cases แยก happy path / negative / edge | ⚠️ | มีแต่ happy path ใน code |
| 3 | Test data เป็น external / config-driven | ✅ | Config sheet + TestData sheet |
| 4 | ไม่ hardcode sensitive data | ✅ | masking + no customer data in code |
| 5 | มี centralized logging | ✅ | `LogTestResult` |
| 6 | มี automatic screenshot on failure | ✅ | `CaptureScreenshot` ถูกเรียกเมื่อ FAIL/ERROR |
| 7 | มี report generation | ✅ | `GenerateTestReport` |
| 8 | มี test runner ที่รัน single / pack / full | ✅ | `RunSingleTestCase`, `RunSmokePack`, `RunT1ProcessPack` |
| 9 | Error handler ทุก test case | ✅ | แต่ใช้ pattern ที่ซ้ำมาก |
| 10 | Browser cleanup on failure (teardown) | ✅ | `SafeQuitDriver` ใน ErrorHandler |
| 11 | Assertion framework / helpers | ❌ | ไม่มี — ทำให้ code ซ้ำ |
| 12 | Dynamic test discovery | ❌ | Hardcoded `Select Case` |
| 13 | Test execution history / trend | ❌ | OverWrite ทุกรอบ |
| 14 | Parameterized / data-driven tests | ⚠️ | มีบางส่วน (market symbols) แต่ยังไม่เป็น framework |
| 15 | CI/CD integration | ❌ | ไม่มี (แต่อาจไม่ applicable กับ VBA environment) |
| 16 | Test independence / isolation | ⚠️ | บาง test พึ่ง shared state (TestData sheet ถูก seed รวม) |
| 17 | Retry mechanism | ✅ | `RetryAction` มีแต่ยังไม่สมบูรณ์ |
| 18 | Timeout configuration | ✅ | Config-driven `DefaultTimeoutSeconds` |
| 19 | Documentation ครบ | ✅ | Plan + Catalog + Execution Matrix + Setup Guide |
| 20 | Naming convention สม่ำเสมอ | ⚠️ | ขาด TC-MKT-001, T1ProcessPack = SmokePack |

---

## 🎯 ข้อเสนอแนะ (Prioritized Recommendations)

### Priority 1 — ควรแก้ก่อน extend ต่อ
1. **เพิ่ม Negative Test Cases** — ตาม list ที่ระบุใน PLAN.md
2. **สร้าง Assertion Helpers** — `AssertTrue`, `AssertEquals`, `AssertFileExists` เพื่อลด boilerplate
3. **แก้ `CreateWebDriver`** — ให้ support Edge/Firefox จริง หรือ log warning เมื่อ fallback

### Priority 2 — ควรทำก่อน Sprint 4-5
4. **ปรับ Test Runner** ให้เป็น registry-based หรือ data-driven แทน hardcoded
5. **เพิ่ม date filter ใน `VerifyEmailSent`** เพื่อป้องกัน false positive
6. **ปรับ `EnsureFolderExists`** ให้รองรับ nested path creation

### Priority 3 — Nice to have
7. **เพิ่ม Run History** ใน `RunSummary` sheet — append แทน overwrite
8. **เพิ่ม retry logging** ใน `RetryAction` — บันทึกแต่ละ attempt
9. **ปรับ `WaitForElement`** ให้ตรวจ error type ก่อน continue loop
10. **จัด TC-MKT-001** ให้เข้าที่ — หรือ document ว่าทำไมข้าม

---

## สรุป

> โดยรวมโปรเจกต์นี้มี **foundation ที่ดีกว่า average** สำหรับ QA Test Automation ในข้อจำกัดของ Excel VBA environment จุดแข็งหลักคือ **planning ที่ครบ**, **module separation ชัดเจน**, **centralized logging**, และ **data masking ตั้งแต่ต้น** จุดที่ต้องเร่งทำคือ **เพิ่ม negative test cases** ที่ plan ระบุไว้แต่ยังไม่มีใน code, **สร้าง assertion helpers** เพื่อลดความซ้ำซ้อน, และ **ปรับ test runner** ให้ scale ได้ดีขึ้น
