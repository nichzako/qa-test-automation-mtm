# Refactor QA Test Automation — Task Tracker

## Git Setup
- [ ] Commit code เดิมลง main
- [ ] สร้าง branch refactor/qa-improvements

## ข้อ 1: Negative / Edge Cases
- [ ] สร้าง modTestCases_T1Negative.bas (6 test cases)

## ข้อ 2: Registry-Based Test Runner
- [ ] Refactor modTestRunner.bas

## ข้อ 3: Assertion Framework
- [ ] สร้าง modAssertions.bas

## ข้อ 4: TC-MKT-001
- [ ] เพิ่ม TC_MKT_001 ใน modTestCases_T1Smoke.bas

## ข้อ 5: CreateWebDriver multi-browser
- [ ] แก้ CreateWebDriver ใน modTestUtilities.bas

## ข้อ 6: Error Handling WaitForElement / ExecuteScriptText
- [ ] ปรับ WaitForElement ใน modTestUtilities.bas
- [ ] ปรับ ExecuteScriptText ใน modTestUtilities.bas

## ข้อ 7: EnsureFolderExists recursive
- [ ] แก้ EnsureFolderExists ใน modTestUtilities.bas

## ข้อ 8: VerifyEmailSent date filter
- [ ] แก้ VerifyEmailSent ใน modTestUtilities.bas

## ข้อ 9: RetryAction logging
- [ ] แก้ RetryAction ใน modTestUtilities.bas

## ข้อ 10: Report historical runs
- [ ] เพิ่ม SHEET_RUN_HISTORY ใน modConstants.bas
- [ ] แก้ modReport.bas เพิ่ม history

## Final
- [ ] Commit ทั้งหมดลง refactor branch
- [ ] Verify main ยังคง code เดิม
