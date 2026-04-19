# Test Automation Plan for MTM / T+1 Project

## Summary
วางแผน `MVP-first` สำหรับระบบทดสอบอัตโนมัติของกระบวนการ `MTM T#1, T#2, T#3 และ T+1` โดยยึดข้อจำกัดจริงของโปรเจกต์คือใช้ `Excel VBA + SeleniumVBA` เป็นแกนหลัก, อ้างอิง test data จาก `Customer Master`, และรองรับงานในสภาพแวดล้อมธนาคารที่ติดตั้งเครื่องมือเพิ่มได้จำกัด

เป้าหมายของรอบแรกคือให้ได้ framework ที่รันได้จริง, มีมาตรฐาน logging/reporting/screenshot/error handling, และครอบคลุม high-risk flows ก่อน แล้วจึงค่อยต่อยอดไปสู่ regression ครบทุกหมวด

## Key Changes
### 1. สร้าง test automation foundation กลาง
- กำหนด workbook โครงสร้างเดียวสำหรับการทดสอบ เช่น `Config`, `TestData`, `TestResults`, `RunSummary`
- แยก VBA modules เป็น 3 กลุ่มชัดเจน: `TestCases`, `Utilities`, `BusinessFlows`
- บังคับมาตรฐานทุก test case ให้มี `Test Case ID`, `Priority`, `Precondition`, `Expected Result`, `Actual Result`, `PASS/FAIL/ERROR`
- สร้าง utility กลางตามต้นฉบับ: `LogTestResult`, `CaptureScreenshot`, `WaitForElement`, `ReadExcelValue`, `VerifyEmailSent`, `GenerateTestReport`
- เพิ่ม shared wrappers สำหรับ `browser setup/teardown`, `retry`, `masked logging`, และ `error email verification`

### 2. กำหนด MVP coverage ให้เน้น business risk สูง
- Phase 1 ครอบคลุม `Prerequisite Validation`, `critical 1P integration`, `Calculation Result creation`, `core email checks`, และ `letter generation path`
- ใช้ `T#1 Normal` เป็น process หลักสำหรับสร้าง reusable flow เพราะมี dependency เยอะที่สุด
- เลือก automate test cases สำคัญก่อน เช่น shared folder access, customer master existence/format, market status closed/offhour, stock price found/not found, 1P login retry, valid facility/account lookup, result file creation, threshold email, template replace, zip/password, และ fail logging
- วาง `T#2`, `T#3`, `T+1` เป็น extension phases โดย reuse utility และ business flow เดิมให้มากที่สุด

### 3. ออกแบบ business flow abstraction เพื่อลด duplication
- แยก flow reusable เป็นหน่วย เช่น `ValidatePrerequisites`, `OpenSETAndCheckStatus`, `FetchClosingPrice`, `Login1P`, `FindFacilityAndAccount`, `PopulateCalculationResult`, `GenerateNotificationLetter`, `SendRMEmail`, `CheckCheckerReply`, `SendCustomerLetter`
- แยก source-specific adapters สำหรับราคา `SET`, `1P Collateral`, `SGX`, `BOT`
- รองรับ special rules ที่ต้องไม่ hardcode ใน test logic เช่น `General Term Loan`, `3X = N/A`, `Prasert -> Project Begonia`, `T+1 ใช้ข้อมูลวันทำการก่อนหน้า`, `Multiple Facilities 5 sheets`

### 4. กำหนด reporting และ control ที่พร้อมใช้งานจริง
- บันทึกผลลง `TestResults` แบบ masked data เท่านั้น ห้ามแสดงข้อมูลลูกค้าจริง
- เก็บ screenshot อัตโนมัติเมื่อ `FAIL/ERROR` พร้อมผูกกับ `Test Case ID`
- สรุปผลท้ายรอบเป็น `Pass/Fail/Error count` และรายการ defect-ready remarks
- ระบุ mapping ระหว่าง test case กับ process (`T#1/T#2/T#3/T+1`) เพื่อให้เลือก run เป็นรายชุดได้
- วาง convention สำหรับ config ภายนอก เช่น path โฟลเดอร์, timeout, URL, email recipients, holiday calendar location

### 5. แผน rollout เป็นลำดับ
- Sprint 1: Framework + utilities + reporting + smoke cases สำหรับ prerequisite/market/1P login
- Sprint 2: T#1 critical path end-to-end จนถึง calculation result และ RM email
- Sprint 3: Letter generation + checker flow + failure handling completeness
- Sprint 4: Extend ไป `T#2` และ `T#3`
- Sprint 5: Extend ไป `T+1` และเพิ่ม regression pack พร้อม runbook สำหรับผู้ใช้ธุรกิจ

## Public Interfaces / Artifacts
- ไฟล์เอกสารหลักที่จะสร้างควรเป็น markdown สำหรับ kickoff เช่น `TEST_AUTOMATION_PLAN.md`
- ภายในแผนควรระบุ artifact มาตรฐานที่ implementation ต้องมี:
  - `Test Case Catalog`
  - `Automation Architecture`
  - `Execution Matrix by Process`
  - `Config/Data Source Definition`
  - `Reporting and Failure Handling Rules`
- VBA interface หลักที่ต้องคงรูปแบบสม่ำเสมอ:
  - `Sub TC_XXX_NNN()`
  - utility functions สำหรับ logging, screenshot, wait, excel read, email verify, report generation
- Input ภายนอกที่ implementation ต้องรองรับ:
  - Shared/Input/Execute/Output folders
  - Customer Master / Calculation files / Letter templates
  - Holiday calendar
  - Mailbox / Sent Items / reply matching rules

## Test Plan
- ตรวจว่า framework สามารถรัน test case เดี่ยว, รันเป็นหมวด, และรันเป็น process pack ได้
- ตรวจว่า `PASS/FAIL/ERROR` ถูกบันทึกลง sheet ถูกต้อง พร้อม timestamp และ masked identifiers
- ตรวจว่าเมื่อ fail มี screenshot, remark, และ cleanup browser ทุกครั้ง
- ตรวจว่า config-driven paths และ test data อ่านจาก Excel ได้จริงโดยไม่ hardcode ลูกค้า
- ตรวจว่า reusable flow เดียวกันรองรับความต่างของ `T#1`, `T#2`, `T#3`, `T+1`
- ตรวจกรณี negative/high-risk อย่างน้อย:
  - shared folder เข้าไม่ได้
  - market ไม่ปิดก่อน cutoff
  - stock price หาไม่พบ
  - 1P login fail ครบ retry
  - facility/account ไม่ตรงเงื่อนไข
  - template ไม่พบ
  - checker/RM reply ไม่ครบ
  - holiday/date logic ผิดเงื่อนไข
- Acceptance criteria ของ MVP:
  - รัน smoke pack ได้ end-to-end บน environment จริง
  - มีผลทดสอบสรุปอัตโนมัติ
  - มี utility กลางครบตามมาตรฐาน
  - ครอบคลุม high-risk flow ของ `T#1` อย่างน้อย 1 happy path และหลาย failure paths

## Assumptions
- ใช้แนวทาง `MVP First` ตามที่เลือก และใช้ `T#1 Normal` เป็น template หลักของ automation
- ยึด technology stack ตามเอกสารต้นทาง คือ `Excel VBA + SeleniumVBA` ไม่เปลี่ยนไปใช้ framework อื่น
- การเชื่อมต่อ `1P`, email, shared folders, และเว็บไซต์ภายนอกจะถูกทดสอบใน environment ที่มีสิทธิ์เข้าถึงจริง
- Test data ต้องอ้างอิงจากไฟล์ธุรกิจจริงหรือชุด mock ที่มี schema เดียวกัน โดยต้อง mask ข้อมูลลับในรายงานเสมอ
- วันทำการและ holiday logic จะอิงปฏิทินกลางของ CIMB เท่านั้น
