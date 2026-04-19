# Test Automation Plan for MTM / T+1 Project

## Summary
เอกสารนี้ใช้เป็น kickoff และ implementation baseline สำหรับการสร้างระบบ test automation ของกระบวนการ `MTM T#1`, `MTM T#2`, `MTM T#3` และ `T+1` โดยยึด `Excel VBA + SeleniumVBA` เป็น technology หลักตามข้อจำกัดของสภาพแวดล้อมธนาคาร

MVP รอบแรกมุ่งเน้น 3 เรื่อง:
- มี framework กลางที่ import เข้า Excel แล้วใช้งานต่อได้
- มีมาตรฐาน logging, reporting, screenshot และ error handling
- ครอบคลุม smoke automation สำหรับ `T#1 Normal` และ reusable flow ที่ขยายไป process อื่นได้

## Deliverables
- `docs/TEST_CASE_CATALOG.md`
- `docs/EXECUTION_MATRIX.md`
- `vba/Utilities/*.bas`
- `vba/BusinessFlows/*.bas`
- `vba/TestCases/*.bas`

## Workbook Structure
ควรเตรียม workbook กลางโดยมี sheet อย่างน้อยดังนี้

| Sheet | Purpose |
| --- | --- |
| `Config` | เก็บ key/value ของ path, timeout, URLs, mailbox settings |
| `TestData` | เก็บ test data ที่ไม่เป็นความลับ และ pointer ไปยังไฟล์จริง |
| `TestResults` | บันทึกผลการรันราย test case |
| `RunSummary` | สรุป Pass/Fail/Error ของแต่ละรอบ |

## VBA Module Layout
- `Utilities`
  - constants, config reader, logging, masking, screenshot, mail verification, report generation
- `BusinessFlows`
  - reusable flows สำหรับ prerequisite, market, 1P, calculation, letter, T+1
- `TestCases`
  - smoke tests, negative tests, process packs, test runners

## MVP Scope
MVP รอบแรกที่ implement แล้วในชุดนี้ครอบคลุม foundation และ smoke flow สำหรับ `T#1` ดังนี้
- prerequisite validation
- market status / price lookup skeleton
- 1P login retry wrapper
- result logging และ summary generation
- failure screenshot และ masked remark
- runner สำหรับ single test, smoke pack และ T#1 pack

## Required Config Keys
ค่าต่อไปนี้ควรอยู่ใน sheet `Config` คอลัมน์ A=`Key`, B=`Value`

| Key | Example |
| --- | --- |
| `SharedInputRoot` | `\\share\mtm\Input Folder` |
| `SharedOutputRoot` | `\\share\mtm\Output Folder` |
| `LocalExecuteRoot` | `C:\MTM\Execute Folder` |
| `CustomerMasterFileName` | `Customer_Master.xlsx` |
| `HolidayCalendarPath` | `\\share\calendar\CIMB_Holiday.xlsx` |
| `SETMarketUrl` | `https://www.set.or.th` |
| `SGXThaiBevUrl` | `https://investors.sgx.com/_security-types/stocks/Y92?lang=en` |
| `BOTFxUrl` | `https://www.bot.or.th` |
| `OnePLoginUrl` | `https://1p.example.local/login` |
| `Browser` | `chrome` |
| `DefaultTimeoutSeconds` | `30` |
| `RetryCount` | `3` |
| `ScreenshotFolder` | `C:\MTM\Screenshots` |
| `SupportEmail` | `xxx@cimbthai.com` |
| `ProcessOwnerEmail` | `owner@cimbthai.com` |

## Notes
- ห้าม hardcode ข้อมูลลูกค้าจริงใน code หรือ report
- ใช้ masked value ใน remark เสมอ
- holiday/date logic ต้องอ่านจากปฏิทินกลาง
- `T+1` ต้องอ้างอิง output ของวันทำการก่อนหน้า ไม่ใช่วัน calendar ก่อนหน้า
