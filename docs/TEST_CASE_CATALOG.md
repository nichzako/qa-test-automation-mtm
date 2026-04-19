# Test Case Catalog

## MVP Smoke Coverage

| Test Case ID | Process | Priority | Description | Status |
| --- | --- | --- | --- | --- |
| `TC-PRE-001` | T#1 | High | ตรวจว่า Shared Input Folder เข้าถึงได้ | Implemented |
| `TC-PRE-002` | T#1 | High | ตรวจว่า Customer Master file มีอยู่จริง | Implemented |
| `TC-PRE-003` | T#1 | High | ตรวจนามสกุล Customer Master ต้องเป็น `.xlsx` | Implemented |
| `TC-MKT-002` | T#1 | High | ตรวจสถานะตลาดเป็น `Closed` | Implemented |
| `TC-MKT-003` | T#1 | High | ตรวจสถานะตลาดเป็น `OffHour` | Implemented |
| `TC-MKT-005` | T#1 | High | ตรวจดึง closing price ได้ | Implemented (skeleton) |
| `TC-MKT-006` | T#1 | High | ตรวจกรณีหา closing price ไม่พบ | Implemented (skeleton) |
| `TC-1P-001` | T#1 | High | ตรวจ login 1P สำเร็จ | Implemented (config-driven) |
| `TC-1P-002` | T#1 | High | ตรวจ retry เมื่อ login 1P fail | Implemented |
| `TC-CAL-001` | T#1 | High | ตรวจสร้าง Calculation Result file | Implemented |
| `TC-EML-012` | T#1 | Medium | ตรวจ subject ของ error email | Implemented (mailbox verification helper) |
| `TC-LTR-001` | T#1 | Medium | ตรวจพบ template file | Implemented |
| `TC-LTR-002` | T#1 | Medium | ตรวจกรณี template file ไม่พบ | Implemented |

## Deferred to Next Phase
- `T#2` cash account และ non-listed share pricing
- `T#3` AWC / ThaiBev / BOT FX retrieval
- `T+1` checker reply, RM reply, customer send flow
- multi-facility aggregation across 5 sheets
- threshold-specific email content validation

## Test Case Template
ทุก test case ต้องอยู่ในรูปแบบนี้

```vb
'=================================================================
' Test Case ID: TC-XXX-NNN
' Test Name: [ชื่อ Test Case]
' Process: T#1 Normal / T#2 Non-listed / T#3 SGD / T+1
' Category: [Prerequisite/Market/1P/Calculation/Email/Letter/T+1/SGD]
' Priority: High / Medium / Low
' Precondition: [เงื่อนไขก่อนทดสอบ]
' Expected Result: [ผลลัพธ์ที่คาดหวัง]
'=================================================================
Sub TC_XXX_NNN()
End Sub
```
