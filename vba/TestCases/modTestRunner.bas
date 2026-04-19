Attribute VB_Name = "modTestRunner"
Option Explicit

Public Sub RunSmokePack()
    InitializeTestWorkbook
    SeedDefaultTestData

    TC_PRE_001
    TC_PRE_002
    TC_MKT_002
    TC_MKT_003
    TC_MKT_004
    TC_MKT_005
    TC_MKT_006
    TC_1P_001
    TC_CAL_001
    TC_LTR_001

    GenerateTestReport
End Sub

Public Sub RunMarketPriceSmokePack()
    InitializeTestWorkbook
    SeedDefaultTestData

    TC_MKT_002
    TC_MKT_003
    TC_MKT_004
    TC_MKT_005
    TC_MKT_006

    GenerateTestReport
End Sub

Public Sub RunT1ProcessPack()
    RunSmokePack
End Sub

Public Sub RunSingleTestCase(ByVal testCaseID As String)
    InitializeTestWorkbook
    SeedDefaultTestData

    Select Case UCase$(Trim$(testCaseID))
        Case "TC-PRE-001"
            TC_PRE_001
        Case "TC-PRE-002"
            TC_PRE_002
        Case "TC-MKT-002"
            TC_MKT_002
        Case "TC-MKT-003"
            TC_MKT_003
        Case "TC-MKT-004"
            TC_MKT_004
        Case "TC-MKT-005"
            TC_MKT_005
        Case "TC-MKT-006"
            TC_MKT_006
        Case "TC-1P-001"
            TC_1P_001
        Case "TC-CAL-001"
            TC_CAL_001
        Case "TC-LTR-001"
            TC_LTR_001
        Case Else
            LogTestResult testCaseID, PROCESS_T1, "Runner", "High", "Known test case", "Unknown test case id", RESULT_ERROR, "Unknown test case id"
    End Select

    GenerateTestReport
End Sub

Public Sub SeedDefaultTestData()
    Dim ws As Worksheet

    EnsureSheetExists SHEET_TEST_DATA
    Set ws = ThisWorkbook.Worksheets(SHEET_TEST_DATA)

    If Trim$(CStr(ws.Cells(1, 1).Value)) = "" Then
        ws.Cells(1, 1).Value = "Key"
        ws.Cells(1, 2).Value = "Value"
    End If

    UpsertTestData ws, "TC-MKT-002.Symbol", "AWC"
    UpsertTestData ws, "TC-MKT-003.Symbol", "ADVANC"
    UpsertTestData ws, "TC-MKT-004.Symbol", "PTT"
    UpsertTestData ws, "TC-MKT-005.Symbol", "SCB"
    UpsertTestData ws, "TC-MKT-006.Symbol", "CPALL"
    UpsertTestData ws, "SETQuoteBaseUrl", "https://www.set.or.th/en/market/product/stock/quote/"
    UpsertTestData ws, "OnePLoginResult", "Success"
    UpsertTestData ws, "SmokeTemplateName", "Customer_Share_LTV_with sig.doc"
End Sub

Private Sub UpsertTestData(ByVal ws As Worksheet, ByVal keyName As String, ByVal keyValue As String)
    Dim lastRow As Long
    Dim rowIndex As Long

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For rowIndex = 2 To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, 1).Value)) = keyName Then
            ws.Cells(rowIndex, 2).Value = keyValue
            Exit Sub
        End If
    Next rowIndex

    ws.Cells(lastRow + 1, 1).Value = keyName
    ws.Cells(lastRow + 1, 2).Value = keyValue
End Sub
