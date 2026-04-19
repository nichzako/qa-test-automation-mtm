Attribute VB_Name = "modTestRunner"
Option Explicit

'=================================================================
' Module: modTestRunner
' Purpose: Registry-based test runner that discovers and executes
'          test cases via a central dictionary instead of hardcoded
'          Select Case / individual Sub calls.
'
' Refactored as part of QA Review (ข้อ 2)
' Adding a new test case now requires editing ONLY RegisterAllTestCases()
'=================================================================

' Test Registry — central dictionary mapping testCaseID -> subName
Private testRegistry As Object

' Pack definitions — which test case IDs belong to each pack
Private Const SMOKE_PACK As String = "TC-PRE-001,TC-PRE-002,TC-MKT-001,TC-MKT-002,TC-MKT-003,TC-MKT-004,TC-MKT-005,TC-MKT-006,TC-1P-001,TC-CAL-001,TC-LTR-001"
Private Const MARKET_SMOKE_PACK As String = "TC-MKT-001,TC-MKT-002,TC-MKT-003,TC-MKT-004,TC-MKT-005,TC-MKT-006"
Private Const NEGATIVE_PACK As String = "TC-PRE-NEG-001,TC-MKT-NEG-001,TC-MKT-NEG-002,TC-1P-NEG-001,TC-CAL-NEG-001,TC-LTR-NEG-001"

'=================================================================
' RegisterAllTestCases
' Central registry — add new test cases HERE ONLY
' Format: testRegistry.Add "TEST-CASE-ID", "SubName"
'=================================================================
Private Sub RegisterAllTestCases()
    If Not testRegistry Is Nothing Then Exit Sub

    Set testRegistry = CreateObject("Scripting.Dictionary")

    ' === Smoke / Happy Path Tests ===
    testRegistry.Add "TC-PRE-001", "TC_PRE_001"
    testRegistry.Add "TC-PRE-002", "TC_PRE_002"
    testRegistry.Add "TC-MKT-001", "TC_MKT_001"
    testRegistry.Add "TC-MKT-002", "TC_MKT_002"
    testRegistry.Add "TC-MKT-003", "TC_MKT_003"
    testRegistry.Add "TC-MKT-004", "TC_MKT_004"
    testRegistry.Add "TC-MKT-005", "TC_MKT_005"
    testRegistry.Add "TC-MKT-006", "TC_MKT_006"
    testRegistry.Add "TC-1P-001", "TC_1P_001"
    testRegistry.Add "TC-CAL-001", "TC_CAL_001"
    testRegistry.Add "TC-LTR-001", "TC_LTR_001"

    ' === Negative / Edge Case Tests ===
    testRegistry.Add "TC-PRE-NEG-001", "TC_PRE_NEG_001"
    testRegistry.Add "TC-MKT-NEG-001", "TC_MKT_NEG_001"
    testRegistry.Add "TC-MKT-NEG-002", "TC_MKT_NEG_002"
    testRegistry.Add "TC-1P-NEG-001", "TC_1P_NEG_001"
    testRegistry.Add "TC-CAL-NEG-001", "TC_CAL_NEG_001"
    testRegistry.Add "TC-LTR-NEG-001", "TC_LTR_NEG_001"
End Sub

'=================================================================
' RunTestByID — execute a single test case from registry
'=================================================================
Private Sub RunTestByID(ByVal testCaseID As String)
    Dim subName As String
    Dim normalizedID As String

    normalizedID = UCase$(Trim$(testCaseID))
    RegisterAllTestCases

    If testRegistry.Exists(normalizedID) Then
        subName = testRegistry(normalizedID)
        Application.Run subName
    Else
        LogTestResult normalizedID, PROCESS_T1, "Runner", "High", _
            "Known test case", "Unknown test case id: " & normalizedID, _
            RESULT_ERROR, "Test case '" & normalizedID & "' not found in registry"
    End If
End Sub

'=================================================================
' RunPack — execute a comma-separated list of test case IDs
'=================================================================
Private Sub RunPack(ByVal packDefinition As String, ByVal packName As String)
    Dim testCaseIDs() As String
    Dim i As Long

    InitializeTestWorkbook
    SeedDefaultTestData

    testCaseIDs = Split(packDefinition, ",")
    For i = LBound(testCaseIDs) To UBound(testCaseIDs)
        RunTestByID Trim$(testCaseIDs(i))
    Next i

    GenerateTestReport packName
End Sub

'=================================================================
' Public entry points — backward compatible with original runner
'=================================================================
Public Sub RunSmokePack()
    RunPack SMOKE_PACK, "SmokePack"
End Sub

Public Sub RunMarketPriceSmokePack()
    RunPack MARKET_SMOKE_PACK, "MarketSmokePack"
End Sub

Public Sub RunT1ProcessPack()
    RunPack SMOKE_PACK, "T1ProcessPack"
End Sub

Public Sub RunNegativePack()
    RunPack NEGATIVE_PACK, "NegativePack"
End Sub

Public Sub RunFullPack()
    RunPack SMOKE_PACK & "," & NEGATIVE_PACK, "FullPack"
End Sub

'=================================================================
' RunSingleTestCase — backward compatible signature
'=================================================================
Public Sub RunSingleTestCase(ByVal testCaseID As String)
    InitializeTestWorkbook
    SeedDefaultTestData

    RunTestByID testCaseID

    GenerateTestReport "SingleTest"
End Sub

'=================================================================
' SeedDefaultTestData — unchanged from original
'=================================================================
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
