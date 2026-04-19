Attribute VB_Name = "modTestCases_T1Negative"
Option Explicit

'=================================================================
' Module: modTestCases_T1Negative
' Purpose: Negative / Edge case test cases for T#1 Normal process.
'          These test expected-failure scenarios that the PLAN.md
'          specified but were missing from the original smoke tests.
'
' Created as part of QA Review refactor (ข้อ 1)
' Uses AssertTrue/AssertFalse from modAssertions to reduce boilerplate
'=================================================================

'=================================================================
' Test Case ID: TC-PRE-NEG-001
' Test Name: Shared folder inaccessible when config points to invalid path
' Process: T#1 Normal
' Category: Prerequisite
' Priority: High
' Precondition: Config "SharedInputRoot" is overridden to invalid path
' Expected Result: ValidatePrerequisites returns False with clear failure reason
'=================================================================
Public Sub TC_PRE_NEG_001()
    Dim originalPath As String
    Dim failureReason As String
    Dim passed As Boolean

    On Error GoTo ErrorHandler

    ' Save original config value
    originalPath = GetConfigValue("SharedInputRoot")

    ' Override to an invalid path for negative test
    SetConfigValue "SharedInputRoot", "Z:\__NONEXISTENT_PATH_FOR_QA_TEST__"

    passed = ValidatePrerequisites(failureReason)

    ' Restore original config
    SetConfigValue "SharedInputRoot", originalPath

    ' In negative test, we EXPECT passed = False
    AssertFalse "TC-PRE-NEG-001", passed, PROCESS_T1, CATEGORY_PRE, "High", _
        "ValidatePrerequisites returns False when shared folder is inaccessible", _
        "ValidatePrerequisites returned True (expected failure)"

    Exit Sub

ErrorHandler:
    ' Restore config on error
    On Error Resume Next
    SetConfigValue "SharedInputRoot", originalPath
    On Error GoTo 0

    AssertError "TC-PRE-NEG-001", PROCESS_T1, CATEGORY_PRE, "High", _
        "ValidatePrerequisites returns False when shared folder is inaccessible", _
        Err.Description
End Sub

'=================================================================
' Test Case ID: TC-MKT-NEG-001
' Test Name: Market not closed before cutoff
' Process: T#1 Normal
' Category: Market
' Priority: High
' Precondition: TestData "MarketStatus" is set to non-closed value
' Expected Result: OpenSETAndCheckStatus returns False
'=================================================================
Public Sub TC_MKT_NEG_001()
    Dim driver As Object
    Dim marketStatus As String
    Dim failureReason As String
    Dim originalStatus As String
    Dim result As Boolean

    On Error GoTo ErrorHandler

    ' Save and override market status to simulate non-closed market
    originalStatus = ReadTestDataValue("MarketStatus", "Closed")
    SetTestDataValue "MarketStatus", "Open"

    Set driver = CreateWebDriver()
    result = OpenSETAndCheckStatus(driver, marketStatus, failureReason)

    ' Restore original test data
    SetTestDataValue "MarketStatus", originalStatus

    ' We EXPECT this to fail
    AssertFalse "TC-MKT-NEG-001", result, PROCESS_T1, CATEGORY_MARKET, "High", _
        "OpenSETAndCheckStatus returns False when market is not closed", _
        "OpenSETAndCheckStatus returned True (expected failure)"

    SafeQuitDriver driver
    Exit Sub

ErrorHandler:
    On Error Resume Next
    SetTestDataValue "MarketStatus", originalStatus
    SafeQuitDriver driver
    On Error GoTo 0

    AssertError "TC-MKT-NEG-001", PROCESS_T1, CATEGORY_MARKET, "High", _
        "OpenSETAndCheckStatus returns False when market is not closed", _
        Err.Description
End Sub

'=================================================================
' Test Case ID: TC-MKT-NEG-002
' Test Name: Stock price not found for non-existent symbol
' Process: T#1 Normal
' Category: Market
' Priority: High
' Precondition: SET website is reachable
' Expected Result: FetchClosingPriceFromSET returns False with failure reason
'=================================================================
Public Sub TC_MKT_NEG_002()
    Dim closingPrice As Double
    Dim failureReason As String
    Dim marketStatus As String
    Dim quoteUrl As String
    Dim result As Boolean
    Dim fakeSymbol As String

    On Error GoTo ErrorHandler

    fakeSymbol = "ZZZZNOTEXIST99"
    result = FetchClosingPriceFromSET(fakeSymbol, marketStatus, closingPrice, quoteUrl, failureReason)

    ' We EXPECT this to fail — symbol does not exist
    AssertFalse "TC-MKT-NEG-002", result, PROCESS_T1, CATEGORY_MARKET, "High", _
        "FetchClosingPriceFromSET returns False for non-existent symbol", _
        "FetchClosingPriceFromSET returned True for fake symbol '" & fakeSymbol & "'"

    If Not result Then
        AppendMarketDataResult "TC-MKT-NEG-002", fakeSymbol, "", "", quoteUrl, RESULT_PASS, _
            "Correctly failed: " & failureReason
    End If

    Exit Sub

ErrorHandler:
    AssertError "TC-MKT-NEG-002", PROCESS_T1, CATEGORY_MARKET, "High", _
        "FetchClosingPriceFromSET returns False for non-existent symbol", _
        Err.Description
End Sub

'=================================================================
' Test Case ID: TC-1P-NEG-001
' Test Name: 1P login fails after retries
' Process: T#1 Normal
' Category: 1P
' Priority: High
' Precondition: TestData "OnePLoginResult" is set to "Fail"
' Expected Result: Login1P returns False with failure reason
'=================================================================
Public Sub TC_1P_NEG_001()
    Dim driver As Object
    Dim failureReason As String
    Dim originalResult As String
    Dim result As Boolean
    Dim screenshotPath As String

    On Error GoTo ErrorHandler

    ' Save and override login result to simulate failure
    originalResult = ReadTestDataValue("OnePLoginResult", "Success")
    SetTestDataValue "OnePLoginResult", "Fail"

    Set driver = CreateWebDriver()
    result = Login1P(driver, failureReason)

    ' Restore original test data
    SetTestDataValue "OnePLoginResult", originalResult

    ' We EXPECT this to fail
    AssertFalse "TC-1P-NEG-001", result, PROCESS_T1, CATEGORY_ONEP, "High", _
        "Login1P returns False when login fails", _
        "Login1P returned True (expected failure)", "", driver

    SafeQuitDriver driver
    Exit Sub

ErrorHandler:
    On Error Resume Next
    SetTestDataValue "OnePLoginResult", originalResult
    SafeQuitDriver driver
    On Error GoTo 0

    AssertError "TC-1P-NEG-001", PROCESS_T1, CATEGORY_ONEP, "High", _
        "Login1P returns False when login fails", _
        Err.Description
End Sub

'=================================================================
' Test Case ID: TC-CAL-NEG-001
' Test Name: Calculation result file creation fails with invalid path
' Process: T#1 Normal
' Category: Calculation
' Priority: High
' Precondition: Config "LocalExecuteRoot" is overridden to invalid/read-only path
' Expected Result: CreateCalculationResultFile returns False
'=================================================================
Public Sub TC_CAL_NEG_001()
    Dim createdFilePath As String
    Dim failureReason As String
    Dim originalRoot As String
    Dim result As Boolean

    On Error GoTo ErrorHandler

    ' Save and override local execute root to invalid path
    originalRoot = GetConfigValue("LocalExecuteRoot", "")
    SetConfigValue "LocalExecuteRoot", "Z:\__NONEXISTENT_ROOT_FOR_QA_TEST__"

    result = CreateCalculationResultFile(createdFilePath, failureReason)

    ' Restore original config
    SetConfigValue "LocalExecuteRoot", originalRoot

    ' We EXPECT this to fail
    AssertFalse "TC-CAL-NEG-001", result, PROCESS_T1, CATEGORY_CALC, "High", _
        "CreateCalculationResultFile returns False with invalid path", _
        "CreateCalculationResultFile returned True (expected failure)"

    Exit Sub

ErrorHandler:
    On Error Resume Next
    SetConfigValue "LocalExecuteRoot", originalRoot
    On Error GoTo 0

    AssertError "TC-CAL-NEG-001", PROCESS_T1, CATEGORY_CALC, "High", _
        "CreateCalculationResultFile returns False with invalid path", _
        Err.Description
End Sub

'=================================================================
' Test Case ID: TC-LTR-NEG-001
' Test Name: Template file not found with non-existent filename
' Process: T#1 Normal
' Category: Letter
' Priority: Medium
' Precondition: Shared Input Master folder is accessible
' Expected Result: VerifyLetterTemplateExists returns False
'=================================================================
Public Sub TC_LTR_NEG_001()
    Dim templatePath As String
    Dim failureReason As String
    Dim result As Boolean
    Dim fakeTemplate As String

    On Error GoTo ErrorHandler

    fakeTemplate = "__NONEXISTENT_TEMPLATE_QA_TEST__.doc"
    result = VerifyLetterTemplateExists(fakeTemplate, templatePath, failureReason)

    ' We EXPECT this to fail — template does not exist
    AssertFalse "TC-LTR-NEG-001", result, PROCESS_T1, CATEGORY_LETTER, "Medium", _
        "VerifyLetterTemplateExists returns False for non-existent template", _
        "VerifyLetterTemplateExists returned True for fake template '" & fakeTemplate & "'"

    Exit Sub

ErrorHandler:
    AssertError "TC-LTR-NEG-001", PROCESS_T1, CATEGORY_LETTER, "Medium", _
        "VerifyLetterTemplateExists returns False for non-existent template", _
        Err.Description
End Sub

'=================================================================
' Helper: SetConfigValue — write/update a config key in Config sheet
' Used by negative tests to temporarily override config values
'=================================================================
Private Sub SetConfigValue(ByVal configKey As String, ByVal configValue As String)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_CONFIG)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    For rowIndex = 2 To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, 1).Value)) = configKey Then
            ws.Cells(rowIndex, 2).Value = configValue
            Exit Sub
        End If
    Next rowIndex

    ' Key doesn't exist — add it
    ws.Cells(lastRow + 1, 1).Value = configKey
    ws.Cells(lastRow + 1, 2).Value = configValue
End Sub

'=================================================================
' Helper: SetTestDataValue — write/update a test data key in TestData sheet
' Used by negative tests to temporarily override test data values
'=================================================================
Private Sub SetTestDataValue(ByVal keyName As String, ByVal keyValue As String)
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_TEST_DATA)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    For rowIndex = 2 To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, 1).Value)) = keyName Then
            ws.Cells(rowIndex, 2).Value = keyValue
            Exit Sub
        End If
    Next rowIndex

    ' Key doesn't exist — add it
    ws.Cells(lastRow + 1, 1).Value = keyName
    ws.Cells(lastRow + 1, 2).Value = keyValue
End Sub
