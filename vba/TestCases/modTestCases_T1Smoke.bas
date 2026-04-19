Attribute VB_Name = "modTestCases_T1Smoke"
Option Explicit

'=================================================================
' Test Case ID: TC-PRE-001
' Test Name: Shared folder accessibility check
' Process: T#1 Normal
' Category: Prerequisite
' Priority: High
' Precondition: Config sheet has SharedInputRoot
' Expected Result: shared input folder is accessible
'=================================================================
Public Sub TC_PRE_001()
    Dim failureReason As String
    Dim passed As Boolean

    On Error GoTo ErrorHandler
    passed = ValidatePrerequisites(failureReason)

    If passed Then
        LogTestResult "TC-PRE-001", PROCESS_T1, CATEGORY_PRE, "High", "Shared input folder is accessible", "Shared input folder is accessible", RESULT_PASS
    Else
        LogTestResult "TC-PRE-001", PROCESS_T1, CATEGORY_PRE, "High", "Shared input folder is accessible", failureReason, RESULT_FAIL, failureReason
    End If
    Exit Sub

ErrorHandler:
    LogTestResult "TC-PRE-001", PROCESS_T1, CATEGORY_PRE, "High", "Shared input folder is accessible", Err.Description, RESULT_ERROR, Err.Description
End Sub

'=================================================================
' Test Case ID: TC-PRE-002
' Test Name: Customer Master file existence verification
' Process: T#1 Normal
' Category: Prerequisite
' Priority: High
' Precondition: Shared input folder is reachable
' Expected Result: Customer Master file exists
'=================================================================
Public Sub TC_PRE_002()
    Dim customerMasterPath As String
    Dim actualResult As String

    On Error GoTo ErrorHandler
    customerMasterPath = GetCustomerMasterPath()

    If FileExists(customerMasterPath) Then
        actualResult = "Found Customer Master file"
        LogTestResult "TC-PRE-002", PROCESS_T1, CATEGORY_PRE, "High", "Customer Master file exists", actualResult, RESULT_PASS, "", customerMasterPath
    Else
        actualResult = "Customer Master file is missing"
        LogTestResult "TC-PRE-002", PROCESS_T1, CATEGORY_PRE, "High", "Customer Master file exists", actualResult, RESULT_FAIL, actualResult, customerMasterPath
    End If
    Exit Sub

ErrorHandler:
    LogTestResult "TC-PRE-002", PROCESS_T1, CATEGORY_PRE, "High", "Customer Master file exists", Err.Description, RESULT_ERROR, Err.Description
End Sub

'=================================================================
' Test Case ID: TC-MKT-001
' Test Name: SET market status check — verify market is Closed/OffHour
' Process: T#1 Normal
' Category: Market
' Priority: High
' Precondition: SET website is reachable, Config has SETMarketUrl
' Expected Result: Market status is Closed or OffHour
'=================================================================
Public Sub TC_MKT_001()
    Dim driver As Object
    Dim marketStatus As String
    Dim failureReason As String
    Dim screenshotPath As String

    On Error GoTo ErrorHandler

    Set driver = CreateWebDriver()

    If OpenSETAndCheckStatus(driver, marketStatus, failureReason) Then
        LogTestResult "TC-MKT-001", PROCESS_T1, CATEGORY_MARKET, "High", _
            "Market status is Closed or OffHour", "Status=" & marketStatus, RESULT_PASS
    Else
        screenshotPath = CaptureScreenshot(driver, "TC-MKT-001")
        LogTestResult "TC-MKT-001", PROCESS_T1, CATEGORY_MARKET, "High", _
            "Market status is Closed or OffHour", failureReason, RESULT_FAIL, failureReason, "", screenshotPath
    End If

    SafeQuitDriver driver
    Exit Sub

ErrorHandler:
    screenshotPath = CaptureScreenshot(driver, "TC-MKT-001")
    LogTestResult "TC-MKT-001", PROCESS_T1, CATEGORY_MARKET, "High", _
        "Market status is Closed or OffHour", Err.Description, RESULT_ERROR, Err.Description, "", screenshotPath
    SafeQuitDriver driver
End Sub

'=================================================================
' Test Case ID: TC-MKT-002
' Test Name: SET closing price retrieval - market smoke 1
' Process: T#1 Normal
' Category: Market
' Priority: High
' Precondition: SET website is reachable and the symbol exists
' Expected Result: closing price is retrieved and saved to Excel
'=================================================================
Public Sub TC_MKT_002()
    RunClosingPriceSmokeCase "TC-MKT-002", ReadTestDataValue("TC-MKT-002.Symbol", "AWC")
End Sub

'=================================================================
' Test Case ID: TC-MKT-003
' Test Name: SET closing price retrieval - market smoke 2
' Process: T#1 Normal
' Category: Market
' Priority: High
' Precondition: SET website is reachable and the symbol exists
' Expected Result: closing price is retrieved and saved to Excel
'=================================================================
Public Sub TC_MKT_003()
    RunClosingPriceSmokeCase "TC-MKT-003", ReadTestDataValue("TC-MKT-003.Symbol", "ADVANC")
End Sub

'=================================================================
' Test Case ID: TC-MKT-004
' Test Name: SET closing price retrieval - market smoke 3
' Process: T#1 Normal
' Category: Market
' Priority: High
' Precondition: SET website is reachable and the symbol exists
' Expected Result: closing price is retrieved and saved to Excel
'=================================================================
Public Sub TC_MKT_004()
    RunClosingPriceSmokeCase "TC-MKT-004", ReadTestDataValue("TC-MKT-004.Symbol", "PTT")
End Sub

'=================================================================
' Test Case ID: TC-MKT-005
' Test Name: SET closing price retrieval - market smoke 4
' Process: T#1 Normal
' Category: Market
' Priority: High
' Precondition: SET website is reachable and the symbol exists
' Expected Result: closing price is retrieved and saved to Excel
'=================================================================
Public Sub TC_MKT_005()
    RunClosingPriceSmokeCase "TC-MKT-005", ReadTestDataValue("TC-MKT-005.Symbol", "SCB")
End Sub

'=================================================================
' Test Case ID: TC-MKT-006
' Test Name: SET closing price retrieval - market smoke 5
' Process: T#1 Normal
' Category: Market
' Priority: High
' Precondition: SET website is reachable and the symbol exists
' Expected Result: closing price is retrieved and saved to Excel
'=================================================================
Public Sub TC_MKT_006()
    RunClosingPriceSmokeCase "TC-MKT-006", ReadTestDataValue("TC-MKT-006.Symbol", "CPALL")
End Sub

Private Sub RunClosingPriceSmokeCase(ByVal testCaseID As String, ByVal symbol As String)
    Dim closingPrice As Double
    Dim failureReason As String
    Dim marketStatus As String
    Dim quoteUrl As String

    On Error GoTo ErrorHandler

    If FetchClosingPriceFromSET(symbol, marketStatus, closingPrice, quoteUrl, failureReason) Then
        AppendMarketDataResult testCaseID, symbol, marketStatus, closingPrice, quoteUrl, RESULT_PASS, ""
        LogTestResult testCaseID, PROCESS_T1, CATEGORY_MARKET, "High", "SET closing price is retrieved and saved", "Status=" & marketStatus & ", Close=" & CStr(closingPrice), RESULT_PASS, "", symbol
    Else
        AppendMarketDataResult testCaseID, symbol, "", "", quoteUrl, RESULT_FAIL, failureReason
        LogTestResult testCaseID, PROCESS_T1, CATEGORY_MARKET, "High", "SET closing price is retrieved and saved", failureReason, RESULT_FAIL, failureReason, symbol
    End If
    Exit Sub

ErrorHandler:
    AppendMarketDataResult testCaseID, symbol, "", "", quoteUrl, RESULT_ERROR, Err.Description
    LogTestResult testCaseID, PROCESS_T1, CATEGORY_MARKET, "High", "SET closing price is retrieved and saved", Err.Description, RESULT_ERROR, Err.Description, symbol
End Sub

'=================================================================
' Test Case ID: TC-1P-001
' Test Name: 1P login success
' Process: T#1 Normal
' Category: 1P
' Priority: High
' Precondition: OnePLoginUrl is configured
' Expected Result: 1P login succeeds
'=================================================================
Public Sub TC_1P_001()
    Dim driver As Object
    Dim failureReason As String
    Dim screenshotPath As String

    On Error GoTo ErrorHandler
    Set driver = CreateWebDriver()

    If Login1P(driver, failureReason) Then
        LogTestResult "TC-1P-001", PROCESS_T1, CATEGORY_ONEP, "High", "1P login succeeds", "1P login succeeds", RESULT_PASS
    Else
        screenshotPath = CaptureScreenshot(driver, "TC-1P-001")
        LogTestResult "TC-1P-001", PROCESS_T1, CATEGORY_ONEP, "High", "1P login succeeds", failureReason, RESULT_FAIL, failureReason, "", screenshotPath
    End If

    SafeQuitDriver driver
    Exit Sub

ErrorHandler:
    screenshotPath = CaptureScreenshot(driver, "TC-1P-001")
    LogTestResult "TC-1P-001", PROCESS_T1, CATEGORY_ONEP, "High", "1P login succeeds", Err.Description, RESULT_ERROR, Err.Description, "", screenshotPath
    SafeQuitDriver driver
End Sub

'=================================================================
' Test Case ID: TC-CAL-001
' Test Name: Calculation Result file creation with correct naming pattern
' Process: T#1 Normal
' Category: Calculation
' Priority: High
' Precondition: LocalExecuteRoot is configured and writable
' Expected Result: Calculation Result file is created
'=================================================================
Public Sub TC_CAL_001()
    Dim createdFilePath As String
    Dim failureReason As String

    On Error GoTo ErrorHandler
    If CreateCalculationResultFile(createdFilePath, failureReason) Then
        LogTestResult "TC-CAL-001", PROCESS_T1, CATEGORY_CALC, "High", "Calculation Result file is created", createdFilePath, RESULT_PASS, "", createdFilePath
    Else
        LogTestResult "TC-CAL-001", PROCESS_T1, CATEGORY_CALC, "High", "Calculation Result file is created", failureReason, RESULT_FAIL, failureReason
    End If
    Exit Sub

ErrorHandler:
    LogTestResult "TC-CAL-001", PROCESS_T1, CATEGORY_CALC, "High", "Calculation Result file is created", Err.Description, RESULT_ERROR, Err.Description
End Sub

'=================================================================
' Test Case ID: TC-LTR-001
' Test Name: Template file found
' Process: T#1 Normal
' Category: Letter
' Priority: Medium
' Precondition: Shared Input Master folder contains template
' Expected Result: template file exists
'=================================================================
Public Sub TC_LTR_001()
    Dim templateName As String
    Dim templatePath As String
    Dim failureReason As String

    On Error GoTo ErrorHandler
    templateName = ReadTestDataValue("SmokeTemplateName", "Customer_Share_LTV_with sig.doc")

    If VerifyLetterTemplateExists(templateName, templatePath, failureReason) Then
        LogTestResult "TC-LTR-001", PROCESS_T1, CATEGORY_LETTER, "Medium", "Template file exists", templatePath, RESULT_PASS, "", templateName
    Else
        LogTestResult "TC-LTR-001", PROCESS_T1, CATEGORY_LETTER, "Medium", "Template file exists", failureReason, RESULT_FAIL, failureReason, templateName
    End If
    Exit Sub

ErrorHandler:
    LogTestResult "TC-LTR-001", PROCESS_T1, CATEGORY_LETTER, "Medium", "Template file exists", Err.Description, RESULT_ERROR, Err.Description, templateName
End Sub
