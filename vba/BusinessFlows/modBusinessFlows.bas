Attribute VB_Name = "modBusinessFlows"
Option Explicit

Public Function ValidatePrerequisites(ByRef failureReason As String) As Boolean
    Dim sharedInputRoot As String
    Dim customerMasterPath As String

    sharedInputRoot = GetConfigValue("SharedInputRoot")
    customerMasterPath = GetCustomerMasterPath()

    If Len(sharedInputRoot) = 0 Then
        failureReason = "SharedInputRoot config is missing"
        Exit Function
    End If

    If Not FolderExists(sharedInputRoot) Then
        failureReason = "Shared input folder is not accessible"
        Exit Function
    End If

    If Not FileExists(customerMasterPath) Then
        failureReason = "Customer Master file is missing"
        Exit Function
    End If

    If LCase$(Right$(customerMasterPath, 5)) <> ".xlsx" Then
        failureReason = "Customer Master file extension is invalid"
        Exit Function
    End If

    ValidatePrerequisites = True
End Function

Public Function OpenSETAndCheckStatus(ByRef driver As Object, ByRef marketStatus As String, ByRef failureReason As String) As Boolean
    Dim targetUrl As String

    targetUrl = GetConfigValue("SETMarketUrl")
    If Len(targetUrl) = 0 Then
        failureReason = "SETMarketUrl config is missing"
        Exit Function
    End If

    driver.Get targetUrl
    marketStatus = ReadTestDataValue("MarketStatus", "Closed")

    If marketStatus = "Closed" Or marketStatus = "OffHour" Then
        OpenSETAndCheckStatus = True
    Else
        failureReason = "Market status is not Closed/OffHour"
    End If
End Function

Public Function FetchClosingPrice(ByVal shareName As String, ByRef closingPrice As Double, ByRef failureReason As String) As Boolean
    Dim rawValue As String

    rawValue = ReadTestDataValue("ClosingPrice_" & shareName, "")
    If Len(rawValue) = 0 Then
        failureReason = "Closing price not found for share"
        Exit Function
    End If

    If Not IsNumeric(rawValue) Then
        failureReason = "Closing price is not numeric"
        Exit Function
    End If

    closingPrice = CDbl(rawValue)
    FetchClosingPrice = True
End Function

Public Function BuildSETQuoteUrl(ByVal symbol As String) As String
    Dim baseUrl As String
    Dim trimmedSymbol As String

    trimmedSymbol = UCase$(Trim$(symbol))
    baseUrl = ReadTestDataValue("SETQuoteBaseUrl", GetConfigValue("SETQuoteBaseUrl", "https://www.set.or.th/en/market/product/stock/quote/"))

    If Right$(baseUrl, 1) <> "/" Then
        baseUrl = baseUrl & "/"
    End If

    BuildSETQuoteUrl = baseUrl & trimmedSymbol & "/price"
End Function

Public Function FetchClosingPriceFromSET(ByVal symbol As String, ByRef marketStatus As String, ByRef closingPrice As Double, ByRef quoteUrl As String, ByRef failureReason As String) As Boolean
    Dim driver As Object
    Dim jsonPayload As String
    Dim priorValue As String
    Dim statusValue As String

    On Error GoTo HandleFail

    quoteUrl = BuildSETQuoteUrl(symbol)
    Set driver = CreateWebDriver()
    driver.NavigateTo quoteUrl

    jsonPayload = WaitForScriptValue(driver, "return (window.__NUXT__ && window.__NUXT__.state && window.__NUXT__.state.quote && window.__NUXT__.state.quote.info) ? JSON.stringify(window.__NUXT__.state.quote.info) : '';", 30)
    If Len(jsonPayload) = 0 Then
        failureReason = "Quote payload not available from SET page"
        GoTo CleanExit
    End If

    statusValue = RegexExtract(jsonPayload, """marketStatus"":""([^""]*)""")
    priorValue = RegexExtract(jsonPayload, """prior"":(-?\d+(?:\.\d+)?)")

    If Len(statusValue) = 0 Then
        failureReason = "Market status not found in SET payload"
        GoTo CleanExit
    End If

    If Len(priorValue) = 0 Or Not IsNumeric(priorValue) Then
        failureReason = "Closing price not found in SET payload"
        GoTo CleanExit
    End If

    marketStatus = statusValue
    closingPrice = CDbl(priorValue)
    FetchClosingPriceFromSET = True

CleanExit:
    SafeQuitDriver driver
    Exit Function

HandleFail:
    failureReason = Err.Description
    Resume CleanExit
End Function

Public Function Login1P(ByRef driver As Object, ByRef failureReason As String) As Boolean
    Dim targetUrl As String
    Dim configuredResult As String

    targetUrl = GetConfigValue("OnePLoginUrl")
    If Len(targetUrl) = 0 Then
        failureReason = "OnePLoginUrl config is missing"
        Exit Function
    End If

    driver.Get targetUrl
    configuredResult = ReadTestDataValue("OnePLoginResult", "Success")
    If LCase$(configuredResult) = "success" Then
        Login1P = True
    Else
        failureReason = "1P login failed after retries"
    End If
End Function

Public Function CreateCalculationResultFile(ByRef createdFilePath As String, ByRef failureReason As String) As Boolean
    Dim executeRoot As String
    Dim resultFolder As String
    Dim fileName As String
    Dim wb As Workbook
    Dim ws As Worksheet

    executeRoot = GetConfigValue("LocalExecuteRoot", ThisWorkbook.Path)
    resultFolder = BuildPath(executeRoot, "Calculation Result")
    EnsureFolderExists resultFolder

    fileName = "Calculation_Result_" & Format$(Now, "yyyymmdd hhnn") & ".xlsx"
    createdFilePath = BuildPath(resultFolder, fileName)

    On Error GoTo HandleFail
    Set wb = Application.Workbooks.Add
    Set ws = wb.Worksheets(1)
    ws.Name = "CalculationResult"
    ws.Cells(1, 1).Value = "No"
    ws.Cells(1, 2).Value = "Customer Name"
    ws.Cells(1, 3).Value = "Customer Short Name"
    ws.Cells(1, 4).Value = "Fac Type"
    ws.Cells(1, 5).Value = "Share Name"
    ws.Cells(1, 6).Value = "SCR or LTV"
    ws.Cells(1, 7).Value = "Closing Price"
    ws.Cells(1, 8).Value = "Principal Outstanding"
    ws.Cells(1, 9).Value = "Per Day Accrual Interest"
    ws.Cells(1, 10).Value = "Accrued Interest"
    ws.Cells(1, 11).Value = "Daily SCR/LTV"
    ws.Cells(1, 12).Value = "Result"
    ws.Cells(1, 13).Value = "Remark"
    wb.SaveAs createdFilePath
    wb.Close SaveChanges:=False

    CreateCalculationResultFile = True
    Exit Function

HandleFail:
    failureReason = "Unable to create Calculation Result file"
    On Error Resume Next
    wb.Close SaveChanges:=False
End Function

Public Function VerifyLetterTemplateExists(ByVal templateFileName As String, ByRef fullTemplatePath As String, ByRef failureReason As String) As Boolean
    Dim masterFolder As String

    masterFolder = BuildPath(GetConfigValue("SharedInputRoot"), "Master")
    fullTemplatePath = BuildPath(masterFolder, templateFileName)

    If Not FileExists(fullTemplatePath) Then
        failureReason = "Template file not found"
        Exit Function
    End If

    VerifyLetterTemplateExists = True
End Function

Public Function ReadTestDataValue(ByVal keyName As String, Optional ByVal defaultValue As String = "") As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    On Error GoTo ReturnDefault
    Set ws = ThisWorkbook.Worksheets(SHEET_TEST_DATA)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    For rowIndex = 2 To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, 1).Value)) = keyName Then
            ReadTestDataValue = Trim$(CStr(ws.Cells(rowIndex, 2).Value))
            Exit Function
        End If
    Next rowIndex

ReturnDefault:
    ReadTestDataValue = defaultValue
End Function
