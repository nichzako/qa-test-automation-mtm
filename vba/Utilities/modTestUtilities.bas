Attribute VB_Name = "modTestUtilities"
Option Explicit

Public Sub InitializeTestWorkbook()
    EnsureSheetExists SHEET_CONFIG
    EnsureSheetExists SHEET_TEST_DATA
    EnsureSheetExists SHEET_TEST_RESULTS
    EnsureSheetExists SHEET_RUN_SUMMARY
    EnsureSheetExists SHEET_MARKET_DATA

    InitializeConfigSheet
    InitializeResultsSheet
    InitializeSummarySheet
    InitializeMarketDataSheet
End Sub

Public Sub EnsureSheetExists(ByVal sheetName As String)
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = sheetName
    End If
End Sub

Private Sub InitializeConfigSheet()
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets(SHEET_CONFIG)
    If Trim$(CStr(ws.Cells(1, 1).Value)) = "" Then
        ws.Cells(1, 1).Value = "Key"
        ws.Cells(1, 2).Value = "Value"
    End If
End Sub

Private Sub InitializeResultsSheet()
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets(SHEET_TEST_RESULTS)
    If Trim$(CStr(ws.Cells(1, 1).Value)) = "" Then
        ws.Cells(1, 1).Value = "Timestamp"
        ws.Cells(1, 2).Value = "TestCaseID"
        ws.Cells(1, 3).Value = "Process"
        ws.Cells(1, 4).Value = "Category"
        ws.Cells(1, 5).Value = "Priority"
        ws.Cells(1, 6).Value = "Result"
        ws.Cells(1, 7).Value = "ExpectedResult"
        ws.Cells(1, 8).Value = "ActualResult"
        ws.Cells(1, 9).Value = "Remark"
        ws.Cells(1, 10).Value = "MaskedEntity"
        ws.Cells(1, 11).Value = "ScreenshotPath"
        ws.Cells(1, 12).Value = "ExecutedBy"
    End If
End Sub

Private Sub InitializeSummarySheet()
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets(SHEET_RUN_SUMMARY)
    If Trim$(CStr(ws.Cells(1, 1).Value)) = "" Then
        ws.Cells(1, 1).Value = "Metric"
        ws.Cells(1, 2).Value = "Value"
        ws.Cells(2, 1).Value = "PassCount"
        ws.Cells(2, 2).Value = 0
        ws.Cells(3, 1).Value = "FailCount"
        ws.Cells(3, 2).Value = 0
        ws.Cells(4, 1).Value = "ErrorCount"
        ws.Cells(4, 2).Value = 0
        ws.Cells(5, 1).Value = "LastGeneratedAt"
        ws.Cells(5, 2).Value = ""
    End If
End Sub

Private Sub InitializeMarketDataSheet()
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets(SHEET_MARKET_DATA)
    If Trim$(CStr(ws.Cells(1, 1).Value)) = "" Then
        ws.Cells(1, 1).Value = "Timestamp"
        ws.Cells(1, 2).Value = "TestCaseID"
        ws.Cells(1, 3).Value = "Symbol"
        ws.Cells(1, 4).Value = "MarketStatus"
        ws.Cells(1, 5).Value = "ClosingPrice"
        ws.Cells(1, 6).Value = "QuoteUrl"
        ws.Cells(1, 7).Value = "Result"
        ws.Cells(1, 8).Value = "Remark"
    End If
End Sub

Public Sub LogTestResult( _
    ByVal testCaseID As String, _
    ByVal processName As String, _
    ByVal categoryName As String, _
    ByVal priorityName As String, _
    ByVal expectedResult As String, _
    ByVal actualResult As String, _
    ByVal resultStatus As String, _
    Optional ByVal remark As String = "", _
    Optional ByVal maskedEntity As String = "", _
    Optional ByVal screenshotPath As String = "" _
)
    Dim ws As Worksheet
    Dim nextRow As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_TEST_RESULTS)
    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(nextRow, 1).Value = Now
    ws.Cells(nextRow, 2).Value = testCaseID
    ws.Cells(nextRow, 3).Value = processName
    ws.Cells(nextRow, 4).Value = categoryName
    ws.Cells(nextRow, 5).Value = priorityName
    ws.Cells(nextRow, 6).Value = resultStatus
    ws.Cells(nextRow, 7).Value = expectedResult
    ws.Cells(nextRow, 8).Value = actualResult
    ws.Cells(nextRow, 9).Value = MaskSensitiveText(remark)
    ws.Cells(nextRow, 10).Value = MaskSensitiveText(maskedEntity)
    ws.Cells(nextRow, 11).Value = screenshotPath
    ws.Cells(nextRow, 12).Value = Environ$("Username")
End Sub

Public Function MaskSensitiveText(ByVal rawValue As String) As String
    If Len(Trim$(rawValue)) = 0 Then
        MaskSensitiveText = ""
    ElseIf Len(rawValue) <= 4 Then
        MaskSensitiveText = CONFIDENTIAL_MASK
    Else
        MaskSensitiveText = Left$(rawValue, 2) & CONFIDENTIAL_MASK & Right$(rawValue, 2)
    End If
End Function

Public Function ReadExcelValue(ByVal filePath As String, ByVal sheetName As String, ByVal rowIndex As Long, ByVal columnIndex As Long) As Variant
    Dim targetWorkbook As Workbook
    Dim targetValue As Variant
    Dim shouldClose As Boolean

    shouldClose = False
    On Error GoTo CleanFail

    Set targetWorkbook = Workbooks.Open(filePath, ReadOnly:=True)
    shouldClose = True
    targetValue = targetWorkbook.Worksheets(sheetName).Cells(rowIndex, columnIndex).Value

    If shouldClose Then targetWorkbook.Close SaveChanges:=False
    ReadExcelValue = targetValue
    Exit Function

CleanFail:
    If shouldClose Then targetWorkbook.Close SaveChanges:=False
    ReadExcelValue = Empty
End Function

Public Function WaitForElement(ByVal driver As Object, ByVal locator As String, Optional ByVal timeoutSeconds As Long = 30) As Boolean
    Dim startTime As Date
    Dim foundEl As Object
    Dim lastErr As Long
    Dim lastDesc As String

    startTime = Now
    Do While DateDiff("s", startTime, Now) < timeoutSeconds
        Set foundEl = Nothing
        On Error Resume Next
        Set foundEl = driver.FindElementByCss(locator)
        lastErr = Err.Number
        lastDesc = Err.Description
        Err.Clear
        On Error GoTo 0

        If Not foundEl Is Nothing Then
            WaitForElement = True
            Exit Function
        End If

        ' If error is NOT element-not-found (e.g. session expired, driver crash)
        ' exit loop immediately to avoid infinite waiting
        If lastErr <> 0 And lastErr <> 7 Then
            Debug.Print "[WaitForElement] Fatal error #" & lastErr & ": " & lastDesc & " — aborting wait"
            Exit Do
        End If

        DoEvents
        Application.Wait Now + TimeSerial(0, 0, 1)
    Loop

    WaitForElement = False
End Function

Public Function CreateWebDriver() As Object
    Dim browserName As String
    Dim driver As Object

    browserName = LCase$(GetConfigValue("Browser", "chrome"))

    Set driver = CreateObject("SeleniumVBA.WebDriver")

    Select Case browserName
        Case "chrome"
            driver.StartChrome
        Case "edge"
            driver.StartEdge
        Case "firefox"
            driver.StartFirefox
        Case Else
            ' Log warning about unsupported browser, fallback to Chrome
            Debug.Print "[CreateWebDriver] WARNING: Unsupported browser '" & browserName & "', falling back to Chrome"
            LogTestResult "SYS-BROWSER", "System", "Config", "Medium", _
                "Browser=" & browserName, "Falling back to Chrome", RESULT_PASS, _
                "Unsupported browser '" & browserName & "', using Chrome as fallback"
            driver.StartChrome
    End Select

    driver.OpenBrowser

    Set CreateWebDriver = driver
End Function

Public Function ExecuteScriptText(ByVal driver As Object, ByVal scriptText As String) As String
    Dim lastErr As Long
    Dim lastDesc As String

    On Error Resume Next
    ExecuteScriptText = CStr(driver.ExecuteScript(scriptText))
    lastErr = Err.Number
    lastDesc = Err.Description
    Err.Clear
    On Error GoTo 0

    If lastErr <> 0 Then
        Debug.Print "[ExecuteScriptText] Error #" & lastErr & ": " & lastDesc
        ExecuteScriptText = ""
    End If
End Function

Public Function WaitForScriptValue(ByVal driver As Object, ByVal scriptText As String, Optional ByVal timeoutSeconds As Long = 30) As String
    Dim startTime As Date
    Dim currentValue As String

    startTime = Now
    Do While DateDiff("s", startTime, Now) < timeoutSeconds
        currentValue = ExecuteScriptText(driver, scriptText)
        If Len(Trim$(currentValue)) > 0 Then
            WaitForScriptValue = currentValue
            Exit Function
        End If

        DoEvents
        Application.Wait Now + TimeSerial(0, 0, 1)
    Loop
End Function

Public Sub SafeQuitDriver(ByRef driver As Object)
    On Error Resume Next
    If Not driver Is Nothing Then driver.Quit
    Set driver = Nothing
    On Error GoTo 0
End Sub

Public Function CaptureScreenshot(ByVal driver As Object, ByVal testCaseID As String) As String
    Dim screenshotFolder As String
    Dim screenshotPath As String

    screenshotFolder = GetScreenshotFolder()
    EnsureFolderExists screenshotFolder
    screenshotPath = BuildPath(screenshotFolder, testCaseID & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".png")

    On Error Resume Next
    driver.TakeScreenshot.SaveAs screenshotPath
    On Error GoTo 0

    CaptureScreenshot = screenshotPath
End Function

Public Sub AppendMarketDataResult( _
    ByVal testCaseID As String, _
    ByVal symbol As String, _
    ByVal marketStatus As String, _
    ByVal closingPrice As Variant, _
    ByVal quoteUrl As String, _
    ByVal resultStatus As String, _
    Optional ByVal remark As String = "" _
)
    Dim ws As Worksheet
    Dim nextRow As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_MARKET_DATA)
    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(nextRow, 1).Value = Now
    ws.Cells(nextRow, 2).Value = testCaseID
    ws.Cells(nextRow, 3).Value = UCase$(Trim$(symbol))
    ws.Cells(nextRow, 4).Value = marketStatus
    If IsNumeric(closingPrice) Then
        ws.Cells(nextRow, 5).Value = CDbl(closingPrice)
    Else
        ws.Cells(nextRow, 5).Value = closingPrice
    End If
    ws.Cells(nextRow, 6).Value = quoteUrl
    ws.Cells(nextRow, 7).Value = resultStatus
    ws.Cells(nextRow, 8).Value = remark
End Sub

Public Function RegexExtract(ByVal inputText As String, ByVal pattern As String, Optional ByVal subMatchIndex As Long = 0) As String
    Dim regex As Object
    Dim matches As Object

    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = False
    regex.IgnoreCase = True
    regex.MultiLine = True
    regex.Pattern = pattern

    If regex.Test(inputText) Then
        Set matches = regex.Execute(inputText)
        RegexExtract = matches(0).SubMatches(subMatchIndex)
    End If
End Function

Public Sub EnsureFolderExists(ByVal folderPath As String)
    Dim fso As Object
    Dim parentPath As String

    Set fso = CreateObject("Scripting.FileSystemObject")

    If fso.FolderExists(folderPath) Then Exit Sub

    ' Recursive: create parent folders first if they don't exist
    parentPath = fso.GetParentFolderName(folderPath)
    If Len(parentPath) > 0 And Not fso.FolderExists(parentPath) Then
        EnsureFolderExists parentPath
    End If

    ' Now create this folder (parent is guaranteed to exist)
    fso.CreateFolder folderPath
End Sub

Public Function FileExists(ByVal filePath As String) As Boolean
    FileExists = (Len(Dir$(filePath, vbNormal)) > 0)
End Function

Public Function FolderExists(ByVal folderPath As String) As Boolean
    FolderExists = (Len(Dir$(folderPath, vbDirectory)) > 0)
End Function

Public Function VerifyEmailSent( _
    ByVal subjectLine As String, _
    ByVal recipientAddress As String, _
    Optional ByVal sinceDate As Date = 0 _
) As Boolean
    Dim outlookApp As Object
    Dim nameSpace As Object
    Dim sentFolder As Object
    Dim allItems As Object
    Dim filteredItems As Object
    Dim item As Object
    Dim dateFilter As String

    On Error GoTo CleanFail

    ' Default to today 00:00 to prevent false positives from old emails
    If sinceDate = 0 Then sinceDate = Date

    Set outlookApp = GetObject(, "Outlook.Application")
    Set nameSpace = outlookApp.GetNamespace("MAPI")
    Set sentFolder = nameSpace.GetDefaultFolder(5)
    Set allItems = sentFolder.Items

    ' Use Restrict filter instead of scanning all emails — much better performance
    dateFilter = "[SentOn] >= '" & Format$(sinceDate, "mm/dd/yyyy hh:nn AM/PM") & "'"
    Set filteredItems = allItems.Restrict(dateFilter)
    filteredItems.Sort "[SentOn]", True

    For Each item In filteredItems
        If InStr(1, item.Subject, subjectLine, vbTextCompare) > 0 Then
            If InStr(1, item.To, recipientAddress, vbTextCompare) > 0 Then
                VerifyEmailSent = True
                Exit Function
            End If
        End If
    Next item

CleanFail:
End Function

Public Function RetryAction(ByVal actionName As String, ByVal maxRetries As Long, ByRef worker As Object) As Boolean
    Dim attempt As Long
    Dim lastErr As Long
    Dim lastDesc As String

    ' Validate actionName is not empty
    If Len(Trim$(actionName)) = 0 Then
        Debug.Print "[RetryAction] ERROR: actionName is empty — skipping retry"
        Exit Function
    End If

    For attempt = 1 To maxRetries
        Debug.Print "[RetryAction] Attempt " & attempt & "/" & maxRetries & " for '" & actionName & "'"

        On Error Resume Next
        worker.Run actionName
        lastErr = Err.Number
        lastDesc = Err.Description
        Err.Clear
        On Error GoTo 0

        If lastErr = 0 Then
            Debug.Print "[RetryAction] '" & actionName & "' succeeded on attempt " & attempt
            RetryAction = True
            Exit Function
        Else
            Debug.Print "[RetryAction] Attempt " & attempt & " failed — Error #" & lastErr & ": " & lastDesc
        End If
    Next attempt

    ' All retries exhausted
    Debug.Print "[RetryAction] '" & actionName & "' FAILED after " & maxRetries & " attempts. Last error: " & lastDesc
End Function

Public Function BuildErrorEmailSubject(ByVal errorDescription As String) As String
    BuildErrorEmailSubject = "Confidential : (RPA-MTM) " & errorDescription
End Function
