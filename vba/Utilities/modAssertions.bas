Attribute VB_Name = "modAssertions"
Option Explicit

'=================================================================
' Module: modAssertions
' Purpose: Assertion framework helpers to reduce boilerplate in
'          test cases. Each assertion auto-logs PASS/FAIL via
'          the centralized LogTestResult routine.
'
' Created as part of QA Review refactor (ข้อ 3)
' All assertions are backward compatible with existing LogTestResult
'=================================================================

Public Sub AssertTrue( _
    ByVal testCaseID As String, _
    ByVal condition As Boolean, _
    ByVal processName As String, _
    ByVal categoryName As String, _
    ByVal priorityName As String, _
    ByVal expected As String, _
    Optional ByVal actualOnFail As String = "", _
    Optional ByVal maskedEntity As String = "", _
    Optional ByVal screenshotDriver As Object = Nothing _
)
    Dim screenshotPath As String

    If condition Then
        LogTestResult testCaseID, processName, categoryName, priorityName, _
            expected, expected, RESULT_PASS, "", maskedEntity
    Else
        If actualOnFail = "" Then actualOnFail = "Condition is False"
        If Not screenshotDriver Is Nothing Then
            screenshotPath = CaptureScreenshot(screenshotDriver, testCaseID)
        End If
        LogTestResult testCaseID, processName, categoryName, priorityName, _
            expected, actualOnFail, RESULT_FAIL, actualOnFail, maskedEntity, screenshotPath
    End If
End Sub

Public Sub AssertFalse( _
    ByVal testCaseID As String, _
    ByVal condition As Boolean, _
    ByVal processName As String, _
    ByVal categoryName As String, _
    ByVal priorityName As String, _
    ByVal expected As String, _
    Optional ByVal actualOnFail As String = "", _
    Optional ByVal maskedEntity As String = "", _
    Optional ByVal screenshotDriver As Object = Nothing _
)
    ' AssertFalse is simply AssertTrue with inverted condition
    If actualOnFail = "" Then actualOnFail = "Condition is True (expected False)"
    AssertTrue testCaseID, Not condition, processName, categoryName, priorityName, _
        expected, actualOnFail, maskedEntity, screenshotDriver
End Sub

Public Sub AssertEquals( _
    ByVal testCaseID As String, _
    ByVal expectedValue As Variant, _
    ByVal actualValue As Variant, _
    ByVal processName As String, _
    ByVal categoryName As String, _
    ByVal priorityName As String, _
    Optional ByVal description As String = "", _
    Optional ByVal maskedEntity As String = "", _
    Optional ByVal screenshotDriver As Object = Nothing _
)
    Dim expectedStr As String
    Dim actualStr As String
    Dim screenshotPath As String

    expectedStr = CStr(expectedValue)
    actualStr = CStr(actualValue)

    If description = "" Then description = "Expected=" & expectedStr

    If CStr(expectedValue) = CStr(actualValue) Then
        LogTestResult testCaseID, processName, categoryName, priorityName, _
            description, "Actual=" & actualStr, RESULT_PASS, "", maskedEntity
    Else
        If Not screenshotDriver Is Nothing Then
            screenshotPath = CaptureScreenshot(screenshotDriver, testCaseID)
        End If
        LogTestResult testCaseID, processName, categoryName, priorityName, _
            description, "Actual=" & actualStr & " (expected " & expectedStr & ")", _
            RESULT_FAIL, "Mismatch: expected '" & expectedStr & "' but got '" & actualStr & "'", _
            maskedEntity, screenshotPath
    End If
End Sub

Public Sub AssertFileExists( _
    ByVal testCaseID As String, _
    ByVal filePath As String, _
    ByVal processName As String, _
    ByVal categoryName As String, _
    ByVal priorityName As String, _
    Optional ByVal maskedEntity As String = "" _
)
    If FileExists(filePath) Then
        LogTestResult testCaseID, processName, categoryName, priorityName, _
            "File exists", "File found: " & filePath, RESULT_PASS, "", maskedEntity
    Else
        LogTestResult testCaseID, processName, categoryName, priorityName, _
            "File exists", "File not found: " & filePath, RESULT_FAIL, _
            "File not found: " & filePath, maskedEntity
    End If
End Sub

Public Sub AssertFolderExists( _
    ByVal testCaseID As String, _
    ByVal folderPath As String, _
    ByVal processName As String, _
    ByVal categoryName As String, _
    ByVal priorityName As String, _
    Optional ByVal maskedEntity As String = "" _
)
    If FolderExists(folderPath) Then
        LogTestResult testCaseID, processName, categoryName, priorityName, _
            "Folder exists", "Folder found: " & folderPath, RESULT_PASS, "", maskedEntity
    Else
        LogTestResult testCaseID, processName, categoryName, priorityName, _
            "Folder exists", "Folder not found: " & folderPath, RESULT_FAIL, _
            "Folder not found: " & folderPath, maskedEntity
    End If
End Sub

Public Sub AssertError( _
    ByVal testCaseID As String, _
    ByVal processName As String, _
    ByVal categoryName As String, _
    ByVal priorityName As String, _
    ByVal expected As String, _
    ByVal errorDescription As String, _
    Optional ByVal maskedEntity As String = "", _
    Optional ByVal screenshotDriver As Object = Nothing _
)
    ' Helper specifically for ErrorHandler blocks — logs as ERROR status
    Dim screenshotPath As String

    If Not screenshotDriver Is Nothing Then
        screenshotPath = CaptureScreenshot(screenshotDriver, testCaseID)
    End If

    LogTestResult testCaseID, processName, categoryName, priorityName, _
        expected, errorDescription, RESULT_ERROR, errorDescription, maskedEntity, screenshotPath
End Sub
