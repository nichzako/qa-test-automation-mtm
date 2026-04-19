Attribute VB_Name = "modConfig"
Option Explicit

Public Function GetConfigValue(ByVal configKey As String, Optional ByVal defaultValue As String = "") As String
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long

    Set ws = ThisWorkbook.Worksheets(SHEET_CONFIG)
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    For rowIndex = 2 To lastRow
        If Trim$(CStr(ws.Cells(rowIndex, 1).Value)) = configKey Then
            GetConfigValue = Trim$(CStr(ws.Cells(rowIndex, 2).Value))
            Exit Function
        End If
    Next rowIndex

    GetConfigValue = defaultValue
End Function

Public Function GetConfigNumber(ByVal configKey As String, Optional ByVal defaultValue As Long = 0) As Long
    Dim rawValue As String

    rawValue = GetConfigValue(configKey, CStr(defaultValue))
    If Len(rawValue) = 0 Or Not IsNumeric(rawValue) Then
        GetConfigNumber = defaultValue
    Else
        GetConfigNumber = CLng(rawValue)
    End If
End Function

Public Function BuildPath(ByVal rootPath As String, ByVal childName As String) As String
    If Right$(rootPath, 1) = "\" Then
        BuildPath = rootPath & childName
    Else
        BuildPath = rootPath & "\" & childName
    End If
End Function

Public Function GetCustomerMasterPath() As String
    GetCustomerMasterPath = BuildPath(GetConfigValue("SharedInputRoot"), GetConfigValue("CustomerMasterFileName"))
End Function

Public Function GetScreenshotFolder() As String
    GetScreenshotFolder = GetConfigValue("ScreenshotFolder", BuildPath(ThisWorkbook.Path, "Screenshots"))
End Function
