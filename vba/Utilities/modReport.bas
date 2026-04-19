Attribute VB_Name = "modReport"
Option Explicit

Public Sub GenerateTestReport()
    Dim wsResults As Worksheet
    Dim wsSummary As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim passCount As Long
    Dim failCount As Long
    Dim errorCount As Long
    Dim resultValue As String

    Set wsResults = ThisWorkbook.Worksheets(SHEET_TEST_RESULTS)
    Set wsSummary = ThisWorkbook.Worksheets(SHEET_RUN_SUMMARY)

    lastRow = wsResults.Cells(wsResults.Rows.Count, 1).End(xlUp).Row
    passCount = 0
    failCount = 0
    errorCount = 0

    For rowIndex = 2 To lastRow
        resultValue = Trim$(CStr(wsResults.Cells(rowIndex, 6).Value))
        Select Case resultValue
            Case RESULT_PASS
                passCount = passCount + 1
            Case RESULT_FAIL
                failCount = failCount + 1
            Case RESULT_ERROR
                errorCount = errorCount + 1
        End Select
    Next rowIndex

    wsSummary.Cells(2, 2).Value = passCount
    wsSummary.Cells(3, 2).Value = failCount
    wsSummary.Cells(4, 2).Value = errorCount
    wsSummary.Cells(5, 2).Value = Now
End Sub
