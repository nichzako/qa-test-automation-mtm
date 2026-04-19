Attribute VB_Name = "modReport"
Option Explicit

'=================================================================
' Module: modReport
' Purpose: Generate test reports with both current summary
'          (backward compatible) and historical run tracking.
'
' Refactored as part of QA Review (ข้อ 10)
' - RunSummary sheet still gets updated (backward compatible)
' - RunHistory sheet appends a new row each run for trend analysis
'=================================================================

Public Sub GenerateTestReport(Optional ByVal packName As String = "")
    Dim wsResults As Worksheet
    Dim wsSummary As Worksheet
    Dim lastRow As Long
    Dim rowIndex As Long
    Dim passCount As Long
    Dim failCount As Long
    Dim errorCount As Long
    Dim totalCount As Long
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

    totalCount = passCount + failCount + errorCount

    ' === Backward compatible: update RunSummary (same as original) ===
    wsSummary.Cells(2, 2).Value = passCount
    wsSummary.Cells(3, 2).Value = failCount
    wsSummary.Cells(4, 2).Value = errorCount
    wsSummary.Cells(5, 2).Value = Now

    ' === NEW: Append to RunHistory sheet for trend tracking ===
    AppendRunHistory packName, passCount, failCount, errorCount, totalCount
End Sub

'=================================================================
' AppendRunHistory — append a row to RunHistory sheet
' Each run gets a unique RunID (timestamp-based) for traceability
'=================================================================
Private Sub AppendRunHistory( _
    ByVal packName As String, _
    ByVal passCount As Long, _
    ByVal failCount As Long, _
    ByVal errorCount As Long, _
    ByVal totalCount As Long _
)
    Dim wsHistory As Worksheet
    Dim nextRow As Long
    Dim runID As String

    ' Ensure RunHistory sheet exists
    EnsureSheetExists SHEET_RUN_HISTORY
    Set wsHistory = ThisWorkbook.Worksheets(SHEET_RUN_HISTORY)

    ' Initialize headers if empty
    If Trim$(CStr(wsHistory.Cells(1, 1).Value)) = "" Then
        wsHistory.Cells(1, 1).Value = "RunID"
        wsHistory.Cells(1, 2).Value = "Timestamp"
        wsHistory.Cells(1, 3).Value = "PackName"
        wsHistory.Cells(1, 4).Value = "PassCount"
        wsHistory.Cells(1, 5).Value = "FailCount"
        wsHistory.Cells(1, 6).Value = "ErrorCount"
        wsHistory.Cells(1, 7).Value = "TotalCases"
        wsHistory.Cells(1, 8).Value = "PassRate"
        wsHistory.Cells(1, 9).Value = "ExecutedBy"
    End If

    ' Generate unique RunID: RUN-yyyymmdd-hhnnss
    runID = "RUN-" & Format$(Now, "yyyymmdd-hhnnss")

    ' Append new row
    nextRow = wsHistory.Cells(wsHistory.Rows.Count, 1).End(xlUp).Row + 1

    wsHistory.Cells(nextRow, 1).Value = runID
    wsHistory.Cells(nextRow, 2).Value = Now
    wsHistory.Cells(nextRow, 3).Value = IIf(Len(packName) > 0, packName, "Unknown")
    wsHistory.Cells(nextRow, 4).Value = passCount
    wsHistory.Cells(nextRow, 5).Value = failCount
    wsHistory.Cells(nextRow, 6).Value = errorCount
    wsHistory.Cells(nextRow, 7).Value = totalCount

    ' Calculate pass rate (avoid division by zero)
    If totalCount > 0 Then
        wsHistory.Cells(nextRow, 8).Value = Format$(passCount / totalCount, "0.0%")
    Else
        wsHistory.Cells(nextRow, 8).Value = "N/A"
    End If

    wsHistory.Cells(nextRow, 9).Value = Environ$("Username")
End Sub
