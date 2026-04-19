Attribute VB_Name = "modTemplateUI"
Option Explicit

Private Const SHEET_QA_RUNNER As String = "QA Runner"
Private Const CELL_SINGLE_TEST_ID As String = "B6"

Public Sub RunMarketSmokeButton()
    RunMarketPriceSmokePack
    ActivateRunnerSheet
    MsgBox "Run Market Smoke finished. Please check MarketData, TestResults, and RunSummary.", vbInformation, "QA Smoke Test"
End Sub

Public Sub RunSelectedTestCaseButton()
    Dim testCaseID As String

    ActivateRunnerSheet
    testCaseID = Trim$(CStr(ThisWorkbook.Worksheets(SHEET_QA_RUNNER).Range(CELL_SINGLE_TEST_ID).Value))

    If Len(testCaseID) = 0 Then
        MsgBox "Please enter a Test Case ID in cell " & CELL_SINGLE_TEST_ID & ".", vbExclamation, "QA Smoke Test"
        Exit Sub
    End If

    RunSingleTestCase testCaseID
    ActivateRunnerSheet
    MsgBox "Run Single Test finished for " & testCaseID & ".", vbInformation, "QA Smoke Test"
End Sub

Public Sub ActivateRunnerSheet()
    On Error Resume Next
    ThisWorkbook.Worksheets(SHEET_QA_RUNNER).Activate
    On Error GoTo 0
End Sub
