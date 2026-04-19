Attribute VB_Name = "modConstants"
Option Explicit

Public Const SHEET_CONFIG As String = "Config"
Public Const SHEET_TEST_DATA As String = "TestData"
Public Const SHEET_TEST_RESULTS As String = "TestResults"
Public Const SHEET_RUN_SUMMARY As String = "RunSummary"
Public Const SHEET_MARKET_DATA As String = "MarketData"

Public Const RESULT_PASS As String = "PASS"
Public Const RESULT_FAIL As String = "FAIL"
Public Const RESULT_ERROR As String = "ERROR"

Public Const PROCESS_T1 As String = "T#1"
Public Const PROCESS_T2 As String = "T#2"
Public Const PROCESS_T3 As String = "T#3"
Public Const PROCESS_TPLUS1 As String = "T+1"

Public Const CATEGORY_PRE As String = "Prerequisite"
Public Const CATEGORY_MARKET As String = "Market"
Public Const CATEGORY_ONEP As String = "1P"
Public Const CATEGORY_CALC As String = "Calculation"
Public Const CATEGORY_EMAIL As String = "Email"
Public Const CATEGORY_LETTER As String = "Letter"
Public Const CATEGORY_TPLUS1 As String = "T+1"
Public Const CATEGORY_SGD As String = "SGD"

Public Const CONFIDENTIAL_MASK As String = "***MASKED***"

' Sheet for historical run tracking (ข้อ 10 — QA Review refactor)
Public Const SHEET_RUN_HISTORY As String = "RunHistory"
