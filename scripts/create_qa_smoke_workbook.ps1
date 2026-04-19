$ErrorActionPreference = "Stop"

$projectRoot = "C:\Users\Nichchan Prakhunt\Documents\New project"
$outputDir = Join-Path $projectRoot "outputs"
$outputPath = Join-Path $outputDir "QA_Smoke_Test.xlsm"

$modulePaths = @(
    (Join-Path $projectRoot "vba\Utilities\modConstants.bas"),
    (Join-Path $projectRoot "vba\Utilities\modConfig.bas"),
    (Join-Path $projectRoot "vba\Utilities\modReport.bas"),
    (Join-Path $projectRoot "vba\Utilities\modTestUtilities.bas"),
    (Join-Path $projectRoot "vba\BusinessFlows\modBusinessFlows.bas"),
    (Join-Path $projectRoot "vba\TestCases\modTestCases_T1Smoke.bas"),
    (Join-Path $projectRoot "vba\TestCases\modTestRunner.bas"),
    (Join-Path $projectRoot "vba\UI\modTemplateUI.bas")
)

foreach ($modulePath in $modulePaths) {
    if (-not (Test-Path $modulePath)) {
        throw "Module file not found: $modulePath"
    }
}

New-Item -ItemType Directory -Force -Path $outputDir | Out-Null

$excelSecurityKey = "HKCU:\Software\Microsoft\Office\16.0\Excel\Security"
New-Item -Path $excelSecurityKey -Force | Out-Null
Set-ItemProperty -Path $excelSecurityKey -Name AccessVBOM -Value 1 -Type DWord

$excel = $null
$workbook = $null

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $workbook = $excel.Workbooks.Add()
    $workbookTitle = "QA_Smoke_Test"

    $qaSheet = $workbook.Worksheets.Item(1)
    $qaSheet.Name = "QA Runner"

    $workbook.SaveAs($outputPath, 52)

    foreach ($modulePath in $modulePaths) {
        $workbook.VBProject.VBComponents.Import($modulePath) | Out-Null
    }

    $qaSheet.Range("A1").Value2 = "QA Smoke Test Runner"
    $qaSheet.Range("A2").Value2 = "Use the buttons below to run the SET market smoke tests."
    $qaSheet.Range("A4").Value2 = "Run all market tests:"
    $qaSheet.Range("A6").Value2 = "Single Test Case ID:"
    $qaSheet.Range("B6").Value2 = "TC-MKT-002"
    $qaSheet.Range("A9").Value2 = "Current default symbols are maintained in TestData sheet."
    $qaSheet.Range("A10").Value2 = "Results will be written to MarketData, TestResults, and RunSummary."
    $qaSheet.Range("A12").Value2 = "Tip:"
    $qaSheet.Range("B12").Value2 = "To debug, press Alt+F11 and use F8 in modBusinessFlows or modTestCases_T1Smoke."

    $qaSheet.Range("A1:B1").Merge()
    $qaSheet.Range("A1").Font.Size = 18
    $qaSheet.Range("A1").Font.Bold = $true
    $qaSheet.Range("A2:B2").Merge()
    $qaSheet.Range("A4:A12").Font.Bold = $true
    $qaSheet.Range("B6").Interior.Color = 13434879
    $qaSheet.Range("B6").Borders.LineStyle = 1
    $qaSheet.Range("A:B").ColumnWidth = 34
    $qaSheet.Rows("1:12").RowHeight = 24

    $buttonAll = $qaSheet.Shapes.AddFormControl(0, 280, 88, 180, 28)
    $buttonAll.TextFrame.Characters().Text = "Run Market Smoke"
    $buttonAll.OnAction = "'" + $workbook.Name + "'!RunMarketSmokeButton"

    $buttonSingle = $qaSheet.Shapes.AddFormControl(0, 280, 136, 180, 28)
    $buttonSingle.TextFrame.Characters().Text = "Run Single Test"
    $buttonSingle.OnAction = "'" + $workbook.Name + "'!RunSelectedTestCaseButton"

    $excel.Run("'" + $workbook.Name + "'!InitializeTestWorkbook")
    $excel.Run("'" + $workbook.Name + "'!SeedDefaultTestData")

    $qaSheet.Move($workbook.Worksheets.Item(1))
    $qaSheet.Activate() | Out-Null

    $workbook.Save()
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($true)
    }
    if ($excel -ne $null) {
        $excel.Quit()
    }

    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($qaSheet) 2>$null | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) 2>$null | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) 2>$null | Out-Null
}

Write-Output "CREATED: $outputPath"
