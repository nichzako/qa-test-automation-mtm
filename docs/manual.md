# Manual: Install SeleniumVBA And Run Excel VBA Smoke Test

This manual is written for a beginner QA tester.
You can follow it step by step even if you are not a VBA developer.

## 1. Install SeleniumVBA from GitHub first

This project uses SeleniumVBA from:

- [GCuser99/SeleniumVBA](https://github.com/GCuser99/SeleniumVBA)

At the time of setup verification for this project, the latest release shown on GitHub was:

- `v7.3`
- release date: `April 16, 2026`

### Recommended install method

Use the SeleniumVBA DLL installer from the GitHub release package.

Reason:

- this project uses late binding with `CreateObject("SeleniumVBA.WebDriver")`
- that means the DLL install is the cleanest setup for this workbook
- you do not need to import the full SeleniumVBA source into your workbook

### Step-by-step install for normal users

1. Open the SeleniumVBA GitHub page:
   [GCuser99/SeleniumVBA](https://github.com/GCuser99/SeleniumVBA)
2. Click `Releases`
3. Open the latest release
4. Download the installer file:
   `SeleniumVBADLLSetup.exe`
5. After download finishes, double-click `SeleniumVBADLLSetup.exe`
6. Follow the installer steps until finish
7. If Windows asks for permission, click `Yes`

### What this installer does

It installs and registers the SeleniumVBA ActiveX DLL on Windows so VBA can create this object:

```vb
Set driver = CreateObject("SeleniumVBA.WebDriver")
```

### Quick install verification

After install, open Excel VBA Editor and run this small macro:

```vb
Sub TestSeleniumInstall()
    Dim driver As Object
    Set driver = CreateObject("SeleniumVBA.WebDriver")
    driver.StartChrome
    driver.OpenBrowser
    driver.NavigateTo "https://www.set.or.th/"
End Sub
```

Expected result:

- Chrome opens
- SET website loads

If this works, SeleniumVBA is installed correctly.

### Notes

- Chrome should already be installed on the machine
- SeleniumVBA can auto-manage the browser driver when it starts the browser
- if you use company security software, Windows Defender may warn on some downloaded sample files from GitHub; the installer is the preferred path for this project

## 2. Where is the Excel Workbook VBA?

Right now, this project does **not** contain the real Excel workbook file yet.

What exists in this repo is the VBA source code only:

- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\BusinessFlows\modBusinessFlows.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\TestCases\modTestCases_T1Smoke.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\TestCases\modTestRunner.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\Utilities\modConfig.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\Utilities\modConstants.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\Utilities\modReport.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\Utilities\modTestUtilities.bas`

That means you need to create or open an Excel macro workbook (`.xlsm`) first, then import these modules into it.

## 2.1 Ready-made workbook template

There is now a ready-made workbook template created for this project:

- [QA_Smoke_Test.xlsm](C:/Users/Nichchan%20Prakhunt/Documents/New%20project/outputs/QA_Smoke_Test.xlsm)

This template already includes:

- imported VBA modules
- sheet setup
- default test data
- button `Run Market Smoke`
- button `Run Single Test`

If you use this template, you can skip the manual module import steps.

## 3. What this smoke test does

This smoke test focuses only on:

- open SET website
- go to stock quote page
- read market status
- read closing price from SET data
- save result back into Excel sheets

Current test cases:

- `TC-MKT-002`
- `TC-MKT-003`
- `TC-MKT-004`
- `TC-MKT-005`
- `TC-MKT-006`

Default symbols:

- `AWC`
- `ADVANC`
- `PTT`
- `SCB`
- `CPALL`

## 4. Before you start

Please make sure:

- Microsoft Excel is installed
- macros are allowed to run
- SeleniumVBA is installed on the machine
- Chrome browser is installed

## 5. Create the Excel workbook

1. Open Microsoft Excel.
2. Create a new blank workbook.
3. Save it as `Excel Macro-Enabled Workbook (*.xlsm)`.
4. Suggested filename: `QA_Smoke_Test.xlsm`
5. Save it anywhere you want, for example on Desktop.

## 6. Show Developer tab if you cannot see it

1. In Excel, click `File`
2. Click `Options`
3. Click `Customize Ribbon`
4. Tick `Developer`
5. Click `OK`

## 7. Open VBA Editor

1. In Excel, click `Developer`
2. Click `Visual Basic`

Shortcut:

- Press `Alt + F11`

## 8. Import the VBA modules

In the VBA Editor:

1. Find your workbook in the left panel called `Project Explorer`
2. Right-click your workbook
3. Choose `Import File...`
4. Import these files one by one:

- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\Utilities\modConstants.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\Utilities\modConfig.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\Utilities\modReport.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\Utilities\modTestUtilities.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\BusinessFlows\modBusinessFlows.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\TestCases\modTestCases_T1Smoke.bas`
- `C:\Users\Nichchan Prakhunt\Documents\New project\vba\TestCases\modTestRunner.bas`

When finished, you should see these modules under `Modules`.

## 9. First run: create required sheets

1. In VBA Editor, press `Ctrl + G` to open `Immediate Window` if needed
2. Open module `modTestUtilities`
3. Click anywhere inside `InitializeTestWorkbook`
4. Press `F5`

Expected result:

- Excel creates these sheets automatically:
- `Config`
- `TestData`
- `TestResults`
- `RunSummary`
- `MarketData`

## 10. Seed default test data

1. Open module `modTestRunner`
2. Click inside `SeedDefaultTestData`
3. Press `F5`

Expected result:

- `TestData` sheet gets default values
- you should see keys like:
- `TC-MKT-002.Symbol`
- `TC-MKT-003.Symbol`
- `TC-MKT-004.Symbol`
- `TC-MKT-005.Symbol`
- `TC-MKT-006.Symbol`
- `SETQuoteBaseUrl`

## 11. Change stock symbols if needed

Open sheet `TestData`

You can change these values:

- `TC-MKT-002.Symbol`
- `TC-MKT-003.Symbol`
- `TC-MKT-004.Symbol`
- `TC-MKT-005.Symbol`
- `TC-MKT-006.Symbol`

Example:

- `AWC`
- `PTT`
- `KBANK`
- `CPALL`
- `BDMS`

Use valid SET stock symbols only.

## 12. Run the market smoke test pack

1. Open module `modTestRunner`
2. Click anywhere inside `RunMarketPriceSmokePack`
3. Press `F5`

What will happen:

- Chrome will open
- the test will go to SET pages one by one
- it will read market status and closing price
- it will save results into Excel

After run finishes, check these sheets:

- `MarketData`
- `TestResults`
- `RunSummary`

## 13. Run only one test case

If you want to test only one case:

1. Open module `modTestRunner`
2. Put this in the `Immediate Window`

```vb
RunSingleTestCase "TC-MKT-002"
```

3. Press `Enter`

You can change the test id to:

- `TC-MKT-002`
- `TC-MKT-003`
- `TC-MKT-004`
- `TC-MKT-005`
- `TC-MKT-006`

## 14. Where to look at the result

### Sheet: `MarketData`

This is the easiest sheet for QA to read.

Columns:

- `Timestamp`
- `TestCaseID`
- `Symbol`
- `MarketStatus`
- `ClosingPrice`
- `QuoteUrl`
- `Result`
- `Remark`

### Sheet: `TestResults`

This is the standard test log sheet.

### Sheet: `RunSummary`

This shows:

- pass count
- fail count
- error count

## 15. Debug step by step for beginners

This section is the easiest way to debug slowly.

### Method A: Step line by line with `F8`

1. Open VBA Editor
2. Open `modTestCases_T1Smoke`
3. Click inside `TC_MKT_002`
4. Press `F8`

What `F8` does:

- it runs one line at a time

Press `F8` again and again to move through the code.

Watch what happens:

- variable is assigned
- function is called
- Chrome opens
- result is written back to sheet

### Method B: Use a breakpoint

1. Open `modBusinessFlows`
2. Find this function:

```vb
FetchClosingPriceFromSET
```

3. Click the gray margin on the left of a line
4. A red dot appears
5. Run `RunMarketPriceSmokePack`

Excel will stop at that line.

Now you can:

- press `F8` to continue line by line
- move mouse over variables to see values

Good variables to watch:

- `symbol`
- `quoteUrl`
- `jsonPayload`
- `statusValue`
- `priorValue`
- `closingPrice`

### Method C: Use Immediate Window

Open it with:

- `Ctrl + G`

When code pauses on a breakpoint, type:

```vb
? symbol
? quoteUrl
? marketStatus
? closingPrice
? failureReason
```

Then press `Enter`

Excel will print current values.

## 16. Recommended beginner debug flow

If you are a new QA tester, use this order:

1. Run `InitializeTestWorkbook`
2. Run `SeedDefaultTestData`
3. Run only `RunSingleTestCase "TC-MKT-002"`
4. Check `MarketData`
5. If fail, put breakpoint in `FetchClosingPriceFromSET`
6. Run again
7. Press `F8` slowly
8. Read values from `Immediate Window`

Do not start with the whole pack if this is your first run.

## 17. Common problems and what to do

### Problem: Nothing happens when pressing F5

Check:

- macro security allows running VBA
- cursor is inside the correct Sub

### Problem: Chrome opens but no result is written

Check:

- internet connection
- SET website is reachable
- `MarketData` sheet exists
- `jsonPayload` has data when debugging

### Problem: Error about SeleniumVBA or CreateObject

Check:

- SeleniumVBA installation
- Chrome installed
- the installer from GitHub was completed successfully

If needed, test with a very small macro:

```vb
Sub TestDriver()
    Dim driver As Object
    Set driver = CreateObject("SeleniumVBA.WebDriver")
    driver.StartChrome
    driver.OpenBrowser
    driver.NavigateTo "https://www.set.or.th/"
End Sub
```

### Problem: Wrong symbol

Check values in `TestData`.

Example of correct symbol:

- `AWC`
- `PTT`
- `SCB`

## 18. Safe daily usage for QA

For normal daily work, use only this flow:

1. Open workbook
2. Enable macros
3. Run `RunMarketPriceSmokePack`
4. Wait until Chrome finishes
5. Read output from `MarketData`

## 19. Important note

The workbook file is still something you create locally.
The repo currently stores the VBA source modules, not the final `.xlsm`.

If later you want, the next step can be:

- create a standard project workbook template
- pre-wire buttons like `Run Market Smoke`
- save a ready-to-use `.xlsm` file for QA team
