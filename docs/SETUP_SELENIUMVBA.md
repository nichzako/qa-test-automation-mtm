# SeleniumVBA Setup

This project uses `GCuser99/SeleniumVBA` through the registered ActiveX DLL.

## Installed Version

- Source repo: [GCuser99/SeleniumVBA](https://github.com/GCuser99/SeleniumVBA)
- Installed release: `v7.3`
- Installed DLL: `C:\Users\Nichchan Prakhunt\AppData\Local\SeleniumVBA\SeleniumVBA_win64.dll`

## Why This Install Mode

The current VBA code creates the driver with:

```vb
Set driver = CreateObject("SeleniumVBA.WebDriver")
```

That means the DLL installation path is the best fit for this project. It keeps the current late-bound code working without importing all SeleniumVBA source modules into the workbook.

## Verification Performed

- Confirmed `CreateObject("SeleniumVBA.WebDriver")` succeeds.
- Confirmed a short browser smoke test succeeds with Chrome:
  - `StartChrome`
  - `OpenBrowser`
  - `NavigateTo "about:blank"`
  - `CloseBrowser`
  - `Shutdown`

## Notes For Future Setup

- SeleniumVBA auto-manages the matching WebDriver when the browser starts.
- Because this project uses late binding, adding the `SeleniumVBA` reference in `Tools > References` is optional for IntelliSense and early-bound code, but not required for the current implementation.
- If SeleniumVBA needs reinstalling, run `SeleniumVBADLLSetup.exe` from the SeleniumVBA release package.
