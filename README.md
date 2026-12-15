# SuperCalc Reader for Windows

Open a SuperCalc 5.5 A worksheet, change its input values and export a working Excel file. This independent Windows application runs locally without Excel or the original SuperCalc software.

## Download v1.1

| Language | Windows ZIP | Guide |
|---|---|---|
| English | [Download English edition](https://github.com/vigg0221/SuperCalc-Reader/releases/download/v1.1/SuperCalc-1.1-Windows-EN.zip) | [Getting started](docs/Getting%20started.txt) |
| Dansk | [Hent den danske udgave](https://github.com/vigg0221/SuperCalc-Reader/releases/download/v1.1/SuperCalc-1.1-Windows-DA.zip) | [Start her](docs/Start%20her.txt) |

Each ZIP includes a Windows executable and a guide. The language setting affects the interface and number formatting. Your worksheet keeps its original text.

![An example stationery order with blue input cells, green calculated totals and the selected SUM formula](docs/screenshot.png)

*The example above uses fictional data. Selecting a calculated cell shows its formula at the top.*

## Open your first worksheet

1. Extract the ZIP to a folder you plan to keep. Open `SuperCalc-EN.exe` for English or `SuperCalc.exe` for Danish.
2. Select **Open file** or drag a `.CAL` file into the window. To open files by double-clicking, choose **Associate .CAL** and confirm the default app in Windows if prompted.
3. Edit a **blue** number and press **Enter**. **Green** cells recalculate. Use **Undo** to reverse an edit.
4. Choose **Save workbook** to reopen your working copy later, or **Export to Excel** to create an `.xlsx` file with supported formulas. The original `.CAL` file stays unchanged.

## Compatibility and privacy

- Tested with SuperCalc 5.5 A worksheets using the `SuperCalc90c` header. Earlier formats and unrelated files with the same extension may not open.
- **Orange cells** may have missing data or retain old results. Check these cells, dependent formulas, dates and totals against a known result before relying on them. Formatting can differ from the original.
- A `.scark` working copy contains **the entire original worksheet**, even after you edit values. Do not post confidential files in public issues. Use fictional data to illustrate problems.
- The Windows builds are unsigned. Follow your organisation’s software policy if Windows displays a warning.

## Dansk

Pak ZIP-filen ud, og åbn `SuperCalc.exe`. Vælg **Åbn fil**, eller træk et regneark ind i vinduet. Ret de blå tal, og tryk **Enter**. De grønne celler genberegnes. Kontrollér orange celler og de resultater, der afhænger af dem. **Gem ark** opretter en arbejdskopi, som indeholder hele originalfilen.

## Build both editions

Run the following in PowerShell from the repository root on 64-bit Windows with .NET Framework 4.8. The two ZIP files are written to `dist`.

```powershell
New-Item -Path .\dist -ItemType Directory -Force | Out-Null
$csc = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$common = '/nologo','/target:winexe','/codepage:65001','/optimize+','/r:System.IO.Compression.dll','/r:System.IO.Compression.FileSystem.dll'
& $csc @common /out:dist\SuperCalc.exe src\Ark.cs src\App.cs src\Save.cs
if ($LASTEXITCODE -ne 0) { throw 'Danish build failed' }
& $csc @common /define:ENGLISH /out:dist\SuperCalc-EN.exe src\Ark.cs src\App.cs src\Save.cs
if ($LASTEXITCODE -ne 0) { throw 'English build failed' }
Compress-Archive -LiteralPath '.\dist\SuperCalc.exe','.\docs\Start her.txt' -DestinationPath '.\dist\SuperCalc-1.1-Windows-DA.zip' -Force
Compress-Archive -LiteralPath '.\dist\SuperCalc-EN.exe','.\docs\Getting started.txt' -DestinationPath '.\dist\SuperCalc-1.1-Windows-EN.zip' -Force
```
