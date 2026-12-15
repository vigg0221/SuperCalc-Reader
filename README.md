# SuperCalc Reader for Windows

Open old SuperCalc 5.5 A `.CAL` files, edit numeric inputs and convert worksheets to Excel (`.xlsx`). **Supported formulas stay live in Excel**, so changing a quantity or price updates the totals.

SuperCalc Reader runs locally on Windows. You can open, recalculate and export a worksheet without installing Excel or the original SuperCalc software.

[English website](https://vigg0221.github.io/SuperCalc-Reader/) · [Dansk hjemmeside](https://vigg0221.github.io/SuperCalc-Reader/da.html) · [Dansk vejledning nedenfor](#dansk)

## Download v1.1

| Language | Windows ZIP | Guide |
|---|---|---|
| English | [Download the English edition](https://github.com/vigg0221/SuperCalc-Reader/releases/download/v1.1/SuperCalc-1.1-Windows-EN.zip) | [Getting started](docs/Getting%20started.txt) |
| Dansk | [Hent den danske udgave](https://github.com/vigg0221/SuperCalc-Reader/releases/download/v1.1/SuperCalc-1.1-Windows-DA.zip) | [Start her](docs/Start%20her.txt) |

Each ZIP includes the app and a guide. The two editions use different menus, number formats and date formats. Your worksheet text stays in its original language.

![SuperCalc Reader showing a sample stationery order with blue inputs, green totals and a selected SUM formula](docs/screenshot.png)

*Select a green cell to see its formula above the worksheet. The example uses fictional data.*

## Open a .CAL file and convert it to Excel

1. Extract the English ZIP to a folder you plan to keep. Run `SuperCalc-EN.exe`.
2. Select **Open file** or drag a worksheet into the window. To open files by double-clicking, choose **Associate .CAL** and confirm your choice in Windows if prompted.
3. Edit a **blue** number and press **Enter**. **Green** cells recalculate. Use **Undo** to reverse an edit.
4. Choose **Export to Excel** to create an `.xlsx` file or **Save workbook** to reopen a `.scark` working copy in SuperCalc Reader. The original `.CAL` file stays unchanged.

### Compatibility and privacy

- The reader recognises the `SuperCalc90c` header and has been tested with SuperCalc 5.5 A. Other `.CAL` formats may not open.
- Supported calculations include arithmetic, cell references, range sums and rounding. **Orange cells** may have missing data or old results. Check dependent totals and dates before relying on them. Formatting may differ from the original.
- A `.scark` file contains **the entire original worksheet**, even after you edit values. Use fictional data when reporting a problem publicly.
- Both Windows editions are unsigned. Follow your organisation’s software policy if Windows displays a warning.

## Dansk

Åbn gamle `.CAL`-filer fra SuperCalc 5.5 A, ret tal, og konvertér regnearket til Excel. **De understøttede formler regner videre i Excel.** Programmet kører lokalt på din Windows-pc og kræver hverken Excel eller det oprindelige SuperCalc.

1. Pak den danske ZIP-fil ud i en fast mappe, og åbn `SuperCalc.exe`.
2. Vælg **Åbn fil**, eller træk regnearket ind i vinduet. Vælg **Tilknyt .CAL**, hvis du vil åbne filerne med dobbeltklik. Bekræft valget, hvis Windows spørger.
3. Ret et **blåt** tal, og tryk **Enter**. De **grønne** celler genberegnes. Med **Fortryd** kan du gendanne den tidligere værdi.
4. Vælg **Gem til Excel** for at oprette en `.xlsx`-fil eller **Gem ark** for at arbejde videre i en `.scark`-kopi. Originalfilen bevares.

### Kompatibilitet og fortrolighed

- Programmet genkender filsignaturen `SuperCalc90c`. Andre typer `.CAL`-filer kan være ulæselige.
- **Orange celler** kan mangle data eller vise gamle resultater. Kontrollér datoer og de summer, der afhænger af disse celler. Formateringen kan afvige fra originalen.
- En `.scark`-fil indeholder **hele det oprindelige regneark**, også efter rettelser. Brug fiktive data i offentlige fejlrapporter.
- Begge udgaver er uden digital signatur. Følg jeres it-retningslinjer, hvis Windows viser en advarsel.

## Build both editions / Byg begge udgaver

Run these commands in PowerShell from the repository root on 64-bit Windows with .NET Framework 4.8. Both ZIP files are written to `dist`.

Kør kommandoerne i PowerShell fra projektets rodmappe på 64-bit Windows med .NET Framework 4.8. Begge ZIP-filer gemmes i `dist`.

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
