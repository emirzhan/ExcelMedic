![ExcelMedic](assets/banner.svg)

**English** · [Русский](README.ru.md) · [Қазақша](README.kk.md)

# ExcelMedic

Check a spreadsheet, jump to cells that need attention and review each proposed fix before you save a copy. ExcelMedic runs locally on Windows, without Microsoft Office, an account or an internet connection.

**Preview 0.1.0-preview.1** · [Release page](https://github.com/emirzhan/ExcelMedic/releases/tag/v0.1.0-preview.1) · [Examples](examples/) · [User guide in Russian](docs/user-guide.md) · [Project status](PROJECT_STATUS.md) · [Apache-2.0](LICENSE)

![Diagnostics for the synthetic orders workbook in Russian, showing 20 findings across two sheets and 11 suggested fixes](screenshots/diagnostics.png)

[Home](screenshots/home.png) · [Data grid](screenshots/data.png) · [Cleaning tools in English](screenshots/clean-en.png) · [Dark theme in Kazakh](screenshots/dark-kk.png)

## Install on Windows

The desktop app targets **Windows 10 version 1903 or later and Windows 11, x64**, with .NET Framework 4.8 or a compatible update. No developer tools are needed to run the Windows build. The interface is available in English, Russian and Kazakh.

Choose one [preview package](https://github.com/emirzhan/ExcelMedic/releases/tag/v0.1.0-preview.1). The EXE and MSI are **unsigned**. Check the download source and compare its SHA-256 hash with the corresponding entry in `SHA256SUMS.txt`. Keep Windows security protections enabled.

| Package | How to use it |
|---|---|
| [ExcelMedic-Setup-Windows-x64.exe](https://github.com/emirzhan/ExcelMedic/releases/download/v0.1.0-preview.1/ExcelMedic-Setup-Windows-x64.exe) | Run the installer for the current user, then open ExcelMedic from Start. |
| [ExcelMedic-Windows-x64.msi](https://github.com/emirzhan/ExcelMedic/releases/download/v0.1.0-preview.1/ExcelMedic-Windows-x64.msi) | Install the same application directly with Windows Installer. |
| [ExcelMedic-Portable-Windows-x64.zip](https://github.com/emirzhan/ExcelMedic/releases/download/v0.1.0-preview.1/ExcelMedic-Portable-Windows-x64.zip) | Extract the entire archive and launch `ExcelMedic.exe`. Keep the DLL and examples alongside it. |

For example, run `Get-FileHash .\ExcelMedic-Setup-Windows-x64.exe -Algorithm SHA256` in PowerShell. [Installation and removal](docs/installation.md) · [Troubleshooting](docs/troubleshooting.md)

## Try a real check

1. Choose **Home → Try an example**, or open [demo-dirty-data.xlsx](examples/demo-dirty-data.xlsx). The two sheets contain fictional orders and prices.
2. The default scan found **20 findings** across 272 populated cells. Search for `F4` to find 31 April, then double-click the finding to inspect the order.
3. Select **Safe clean** and review the before and after values. The sample trims three cells, including `  Алматы  ` in B2. Apply the changes. That leaves **17 findings** for review, including the invalid date and a division by zero in E8.
4. Use Ctrl+Z and Ctrl+Y to undo and redo. Press Ctrl+S for **Save a copy**, choose a new filename and reopen the result. Export a report without original values before sharing it.

[All examples and expected results](examples/README.md) · [Sample CSV](examples/demo-dirty-data.csv) · [How the quality score works](docs/data-validation.md)

## What you can do

| Task | Available in this preview |
|---|---|
| Diagnose data | Find missing values, duplicate rows, similar names, text numbers, ambiguous dates, unusual values, hidden content and selected formula errors. Filter by severity or category. |
| Clean and validate | Normalize text, apply a dictionary or regular expression, choose a duplicate survivor, fill gaps and create rules. Optional Kazakhstan checks cover IIN, BIN structure, IBAN and phone formats. |
| Compare and combine | Match records by position or key, inspect changed values and sums, append tables by header, join two tables or split a sheet by row count, field or month. |
| Prepare a copy | Mask selected values, replace them with consistent codes within an operation, export a sheet or recompress an XLSX package. |
| Repeat a process | Save ordered workflows as JSON, preview the enabled steps and run a folder in a batch. Export HTML, XLSX, CSV or JSON reports. |
| Recover data | Attempt to extract readable rows or sheets from damaged OOXML, then review the recovery notes and save a new file. |

## Formats and limits

| Format | Read | Write | Important details |
|---|---|---|---|
| XLSX | Yes | Yes | An eligible cell edit can retain original package parts. Structural edits create a data-only workbook. |
| CSV, TSV, TXT | Yes | Yes | One sheet per file. UTF-8 with or without BOM, UTF-16 and Windows-1251. TXT output is available through the CLI. |
| XLSM, ODS | Data import | Other formats | Macros are never run. Original objects and formatting are excluded from data export. |
| JSON, JSONL, NDJSON | Flat rows | Arrays of strings | One sheet. Object keys become headers and null becomes blank. |
| XLS, XLSB, Parquet, SQLite, standalone XML | No | No | Outside this preview. |

**Choose the export mode carefully.** A copy retaining XLSX parts can still contain original shared strings, external links and hidden information. A data-only workbook drops styling, signatures, macros and objects. Previously hidden values can become visible. Formulas become inert text or available cached values. ExcelMedic does not recalculate formulas, restore missing digits or guarantee recovery. Inspect the output before relying on it or disclosing it to others.

[Format matrix](docs/supported-formats.md) · [Recovery](docs/file-recovery.md) · [Known limitations](docs/limitations.md) · [Privacy](PRIVACY.md)

## Command line

From the extracted Windows package, run each command with a fresh output name. The comparison uses column 1 as its key. The final command produces a recovery report **with source values**.

```powershell
.\excelmedic-cli.exe scan examples/demo-dirty-data.xlsx audit.html
.\excelmedic-cli.exe compare examples/demo-old-version.xlsx examples/demo-new-version.xlsx delta.xlsx 1
.\excelmedic-cli.exe stream examples/demo-large-data.csv trimmed.tsv trim
.\excelmedic-cli.exe recover examples/demo-recovery.xlsx recovered.xlsx
```

The comparison sample changes order 02 from 12 to 21, drops 03 and adds 04. The stream command processes records sequentially. It omits the editable workbook and full scan. See [workflow JSON and batch commands](docs/automation.md).

## Frequently asked questions

**Will ExcelMedic overwrite my file?** Existing output files are refused. The application writes to a temporary file, checks the result and moves it into place. Keep independent backups of important workbooks.

**What leaves my computer?** The app sends no documents or telemetry. Recent paths are saved across sessions only if enabled. Network drives and synced folders remain subject to your own storage settings.

**How large a file can I check?** Available memory, contents and format limits matter. In one [four-column CSV benchmark](docs/performance.md), a full scan of one million rows took 8.6 seconds after reading the file. The ten-million-row test measured streaming input only. Interactive previews and undo history require extra memory.

**Can I use it commercially?** Yes, under the [Apache License 2.0](LICENSE). Review the [notices](NOTICE), [third-party inventory](THIRD_PARTY_NOTICES.md) and [CycloneDX SBOM](sbom.cdx.json) when redistributing.

## Build and contribute

The C# core is shared by the WPF desktop application and the CLI. Windows builds use the .NET 10 SDK and .NET Framework 4.8 targeting pack. The core and CLI also target .NET 10. Linux and macOS desktop packages are outside this preview.

```powershell
dotnet build desktop/Desktop.csproj -c Release
dotnet build tests/Tests.csproj -c Release -f net48
.\tests\bin\Release\net48\Tests.exe
```

[Developer guide](docs/developer-guide.md) · [Architecture](docs/architecture.md) · [Tests](docs/testing.md) · [Security reporting](SECURITY.md) · [Contributing](CONTRIBUTING.md) · [Roadmap](ROADMAP.md) · [Changelog](CHANGELOG.md)

For a bug report, use a synthetic workbook and remove names, paths and confidential values. ExcelMedic is an independent project and has no affiliation with Microsoft.
