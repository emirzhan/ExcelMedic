# Developer guide

Use the .NET 10 SDK specified by [global.json](../global.json). On Windows x64 install the .NET Framework 4.8 targeting pack as a build prerequisite. The SDK compiles all five projects from [ExcelMedic.slnx](../ExcelMedic.slnx). NuGet sources are cleared on purpose. The application has no package dependencies.

## Local commands on Windows

```powershell
./scripts/build.ps1
./scripts/build.ps1 -UiTest
./scripts/build.ps1 -Package -InstallTest
./scripts/audit.ps1
dotnet format whitespace ExcelMedic.slnx --no-restore --verify-no-changes
```

Run from a clean working tree. The last packaging command uses the committed HEAD for the source ZIP. The binary build uses the working tree. The install test registers an isolated product for the current user and removes it afterwards. It requires Windows Installer, an interactive desktop capable of rendering WPF and PowerShell. The test refuses to replace an existing test installation. The packaging script uses Windows makecab, Windows Installer COM and the Framework C# compiler for the bootstrapper. Build outputs are in `dist`. Pre-existing portable staging directories are moved to `out` before a fresh build.

## Core and command line on other platforms

```sh
dotnet build tests/Tests.csproj -f net10.0 -c Release
dotnet tests/bin/Release/net10.0/Tests.dll
dotnet build cli/Cli.csproj -f net10.0 -c Release -p:UseAppHost=false
dotnet cli/bin/Release/net10.0/excelmedic-cli.dll scan examples/demo-dirty-data.xlsx audit.html
```

On non-Windows hosts restore may update the platform-specific targets in local lockfiles. Regenerate the committed multi-target locks on Windows. No native cross-platform desktop shell is provided.

## Contribution points

- Add checks in `core/Diagnostics`. Store explanation and action text under matching keys in all three UTF-8 TSV catalogs. Add tests for false positives, signed or protected material and cancellation.
- Add file adapters through `Files.Open` and `Files.Save`. Validate the actual output by reopening it. Use the shared create-new destination policy. Record structural, formula and privacy limits in [the matrix](supported-formats.md).
- Add transformations in `core/Tables`. Review operation allowlists, versioned recipe serialization, localisation, user confirmation and command-line behaviour. Use explicit arguments for destructive changes.
- Tests are independent static suites discovered by the `*Tests.Run()` convention. Pass one or more class names to the test executable to limit a run.
- For new dependencies submit exact versions, distribution details, licences, original notices and a revised component inventory together. See [licensing](licensing.md).
- Regenerate only synthetic examples with Python 3 and `scripts/examples.py`. Review workbook differences before committing.
