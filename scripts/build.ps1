# SPDX-License-Identifier: Apache-2.0
[CmdletBinding()]
param([switch]$Package, [switch]$UiTest, [switch]$InstallTest)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_NOLOGO = '1'

function Invoke-Checked([string]$File, [string[]]$Arguments) {
    & $File @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$File failed with exit code $LASTEXITCODE" }
}
Push-Location -LiteralPath $root
try {
    & ./scripts/licenses.ps1
    Invoke-Checked dotnet @('restore','ExcelMedic.slnx','--locked-mode','-m:1')
    Invoke-Checked dotnet @('build','ExcelMedic.slnx','--no-restore','-c','Release','-m:1','-warnaserror','-p:UseSharedCompilation=false')
    Invoke-Checked ./tests/bin/Release/net48/Tests.exe @()
    Invoke-Checked dotnet @('./tests/bin/Release/net10.0/Tests.dll')
    & ./scripts/licenses.ps1
    if (!$UiTest -and !$Package -and !$InstallTest) { return }

    $stage = Join-Path $root 'dist/portable'
    if (Test-Path -LiteralPath $stage) {
        # Never mix a previously staged payload with a new release.
        $previous = Join-Path $root ('out/stage-' + [guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory((Split-Path $previous))
        if ((Get-Item -LiteralPath $stage).Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Staging link refused.' }
        [IO.Directory]::Move($stage, $previous)
    }
    [void][IO.Directory]::CreateDirectory($stage)
    foreach ($name in 'LICENSE','NOTICE','THIRD_PARTY_NOTICES.md','sbom.cdx.json','examples','templates','docs') {
        Copy-Item -LiteralPath $name -Destination $stage -Recurse
    }
    foreach ($file in 'ExcelMedic.exe','ExcelMedic.exe.config','ExcelMedic.Core.dll') {
        Copy-Item -LiteralPath "desktop/bin/Release/net48/$file" -Destination $stage
    }
    foreach ($file in 'excelmedic-cli.exe','excelmedic-cli.exe.config') {
        Copy-Item -LiteralPath "cli/bin/Release/net48/$file" -Destination $stage
    }
    & ./scripts/licenses.ps1 -Portable $stage
    if ($UiTest -or $Package -or $InstallTest) {
        $folder = Join-Path $root ('out/ui-' + [guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory($folder)
        $p = Start-Process -FilePath "$stage/ExcelMedic.exe" -ArgumentList ('--ui-test "' + $folder + '"') -WindowStyle Hidden -PassThru -RedirectStandardError "$folder/error.log"
        if (!$p.WaitForExit(90000)) { throw "UI test timeout, process $($p.Id)" }
        if ($p.ExitCode -ne 0) { Get-Content "$folder/error.log"; throw 'UI test failed' }
        if (!(Test-Path "$folder/verified.xlsx")) { throw 'No verified export' }
        Write-Host "PASS UI preview, save and reopen. Screenshots in $folder"
    }
    if ($InstallTest) { & ./scripts/test-package.ps1 -Stage $stage }
    if ($Package) {
        & ./scripts/package.ps1 -Stage $stage
        $zip = 'dist/ExcelMedic-Portable-Windows-x64.zip'
        Compress-Archive -Path "$stage/*" -DestinationPath $zip -Force
        Copy-Item -LiteralPath sbom.cdx.json,THIRD_PARTY_NOTICES.md -Destination dist -Force
        Invoke-Checked git @('archive','--format=zip','--prefix=ExcelMedic/','-o','dist/ExcelMedic-Source.zip','HEAD')
        & ./scripts/checksums.ps1
    }
} finally { Pop-Location }
