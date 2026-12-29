# Build, install, exercise and remove a separate product identity on a Windows desktop.
[CmdletBinding()]
param([string]$Stage = (Join-Path $PSScriptRoot '..\dist\portable'))
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$Stage = (Resolve-Path -LiteralPath $Stage).Path.TrimEnd('\')
$root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path
$run = Join-Path $root ('out\setup-test-' + [guid]::NewGuid().ToString('N'))
$dest = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Programs\ExcelMedic-PackageTest'
$link = Join-Path ([Environment]::GetFolderPath('Programs')) 'ExcelMedic-PackageTest.lnk'
$product = '{37CD6B64-BA10-4488-91B6-A813EF7999EA}'

function Get-TestProductState {
    $msi = New-Object -ComObject WindowsInstaller.Installer
    try { $msi.GetType().InvokeMember('ProductState','GetProperty',$null,$msi,@([string]$product)) }
    finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($msi) }
}
function Test-CleanState {
    if ((Get-TestProductState) -ne -1 -or (Test-Path -LiteralPath $dest) -or (Test-Path -LiteralPath $link)) {
        throw 'Test package, folder or Start menu shortcut already present.'
    }
}
function Invoke-CheckedProcess([string]$File, [string]$Arguments) {
    $log = Join-Path $run ("process-" + [guid]::NewGuid().ToString('N') + ".log")
    $p = Start-Process -FilePath $File -ArgumentList $Arguments -WindowStyle Hidden -PassThru -Wait -RedirectStandardError $log
    if ($p.ExitCode -ne 0) {
        Get-Content -LiteralPath $log
        throw "$([IO.Path]::GetFileName($File)) returned $($p.ExitCode)"
    }
}
function Test-Payload {
    if ((Get-TestProductState) -ne 5) { throw 'The test MSI was not registered.' }
    if (-not (Test-Path -LiteralPath $link)) { throw 'Start menu shortcut missing.' }
    $target = (New-Object -ComObject WScript.Shell).CreateShortcut($link).TargetPath
    if ($target -ne (Join-Path $dest 'ExcelMedic.exe')) { throw 'Incorrect shortcut target.' }
    $staged = @(Get-ChildItem -LiteralPath $Stage -File -Recurse -Force)
    foreach ($file in $staged) {
        $installed = Join-Path $dest $file.FullName.Substring($Stage.Length + 1)
        if ((Get-FileHash -LiteralPath $installed).Hash -ne (Get-FileHash -LiteralPath $file.FullName).Hash) {
            throw "Content mismatch: $($file.Name)"
        }
    }
    Write-Host "PASS Windows Installer registration, Start menu shortcut and $($staged.Count) installed file hashes."
}

Test-CleanState
& (Join-Path $PSScriptRoot 'package.ps1') -Stage $Stage -Output $run -TestPackage
$exe = Join-Path $run 'ExcelMedic-Setup-Windows-x64.exe'
$msi = Join-Path $run 'ExcelMedic-Windows-x64.msi'
$service = Join-Path ([Environment]::SystemDirectory) 'msiexec.exe'
Invoke-CheckedProcess $service ('/i "' + $msi + '" /qn /norestart')
try {
    Test-Payload
    $cli = Join-Path $dest 'excelmedic-cli.exe'
    & $cli convert (Join-Path $dest 'examples\demo-dirty-data.csv') (Join-Path $run 'converted.xlsx')
    if ($LASTEXITCODE) { throw 'Installed CLI conversion failed.' }
    & $cli scan (Join-Path $run 'converted.xlsx') (Join-Path $run 'scan.html')
    if ($LASTEXITCODE) { throw 'Installed CLI could not reopen XLSX.' }
} finally {
    Invoke-CheckedProcess $service "/x $product /qn /norestart"
}
Test-CleanState
Write-Host 'PASS standalone MSI install, CLI conversion, re-open, report and uninstall.'

Invoke-CheckedProcess $exe '/quiet'
try {
    Test-Payload
    $capture = Join-Path $run 'ui'
    Invoke-CheckedProcess (Join-Path $dest 'ExcelMedic.exe') ('--ui-test "' + $capture + '"')
    & (Join-Path $dest 'excelmedic-cli.exe') scan (Join-Path $capture 'verified.xlsx') (Join-Path $run 'reopened.html')
    if ($LASTEXITCODE) { throw 'Could not reopen changes made by the installed UI.' }
} finally {
    Invoke-CheckedProcess $exe '/quiet /uninstall'
}
Test-CleanState
Write-Host "PASS Setup install, desktop smoke test, export, re-open and uninstall. Test evidence: $run"
