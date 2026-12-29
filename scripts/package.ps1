[CmdletBinding()]
param(
    [string]$Stage = (Join-Path $PSScriptRoot '..\dist\portable'),
    [string]$Output = (Join-Path $PSScriptRoot '..\dist'),
    [switch]$TestPackage
)

# Windows PowerShell 5.1 or PowerShell 7 on Windows x64. No downloaded build tools.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..')).Path
$Stage = (Resolve-Path -LiteralPath $Stage).Path.TrimEnd('\')
$Output = [IO.Directory]::CreateDirectory($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)).FullName
if ($Output -eq $Stage -or $Output.StartsWith($Stage + '\', [StringComparison]::OrdinalIgnoreCase)) {
    throw 'Installer output must be outside the portable staging directory.'
}
if (-not [Environment]::Is64BitProcess) { throw 'Use 64-bit PowerShell on Windows.' }
if ($TestPackage -and $Output -eq (Join-Path $root 'dist')) { throw 'Test packages require a separate output directory.' }
& (Join-Path $PSScriptRoot 'licenses.ps1') -Portable $Stage
foreach ($required in @('ExcelMedic.exe', 'ExcelMedic.Core.dll', 'excelmedic-cli.exe', 'LICENSE', 'NOTICE', 'THIRD_PARTY_NOTICES.md', 'sbom.cdx.json')) {
    if (-not (Test-Path -LiteralPath (Join-Path $Stage $required) -PathType Leaf)) { throw "Staging file missing: $required" }
}

# A new release must use a new ProductCode. Testing never registers the real product.
$code = '{AF56D610-1782-4B22-9BAF-C954F040E15A}'
$upgradeCode = '{ADCE84FE-8264-40FB-9E5D-391F213F39EB}'
$name = 'ExcelMedic'
if ($TestPackage) {
    $name = 'ExcelMedic-PackageTest'
    $code = '{37CD6B64-BA10-4488-91B6-A813EF7999EA}'
    $upgradeCode = '{84439E4B-C582-4BA7-A554-CAB156A0F660}'
}
$version = '0.1.0'
$display = "$name $version-preview.1"
$cache = [IO.Directory]::CreateDirectory((Join-Path $root '.cache\installer')).FullName
$work = [IO.Directory]::CreateDirectory((Join-Path $cache ([guid]::NewGuid().ToString('N')))).FullName
$msiName = 'ExcelMedic-Windows-x64.msi'
$exeName = 'ExcelMedic-Setup-Windows-x64.exe'
$msi = Join-Path $work $msiName
$exe = Join-Path $work $exeName

function Invoke-MsiCom($Object, [string]$Member, [object[]]$Arguments = @(), [string]$Kind = 'InvokeMethod') {
    # COM must receive native strings/integers rather than decorated PowerShell path objects.
    for ($nArg = 0; $nArg -lt $Arguments.Length; $nArg++) {
        if ($null -ne $Arguments[$nArg]) { $Arguments[$nArg] = $Arguments[$nArg].PSObject.BaseObject }
    }
    $Object.GetType().InvokeMember($Member, $Kind, $null, $Object, $Arguments)
}
function Close-MsiCom($Object) {
    if ($null -ne $Object) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Object) }
}
function Invoke-MsiQuery([string]$Sql, [object[]]$Values = @(), [int]$StreamField = 0) {
    $view = $null
    $record = $null
    try {
        $view = Invoke-MsiCom $db 'OpenView' @($Sql)
        if ($Values.Length -gt 0) {
            $record = Invoke-MsiCom $engine 'CreateRecord' @([int]$Values.Length)
            for ($i = 0; $i -lt $Values.Length; $i++) {
                $value = $Values[$i]
                if ($null -eq $value) { continue }
                $field = $i + 1
                if ($field -eq $StreamField) {
                    Invoke-MsiCom $record 'SetStream' @($field, [string]$value)
                } elseif ($value -is [int]) {
                    Invoke-MsiCom $record 'IntegerData' @($field, $value) 'SetProperty'
                } else {
                    Invoke-MsiCom $record 'StringData' @($field, [string]$value) 'SetProperty'
                }
            }
            Invoke-MsiCom $view 'Execute' @($record)
        } else {
            Invoke-MsiCom $view 'Execute'
        }
        Invoke-MsiCom $view 'Close'
    } catch {
        throw "MSI database error $Sql $($_.Exception.Message)"
    } finally {
        Close-MsiCom $record
        Close-MsiCom $view
    }
}
function New-MsiTable([string]$Name, [string[]]$Columns, [string[]]$Keys) {
    $names = @()
    $types = @()
    foreach ($field in $Columns) {
        $parts = $field -split ' ', 2
        $quoted = ([char]96).ToString() + $parts[0] + [char]96
        $names += $quoted
        $types += "$quoted $($parts[1])"
    }
    $primary = @($Keys | ForEach-Object { ([char]96).ToString() + $_ + [char]96 }) -join ','
    $label = ([char]96).ToString() + $Name + [char]96
    Invoke-MsiQuery "CREATE TABLE $label ($($types -join ',') PRIMARY KEY $primary)"
    $parameters = (@('?') * $names.Length) -join ','
    $inserts[$Name] = "INSERT INTO $label ($($names -join ',')) VALUES ($parameters)"
}
function Add-MsiRow([string]$Table, [object[]]$Values) {
    [void](Invoke-MsiQuery $inserts[$Table] $Values)
}
function Get-ComponentGuid([string]$RelativePath) {
    $hash = [Security.Cryptography.SHA256]::Create()
    try {
        $material = [Text.Encoding]::UTF8.GetBytes("$upgradeCode/$($RelativePath.ToUpperInvariant())")
        $bytes = [byte[]]($hash.ComputeHash($material)[0..15])
        return [guid]::new($bytes).ToString('B').ToUpperInvariant()
    } finally { $hash.Dispose() }
}
function Add-PayloadDirectory([string]$Path) {
    if ($directoryIDs.ContainsKey($Path)) { return $directoryIDs[$Path] }
    $parent = Add-PayloadDirectory ([IO.Path]::GetDirectoryName($Path))
    $id = 'D{0:D6}' -f $directoryIDs.Count
    $directoryIDs.Add($Path, $id)
    Add-MsiRow 'Directory' @($id, $parent, "$id|$([IO.Path]::GetFileName($Path))")
    return $id
}

$engine = $db = $summary = $null
try {
    $engine = New-Object -ComObject WindowsInstaller.Installer
    $db = Invoke-MsiCom $engine 'OpenDatabase' @($msi, 3)
    $summary = Invoke-MsiCom $db 'SummaryInformation' @(20) 'GetProperty'
    $summaryValues = @{
        1 = [Int16]1252
        2 = 'Installation Database'
        3 = $display
        4 = 'ExcelMedic'
        7 = 'x64;1033'
        9 = [guid]::NewGuid().ToString('B').ToUpperInvariant()
        14 = 500
        15 = 10  # long names, internal compressed CAB, no elevation
        18 = 'ExcelMedic packaging'
        19 = 2
    }
    foreach ($key in $summaryValues.Keys) {
        Invoke-MsiCom $summary 'Property' @($key, $summaryValues[$key]) 'SetProperty'
    }
    Invoke-MsiCom $summary 'Persist'
    Close-MsiCom $summary
    $summary = $null

    $inserts = @{}
    New-MsiTable Property @('Property CHAR(72) NOT NULL','Value CHAR(0) NOT NULL LOCALIZABLE') Property
    New-MsiTable Directory @('Directory CHAR(72) NOT NULL','Directory_Parent CHAR(72)','DefaultDir CHAR(255) NOT NULL LOCALIZABLE') Directory
    New-MsiTable Component @('Component CHAR(72) NOT NULL','ComponentId CHAR(38)','Directory_ CHAR(72) NOT NULL','Attributes SHORT NOT NULL','Condition CHAR(255)','KeyPath CHAR(72)') Component
    New-MsiTable Feature @('Feature CHAR(38) NOT NULL','Feature_Parent CHAR(38)','Title CHAR(64) LOCALIZABLE','Description CHAR(255) LOCALIZABLE','Display SHORT','Level SHORT NOT NULL','Directory_ CHAR(72)','Attributes SHORT NOT NULL') Feature
    New-MsiTable FeatureComponents @('Feature_ CHAR(38) NOT NULL','Component_ CHAR(72) NOT NULL') @('Feature_', 'Component_')
    New-MsiTable File @('File CHAR(72) NOT NULL','Component_ CHAR(72) NOT NULL','FileName CHAR(255) NOT NULL LOCALIZABLE','FileSize LONG NOT NULL','Version CHAR(72)','Language CHAR(20)','Attributes SHORT','Sequence SHORT NOT NULL') File
    New-MsiTable Media @('DiskId SHORT NOT NULL','LastSequence SHORT NOT NULL','DiskPrompt CHAR(64) LOCALIZABLE','Cabinet CHAR(255)','VolumeLabel CHAR(32)','Source CHAR(72)') DiskId
    New-MsiTable Registry @('Registry CHAR(72) NOT NULL','Root SHORT NOT NULL','Key CHAR(255) NOT NULL LOCALIZABLE','Name CHAR(255) LOCALIZABLE','Value CHAR(0) LOCALIZABLE','Component_ CHAR(72) NOT NULL') Registry
    New-MsiTable RemoveFile @('FileKey CHAR(72) NOT NULL','Component_ CHAR(72) NOT NULL','FileName CHAR(255) LOCALIZABLE','DirProperty CHAR(72) NOT NULL','InstallMode SHORT NOT NULL') FileKey
    New-MsiTable Shortcut @('Shortcut CHAR(72) NOT NULL','Directory_ CHAR(72) NOT NULL','Name CHAR(128) NOT NULL LOCALIZABLE','Component_ CHAR(72) NOT NULL','Target CHAR(72) NOT NULL','Arguments CHAR(255)','Description CHAR(255) LOCALIZABLE','Hotkey SHORT','Icon_ CHAR(72)','IconIndex SHORT','ShowCmd SHORT','WkDir CHAR(72)') Shortcut
    New-MsiTable LaunchCondition @('Condition CHAR(255) NOT NULL','Description CHAR(255) NOT NULL LOCALIZABLE') Condition
    New-MsiTable AppSearch @('Property CHAR(72) NOT NULL','Signature_ CHAR(72) NOT NULL') @('Property','Signature_')
    New-MsiTable Signature @('Signature CHAR(72) NOT NULL','FileName CHAR(255) NOT NULL','MinVersion CHAR(20)','MaxVersion CHAR(20)','MinSize LONG','MaxSize LONG','MinDate LONG','MaxDate LONG','Languages CHAR(255)') Signature
    New-MsiTable RegLocator @('Signature_ CHAR(72) NOT NULL','Root SHORT NOT NULL','Key CHAR(255) NOT NULL','Name CHAR(255)','Type SHORT') Signature_
    New-MsiTable InstallExecuteSequence @('Action CHAR(72) NOT NULL','Condition CHAR(255)','Sequence SHORT') Action
    New-MsiTable InstallUISequence @('Action CHAR(72) NOT NULL','Condition CHAR(255)','Sequence SHORT') Action
    New-MsiTable Icon @('Name CHAR(72) NOT NULL','Data OBJECT NOT NULL') Name

    $properties = [ordered]@{
        ProductName = $display
        ProductCode = $code
        UpgradeCode = $upgradeCode
        ProductVersion = $version
        ProductLanguage = '1033'
        Manufacturer = 'ExcelMedic'
        INSTALLLEVEL = '1'
        ARPNOMODIFY = '1'
        ARPNOREPAIR = '1'
        ARPPRODUCTICON = 'ExcelMedic.ico'
    }
    foreach ($key in $properties.Keys) { Add-MsiRow Property @($key, $properties[$key]) }
    Invoke-MsiQuery $inserts.Icon @('ExcelMedic.ico', (Join-Path $root 'assets\ExcelMedic.ico')) 2
    Add-MsiRow LaunchCondition @('Installed OR (VersionNT64 AND NOT ALLUSERS)', 'Install for the current user on 64-bit Windows.')
    Add-MsiRow RegLocator @('Framework', 2, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Version', 18)
    Add-MsiRow AppSearch @('NETVERSION', 'Framework')
    Add-MsiRow LaunchCondition @('Installed OR NETVERSION << "4.8"', 'Install Microsoft .NET Framework 4.8 or 4.8.1 first.')
    Add-MsiRow Directory @('TARGETDIR', $null, 'SourceDir')
    Add-MsiRow Directory @('LocalAppDataFolder', 'TARGETDIR', '.')
    Add-MsiRow Directory @('ProgramsDir', 'LocalAppDataFolder', 'Programs')
    Add-MsiRow Directory @('ApplicationDir', 'ProgramsDir', "EXMEDIC|$name")
    Add-MsiRow Directory @('ProgramMenuFolder', 'TARGETDIR', '.')
    Add-MsiRow Feature @('Main', $null, $display, $null, 1, 1, 'ApplicationDir', 0)
    $directoryIDs = @{}
    $directoryIDs[$Stage] = 'ApplicationDir'

    $actions = [ordered]@{
        AppSearch = 50; LaunchConditions = 100; CostInitialize = 800; FileCost = 900; CostFinalize = 1000
        InstallValidate = 1400; InstallInitialize = 1500; ProcessComponents = 1600; UnpublishFeatures = 1800
        RemoveRegistryValues = 2600; RemoveShortcuts = 3200; RemoveFiles = 3500; RemoveFolders = 3600
        CreateFolders = 3700; InstallFiles = 4000; CreateShortcuts = 4500; WriteRegistryValues = 5000
        RegisterUser = 6000; RegisterProduct = 6100; PublishFeatures = 6300; PublishProduct = 6400
        InstallFinalize = 6600
    }
    foreach ($action in $actions.Keys) {
        Add-MsiRow InstallExecuteSequence @($action, $null, $actions[$action])
        if ($actions[$action] -le 1000) { Add-MsiRow InstallUISequence @($action, $null, $actions[$action]) }
    }
    Add-MsiRow InstallUISequence @('ExecuteAction', $null, 1300)
    $ddf = @('.OPTION EXPLICIT', '.Set CabinetNameTemplate=payload.cab', '.Set DiskDirectoryTemplate=.',
        '.Set Cabinet=ON', '.Set Compress=ON', '.Set CompressionType=MSZIP', '.Set MaxDiskSize=0',
        '.Set MaxCabinetSize=0', '.Set MaxDiskFileCount=0', '.Set UniqueFiles=ON')
    $n = 0
    $main = $null
    $entries = @(Get-ChildItem -LiteralPath $Stage -Recurse -Force | Sort-Object FullName)
    foreach ($file in $entries) {
        if ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Do not package junctions or symbolic links.' }
        if ($file.PSIsContainer) { continue }
        $relative = $file.FullName.Substring($Stage.Length + 1)
        if ($relative -match '[^\x20-\x7e]' -or $relative -match '[\[\]]') { throw "Use ASCII paths in staging: $relative" }
        $directory = Add-PayloadDirectory $file.DirectoryName
        $n++
        $id = 'F{0:D6}' -f $n
        $component = "C$n"
        $componentGuid = Get-ComponentGuid $relative
        $registry = "R$n"
        Add-MsiRow Component @($component, $componentGuid, $directory, 260, $null, $registry)
        Add-MsiRow Registry @($registry, 1, "Software\$name\Components", $componentGuid, '#1', $component)
        Add-MsiRow FeatureComponents @('Main', $component)
        $fileVersion = $null
        if ($file.Extension -in @('.exe', '.dll')) {
            $vi = $file.VersionInfo
            if ($vi.FileVersion) { $fileVersion = "$($vi.FileMajorPart).$($vi.FileMinorPart).$($vi.FileBuildPart).$($vi.FilePrivatePart)" }
        }
        Add-MsiRow File @($id, $component, "$id|$($file.Name)", [int]$file.Length, $fileVersion, $null, 16896, $n)
        if ($relative -eq 'ExcelMedic.exe') {
            $main = $component
            Add-MsiRow Shortcut @('StartMenu', 'ProgramMenuFolder', "EXMEDIC|$name", $component,
                "[#$id]", $null, $display, $null, 'ExcelMedic.ico', 0, 1, 'ApplicationDir')
        }
        [IO.File]::Copy($file.FullName, (Join-Path $work $id))
        $ddf += "$id $id"
    }
    if (-not $main) { throw 'Main executable is missing.' }
    foreach ($dir in $directoryIDs.Values) { Add-MsiRow RemoveFile @("Empty$dir", $main, $null, $dir, 2) }
    [IO.File]::WriteAllLines((Join-Path $work 'payload.ddf'), [string[]]$ddf, [Text.Encoding]::ASCII)
    Push-Location -LiteralPath $work
    try {
        & "$env:SystemRoot\System32\makecab.exe" /F payload.ddf | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "makecab failed ($LASTEXITCODE)." }
    } finally { Pop-Location }
    Add-MsiRow Media @(1, $n, $null, '#payload.cab', $null, $null)
    Invoke-MsiQuery 'INSERT INTO @_Streams@ (@Name@,@Data@) VALUES (?,?)'.Replace('@',[char]96) @('payload.cab', (Join-Path $work 'payload.cab')) 2
    Invoke-MsiCom $db 'Commit'
    Close-MsiCom $db
    $db = $null

    $compiler = Join-Path $env:SystemRoot 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    & $compiler /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /warnaserror+ /reference:System.Windows.Forms.dll `
        "/out:$exe" "/resource:$msi,package.msi" "/win32icon:$root\assets\ExcelMedic.ico" `
        "/win32manifest:$root\desktop\app.manifest" "$root\installer\Setup.cs"
    if ($LASTEXITCODE -ne 0) { throw "Bootstrapper build failed ($LASTEXITCODE)." }
    foreach ($item in @($msi, $exe)) {
        [IO.File]::Copy($item, (Join-Path $Output ([IO.Path]::GetFileName($item))), $true)
    }
    Write-Host "$display ($code) - $n files. Unsigned MSI and setup executable in $Output."
} finally {
    Close-MsiCom $summary
    Close-MsiCom $db
    Close-MsiCom $engine
    # Only generated files in the unique, verified build directory are removed.
    $absolute = [IO.Path]::GetFullPath($work)
    if ([IO.Path]::GetDirectoryName($absolute) -eq $cache -and [IO.Path]::GetFileName($absolute) -match '^[0-9a-f]{32}$') {
        Get-ChildItem -LiteralPath $absolute -File -Force | ForEach-Object { Remove-Item -LiteralPath $_.FullName -Force }
        Remove-Item -LiteralPath $absolute
    }
}
