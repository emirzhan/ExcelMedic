# SPDX-License-Identifier: Apache-2.0
# The approved package set is deliberately empty. Every new component requires review.
[CmdletBinding()]
param([switch]$Generate, [string]$Portable)

$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$version = '0.1.0-preview.1'
$files = [ordered]@{
    'LICENSE' = 'CFC7749B96F63BD31C3C42B5C471BF756814053E847C10F3EB003417BC523D30'
    'NOTICE' = 'C42E411A668ECEE0E172A69C1C0E86E54FD1CD748C9F3D56EB53D58B4B4C583C'
    'THIRD_PARTY_NOTICES.md' = 'E589AB764A17E1AD492F5C9A42471850A01656436561237B2975179F2732209A'
    'assets/ExcelMedic.ico' = '9B165BB1553F38C29AF8A36A34065BF72843E580AF5766AE253B1BC8485B3B81'
    'assets/banner.svg' = '1C859D90B05DB0FC016C5F688F458DEEC7F8C16B96626013630E8E7D72210FBD'
    'assets/logo.svg' = 'CA3A19FD8AD6094A1BE22475D53277D85E4719559C837E9C0B9A4835E3D1D449'
}
$projects = @('core/Core.csproj','cli/Cli.csproj','desktop/Desktop.csproj','tests/Tests.csproj','benchmarks/Benchmarks.csproj')
$system = @('System.IO.Compression','System.IO.Compression.FileSystem','System.Xml.Linq','System.Runtime.Serialization')
$notices = @('LICENSE','NOTICE','THIRD_PARTY_NOTICES.md','sbom.cdx.json')
$managed = @('ExcelMedic.exe','excelmedic-cli.exe','ExcelMedic.Core.dll')
$blocked = '^\.(tt[fc]|otf|woff2?|eot|fon|onnx|gguf|safetensors|pt|tflite|exe|dll|dylib|so|node|sys|lib|a|o|obj|msi|cab|nupkg|jar|wasm|pyd|zip|7z|rar|tgz|gz|pdb|bin|com|scr|ocx)$'

function Test-ReviewedFiles([string]$Base) {
    foreach ($key in $files.Keys) {
        $item = Join-Path $Base $key
        if (!(Test-Path -LiteralPath $item -PathType Leaf) -or
            (Get-FileHash -LiteralPath $item -Algorithm SHA256).Hash -ne $files[$key]) {
            throw "Missing or unreviewed notice or artwork: $key"
        }
    }
}

function Test-ProjectXml([string]$Path) {
    $reader = [Xml.XmlReader]::Create($Path)
    try {
        $doc = New-Object Xml.XmlDocument
        $doc.XmlResolver = $null
        $doc.Load($reader)
    } finally { $reader.Dispose() }
    foreach ($node in $doc.SelectNodes('//*')) {
        if ($node.LocalName -match '^(PackageReference|PackageDownload|PackageVersion|GlobalPackageReference|FrameworkReference|COMReference|NativeReference|Analyzer|Import|HintPath|UsingTask|Sdk|ToolReference|DotNetCliToolReference)$') {
            throw "Unapproved MSBuild dependency: $($node.LocalName) in $Path"
        }
        if ($node.HasAttribute('Sdk') -and $node.GetAttribute('Sdk') -ne 'Microsoft.NET.Sdk') {
            throw "Unapproved SDK in $Path"
        }
        if ($node.LocalName -eq 'Reference' -and $node.GetAttribute('Include') -notin $system) {
            throw "Unapproved assembly reference in $Path"
        }
        if ($node.LocalName -eq 'ProjectReference' -and $node.GetAttribute('Include').Replace('\','/') -ne '../core/Core.csproj') {
            throw "Unapproved project reference in $Path"
        }
        if ($node.LocalName -eq 'PackageLicenseExpression' -and $node.InnerText -ne 'Apache-2.0') {
            throw "Unexpected license expression in $Path"
        }
        if ($node.LocalName -in @('PublishSingleFile','SelfContained','PublishAot','PublishReadyToRun') -and $node.InnerText -ne 'false') {
            throw "Unreviewed runtime distribution in $Path"
        }
    }
    if ($Path.EndsWith('.props')) {
        if ($doc.Project.PropertyGroup.PackageLicenseExpression -ne 'Apache-2.0' -or
            $doc.Project.PropertyGroup.Version -ne $version) { throw 'Version or project license mismatch' }
    }
}

function Test-PackageGraph([string]$Project) {
    Test-ProjectXml $Project
    $dir = Split-Path -Parent $Project
    $graph = Get-Content -LiteralPath (Join-Path $dir 'packages.lock.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($graph.version -ne 1 -or !$graph.dependencies) { throw "Invalid lockfile for $Project" }
    foreach ($target in $graph.dependencies.PSObject.Properties) {
        foreach ($entry in $target.Value.PSObject.Properties) {
            if ($entry.Name -ne 'ExcelMedic.Core' -or $entry.Value.type -ne 'Project') {
                throw "Unreviewed direct or transitive package: $($entry.Name)"
            }
        }
    }
    $resolved = Join-Path $dir 'obj/project.assets.json'
    if (Test-Path -LiteralPath $resolved) {
        $state = Get-Content -LiteralPath $resolved -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($entry in $state.libraries.PSObject.Properties) {
            if ($entry.Name -ne "ExcelMedic.Core/$version" -or $entry.Value.type -ne 'project') {
                throw "Unexpected restore result: $($entry.Name)"
            }
        }
    }
}

function Test-SourceTree([string]$Directory, [string]$Prefix) {
    foreach ($entry in Get-ChildItem -LiteralPath $Directory -Force) {
        if ($entry.PSIsContainer -and $entry.Name -in @('.git','.cache','out','bin','obj','dist','.vs','.idea')) { continue }
        $relative = $Prefix + $entry.Name
        if ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Unreviewed link: $relative" }
        if ($entry.PSIsContainer) {
            Test-SourceTree $entry.FullName ($relative + '/')
            continue
        }
        if ($entry.Extension -match $blocked -or $entry.Name -match '(\.so\.\d|^packages\.config$|^package(-lock)?\.json$|^Cargo\.(toml|lock)$|^requirements.*\.txt$|^pyproject\.toml$)') {
            throw "Unreviewed dependency or binary: $relative"
        }
        if ($entry.Extension -match '^\.(.*proj|targets|props)$' -and $relative -notin $projects -and $relative -ne 'Directory.Build.props') {
            throw "Unreviewed project or build rules: $relative"
        }
        if ($entry.Extension -match '^\.(ico|svg|png|jpg|jpeg|gif|webp|bmp)$' -and !$files.Contains($relative) -and
            $relative -notmatch '^screenshots/[^/]+\.png$') { throw "Unreviewed visual: $relative" }
    }
}

function New-BomComponent([string]$Name, [string]$Type, [string]$Ref, [string]$Purpose) {
    return [ordered]@{
        type = $Type
        'bom-ref' = $Ref
        name = $Name
        version = $version
        description = $Purpose
        licenses = @([ordered]@{ license = [ordered]@{ id = 'Apache-2.0' } })
    }
}

Test-ReviewedFiles $root
Test-SourceTree $root ''
Test-ProjectXml (Join-Path $root 'Directory.Build.props')
foreach ($project in $projects) { Test-PackageGraph (Join-Path $root $project) }

$components = @(
    New-BomComponent 'ExcelMedic.exe' 'application' 'desktop' 'Windows x64 desktop client'
    New-BomComponent 'excelmedic-cli' 'application' 'cli' 'Console client'
    New-BomComponent 'ExcelMedic.Core.dll' 'library' 'core' 'Local processing engine and embedded translations'
    New-BomComponent 'ExcelMedic-Windows-x64.msi' 'application' 'msi' 'Project-authored user installation package'
    New-BomComponent 'ExcelMedic-Setup-Windows-x64.exe' 'application' 'setup' 'Project-authored launcher for the embedded MSI'
    New-BomComponent 'ExcelMedic.ico' 'file' 'icon' 'Original application artwork'
)
$components[-1]['hashes'] = @([ordered]@{alg='SHA-256';content=$files['assets/ExcelMedic.ico'].ToLowerInvariant()})
$bill = [ordered]@{
    '$schema' = 'https://cyclonedx.org/schema/bom-1.6.schema.json'
    bomFormat = 'CycloneDX'
    specVersion = '1.6'
    version = 1
    metadata = [ordered]@{
        component = New-BomComponent 'ExcelMedic' 'application' 'excelmedic' 'Windows release composition, excluding unbundled system components and build tools'
        properties = @(
            [ordered]@{name='excelmedic:platform';value='Windows x64, .NET Framework 4.8 or compatible update'}
            [ordered]@{name='excelmedic:installation';value='Windows Installer, system provided'}
        )
    }
    components = $components
    dependencies = @(
        [ordered]@{ref='excelmedic';dependsOn=@('desktop','cli','setup','msi')}
        [ordered]@{ref='desktop';dependsOn=@('core','icon')}
        [ordered]@{ref='cli';dependsOn=@('core')}
        [ordered]@{ref='core';dependsOn=@()}
        [ordered]@{ref='setup';dependsOn=@('msi','icon')}
        [ordered]@{ref='msi';dependsOn=@('desktop','cli','core')}
        [ordered]@{ref='icon';dependsOn=@()}
    )
}
$bomPath = Join-Path $root 'sbom.cdx.json'
if ($Generate) {
    $content = ($bill | ConvertTo-Json -Depth 16).Replace([Environment]::NewLine,"`n") + "`n"
    [IO.File]::WriteAllText($bomPath, $content, [Text.UTF8Encoding]::new($false))
}
$checked = Get-Content -LiteralPath $bomPath -Encoding UTF8 -Raw | ConvertFrom-Json
if (($checked | ConvertTo-Json -Depth 16 -Compress) -cne ($bill | ConvertTo-Json -Depth 16 -Compress)) {
    throw 'SBOM differs from the approved component graph'
}

if ($Portable) {
    $dir = (Resolve-Path -LiteralPath $Portable).Path
    foreach ($name in $notices) {
        $copy = Join-Path $dir $name
        if (!(Test-Path -LiteralPath $copy -PathType Leaf) -or
            (Get-FileHash -LiteralPath $copy).Hash -ne (Get-FileHash -LiteralPath (Join-Path $root $name)).Hash) {
            throw "Missing or altered release notice: $name"
        }
    }
    $found = @()
    foreach ($entry in Get-ChildItem -LiteralPath $dir -Recurse -Force) {
        if ($entry.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Unreviewed link: $($entry.Name)" }
        if ($entry.PSIsContainer) { continue }
        if ($entry.Extension -match $blocked) {
            if ($entry.Name -notin $managed -or $entry.DirectoryName -ne $dir) {
                throw "Unapproved staged binary: $($entry.Name)"
            }
            $assembly = [Reflection.AssemblyName]::GetAssemblyName($entry.FullName)
            if ($assembly.Name -ne $entry.BaseName -or $assembly.Version.ToString(3) -ne $version.Split('-')[0]) {
                throw "Unexpected assembly identity: $($entry.Name)"
            }
            $found += $entry.Name
        } elseif ($entry.Extension -match '^\.(cmd|vbs|ps1|bat|sh|js|hta|lnk|url)$') {
            throw "Unapproved staged script: $($entry.Name)"
        }
    }
    foreach ($name in $managed) { if ($name -notin $found) { throw "Missing release assembly: $name" } }
}
Write-Output "PASS Apache-2.0; $($projects.Count) projects; 0 external packages; reviewed notices and artwork; CycloneDX 1.6."
