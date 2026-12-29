$ErrorActionPreference = 'Stop'
Push-Location (Join-Path $PSScriptRoot '../dist')
try {
    $files = 'ExcelMedic-Setup-Windows-x64.exe','ExcelMedic-Windows-x64.msi','ExcelMedic-Portable-Windows-x64.zip','ExcelMedic-Source.zip','sbom.cdx.json','THIRD_PARTY_NOTICES.md'
    $sums = foreach ($name in $files) {
        $h = Get-FileHash -LiteralPath $name -Algorithm SHA256
        "$($h.Hash.ToLowerInvariant())  $name"
    }
    [IO.File]::WriteAllText((Join-Path $PWD 'SHA256SUMS.txt'), ($sums -join [char]10)+[char]10, [Text.Encoding]::ASCII)
    $sums
} finally { Pop-Location }
