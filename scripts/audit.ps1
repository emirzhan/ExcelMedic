# SPDX-License-Identifier: Apache-2.0
# Check only files intended for the repository. Do not print matching lines.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
Push-Location (Join-Path $PSScriptRoot '..')
try {
    $paths = @(git ls-files --cached)
    if ($LASTEXITCODE -ne 0 -or !$paths.Count) { throw 'No tracked source files.' }
    $secrets = '(?i)(?:gh[pousr]_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{25,}|AKIA[A-Z0-9]{16}|sk-[A-Za-z0-9_-]{32,}|-----BEGIN [A-Z ]*PRIVATE KEY-----|(?:password|access_token|api_key)\s*[:=]\s*["''][^"'']{6,}|[a-z]:[\\/]Users[\\/][^\\/]+[\\/])'
    foreach ($p in $paths) {
        if ($p -match '(?i)(^|/)(?:.env$|\.vs/|\.cache/|bin/|obj/|dist/|out/)|\.(?:pem|key|pfx|p12|user|suo|log|bak|tmp)$') { throw "Unexpected private file: $p" }
        if ($p -match '\.(png|ico|xlsx)$') { continue }
        $text = [IO.File]::ReadAllText((Join-Path $PWD $p))
        if ($text -match $secrets) { throw "Review possible secret or developer path in $p" }
        if ($p -match '^(core|desktop|cli)/.+\.cs$' -and $text -match 'WebClient|HttpClient|Process\.Start|DllImport|System\.Net\.Sockets|BinaryFormatter|DtdProcessing\.Parse|XmlUrlResolver') {
            throw "Review network, native or execution API in $p"
        }
        if ($p -match '\.(cs|ps1|xaml|yml|tsv)$' -and ($text -match '\r(?!\n)|[ \t]+\r?\n' -or !$text.EndsWith([char]10))) { throw "Whitespace error: $p" }
    }
    & ./scripts/licenses.ps1
    Write-Output "PASS static checks on $($paths.Count) tracked paths."
} finally { Pop-Location }
