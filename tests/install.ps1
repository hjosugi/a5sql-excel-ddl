# Run with an installed Python 3.9+ (the fixture uses no network or real A5 installation).
param([Parameter(Mandatory)][string] $Python)
$ErrorActionPreference = 'Stop'
$root = Join-Path ([IO.Path]::GetTempPath()) ('a5-install-' + [guid]::NewGuid().ToString('N'))
$oldLocal = $env:LOCALAPPDATA
$oldArch = $env:PROCESSOR_ARCHITECTURE
$oldNative = $env:PROCESSOR_ARCHITEW6432
$source = Join-Path $PSScriptRoot '../install.ps1'
$standalone = Join-Path $root 'install.ps1'
$a5 = Join-Path $root 'A5 portable'
$fixtureExe = Join-Path $a5 'A5M2.exe'
$fixturePython = $Python
$usePython = $true

# Limit automatic discovery to this test's simulated running A5 and interpreter.
function Get-Process([string] $Name) {
    if ($Name -eq 'A5M2') { [pscustomobject]@{Path=$fixtureExe} }
}
function Get-Command([string] $Name, $CommandType, [switch] $All) {
    if ($Name -eq 'python.exe' -and $usePython) {
        [pscustomobject]@{Source=$fixturePython}
    }
}
function Invoke-WebRequest([string] $Uri, [string] $OutFile, [switch] $UseBasicParsing) {
    if ($Uri -ne 'https://www.python.org/ftp/python/3.14.10/python-3.14.10-embed-arm64.zip') {
        throw "Incorrect download URL: $Uri"
    }
    [IO.File]::WriteAllText($OutFile, 'simulated damaged archive')
}

try {
    $env:LOCALAPPDATA = Join-Path $root 'local app data'
    [void][IO.Directory]::CreateDirectory($a5)
    [IO.File]::WriteAllText($fixtureExe, '')
    Copy-Item -LiteralPath $source -Destination $standalone
    & $standalone
    $menu = Join-Path $a5 'scripts/TreeDB/ExcelDdl.dms'
    $packages = Join-Path $env:LOCALAPPDATA 'A5ExcelDDL/packages'
    $initialHash = (Get-FileHash $menu).Hash
    $timestamp = [IO.File]::GetLastWriteTimeUtc($menu)
    $bytes = [IO.File]::ReadAllBytes($menu)
    if ([BitConverter]::ToString($bytes,0,3) -ne 'EF-BB-BF') { throw 'Missing DMonkey UTF-8 BOM' }
    $initial = (Get-ChildItem $packages -Directory).FullName
    $key = [IO.Path]::GetFileName($initial)
    if (-not [IO.File]::ReadAllText($menu).Contains(('var packageVersion = "' + $key + '";'))) {
        throw 'A5 launcher references the wrong package'
    }
    & $standalone -A5Directory $a5 -Python $Python
    if ([IO.File]::GetLastWriteTimeUtc($menu) -ne $timestamp -or @(Get-ChildItem $packages -Directory).Count -ne 1) {
        throw 'Repeat installation changed the active package'
    }

    # An interrupted or damaged prior installation can be repaired in place.
    [IO.File]::WriteAllText((Join-Path $initial 'native.py'), 'damaged fixture')
    & $standalone -A5Directory $fixtureExe -Python $Python
    $repairedHash = (Get-FileHash $menu).Hash
    if ($initialHash -eq $repairedHash) { throw 'Repair did not activate a fresh package' }
    & $standalone
    if ((Get-FileHash $menu).Hash -ne $repairedHash -or @(Get-ChildItem $packages -Directory).Count -ne 2) {
        throw 'Repaired installation was not reused'
    }

    $usePython = $false
    $env:PROCESSOR_ARCHITEW6432 = 'ARM64'
    $env:PROCESSOR_ARCHITECTURE = 'x86'
    try {
        & $standalone
        throw 'Invalid download was accepted'
    } catch {
        if ($_.Exception.Message -notlike '*SHA-256*') { throw }
    }
    if ((Get-FileHash $menu).Hash -ne $repairedHash -or
        @(Get-ChildItem (Split-Path $packages) -Filter '.install-*').Count) { throw 'Failed installation left a change' }
    Write-Output 'PASS: standalone install, discovery, reinstallation, repair, ARM64 download check and failure cleanup'
} finally {
    $env:LOCALAPPDATA = $oldLocal
    $env:PROCESSOR_ARCHITECTURE = $oldArch
    $env:PROCESSOR_ARCHITEW6432 = $oldNative
    if ([IO.Directory]::Exists($root)) { [IO.Directory]::Delete($root, $true) }
}
