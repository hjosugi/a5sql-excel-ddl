param([Parameter(Mandatory)][string] $A5Directory, [string] $Python)
$ErrorActionPreference = 'Stop'
$a5 = (Resolve-Path -LiteralPath $A5Directory).ProviderPath
if (-not (Test-Path -LiteralPath (Join-Path $a5 'A5M2.exe') -PathType Leaf)) {
    throw 'Specify the directory containing A5M2.exe.'
}
if ($Python) {
    $command = $Python
    $arguments = @()
} elseif (Get-Command py.exe -ErrorAction SilentlyContinue) {
    $command = 'py.exe'
    $arguments = @('-3')
} else {
    $command = 'python.exe'
    $arguments = @()
}
$interpreter = & $command @arguments -c 'import sys; assert sys.version_info >= (3, 9); print(sys.executable)'
if ($LASTEXITCODE -ne 0 -or -not $interpreter) { throw 'Python 3.9 or newer is required.' }
$base = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'A5ExcelDDL'
$tree = Join-Path $a5 'scripts/TreeDB'
$null = [IO.Directory]::CreateDirectory($base)
$null = [IO.Directory]::CreateDirectory($tree)
foreach ($name in 'workbook.py','native.py','postgres.sql','vbaProject.bin') {
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot "addon/$name") -Destination $base -Force
}
[IO.File]::WriteAllText((Join-Path $base 'python-path.txt'), $interpreter)
# DMonkey uses the BOM to recognize a Unicode script on Japanese Windows.
$scriptText = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'addon/ExcelDdl.dms'))
[IO.File]::WriteAllText((Join-Path $tree 'ExcelDdl.dms'), ($scriptText -replace '\r?\n', "`r`n"), [Text.UTF8Encoding]::new($true))
Write-Output "Installed $tree/ExcelDdl.dms"
