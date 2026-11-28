param([Parameter(Mandatory)][string] $EpplusDll)
$ErrorActionPreference = 'Stop'
Add-Type -Path (Resolve-Path -LiteralPath $EpplusDll)
if ($PSVersionTable.PSEdition -eq 'Core') {
    [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance)
}
$package = New-Object OfficeOpenXml.ExcelPackage
$memory = New-Object IO.MemoryStream
try {
    $null = $package.Workbook.Worksheets.Add('Sheet1')
    $package.Workbook.CreateVBAProject()
    $project = $package.Workbook.VbaProject
    # EPPlus 4 initializes this from the build host's ANSI code page.
    $setter = $project.GetType().GetProperty('CodePage').GetSetMethod($true)
    $null = $setter.Invoke($project, @([int]932))
    $module = $project.Modules.AddModule('A5Ddl')
    $source = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'A5Ddl.bas'))
    $module.Code = (($source -replace '(?m)^Attribute VB_Name[^\n]*\n', '') -replace '\r?\n', "`r`n")
    $package.SaveAs($memory)
    $memory.Position = 0
    Add-Type -AssemblyName System.IO.Compression
    $zip = [IO.Compression.ZipArchive]::new($memory, [IO.Compression.ZipArchiveMode]::Read, $true)
    try {
        $entry = $zip.GetEntry('xl/vbaProject.bin').Open()
        $result = New-Object IO.MemoryStream
        try {
            $entry.CopyTo($result)
            [IO.File]::WriteAllBytes((Join-Path $PSScriptRoot '../addon/vbaProject.bin'), $result.ToArray())
        } finally { $entry.Dispose(); $result.Dispose() }
    } finally { $zip.Dispose() }
} finally { $package.Dispose(); $memory.Dispose() }
