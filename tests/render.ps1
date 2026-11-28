param([Parameter(Mandatory,Position=0)][string] $Workbook, [Parameter(Mandatory,Position=1)][string] $OutputSql)
$ErrorActionPreference = 'Stop'
$excel = New-Object -ComObject Excel.Application
$book = $null
try {
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 2  # Apply the user's Excel macro policy.
    $book = $excel.Workbooks.Open((Resolve-Path -LiteralPath $Workbook).ProviderPath, 0, $true)
    $macro = "'" + $book.Name.Replace("'","''") + "'!BuildWorkbookDDL"
    $ddl = $excel.Run($macro)
    [IO.File]::WriteAllText($OutputSql, $ddl, [Text.UTF8Encoding]::new($false))
} finally {
    if ($null -ne $book) { $book.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
