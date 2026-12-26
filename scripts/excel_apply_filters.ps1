# Lets Excel apply the autofilter of every sheet again and prints, as JSON, the
# rows hidden in the file and the rows hidden afterwards.
#
# Excel does not filter when it opens a file, so a file with filter conditions
# also has to hide the rows they exclude. Whether xlsxturbo hides the rows Excel
# would hide only Excel can say. tests/test_filters.py calls this with
# XLSXTURBO_EXCEL=1 on Windows with Excel installed.
#
# Usage:
#   pwsh -NoProfile -File scripts/excel_apply_filters.ps1 -Path book.xlsx
#
# Every sheet needs an autofilter. A file Excel cannot open exits 2.

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Path
)

$ErrorActionPreference = 'Stop'

function Get-HiddenRow($Range) {
    , @(foreach ($row in $Range.Rows) { if ($row.Hidden) { [int]$row.Row } })
}

$full = (Resolve-Path -LiteralPath $Path).Path
$excel = New-Object -ComObject Excel.Application
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    try {
        $book = $excel.Workbooks.Open($full, 0, $true)
    }
    catch {
        Write-Output "[ERROR] Excel could not open ${full}: $($_.Exception.Message)"
        exit 2
    }
    $result = [ordered]@{}
    foreach ($sheet in $book.Worksheets) {
        $range = $sheet.AutoFilter.Range
        $before = Get-HiddenRow $range
        [void]$sheet.AutoFilter.ApplyFilter()
        $result[$sheet.Name] = [ordered]@{ file = $before; excel = Get-HiddenRow $range }
    }
    $book.Close($false)
    $result | ConvertTo-Json -Depth 4 -Compress
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
