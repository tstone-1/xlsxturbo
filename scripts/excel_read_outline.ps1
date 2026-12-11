# Prints, as JSON, the row and column outline Excel itself reads from a workbook.
#
# tests/test_outline_groups.py compares the outline XML xlsxturbo writes with
# workbooks Excel wrote itself (tests/excel_native/outline_*.xlsx). Whether
# Excel builds the same outline from both files only Excel can say; this script
# asks it. The opt-in tests call it with XLSXTURBO_EXCEL=1 on Windows with Excel
# installed.
#
# Usage:
#   pwsh -NoProfile -File scripts/excel_read_outline.ps1 -Path book.xlsx -Rows 15 -Columns 8
#
# For rows 1..Rows and columns 1..Columns of the first sheet: OutlineLevel and
# Hidden. Also the sheet's Outline.SummaryRow and SummaryColumn (1 below/right,
# 0 above/left). A file Excel cannot open exits 2.

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][int]$Rows,
    [Parameter(Mandatory = $true)][int]$Columns
)

$ErrorActionPreference = 'Stop'
$full = (Resolve-Path -LiteralPath $Path).Path
$excel = New-Object -ComObject Excel.Application
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    try {
        $book = $excel.Workbooks.Open($full, 0, $true)
    }
    catch {
        Write-Output "[ERROR] Excel could not open ${full}: $($_.Exception.Message)"
        exit 2
    }
    $sheet = $book.Worksheets.Item(1)
    $result = [ordered]@{
        summary_row    = [int]$sheet.Outline.SummaryRow
        summary_column = [int]$sheet.Outline.SummaryColumn
        rows           = [ordered]@{}
        columns        = [ordered]@{}
    }
    foreach ($n in 1..$Rows) {
        $row = $sheet.Rows($n)
        $result.rows["$n"] = @([int]$row.OutlineLevel, [bool]$row.Hidden)
    }
    foreach ($n in 1..$Columns) {
        $column = $sheet.Columns($n)
        $result.columns["$n"] = @([int]$column.OutlineLevel, [bool]$column.Hidden)
    }
    $book.Close($false)
    $result | ConvertTo-Json -Depth 4 -Compress
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
