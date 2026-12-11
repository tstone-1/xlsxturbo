# Prints, as JSON, what Excel itself reads from given cells of a workbook.
#
# The XML a writer produces is what tests/test_excel_native.py compares in CI.
# What Excel makes of that XML (a recalculated formula, a number past 15
# digits, a cell it counts as blank) only Excel can say; this script asks it.
# The opt-in tests in that module call it with XLSXTURBO_EXCEL=1 on Windows with
# Excel installed.
#
# Usage:
#   pwsh -NoProfile -File scripts/excel_read_cells.ps1 -Path book.xlsx -Cells A2,A3
#
# For each cell: Value2 and its .NET type, Text (as displayed), Formula,
# HasFormula, PrefixCharacter (an apostrophe when the cell has quotePrefix) and
# ISBLANK, evaluated on the first sheet. A file Excel cannot open exits 2.

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string[]]$Cells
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
    $result = [ordered]@{ date1904 = [bool]$book.Date1904; cells = [ordered]@{} }
    foreach ($address in ($Cells -split ',')) {
        $cell = $sheet.Range($address)
        $value = $cell.Value2
        $result.cells[$address] = [ordered]@{
            value  = $value
            type   = if ($null -eq $value) { 'null' } else { $value.GetType().Name }
            text   = $cell.Text
            formula = $cell.Formula
            has_formula = [bool]$cell.HasFormula
            prefix = $cell.PrefixCharacter
            isblank = [bool]$sheet.Evaluate("ISBLANK($address)")
        }
    }
    $book.Close($false)
    $result | ConvertTo-Json -Depth 4 -Compress
}
finally {
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
