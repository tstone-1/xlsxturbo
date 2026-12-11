# Has Microsoft Excel write the reference workbooks in tests/excel_native/.
#
# Each workbook holds one edge case the way Excel itself stores it: a blank cell
# beside an empty string, dates in the 1900 and the 1904 date system, formulas
# with their cached results, text that Excel would read as a number or formula,
# integers past Excel's 15 significant digits, and row and column outline groups
# (nested, collapsed, summary row above). tests/test_excel_native.py
# compares xlsxturbo's output for the same values with these files, and
# tests/excel_native/cases.json records, per file, the Excel version, the steps
# below in words, the cells involved and the behaviour expected of xlsxturbo.
#
# Values are entered through Range.Formula, which Excel parses the way it parses
# typed input (dates, a leading apostrophe), so the stored cells are what typing
# them produces. Two cells cannot be typed and say so: the empty string (a
# formula ="" pasted as values) and the control character (set through Value2).
#
# Usage, on Windows with Excel, in the logged-on desktop session (the paste
# goes through the clipboard):
#   pwsh -NoProfile -File scripts/make_excel_native_fixtures.ps1 -OutDir C:\excel-native
#
# The script refuses an -OutDir that already holds any of the files: the
# committed fixtures are originals and are never rewritten in place. Excel
# records the folder a workbook was saved in (x15ac:absPath in workbook.xml) and
# the Office user name as author and last editor, so pick a neutral folder.
# Each workbook is saved with RemovePersonalInformation on, which empties both
# names; Application.UserName does not reach lastModifiedBy (measured: the
# account name was still written). tests/test_excel_native.py fails on a fixture
# that names anyone. Copy the files into tests/excel_native/ and update the
# SHA-256 values in cases.json.

[CmdletBinding()]
param([Parameter(Mandatory = $true)][string]$OutDir)

$ErrorActionPreference = 'Stop'
$xlOpenXMLWorkbook = 51
$xlPasteValues = -4163

$files = @(
    'blank_and_empty_string.xlsx', 'dates_1900.xlsx', 'dates_1904.xlsx',
    'formula_cached_results.xlsx', 'text_lookalikes.xlsx', 'large_integers.xlsx',
    'outline_rows.xlsx', 'outline_rows_summary_above.xlsx', 'outline_columns.xlsx'
)

New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path
$existing = @($files | Where-Object { Test-Path -LiteralPath (Join-Path $OutDir $_) })
if ($existing.Count -gt 0) {
    Write-Output "[ERROR] $OutDir already holds: $($existing -join ', ')"
    exit 2
}

# Enters each value the way typing it into the cell does.
function Set-Typed($sheet, [string]$address, [string]$text) {
    $sheet.Range($address).Formula = $text
}

function Save-Book($book, [string]$name) {
    $book.RemovePersonalInformation = $true
    $target = Join-Path $OutDir $name
    $book.SaveAs($target, $xlOpenXMLWorkbook)
    $book.Close($false)
    Write-Output "[OK] $target"
}

$excel = New-Object -ComObject Excel.Application
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    Write-Output "Excel $((Get-Item (Join-Path $excel.Path 'EXCEL.EXE')).VersionInfo.ProductVersion), country $($excel.International(1))"

    # blank_and_empty_string.xlsx
    $book = $excel.Workbooks.Add()
    $s = $book.Worksheets.Item(1)
    Set-Typed $s 'A1' 'value'
    # A2 stays untouched: a blank cell.
    Set-Typed $s 'A3' '=""'
    $s.Range('A3').Copy() | Out-Null
    $s.Range('A3').PasteSpecial($xlPasteValues) | Out-Null
    $excel.CutCopyMode = 0
    Set-Typed $s 'A4' '=""'
    $s.Range('A5').NumberFormat = '0.00'
    Set-Typed $s 'B1' 'isblank'
    foreach ($r in 2..5) { Set-Typed $s "B$r" "=ISBLANK(A$r)" }
    Save-Book $book 'blank_and_empty_string.xlsx'

    # dates_1900.xlsx and dates_1904.xlsx: the same typed entries.
    $dates = @('1900-01-01', '1900-02-28', '1900-02-29', '1900-03-01', '1904-01-01',
               '2024-01-15 13:45:30', '9999-12-31', '1899-12-31')
    foreach ($system in 1900, 1904) {
        $book = $excel.Workbooks.Add()
        if ($system -eq 1904) { $book.Date1904 = $true }
        $s = $book.Worksheets.Item(1)
        Set-Typed $s 'A1' 'date'
        for ($i = 0; $i -lt $dates.Count; $i++) { Set-Typed $s "A$($i + 2)" $dates[$i] }
        Save-Book $book "dates_$system.xlsx"
    }

    # formula_cached_results.xlsx: the layout df_to_xlsx writes for a frame
    # {"n": [1, 2]} with five formula_columns.
    $book = $excel.Workbooks.Add()
    $s = $book.Worksheets.Item(1)
    $headers = @('n', 'f', 's', 'b', 'e', 'z')
    for ($c = 0; $c -lt $headers.Count; $c++) { $s.Cells.Item(1, $c + 1).Formula = $headers[$c] }
    Set-Typed $s 'A2' '1'
    Set-Typed $s 'A3' '2'
    foreach ($r in 2, 3) {
        Set-Typed $s "B$r" "=A$r*2"
        Set-Typed $s "C$r" "=""x""&A$r"
        Set-Typed $s "D$r" "=A$r>1"
        Set-Typed $s "E$r" '=1/0'
        Set-Typed $s "F$r" '=""'
    }
    Save-Book $book 'formula_cached_results.xlsx'

    # text_lookalikes.xlsx
    $book = $excel.Workbooks.Add()
    $s = $book.Worksheets.Item(1)
    Set-Typed $s 'A1' 'text'
    Set-Typed $s 'A2' "'=1+1"
    Set-Typed $s 'A3' "'001"
    Set-Typed $s 'A4' "'TRUE"
    Set-Typed $s 'A5' '  pad  '
    Set-Typed $s 'A6' '_x0041_'
    $s.Range('A7').Value2 = "a$([char]1)b"
    Save-Book $book 'text_lookalikes.xlsx'

    # large_integers.xlsx
    $book = $excel.Workbooks.Add()
    $s = $book.Worksheets.Item(1)
    Set-Typed $s 'A1' 'big'
    Set-Typed $s 'A2' '9007199254740993'
    Set-Typed $s 'A3' '12345678901234567890'
    Set-Typed $s 'A4' '123456789012345'
    Set-Typed $s 'A5' '9007199254740992'
    Save-Book $book 'large_integers.xlsx'

    # outline_rows.xlsx and outline_rows_summary_above.xlsx: Data > Group on
    # rows 3:6 and 8:12, a nested group 9:10, which is then collapsed through
    # its summary row (Range.ShowDetail, the + / - button).
    foreach ($above in $false, $true) {
        $book = $excel.Workbooks.Add()
        $s = $book.Worksheets.Item(1)
        if ($above) { $s.Outline.SummaryRow = 0 }  # xlSummaryAbove
        Set-Typed $s 'A1' 'n'
        foreach ($r in 2..15) { Set-Typed $s "A$r" "$($r - 1)" }
        $s.Rows('3:6').Group() | Out-Null
        $s.Rows('8:12').Group() | Out-Null
        $s.Rows('9:10').Group() | Out-Null
        $summary = if ($above) { 8 } else { 11 }
        $s.Rows($summary).ShowDetail = $false
        Save-Book $book $(if ($above) { 'outline_rows_summary_above.xlsx' } else { 'outline_rows.xlsx' })
    }

    # outline_columns.xlsx: columns C:D grouped and collapsed through summary
    # column E, columns F:G grouped and left open.
    $book = $excel.Workbooks.Add()
    $s = $book.Worksheets.Item(1)
    $letters = 'a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'
    for ($c = 0; $c -lt $letters.Count; $c++) {
        $s.Cells.Item(1, $c + 1).Formula = $letters[$c]
        $s.Cells.Item(2, $c + 1).Formula = "$($c + 1)"
    }
    $s.Columns('C:D').Group() | Out-Null
    $s.Columns('F:G').Group() | Out-Null
    $s.Columns(5).ShowDetail = $false
    Save-Book $book 'outline_columns.xlsx'
}
finally {
    foreach ($b in @($excel.Workbooks)) { $b.Close($false) }
    $excel.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
}
