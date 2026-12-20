# Rebuild the Word-exported test PDFs in tests/fixtures/word.
#
# Needs Microsoft Word on Windows. The PDFs are committed, so this only has to
# run when a case is added or changed:
#
#     powershell -File scripts/make_word_fixtures.ps1
#
# Every table has its header row(s) set to repeat on each page, as Word users do.
# Word can hang writing straight into some folders, so each PDF is exported to
# TEMP first and then moved.
param([string]$Out = (Join-Path $PSScriptRoot "..\tests\fixtures\word"))

New-Item -ItemType Directory -Force $Out | Out-Null
$w = New-Object -ComObject Word.Application
$w.DisplayAlerts = 0

function Add-Table($d, [string[]]$lines, [int]$headerRows = 1) {
    $start = $d.Content.End - 1
    $d.Content.InsertAfter(($lines -join "`r") + "`r")
    $t = $d.Range($start, $d.Content.End - 1).ConvertToTable(1)  # 1 = split on tabs
    $t.Borders.Enable = $true
    for ($i = 1; $i -le $headerRows; $i++) { $t.Rows.Item($i).HeadingFormat = -1 }
    , $t
}

function Export($d, $name) {
    $tmp = "$env:TEMP\xlknife_word_$name"
    $d.ExportAsFixedFormat($tmp, 17)  # 17 = PDF
    $d.Close(0)
    Move-Item $tmp (Join-Path $Out $name) -Force
    "wrote $name"
}

function Rows($prefix, $n) { 1..$n | ForEach-Object { "{0}{1:D3}`tItem {1}`t{2}" -f $prefix, $_, ($_ % 7) } }

try {
    # 1. Long table, header repeated on every page
    $d = $w.Documents.Add(); $d.Content.InsertAfter("Case 1`r")
    $null = Add-Table $d (@("Code`tItem`tQty") + (Rows "A" 90))
    Export $d "repeat.pdf"

    # 2. Header with an empty first cell and a duplicate name
    $d = $w.Documents.Add(); $d.Content.InsertAfter("Case 2`r")
    $null = Add-Table $d (@("`tQty`tQty") + (Rows "B" 90))
    Export $d "empty_dup_header.pdf"

    # 3. Two header rows, both repeated
    $d = $w.Documents.Add(); $d.Content.InsertAfter("Case 3`r")
    $null = Add-Table $d (@("Code`tItem`tQty", "(id)`t(name)`t(pcs)") + (Rows "C" 90)) 2
    Export $d "two_header_rows.pdf"

    # 4. A different table with the same column count at the top of the next page
    $d = $w.Documents.Add(); $d.Content.InsertAfter("Case 4`r")
    $null = Add-Table $d (@("Code`tItem`tQty") + (Rows "D" 5))
    $end = $d.Content.End - 1; $d.Range($end, $end).InsertBreak(7)  # 7 = page break
    $null = Add-Table $d @("Month`tRevenue`tProfit", "Jan`t100`t10", "Feb`t200`t20")
    Export $d "new_table_same_width.pdf"

    # 5. Tall rows that Word breaks across pages (its default)
    $d = $w.Documents.Add(); $d.Content.InsertAfter("Case 5`r")
    $long = (1..60 | ForEach-Object { "word$_" }) -join " "
    $t = Add-Table $d (@("Code`tNotes`tQty") + (1..25 | ForEach-Object { "E{0:D3}`tStart {0} $long end {0}`t{0}" -f $_ }))
    $t.Rows.AllowBreakAcrossPages = -1
    Export $d "row_breaks.pdf"

    # 6. Merged cell, empty cell, multi-line cell
    $d = $w.Documents.Add(); $d.Content.InsertAfter("Case 6`r")
    $t = Add-Table $d (@("Code`tItem`tQty") + (Rows "F" 6))
    $t.Cell(3, 2).Range.Text = "First line`vSecond line"
    $t.Cell(4, 3).Range.Text = ""
    $t.Cell(5, 2).Merge($t.Cell(5, 3))
    $t.Cell(5, 2).Range.Text = "Merged across Item and Qty"
    Export $d "merged_empty_multiline.pdf"
}
catch { "error: $($_.Exception.Message)" }
finally { $w.Quit() }
