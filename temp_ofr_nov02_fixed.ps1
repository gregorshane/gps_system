$src = 'C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Vec.xls'
$outDir = 'C:\\Users\\USER\\Desktop\\AIBrain\\02-Journal\\Daily BAU Reports\\Out of Route (OFR)'
$outPath = Join-Path $outDir '2026-11-02 - Daily Out of Route Report.md'

# Ensure output directory exists
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$workbook = $excel.Workbooks.Open($src)
$sheet = $workbook.Worksheets.Item(1)
$used = $sheet.UsedRange
$rows = $used.Rows.Count

# Build markdown header from first row (assumed headers in row 1)
$header = @()
for ($c = 2; $c -le 7; $c++) {
    $header += $used.Cells.Item(1, $c).Text
}
$separator = $header | ForEach-Object { '---' }

$md = "# Daily Out of Route Report for 2026-11-02`n`n"
$md += "| " + ($header -join " | ") + " |`n"
$md += "| " + ($separator -join " | ") + " |`n"

# Data rows start at row 2
for ($r = 2; $r -le $rows; $r++) {
    $rowVals = @()
    for ($c = 2; $c -le 7; $c++) {
        $rowVals += $used.Cells.Item($r, $c).Text
    }
    $md += "| " + ($rowVals -join " | ") + " |`n"
}

$workbook.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($sheet) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($workbook) | Out-Null
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

$md | Out-File -Encoding UTF8 $outPath
Write-Host "Report written to $outPath"
