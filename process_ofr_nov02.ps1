$srcVec = 'C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Vec.xls'
$srcCar = 'C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Car.xls'
$outDir = 'C:\\Users\\USER\\Desktop\\AIBrain\\02-Journal\\Daily BAU Reports\\Out of Route (OFR)'
$outPath = Join-Path $outDir '2026-11-02 - Daily Out of Route Report.md'

if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

function Process-Vec {
    param($file)
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $wb = $excel.Workbooks.Open($file)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rowCount = $used.Rows.Count
    $md = "## OFR‑Vec (Vector)
"
    # Header from columns B‑G (2‑7)
    $headers = @()
    for ($c=2;$c -le 7;$c++) { $headers += $used.Cells.Item(1,$c).Text }
    # Expected split: Object -> Route (text) & Body Number (num)
    $md += "| Route | Body Number | Date | Time | Zone Name | Zone Position |
"
    $md += "|---|---|---|---|---|---|
"
    $data = @()
    for ($r=2;$r -le $rowCount;$r++) {
        $obj = $used.Cells.Item($r,2).Text
        $route = $obj -replace "\s+\d+$",""
        $bodyNum = $obj -replace "^.*\s+(\d+)$","$1"
        $dateTime = $used.Cells.Item($r,4).Text
        $date = $dateTime -replace "\s+.*$",""
        $time = $dateTime -replace "^.*\s+",""
        $zoneName = $used.Cells.Item($r,6).Text
        $zonePos = $used.Cells.Item($r,7).Text
        $data += [pscustomobject]@{Route=$route;Body=$bodyNum;Date=$date;Time=$time;ZoneName=$zoneName;ZonePos=$zonePos}
    }
    $sorted = $data | Sort-Object Route,Body,Date,Time
    foreach ($item in $sorted) {
        $md += "| $($item.Route) | $($item.Body) | $($item.Date) | $($item.Time) | $($item.ZoneName) | $($item.ZonePos) |
"
    }
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ws) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    return $md
}

function Process-Car {
    param($file)
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $wb = $excel.Workbooks.Open($file)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rowCount = $used.Rows.Count
    $md = "## OFR‑Car (Cartrack)
"
    # Identify rows where column B contains "out-of-route group"
    $data = @()
    for ($r=2;$r -le $rowCount;$r++) {
        $group = $used.Cells.Item($r,2).Text
        if ($group -match "out[- ]of[- ]route" ) {
            $colA = $used.Cells.Item($r,1).Text
            $desc = $used.Cells.Item($r,3).Text
            $routeBody = $used.Cells.Item($r,4).Text
            $data += [pscustomobject]@{ColA=$colA;Description=$desc;RouteBody=$routeBody}
        }
    }
    $md += "| Column A | Description | Route / Body |
"
    $md += "|---|---|---|
"
    foreach ($item in $data) {
        $md += "| $($item.ColA) | $($item.Description) | $($item.RouteBody) |
"
    }
    $wb.Close($false)
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ws) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($wb) | Out-Null
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    return $md
}

$report = "# Daily Out of Route Report for 2026‑11‑02`n`n"
$report += Process-Vec -file $srcVec
$report += "`n"
$report += Process-Car -file $srcCar

$report | Out-File -Encoding UTF8 $outPath
Write-Host "Report written to $outPath"
