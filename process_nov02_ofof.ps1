# Quick script to process the November 02 OFR files and generate the final report

$sourceFolder = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026"
$destPath    = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route Report - 2026\\Out of route report_November 2026.xlsx"

# Ensure destination folder exists
$destDir = Split-Path $destPath -Parent
if(-not (Test-Path $destDir)) { New-Item -ItemType Directory -Force -Path $destDir }

# Helper functions
function Split-Combo { param($txt); if($txt -match '^(\S+)\s+(\d+)$'){ return @{Route=$matches[1]; Body=$matches[2]} } else { return @{Route=$txt; Body=''} } }
function Split-Dt   { param($dt);  $parts = $dt -split '\s+'; if($parts.Count -ge 2){ return @{Date=$parts[0]; Time=$parts[1]} } else { return @{Date=$dt; Time=''} } }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# ----- Vectras -----
$vecFile = Join-Path $sourceFolder 'OFR - Nov 02 Vec.xls'
$allVec = @()
if(Test-Path $vecFile){
    $wb = $excel.Workbooks.Open($vecFile,$false,$true)
    $ws = $wb.Worksheets.Item(1)
    $rows = $ws.UsedRange.Rows.Count
    for($r=2;$r -le $rows;$r++){
        $obj     = $ws.Cells.Item($r,2).Text   # Object
        $zoneIn  = $ws.Cells.Item($r,3).Text   # Zone In (date+time)
        $zoneName= $ws.Cells.Item($r,4).Text
        $zonePos = $ws.Cells.Item($r,5).Text
        $addr    = $ws.Cells.Item($r,6).Text
        $o = Split-Combo $obj
        $d = Split-Dt $zoneIn
        $allVec += [pscustomobject]@{Route=$o.Route; BodyNumber=$o.Body; Date=$d.Date; Time=$d.Time; Geofence=$zoneName; Address=$zonePos; Extra=$addr}
    }
    $wb.Close($false)
} else { Write-Error "Vec file not found: $vecFile" }

# ----- Cartrack -----
$carFile = Join-Path $sourceFolder 'OFR - Nov 02 Car.xls'
$allCar = @()
if(Test-Path $carFile){
    $wb = $excel.Workbooks.Open($carFile,$false,$true)
    $ws = $wb.Worksheets.Item(1)
    $rows = $ws.UsedRange.Rows.Count
    for($r=2;$r -le $rows;$r++){
        $group = $ws.Cells.Item($r,2).Text
        if($group -notmatch 'out[- ]of[- ]route group'){ continue }
        $desc = $ws.Cells.Item($r,3).Text   # Description
        $arr  = $ws.Cells.Item($r,4).Text   # Arrival Time
        $geo  = $ws.Cells.Item($r,5).Text   # Geofence
        $o = Split-Combo $desc
        $d = Split-Dt $arr
        $allCar += [pscustomobject]@{Route=$o.Route; BodyNumber=$o.Body; Date=$d.Date; Time=$d.Time; Geofence=$geo; Notes=''}
    }
    $wb.Close($false)
} else { Write-Error "Car file not found: $carFile" }

# Sort data
$allVec = $allVec | Sort-Object Route, {[int]$_.BodyNumber}, Date, Time
$allCar = $allCar | Sort-Object Route, {[int]$_.BodyNumber}, Date, Time

# ----- Write output workbook -----
$wbOut = $excel.Workbooks.Add()
# Vec sheet
$vecWs = $wbOut.Worksheets.Item(1); $vecWs.Name='Vec'
$vecHeaders = 'Route','BodyNumber','Date','Time','Geofence','Address','Extra'
for($c=1;$c -le $vecHeaders.Count;$c++){ $vecWs.Cells.Item(1,$c).Value2 = $vecHeaders[$c-1] }
$row=2
foreach($rec in $allVec){
    $col=1
    foreach($h in $vecHeaders){ $vecWs.Cells.Item($row,$col).Value2 = $rec.$h; $col++ }
    $row++
}
# Car sheet
$carWs = $wbOut.Worksheets.Add()
$carWs.Name='Car'
$carHeaders = 'Route','BodyNumber','Date','Time','Geofence','Notes'
for($c=1;$c -le $carHeaders.Count;$c++){ $carWs.Cells.Item(1,$c).Value2 = $carHeaders[$c-1] }
$row=2
foreach($rec in $allCar){
    $col=1
    foreach($h in $carHeaders){ $carWs.Cells.Item($row,$col).Value2 = $rec.$h; $col++ }
    $row++
}

# Save (overwrite if exists)
if(Test-Path $destPath){ Remove-Item -Force $destPath }
$wbOut.SaveAs($destPath)
$wbOut.Close($false)

$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

Write-Host "✅ Report generated at $destPath"
