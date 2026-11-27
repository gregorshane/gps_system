# PowerShell script (simplified) to create OFR Excel output
$vecPath = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Vec.xls"
$carPath = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Car.xls"
$finalPath = "C:\\Users\\USER\\Desktop\\AIBrain\\02-Journal\\Daily BAU Reports\\Out of Route (OFR)\\2026-11-02 - Daily Out of Route Report.xlsx"
# Ensure final directory exists
$finalDir = Split-Path $finalPath -Parent
if (-not (Test-Path $finalDir)) { New-Item -ItemType Directory -Force -Path $finalDir | Out-Null }
# Start Excel COM
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
function Process-Vec($path){
    $wb = $excel.Workbooks.Open($path,$false,$true)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rows = $used.Rows.Count
    $out = @()
    for($r=2;$r -le $rows;$r++){
        $obj = $ws.Cells.Item($r,2).Text
        $dt = $ws.Cells.Item($r,3).Text
        $zone = $ws.Cells.Item($r,4).Text
        $pos = $ws.Cells.Item($r,5).Text
        $f = $ws.Cells.Item($r,6).Text
        $g = $ws.Cells.Item($r,7).Text
        $route=$null;$body=$null
        if($obj -match '^(\S+)\s+(\d+)$'){ $route=$matches[1]; $body=[int]$matches[2] } else { $route=$obj }
        $date=$null;$time=$null
        if($dt -match '^(\S+)\s+(\S+)$'){ $date=$matches[1]; $time=$matches[2] } else { $date=$dt }
        $out += [pscustomobject]@{Route=$route;BodyNumber=$body;Date=$date;Time=$time;ZoneName=$zone;ZonePos=$pos;ColF=$f;ColG=$g}
    }
    $wb.Close($false)
    return $out
}
function Process-Car($path){
    $wb = $excel.Workbooks.Open($path,$false,$true)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rows = $used.Rows.Count
    $out = @()
    for($r=2;$r -le $rows;$r++){
        $group = $ws.Cells.Item($r,2).Text
        if($group -notmatch 'out[- ]of[- ]route group'){ continue }
        $a = $ws.Cells.Item($r,1).Text
        $c = $ws.Cells.Item($r,3).Text
        $d = $ws.Cells.Item($r,4).Text
        $out += [pscustomobject]@{Group=$group;ColA=$a;ColC=$c;ColD=$d}
    }
    $wb.Close($false)
    return $out
}
$vec = Process-Vec $vecPath | Sort-Object Route,BodyNumber,Date,Time
$car = Process-Car $carPath
# New workbook
$wb = $excel.Workbooks.Add()
# Vec sheet
$vecWs = $wb.Worksheets.Item(1)
$vecWs.Name = 'Vec'
$vecHeaders = @('Route','BodyNumber','Date','Time','ZoneName','ZonePos','ColF','ColG')
for($c=0;$c -lt $vecHeaders.Count;$c++){ $vecWs.Cells.Item(1,$c+1).Value2 = $vecHeaders[$c] }
$row=2
foreach($rowObj in $vec){
    $col=1
    foreach($h in $vecHeaders){
        $val=$rowObj.$h
        if($null -eq $val){ $val='' }
        $vecWs.Cells.Item($row,$col).Value2 = [string]$val
        $col++
    }
    $row++
}
# Car sheet (add new)
$carWs = $wb.Worksheets.Add()
$carWs.Name = 'Car'
$carHeaders = @('Group','ColA','ColC','ColD')
for($c=0;$c -lt $carHeaders.Count;$c++){ $carWs.Cells.Item(1,$c+1).Value2 = $carHeaders[$c] }
$row=2
foreach($rowObj in $car){
    $col=1
    foreach($h in $carHeaders){
        $val=$rowObj.$h
        if($null -eq $val){ $val='' }
        $carWs.Cells.Item($row,$col).Value2 = [string]$val
        $col++
    }
    $row++
}
# Save directly to final path (no temp)
$wb.SaveAs($finalPath)
$wb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
Write-Output "OFR Excel file saved to $finalPath"
