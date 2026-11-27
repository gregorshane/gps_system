# PowerShell script to process OFR Excel files for 2026-11-02 (robust version)
# Use explicit Windows paths (escaped) and a temporary output location to avoid SaveAs issues.
$vecPath = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Vec.xls"
$carPath = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Car.xls"
# Temporary output file (no spaces, no parentheses)
$tempPath = "C:\\Users\\USER\\Desktop\\AIBrain\\OFR_Temp_Output.xlsx"
# Final destination (desired location)
$finalPath = "C:\\Users\\USER\\Desktop\\AIBrain\\02-Journal\\Daily BAU Reports\\Out of Route (OFR)\\2026-11-02 - Daily Out of Route Report.xlsx"

# Ensure final directory exists
$finalDir = Split-Path $finalPath -Parent
if (-not (Test-Path $finalDir)) { New-Item -ItemType Directory -Force -Path $finalDir | Out-Null }
# Remove any existing temp file
if (Test-Path $tempPath) { Remove-Item -Force $tempPath }

# Start Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function Process-VecSheet($path) {
    $wb = $excel.Workbooks.Open($path, $false, $true)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rowCount = $used.Rows.Count
    $data = @()
    for ($r = 2; $r -le $rowCount; $r++) {
        $objVal = $ws.Cells.Item($r, 2).Text
        $dateTimeVal = $ws.Cells.Item($r, 3).Text
        $zoneName = $ws.Cells.Item($r, 4).Text
        $zonePos = $ws.Cells.Item($r, 5).Text
        $colF = $ws.Cells.Item($r, 6).Text
        $colG = $ws.Cells.Item($r, 7).Text
        $route = $null; $body = $null
        if ($objVal -match "^(\S+)\s+(\d+)$") { $route = $matches[1]; $body = [int]$matches[2] } else { $route = $objVal }
        $date = $null; $time = $null
        if ($dateTimeVal -match "^(\S+)\s+(\S+)$") { $date = $matches[1]; $time = $matches[2] } else { $date = $dateTimeVal }
        $data += [pscustomobject]@{
            Route = $route; BodyNumber = $body; Date = $date; Time = $time; ZoneName = $zoneName; ZonePos = $zonePos; ColF = $colF; ColG = $colG
        }
    }
    $wb.Close($false)
    return $data
}

function Process-CarSheet($path) {
    $wb = $excel.Workbooks.Open($path, $false, $true)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rowCount = $used.Rows.Count
    $data = @()
    for ($r = 2; $r -le $rowCount; $r++) {
        $group = $ws.Cells.Item($r, 2).Text
        if ($group -notmatch "out[- ]of[- ]route group") { continue }
        $colA = $ws.Cells.Item($r, 1).Text
        $colC = $ws.Cells.Item($r, 3).Text
        $colD = $ws.Cells.Item($r, 4).Text
        $data += [pscustomobject]@{ Group = $group; ColA = $colA; ColC = $colC; ColD = $colD }
    }
    $wb.Close($false)
    return $data
}

$vecData = Process-VecSheet $vecPath
$vecSorted = $vecData | Sort-Object -Property Route, BodyNumber, Date, Time
$carData = Process-CarSheet $carPath

# Create new workbook for output
$destWb = $excel.Workbooks.Add()
# Vec sheet
$vecWs = $destWb.Worksheets.Item(1)
$vecWs.Name = "Vec"
$vecHeaders = @("Route","BodyNumber","Date","Time","ZoneName","ZonePos","ColF","ColG")
for ($c=0;$c -lt $vecHeaders.Length;$c++) { $vecWs.Cells.Item(1,$c+1).Value2 = $vecHeaders[$c] }
$row = 2
foreach ($rowObj in $vecSorted) {
    $col = 1
    foreach ($prop in $vecHeaders) {
        $val = $rowObj.$prop
        if ($null -eq $val) { $val = "" }
        $vecWs.Cells.Item($row,$col).Value2 = [string]$val
        $col++
    }
    $row++
}
# Car sheet (add after Vec)
$carWs = $destWb.Worksheets.Add()
$carWs.Name = "Car"
$carHeaders = @("Group","ColA","ColC","ColD")
for ($c=0;$c -lt $carHeaders.Length;$c++) { $carWs.Cells.Item(1,$c+1).Value2 = $carHeaders[$c] }
$row = 2
foreach ($rowObj in $carData) {
    $col = 1
    foreach ($prop in $carHeaders) {
        $val = $rowObj.$prop
        if ($null -eq $val) { $val = "" }
        $carWs.Cells.Item($row,$col).Value2 = [string]$val
        $col++
    }
    $row++
}
# Save to temporary location first
$destWb.SaveAs($tempPath, 51)
$destWb.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

# Move temporary file to final destination (overwrites if exists)
Move-Item -Force -Path $tempPath -Destination $finalPath
Write-Output "OFR processing completed. Final file saved to $finalPath"
