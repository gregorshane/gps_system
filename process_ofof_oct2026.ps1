# PowerShell script to copy OFR data (Oct 2026) into the formatted report
# Source folder containing the portal Excel files (Vec and Car)
$sourceFolder = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\October 2026"
# Destination formatted workbook (assumed .xlsx). Adjust extension if needed.
$destPath = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route Report - 2026\\Out of route report_October 2026.xlsx"

# Ensure destination directory exists
$destDir = Split-Path $destPath -Parent
if (-not (Test-Path $destDir)) { New-Item -ItemType Directory -Force -Path $destDir | Out-Null }

# Temp path to avoid COM SaveAs issues (simple name, no spaces)
$tempPath = "$env:TEMP\\OFR_Oct2026_Temp.xlsx"
if (Test-Path $tempPath) { Remove-Item -Force $tempPath }

# Start Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function Process-Vec($filePath) {
    $wb = $excel.Workbooks.Open($filePath, $false, $true)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rows = $used.Rows.Count
    $result = @()
    for ($r = 2; $r -le $rows; $r++) {
        $obj = $ws.Cells.Item($r,2).Text   # Column B – Object
        $dt  = $ws.Cells.Item($r,3).Text   # Column C – DateTime (combined)
        $zoneName = $ws.Cells.Item($r,4).Text
        $zonePos  = $ws.Cells.Item($r,5).Text
        $colF = $ws.Cells.Item($r,6).Text
        $colG = $ws.Cells.Item($r,7).Text
        # Split Object into Route and BodyNumber (e.g., "ROUTE 123")
        $route = $null; $body = $null
        if ($obj -match "^(\S+)\s+(\d+)$") { $route = $matches[1]; $body = [int]$matches[2] } else { $route = $obj }
        # Split DateTime into Date and Time (space separator)
        $date = $null; $time = $null
        if ($dt -match "^(\S+)\s+(\S+)$") { $date = $matches[1]; $time = $matches[2] } else { $date = $dt }
        $result += [pscustomobject]@{
            Route = $route; BodyNumber = $body; Date = $date; Time = $time; ZoneName = $zoneName; ZonePos = $zonePos; ColF = $colF; ColG = $colG
        }
    }
    $wb.Close($false)
    return $result
}

function Process-Car($filePath) {
    $wb = $excel.Workbooks.Open($filePath, $false, $true)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rows = $used.Rows.Count
    $result = @()
    for ($r = 2; $r -le $rows; $r++) {
        $group = $ws.Cells.Item($r,2).Text   # Column B – group name
        if ($group -notmatch "out[- ]of[- ]route group") { continue }
        $colA = $ws.Cells.Item($r,1).Text
        $colC = $ws.Cells.Item($r,3).Text
        $colD = $ws.Cells.Item($r,4).Text
        $result += [pscustomobject]@{ Group = $group; ColA = $colA; ColC = $colC; ColD = $colD }
    }
    $wb.Close($false)
    return $result
}

# Gather all source files
$vecFiles = Get-ChildItem -Path $sourceFolder -Filter "*Vec*.xls*" -File
$carFiles = Get-ChildItem -Path $sourceFolder -Filter "*Car*.xls*" -File

# Process each file type (concatenate results across the month)
$allVec = @()
foreach ($f in $vecFiles) { $allVec += Process-Vec $f.FullName }
$allCar = @()
foreach ($f in $carFiles) { $allCar += Process-Car $f.FullName }

# Sort Vec data as per guidelines
$allVec = $allVec | Sort-Object -Property Route, BodyNumber, Date, Time

# -------------------------------------------------
# Write data into a new workbook (temporary)
$wbOut = $excel.Workbooks.Add()
# --- Vec sheet ---
$vecWs = $wbOut.Worksheets.Item(1)
$vecWs.Name = "Vec"
$vecHeaders = @("Route","BodyNumber","Date","Time","ZoneName","ZonePos","ColF","ColG")
for ($c=0;$c -lt $vecHeaders.Count;$c++) { $vecWs.Cells.Item(1,$c+1).Value2 = $vecHeaders[$c] }
$row = 2
foreach ($rowObj in $allVec) {
    $col = 1
    foreach ($h in $vecHeaders) {
        $val = $rowObj.$h
        if ($null -eq $val) { $val = "" }
        $vecWs.Cells.Item($row,$col).Value2 = [string]$val
        $col++
    }
    $row++
}
# --- Car sheet ---
$carWs = $wbOut.Worksheets.Add()
$carWs.Name = "Car"
$carHeaders = @("Group","ColA","ColC","ColD")
for ($c=0;$c -lt $carHeaders.Count;$c++) { $carWs.Cells.Item(1,$c+1).Value2 = $carHeaders[$c] }
$row = 2
foreach ($rowObj in $allCar) {
    $col = 1
    foreach ($h in $carHeaders) {
        $val = $rowObj.$h
        if ($null -eq $val) { $val = "" }
        $carWs.Cells.Item($row,$col).Value2 = [string]$val
        $col++
    }
    $row++
}
# Save to temporary location
$wbOut.SaveAs($tempPath)
$wbOut.Close($false)

# -------------------------------------------------
# Move the prepared temporary workbook to the final destination, overwriting any existing file
if (Test-Path $destPath) {
    Remove-Item -Force $destPath -ErrorAction SilentlyContinue
}
Move-Item -Force -Path $tempPath -Destination $destPath

# Clean up COM objects
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
Write-Output "OFR data for October 2026 copied into formatting file: $destPath"
