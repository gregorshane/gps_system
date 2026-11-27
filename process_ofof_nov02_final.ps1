# PowerShell script to process OFR Excel files for 2026-11-02 (final version)
# Use Windows style paths to avoid COM SaveAs issues
$vecPath = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Vec.xls"
$carPath = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\November 2026\\OFR - Nov 02 Car.xls"
$destPath = "C:\\Users\\USER\\Desktop\\AIBrain\\02-Journal\\Daily BAU Reports\\Out of Route (OFR)\\2026-11-02 - Daily Out of Route Report.xlsx"

# Ensure destination directory exists
$destDir = Split-Path $destPath -Parent
if (-not (Test-Path $destDir)) { New-Item -ItemType Directory -Force -Path $destDir | Out-Null }
# Remove any existing file so SaveAs can overwrite
if (Test-Path $destPath) { Remove-Item -Force $destPath }

# Start Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function Process-VecSheet($path) {
    $wb = $excel.Workbooks.Open($path, $false, $true) # readonly
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rowCount = $used.Rows.Count
    $data = @()
    for ($r = 2; $r -le $rowCount; $r++) {
        $objVal = $ws.Cells.Item($r, 2).Text   # Column B = Object
        $dateTimeVal = $ws.Cells.Item($r, 3).Text   # Column C = DateTime (combined)
        $zoneName = $ws.Cells.Item($r, 4).Text   # Column D
        $zonePos = $ws.Cells.Item($r, 5).Text   # Column E
        $colF = $ws.Cells.Item($r, 6).Text   # Column F (preserve)
        $colG = $ws.Cells.Item($r, 7).Text   # Column G (preserve)
        # Split Object into Route and BodyNumber (e.g., "ROUTE 123")
        $route = $null; $body = $null
        if ($objVal -match "^(\S+)\s+(\d+)$") {
            $route = $matches[1]
            $body = [int]$matches[2]
        } else {
            $route = $objVal
        }
        # Split DateTime into Date and Time (space separator)
        $date = $null; $time = $null
        if ($dateTimeVal -match "^(\S+)\s+(\S+)$") {
            $date = $matches[1]
            $time = $matches[2]
        } else {
            $date = $dateTimeVal
        }
        $data += [pscustomobject]@{
            Route = $route
            BodyNumber = $body
            Date = $date
            Time = $time
            ZoneName = $zoneName
            ZonePos = $zonePos
            ColF = $colF
            ColG = $colG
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
        $group = $ws.Cells.Item($r, 2).Text   # assume column B holds group name
        if ($group -notmatch "out[- ]of[- ]route group") { continue }
        $colA = $ws.Cells.Item($r, 1).Text   # Column A (preserve)
        $colC = $ws.Cells.Item($r, 3).Text   # Column C (preserve)
        $colD = $ws.Cells.Item($r, 4).Text   # Column D (preserve)
        $data += [pscustomobject]@{
            Group = $group
            ColA = $colA
            ColC = $colC
            ColD = $colD
        }
    }
    $wb.Close($false)
    return $data
}

# Process both sheets
$vecData = Process-VecSheet $vecPath
$vecSorted = $vecData | Sort-Object -Property Route, BodyNumber, Date, Time
$carData = Process-CarSheet $carPath

# Create destination workbook
$destWb = $excel.Workbooks.Add()
# Vec sheet (first sheet)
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
# Car sheet (new sheet)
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
# Save workbook as .xlsx (51 = xlOpenXMLWorkbook)
$destWb.SaveAs($destPath, 51)
$destWb.Close($false)

# Quit Excel
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
Write-Output "OFR processing completed. File saved to $destPath"
