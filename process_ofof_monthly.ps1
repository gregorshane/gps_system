# ---------------------------------------------------------
#   OFR Monthly Consolidation – Generic for any month
# ---------------------------------------------------------
param(
    [ValidateSet('October','November','December')]
    [string] $Month = 'November'   # default; change when you run
)

# ---------- Config ----------
$sourceFolder = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route - Portal Report\\$Month 2026"
$destPath     = "C:\\Hazel File\\Report\\Overspeeding\\Out of Route - Fs\\Out of Route Report - 2026\\Out of route report_$Month 2026.xlsx"
$logFile      = "$PSScriptRoot\\processed_dates_$Month.txt"
$tempPath     = "C:\\Temp\\OFR_${Month}_Temp.xlsx"

# Ensure temp dir exists
if(-not (Test-Path (Split-Path $tempPath))) { New-Item -ItemType Directory -Force -Path (Split-Path $tempPath) }

# Load processed dates (or create blank)
$processed = @()
if(Test-Path $logFile) { $processed = Get-Content $logFile }

# Helper to split "Object"/"Description" into Route and BodyNumber
function Split-Combo {
    param($txt)
    if($txt -match '^(?<route>\S+)\s+(?<body>\d+)$'){
        return @{Route=$matches['route']; Body=$matches['body']}
    }
    return @{Route=$txt; Body=$null}
}
# Helper to split date‑time column into Date and Time
function Split-Dt {
    param($dt)
    if($dt -match '^(?<date>\S+)\s+(?<time>\S+)$'){
        return @{Date=$matches['date']; Time=$matches['time']}
    }
    return @{Date=$dt; Time=$null}
}

# ---------- Start Excel COM ----------
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# ---------- Process Vectras ----------
$allVec = @()
Get-ChildItem $sourceFolder -Filter '*Vec*.xls*' -File |
    Sort-Object LastWriteTime -Descending |
    ForEach-Object {
        $day = ($_ .BaseName -replace '.*(\d{4}-\d{2}-\d{2}).*','$1')
        if($processed -contains $day){ return }   # skip processed day

        $wb = $excel.Workbooks.Open($_.FullName,$false,$true)
        $ws = $wb.Worksheets.Item(1)
        $rows = $ws.UsedRange.Rows.Count
        for($r=2;$r -le $rows;$r++){
            $obj = $ws.Cells.Item($r,2).Text
            $zoneIn = $ws.Cells.Item($r,3).Text
            $zoneName = $ws.Cells.Item($r,4).Text
            $zonePos  = $ws.Cells.Item($r,5).Text
            $addr     = $ws.Cells.Item($r,6).Text

            $o = Split-Combo $obj
            $d = Split-Dt $zoneIn
            $allVec += [pscustomobject]@{
                Route=$o.Route; BodyNumber=$o.Body;
                Date=$d.Date; Time=$d.Time;
                Geofence=$zoneName; Address=$zonePos; Extra=$addr
            }
        }
        $wb.Close($false)
        $processed += $day
    }

# ---------- Process Cartrack ----------
$allCar = @()
Get-ChildItem $sourceFolder -Filter '*Car*.xls*' -File |
    Sort-Object LastWriteTime -Descending |
    ForEach-Object {
        $day = ($_ .BaseName -replace '.*(\d{4}-\d{2}-\d{2}).*','$1')
        if($processed -contains $day){ return }

        $wb = $excel.Workbooks.Open($_.FullName,$false,$true)
        $ws = $wb.Worksheets.Item(1)
        $rows = $ws.UsedRange.Rows.Count
        for($r=2;$r -le $rows;$r++){
            $group = $ws.Cells.Item($r,2).Text
            if($group -notmatch 'out[- ]of[- ]route group'){ continue }

            $desc = $ws.Cells.Item($r,3).Text
            $arr  = $ws.Cells.Item($r,4).Text
            $geo  = $ws.Cells.Item($r,5).Text

            $o = Split-Combo $desc
            $d = Split-Dt $arr
            $allCar += [pscustomobject]@{
                Route=$o.Route; BodyNumber=$o.Body;
                Date=$d.Date; Time=$d.Time;
                Geofence=$geo; Notes=''
            }
        }
        $wb.Close($false)
        $processed += $day
    }

# ---------- Sort ----------
$allVec = $allVec | Sort-Object Route, BodyNumber, Date, Time
$allCar = $allCar | Sort-Object Route, BodyNumber, Date, Time

# ---------- Write to temporary workbook ----------
$wbOut = $excel.Workbooks.Add()

# Vectras sheet
$vecWs = $wbOut.Worksheets.Item(1); $vecWs.Name='Vec'
$vecHeaders = 'Route','BodyNumber','Date','Time','Geofence','Address','Extra'
1..$vecHeaders.Count | % { $vecWs.Cells.Item(1,$_).Value2 = $vecHeaders[$_-1] }
$row=2
foreach($r in $allVec){
    $col=1
    foreach($h in $vecHeaders){
        $vecWs.Cells.Item($row,$col).Value2 = $r.$h
        $col++
    }
    $row++
}

# Cartrack sheet
$carWs = $wbOut.Worksheets.Add()
$carWs.Name='Car'
$carHeaders = 'Route','BodyNumber','Date','Time','Geofence','Notes'
1..$carHeaders.Count | % { $carWs.Cells.Item(1,$_).Value2 = $carHeaders[$_-1] }
$row=2
foreach($r in $allCar){
    $col=1
    foreach($h in $carHeaders){
        $carWs.Cells.Item($row,$col).Value2 = $r.$h
        $col++
    }
    $row++
}

# Save temp workbook (Excel infers .xlsx from extension)
$wbOut.SaveAs($tempPath)
$wbOut.Close($false)

# ---------- Replace final workbook ----------
if(Test-Path $destPath){ Remove-Item -Force $destPath }
Move-Item -Force $tempPath $destPath

# ---------- Cleanup ----------
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

# ---------- Persist processed dates ----------
$processed | Sort-Object -Unique | Set-Content $logFile

Write-Host "✅ $Month 2026 OFR report generated at $destPath"
