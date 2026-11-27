# Inspect first few rows of a source XLS file
$ErrorActionPreference = "Stop"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function Show-FirstRows($path) {
    Write-Host "Opening $path"
    $wb = $excel.Workbooks.Open($path)
    $ws = $wb.Worksheets.Item(1)
    $used = $ws.UsedRange
    $rowCount = $used.Rows.Count
    $colCount = $used.Columns.Count
    Write-Host "Rows=$rowCount, Columns=$colCount"
    $max = [Math]::Min($rowCount,5)
    for ($i = 1; $i -le $max; $i++) {
        $vals = @()
        for ($j = 1; $j -le $colCount; $j++) {
            $vals += $ws.Cells($i,$j).Value2
        }
        Write-Host ("Row " + $i + ": " + ($vals -join ', '))
    }
    $wb.Close($false)
}

# Paths to the two Nov 02 files
$base = "C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route - Portal Report\November 2026"
$car = Join-Path $base "OFR - Nov 02 Car.xls"
$vec = Join-Path $base "OFR - Nov 02 Vec.xls"
Show-FirstRows $car
Show-FirstRows $vec

$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
