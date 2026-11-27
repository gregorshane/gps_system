# PowerShell script to generate Out of Route report for November 02
$ErrorActionPreference = "Stop"

# Paths
$sourceFolder = 'C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route - Portal Report\November 2026'
$destFolder = 'C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route Report - 2026'
$destFile = Join-Path $destFolder 'Out of route report_November 2026.xlsx'
$tempPath = 'C:\Temp\Nov02_Temp.xlsx'

# Clean any previous temp or destination files
if (Test-Path $tempPath) { Remove-Item -Force $tempPath }
if (Test-Path $destFile) { Remove-Item -Force $destFile }

# Ensure folders exist
if (-not (Test-Path $destFolder)) { New-Item -ItemType Directory -Force -Path $destFolder | Out-Null }
if (-not (Test-Path (Split-Path $tempPath -Parent))) { New-Item -ItemType Directory -Force -Path (Split-Path $tempPath -Parent) | Out-Null }

# Kill any lingering Excel processes (safer for this task)
Get-Process excel -ErrorAction SilentlyContinue | Stop-Process -Force

# Start Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# Create a new workbook with two sheets (Vec and Car)
$wbOut = $excel.Workbooks.Add()
# Ensure we have at least two worksheets
while ($wbOut.Worksheets.Count -lt 2) { $wbOut.Worksheets.Add() | Out-Null }
# Rename first two worksheets
$wbOut.Worksheets.Item(1).Name = 'Vec'
$wbOut.Worksheets.Item(2).Name = 'Car'
# Remove any extra sheets beyond the first two
while ($wbOut.Worksheets.Count -gt 2) { $wbOut.Worksheets.Item($wbOut.Worksheets.Count).Delete() }

# Process source files
$sourceFiles = Get-ChildItem -Path $sourceFolder -Filter 'OFR - Nov 02 *.xls'
# Pre-fetch sheet references
$wsVec = $wbOut.Worksheets.Item(1)
$wsCar = $wbOut.Worksheets.Item(2)
foreach ($file in $sourceFiles) {
    $srcPath = $file.FullName
    $sheetName = if ($file.BaseName -match 'Vec') { 'Vec' } else { 'Car' }
    Write-Host "Processing $srcPath into sheet $sheetName"
    $wbIn = $excel.Workbooks.Open($srcPath)
    $wsIn = $wbIn.Worksheets.Item(1)
    $wsOut = if ($sheetName -eq 'Vec') { $wsVec } else { $wsCar }
    $lastRow = $wsOut.Cells($wsOut.Rows.Count, 2).End(-4162).Row + 1
    $used = $wsIn.UsedRange
    $rowCount = $used.Rows.Count
    for ($i = 2; $i -le $rowCount; $i++) {
        $obj = $wsIn.Cells($i,2).Value2
        if ($null -eq $obj -or $obj -match '^(Page|Geofence Visit Report|Dates:|Zone in/out|Object:|$)') { continue }
        $wsOut.Cells($lastRow,2).Value2 = [string] $obj
        $wsOut.Cells($lastRow,3).Value2 = [string] $wsIn.Cells($i,3).Value2
        $wsOut.Cells($lastRow,4).Value2 = [string] $wsIn.Cells($i,4).Value2
        $wsOut.Cells($lastRow,5).Value2 = [string] $wsIn.Cells($i,5).Value2
        $wsOut.Cells($lastRow,6).Value2 = [string] $wsIn.Cells($i,6).Value2
        $wsOut.Cells($lastRow,7).Value2 = [string] $wsIn.Cells($i,7).Value2
        $lastRow++
    }
    $wbIn.Close($false)
    Write-Host "Finished $srcPath"
}

# Save to temporary file then move to final destination
$wbOut.SaveAs($tempPath, 51) # 51 = xlOpenXMLWorkbook (xlsx)
$wbOut.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()

# Move temp to final location
Move-Item -Force $tempPath $destFile
Write-Host "Report generated at $destFile"
