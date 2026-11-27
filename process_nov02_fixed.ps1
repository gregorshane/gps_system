# PowerShell script to generate Out of Route report for Nov 02
$ErrorActionPreference = "Stop"

# Paths
$sourceFolder = "C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route - Portal Report\November 2026"
$destFolder = "C:\Hazel File\Report\Overspeeding\Out of Route - Fs\Out of Route Report - 2026"
$destFile = Join-Path $destFolder "Out of route report_November 2026.xlsx"
$tempPath = "C:\Temp\Nov02_Temp.xlsx"

# Ensure destination folder exists
if (-not (Test-Path $destFolder)) {
    New-Item -ItemType Directory -Force -Path $destFolder | Out-Null
}

# Ensure Temp folder exists
$tempDir = Split-Path $tempPath -Parent
if (-not (Test-Path $tempDir)) {
    New-Item -ItemType Directory -Force -Path $tempDir | Out-Null
}

# Start Excel COM object
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# Open or create the destination workbook
if (Test-Path $destFile) {
    $wbOut = $excel.Workbooks.Open($destFile)
} else {
    $wbOut = $excel.Workbooks.Add()
    # Ensure we have exactly two sheets named Vec and Car
    $wbOut.Worksheets.Item(1).Name = "Vec"
    $wbOut.Worksheets.Add() | Out-Null
    $wbOut.Worksheets.Item(2).Name = "Car"
}

# Process each source file for Nov 02
$sourceFiles = Get-ChildItem -Path $sourceFolder -Filter "OFR - Nov 02 *.xls"
foreach ($file in $sourceFiles) {
    $srcPath = $file.FullName
    $sheetName = if ($file.BaseName -match "Vec") { "Vec" } else { "Car" }
    $wbIn = $excel.Workbooks.Open($srcPath)
    $wsIn = $wbIn.Worksheets.Item(1)
        # Find or create target sheet
        $wsOut = $null
        foreach ($sh in $wbOut.Worksheets) {
            if ($sh.Name -eq $sheetName) { $wsOut = $sh; break }
        }
        if (-not $wsOut) { $wsOut = $wbOut.Worksheets.Add(); $wsOut.Name = $sheetName }
    if (-not $wsOut) { $wsOut = $wbOut.Worksheets.Add(); $wsOut.Name = $sheetName }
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
}

# Save to temporary file then move to final destination
$wbOut.SaveAs($tempPath, 51)
$wbOut.Close($false)
$excel.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null

# Ensure COM objects are fully released and garbage collected
[GC]::Collect()
[GC]::WaitForPendingFinalizers()

# Replace existing destination file safely with retry logic
$maxAttempts = 3
$attempt = 0
while ((Test-Path $destFile) -and ($attempt -lt $maxAttempts)) {
    try {
        Remove-Item -Force $destFile -ErrorAction Stop
        break
    } catch {
        $attempt++
        Start-Sleep -Seconds 2
    }
}
Move-Item -Force $tempPath $destFile

Write-Host "Out of Route report for Nov 02 generated at $destFile"
