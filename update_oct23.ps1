$ErrorActionPreference = "Stop"

$filePath = "C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\CISCO Reports\Cisco Overspeeding Reports\SQBLI & LCTI OS_ Oct 22-28, 2026 - Copy.xlsx"
$jsonPath = "C:\Users\USER\Desktop\AIBrain\oct23_mapping.json"

Write-Host "Reading mapping JSON..."
$rawJson = Get-Content -Raw -Path $jsonPath -Encoding UTF8
$mapping = ConvertFrom-Json $rawJson

$rowCount = $mapping.Count
Write-Host "Total rows to update: $rowCount"

# Create 2D array [rowCount, 2]
$arr = New-Object 'object[,]' $rowCount, 2

for ($i = 0; $i -lt $rowCount; $i++) {
    $rowItem = $mapping[$i]
    $geo = $rowItem[1]
    $rem = $rowItem[2]
    
    $arr[$i, 0] = if ([string]::IsNullOrEmpty($geo)) { $null } else { [string]$geo }
    $arr[$i, 1] = if ([string]::IsNullOrEmpty($rem)) { $null } else { [string]$rem }
}

Write-Host "Connecting to Excel COM..."
# Kill any lingering background excel
Get-Process excel -ErrorAction SilentlyContinue | Where-Object { [string]::IsNullOrEmpty($_.MainWindowTitle) } | Stop-Process -Force

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.ScreenUpdating = $false

try {
    Write-Host "Opening workbook: $filePath"
    $wb = $excel.Workbooks.Open($filePath)
    $ws = $wb.Worksheets.Item("Oct 23")
    
    $startRow = 2
    $endRow = $startRow + $rowCount - 1
    $targetRange = "K{0}:L{1}" -f $startRow, $endRow
    
    Write-Host "Writing values to range $targetRange..."
    $range = $ws.Range($targetRange)
    $range.Value2 = $arr
    
    Write-Host "Saving workbook..."
    $wb.Save()
    Write-Host "Save completed successfully."
}
finally {
    if ($wb) { $wb.Close($false) }
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Write-Host "Process completed."
