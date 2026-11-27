$excel = $null
try {
    $excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
    Write-Host "Connected via GetActiveObject"
} catch {
    Write-Host "GetActiveObject failed: $($_.Exception.Message)"
}

if ($excel -ne $null) {
    Write-Host "Workbooks count: $($excel.Workbooks.Count)"
    foreach ($wb in $excel.Workbooks) {
        Write-Host "Workbook: $($wb.FullName)"
    }
} else {
    Write-Host "Excel is either not running or not in ROT."
}
