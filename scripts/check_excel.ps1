try {
    $excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
    Write-Host "Excel application found."
    foreach ($wb in $excel.Workbooks) {
        Write-Host "Open workbook: $($wb.FullName)"
    }
} catch {
    Write-Host "Error or no active Excel: $($_.Exception.Message)"
}
