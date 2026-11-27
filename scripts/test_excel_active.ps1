try {
    $excel = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")
    Write-Host "Success! Found Excel.Application"
    foreach ($wb in $excel.Workbooks) {
        Write-Host "Workbook: $($wb.FullName)"
    }
} catch {
    Write-Host "Error: $($_.Exception.Message)"
}
