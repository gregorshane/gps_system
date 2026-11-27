$path = "C:\Hazel File\Report\Overspeeding\FNLT-BATAAN-MDL-CISCO\NB & SB Route\FNLT Reports\AI Works\FNLT Overspeeding Report\November 2026\FNLT OS Report from November 11-17, 2026.xlsx"
try {
    $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
    Write-Host "File successfully opened with exclusive access!"
    $stream.Close()
} catch {
    Write-Host "Error opening file: $($_.Exception.Message)"
    Write-Host "Inner exception: $($_.Exception.InnerException.Message)"
}
