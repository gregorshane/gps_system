Get-CimInstance Win32_Process -Filter "ProcessId = 11188" | Select-Object ProcessId, CommandLine, CreationDate | Format-List
