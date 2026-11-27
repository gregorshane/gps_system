Get-Process | Sort-Object ProcessName | Select-Object -Unique ProcessName | ForEach-Object { $_.ProcessName }
