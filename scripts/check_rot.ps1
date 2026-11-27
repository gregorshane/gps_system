Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public class RotHelper {
    [DllImport("ole32.dll")]
    public static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable prot);

    [DllImport("ole32.dll")]
    public static extern int CreateBindCtx(int reserved, out IBindCtx ppbc);
}
"@

$rot = $null
[RotHelper]::GetRunningObjectTable(0, [ref]$rot)
$bindCtx = $null
[RotHelper]::CreateBindCtx(0, [ref]$bindCtx)

$enumMoniker = $null
$rot.EnumRunning([ref]$enumMoniker)
$monikers = New-Object System.Runtime.InteropServices.ComTypes.IMoniker[] 1
$fetched = [IntPtr]::Zero

Write-Host "--- Inspecting ROT ---"
while ($enumMoniker.Next(1, $monikers, $fetched) -eq 0) {
    $displayName = ""
    $monikers[0].GetDisplayName($bindCtx, $null, [ref]$displayName)
    if ($displayName -match "xlsx|xls|excel") {
        Write-Host "Found in ROT: $displayName"
    }
}
