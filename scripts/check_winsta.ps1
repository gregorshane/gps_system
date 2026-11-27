Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;

public class WinStaHelper {
    [DllImport("user32.dll")]
    public static extern IntPtr GetProcessWindowStation();

    [DllImport("user32.dll", SetLastError = true)]
    public static extern bool GetUserObjectInformation(
        IntPtr hObj, int nIndex, StringBuilder pvInfo, int nLength, out int lpnLengthNeeded
    );

    public const int UOI_NAME = 2;

    public static string GetStationName() {
        IntPtr h = GetProcessWindowStation();
        StringBuilder sb = new StringBuilder(256);
        int needed;
        GetUserObjectInformation(h, UOI_NAME, sb, sb.Capacity, out needed);
        return sb.ToString();
    }
}
"@

Write-Host "Window Station: $([WinStaHelper]::GetStationName())"
