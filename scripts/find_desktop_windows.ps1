Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public class DesktopHelper {
    public delegate bool EnumDesktopProc(string lpszDesktop, IntPtr lParam);
    public delegate bool EnumDesktopWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool EnumDesktops(IntPtr hwinsta, EnumDesktopProc lpEnumFunc, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern IntPtr OpenDesktop(string lpszDesktop, int dwFlags, bool fInherit, uint dwDesiredAccess);

    [DllImport("user32.dll")]
    public static extern bool CloseDesktop(IntPtr hDesktop);

    [DllImport("user32.dll")]
    public static extern bool EnumDesktopWindows(IntPtr hDesktop, EnumDesktopWindowsProc lpfn, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern IntPtr GetProcessWindowStation();

    [DllImport("user32.dll", SetLastError=true)]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
    public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
    public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

    public static void FindWindowsForPid(uint targetPid) {
        IntPtr hwinsta = GetProcessWindowStation();
        EnumDesktops(hwinsta, (string deskName, IntPtr lParam) => {
            Console.WriteLine("Desktop: " + deskName);
            IntPtr hDesk = OpenDesktop(deskName, 0, false, 0x0100 /* DESKTOP_READOBJECTS */);
            if (hDesk != IntPtr.Zero) {
                EnumDesktopWindows(hDesk, (IntPtr hwnd, IntPtr lp) => {
                    uint pid;
                    GetWindowThreadProcessId(hwnd, out pid);
                    if (pid == targetPid) {
                        StringBuilder sbText = new StringBuilder(256);
                        StringBuilder sbClass = new StringBuilder(256);
                        GetWindowText(hwnd, sbText, sbText.Capacity);
                        GetClassName(hwnd, sbClass, sbClass.Capacity);
                        Console.WriteLine("  HWND: " + hwnd + " | Class: " + sbClass.ToString() + " | Title: " + sbText.ToString());
                    }
                    return true;
                }, IntPtr.Zero);
                CloseDesktop(hDesk);
            }
            return true;
        }, IntPtr.Zero);
    }
}
"@

[DesktopHelper]::FindWindowsForPid(11188)
