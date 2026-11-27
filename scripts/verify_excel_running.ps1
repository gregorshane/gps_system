Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;

public class ComCheckHelper {
    [DllImport("user32.dll")]
    public static extern IntPtr OpenDesktop(string lpszDesktop, int dwFlags, bool fInherit, uint dwDesiredAccess);

    [DllImport("user32.dll")]
    public static extern bool SetThreadDesktop(IntPtr hDesktop);

    [DllImport("user32.dll")]
    public static extern bool CloseDesktop(IntPtr hDesktop);

    public delegate bool EnumChildCallback(IntPtr hwnd, ref IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool EnumChildWindows(IntPtr hWndParent, EnumChildCallback lpEnumFunc, ref IntPtr lParam);

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
    public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

    [DllImport("oleacc.dll")]
    public static extern int AccessibleObjectFromWindow(
        IntPtr hwnd,
        uint dwId,
        ref Guid riid,
        [MarshalAs(UnmanagedType.IDispatch)] out object ppvObject
    );

    public const uint OBJID_NATIVEOM = 0xFFFFFFF0;
    public static Guid IID_IDispatch = new Guid("{00020400-0000-0000-C000-000000000046}");

    public static object GetExcelFromTopWindow(IntPtr topHwnd) {
        IntPtr hDesk = OpenDesktop("Default", 0, false, 0x01FF);
        if (hDesk == IntPtr.Zero) return null;
        SetThreadDesktop(hDesk);

        IntPtr excel7Hwnd = IntPtr.Zero;
        EnumChildCallback cb = (IntPtr hwnd, ref IntPtr lParam) => {
            StringBuilder sb = new StringBuilder(256);
            GetClassName(hwnd, sb, sb.Capacity);
            if (sb.ToString() == "EXCEL7") {
                excel7Hwnd = hwnd;
                return false;
            }
            return true;
        };
        IntPtr dummy = IntPtr.Zero;
        EnumChildWindows(topHwnd, cb, ref dummy);

        if (excel7Hwnd != IntPtr.Zero) {
            object obj;
            Guid iid = IID_IDispatch;
            int res = AccessibleObjectFromWindow(excel7Hwnd, OBJID_NATIVEOM, ref iid, out obj);
            CloseDesktop(hDesk);
            if (res == 0 && obj != null) return obj;
        }

        CloseDesktop(hDesk);
        return null;
    }
}
"@

# Find any XLMAIN window
Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public class TopHelper {
    public delegate bool EnumDesktopWindowsProc(IntPtr hWnd, IntPtr lParam);
    [DllImport("user32.dll")]
    public static extern IntPtr OpenDesktop(string lpszDesktop, int dwFlags, bool fInherit, uint dwDesiredAccess);
    [DllImport("user32.dll")]
    public static extern bool EnumDesktopWindows(IntPtr hDesktop, EnumDesktopWindowsProc lpfn, IntPtr lParam);
    [DllImport("user32.dll", SetLastError=true)]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    public static IntPtr FindFirstWindow(uint pid) {
        IntPtr hDesk = OpenDesktop("Default", 0, false, 0x0100);
        IntPtr found = IntPtr.Zero;
        EnumDesktopWindows(hDesk, (IntPtr hwnd, IntPtr lp) => {
            uint procId;
            GetWindowThreadProcessId(hwnd, out procId);
            if (procId == pid && found == IntPtr.Zero) {
                found = hwnd;
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }
}
"@

$top = [TopHelper]::FindFirstWindow(11188)
$obj = [ComCheckHelper]::GetExcelFromTopWindow($top)
if ($obj -ne $null) {
    $app = $obj.Application
    Write-Host "Excel application status: Running normally."
    Write-Host "Currently open workbooks in user's Excel session:"
    foreach ($wb in $app.Workbooks) {
        Write-Host "  - $($wb.Name)"
    }
} else {
    Write-Host "Could not query Excel COM."
}
