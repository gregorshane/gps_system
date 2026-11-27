Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Text;

public class ComAttachHelper {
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

    public static object GetExcelFromWindow(IntPtr xlmainHwnd) {
        IntPtr hDesk = OpenDesktop("Default", 0, false, 0x01FF);
        if (hDesk == IntPtr.Zero) return null;
        SetThreadDesktop(hDesk);

        IntPtr excel7Hwnd = IntPtr.Zero;
        EnumChildCallback cb = (IntPtr hwnd, ref IntPtr lParam) => {
            StringBuilder sb = new StringBuilder(256);
            GetClassName(hwnd, sb, sb.Capacity);
            if (sb.ToString() == "EXCEL7") {
                excel7Hwnd = hwnd;
                return false; // stop
            }
            return true;
        };
        IntPtr dummy = IntPtr.Zero;
        EnumChildWindows(xlmainHwnd, cb, ref dummy);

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

$obj = [ComAttachHelper]::GetExcelFromWindow([IntPtr]4589518)
if ($obj -ne $null) {
    Write-Host "Successfully attached to Excel Window COM!"
    $app = $obj.Application
    Write-Host "Excel App Version: $($app.Version)"
    foreach ($wb in $app.Workbooks) {
        Write-Host "  Workbook: $($wb.Name)"
    }
} else {
    Write-Host "Could not attach to Excel Window COM."
}
