Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public class ComDynamicAttachMDL {
    [DllImport("user32.dll")]
    public static extern IntPtr OpenDesktop(string lpszDesktop, int dwFlags, bool fInherit, uint dwDesiredAccess);

    [DllImport("user32.dll")]
    public static extern bool SetThreadDesktop(IntPtr hDesktop);

    [DllImport("user32.dll")]
    public static extern bool CloseDesktop(IntPtr hDesktop);

    public delegate bool EnumDesktopWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool EnumDesktopWindows(IntPtr hDesktop, EnumDesktopWindowsProc lpfn, IntPtr lParam);

    [DllImport("user32.dll", SetLastError=true)]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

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

    public static object GetExcelApp(uint pid) {
        IntPtr hDesk = OpenDesktop("Default", 0, false, 0x01FF);
        if (hDesk == IntPtr.Zero) return null;
        SetThreadDesktop(hDesk);

        IntPtr foundExcel7 = IntPtr.Zero;
        EnumDesktopWindows(hDesk, (IntPtr hwnd, IntPtr lp) => {
            uint procId;
            GetWindowThreadProcessId(hwnd, out procId);
            if (procId == pid) {
                EnumChildCallback cb = (IntPtr childHwnd, ref IntPtr lParam) => {
                    StringBuilder sb = new StringBuilder(256);
                    GetClassName(childHwnd, sb, sb.Capacity);
                    if (sb.ToString() == "EXCEL7") {
                        foundExcel7 = childHwnd;
                        return false;
                    }
                    return true;
                };
                IntPtr dummy = IntPtr.Zero;
                EnumChildWindows(hwnd, cb, ref dummy);
                if (foundExcel7 != IntPtr.Zero) return false;
            }
            return true;
        }, IntPtr.Zero);

        if (foundExcel7 != IntPtr.Zero) {
            object obj;
            Guid iid = IID_IDispatch;
            int res = AccessibleObjectFromWindow(foundExcel7, OBJID_NATIVEOM, ref iid, out obj);
            CloseDesktop(hDesk);
            if (res == 0 && obj != null) return obj;
        }

        CloseDesktop(hDesk);
        return null;
    }
}
"@

$excelProc = Get-Process -Name EXCEL -ErrorAction SilentlyContinue
if ($excelProc -eq $null) {
    Write-Host "Excel is not running."
    exit 0
}

$targetName = "MDL OS Report from November 11-17, 2026.xlsx"
$closed = $false

foreach ($proc in $excelProc) {
    $obj = [ComDynamicAttachMDL]::GetExcelApp($proc.Id)
    if ($obj -ne $null) {
        $app = $obj.Application
        Write-Host "Connected dynamically to Excel PID $($proc.Id). Scanning workbooks..."
        foreach ($wb in $app.Workbooks) {
            Write-Host "Open workbook: $($wb.Name)"
            if ($wb.Name -eq $targetName) {
                Write-Host "Target workbook found: $($wb.FullName)"
                Write-Host "Surgically saving and closing ONLY this workbook..."
                $wb.Close($true)
                [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null
                $closed = $true
                break
            }
        }
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) | Out-Null
    }
}

if ($closed) {
    Write-Host "SUCCESS: Target workbook saved and closed cleanly. Other workbooks remained open."
} else {
    Write-Host "INFO: Target workbook '$targetName' was not open in Excel."
}
