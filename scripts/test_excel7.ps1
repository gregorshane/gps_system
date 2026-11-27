Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public class ExcelHwndHelper {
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

    public static List<IntPtr> FindExcel7Hwnds(IntPtr parentHwnd) {
        var hwnds = new List<IntPtr>();
        EnumChildCallback cb = (IntPtr hwnd, ref IntPtr lParam) => {
            StringBuilder sb = new StringBuilder(256);
            GetClassName(hwnd, sb, sb.Capacity);
            if (sb.ToString() == "EXCEL7") {
                hwnds.Add(hwnd);
            }
            return true;
        };
        IntPtr dummy = IntPtr.Zero;
        EnumChildWindows(parentHwnd, cb, ref dummy);
        return hwnds;
    }

    public static object GetExcelObjectFromHwnd(IntPtr hwnd) {
        object obj;
        Guid iid = IID_IDispatch;
        int res = AccessibleObjectFromWindow(hwnd, OBJID_NATIVEOM, ref iid, out obj);
        if (res == 0 && obj != null) {
            return obj;
        }
        return null;
    }
}
"@

$excelProc = Get-Process -Id 11188
Write-Host "Excel Process Handle: $($excelProc.Handle)"
$hwnds = [ExcelHwndHelper]::FindExcel7Hwnds($excelProc.MainWindowHandle)
Write-Host "Found $($hwnds.Count) EXCEL7 windows under MainWindowHandle."

# If main window handle didn't have children or was 0, enumerate all windows of process
if ($hwnds.Count -eq 0) {
    # Check all top-level windows of PID 11188
    Add-Type -TypeDefinition @"
    using System;
    using System.Collections.Generic;
    using System.Runtime.InteropServices;

    public class TopLevelHelper {
        public delegate bool EnumWindowsProc(IntPtr hWnd, ref IntPtr lParam);
        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, ref IntPtr lParam);
        [DllImport("user32.dll", SetLastError=true)]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        public static List<IntPtr> GetProcessWindows(uint pid) {
            var res = new List<IntPtr>();
            EnumWindowsProc cb = (IntPtr hwnd, ref IntPtr lParam) => {
                uint procId;
                GetWindowThreadProcessId(hwnd, out procId);
                if (procId == pid) res.Add(hwnd);
                return true;
            };
            IntPtr dummy = IntPtr.Zero;
            EnumWindows(cb, ref dummy);
            return res;
        }
    }
"@
    $topWindows = [TopLevelHelper]::GetProcessWindows(11188)
    Write-Host "Found $($topWindows.Count) top-level windows for PID 11188."
    foreach ($tw in $topWindows) {
        $ch = [ExcelHwndHelper]::FindExcel7Hwnds($tw)
        foreach ($h in $ch) {
            Write-Host "Found EXCEL7 HWND: $h"
            $obj = [ExcelHwndHelper]::GetExcelObjectFromHwnd($h)
            if ($obj -ne $null) {
                Write-Host "Successfully got Excel Window COM object!"
                $app = $obj.Application
                Write-Host "Excel App Version: $($app.Version)"
                foreach ($wb in $app.Workbooks) {
                    Write-Host "  Open Workbook: $($wb.FullName)"
                }
            }
        }
    }
}
