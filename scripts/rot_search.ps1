Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public class RotSearch {
    [DllImport("ole32.dll")]
    public static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable prot);

    [DllImport("ole32.dll")]
    public static extern int CreateBindCtx(int reserved, out IBindCtx ppbc);

    public static List<string> GetRunningObjects() {
        var list = new List<string>();
        IRunningObjectTable rot;
        if (GetRunningObjectTable(0, out rot) != 0) return list;
        IBindCtx bindCtx;
        if (CreateBindCtx(0, out bindCtx) != 0) return list;

        IEnumMoniker enumMoniker;
        rot.EnumRunning(out enumMoniker);
        IMoniker[] monikers = new IMoniker[1];
        while (enumMoniker.Next(1, monikers, IntPtr.Zero) == 0) {
            string name;
            monikers[0].GetDisplayName(bindCtx, null, out name);
            list.Add(name);
        }
        return list;
    }

    public static object GetObject(string path) {
        IRunningObjectTable rot;
        if (GetRunningObjectTable(0, out rot) != 0) return null;
        IBindCtx bindCtx;
        if (CreateBindCtx(0, out bindCtx) != 0) return null;

        IEnumMoniker enumMoniker;
        rot.EnumRunning(out enumMoniker);
        IMoniker[] monikers = new IMoniker[1];
        while (enumMoniker.Next(1, monikers, IntPtr.Zero) == 0) {
            string name;
            monikers[0].GetDisplayName(bindCtx, null, out name);
            if (name.IndexOf(path, StringComparison.OrdinalIgnoreCase) >= 0) {
                object obj;
                rot.GetObject(monikers[0], out obj);
                return obj;
            }
        }
        return null;
    }
}
"@

$objects = [RotSearch]::GetRunningObjects()
Write-Host "Total objects in ROT: $($objects.Count)"
foreach ($o in $objects) {
    if ($o -match "xlsx|xls|excel") {
        Write-Host "MATCH: $o"
    }
}
