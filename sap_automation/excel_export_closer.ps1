# SAP XXL export auto-closer (runs during SAP sync, started/stopped by sync_engine.js)
#
# SAP GUI opens every exported export_*.MHTML in Excel. This watcher closes each one as soon as
# Excel has FINISHED opening it (its workbook window "export_... - Excel" exists), then deletes the file.
# Closing/deleting before Excel finished loading caused "file not found" dialogs that froze SAP GUI,
# so we only act on windows that already exist.
#
# Only windows titled export_* whose file is in -ExportDir are touched. User workbooks are never closed.
# On stop (StopFile exists) a final pass runs and then exits; empty Excel instances started by SAP
# during this sync (no workbook windows) are quit.
#
# NOTE: keep this file ASCII-only (Windows PowerShell 5.1 reads scripts as ANSI).
param(
    [Parameter(Mandatory = $true)][string]$ExportDir,
    [Parameter(Mandatory = $true)][string]$StopFile,
    [Parameter(Mandatory = $true)][string]$SinceIso,
    # sync_engine.js copies each export to <TmpDir>\<key>.mhtml; only close after that copy exists
    [string]$TmpDir = ''
)

$ErrorActionPreference = 'SilentlyContinue'
$since = [DateTime]::Parse($SinceIso).ToLocalTime()

Add-Type @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Collections.Generic;
public class XlWin {
    public delegate bool P(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumWindows(P f, IntPtr l);
    [DllImport("user32.dll")] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] public static extern IntPtr FindWindowEx(IntPtr p, IntPtr a, string cls, string title);
    [DllImport("oleacc.dll")] public static extern int AccessibleObjectFromWindow(IntPtr h, uint id, ref Guid iid, [MarshalAs(UnmanagedType.IDispatch)] out object o);
    // Excel Window object of a workbook window (XLMAIN -> XLDESK -> EXCEL7), works for any Excel instance
    public static object ExcelWindowFromMain(IntPtr main) {
        IntPtr desk = FindWindowEx(main, IntPtr.Zero, "XLDESK", null);
        if (desk == IntPtr.Zero) return null;
        IntPtr x7 = FindWindowEx(desk, IntPtr.Zero, "EXCEL7", null);
        if (x7 == IntPtr.Zero) return null;
        Guid iid = new Guid("00020400-0000-0000-C000-000000000046");
        object o;
        if (AccessibleObjectFromWindow(x7, 0xFFFFFFF0, ref iid, out o) == 0) return o;
        return null;
    }
    public static List<string> List() {
        var r = new List<string>();
        EnumWindows((h, l) => {
            var c = new StringBuilder(64); GetClassName(h, c, 64);
            string cls = c.ToString();
            if (cls == "XLMAIN" || cls == "NUIDialog") {
                var t = new StringBuilder(512); GetWindowText(h, t, 512);
                uint pid; GetWindowThreadProcessId(h, out pid);
                r.Add(pid + "|" + cls + "|" + h + "|" + t.ToString());
            }
            return true;
        }, IntPtr.Zero);
        return r;
    }
}
"@

function Get-ExcelWindows {
    foreach ($line in [XlWin]::List()) {
        $parts = $line.Split('|', 4)
        [pscustomobject]@{ Pid = [int]$parts[0]; Class = $parts[1]; Hwnd = [int64]$parts[2]; Title = $parts[3] }
    }
}

function Close-ExportWorkbook([string]$path, [int64]$hwnd) {
    # 1) Through the workbook's own window (reaches any Excel instance, incl. the user's running Excel)
    try {
        $xw = [XlWin]::ExcelWindowFromMain([IntPtr]$hwnd)
        if ($xw) {
            # Pick the workbook by exact full path inside that Excel instance (never by "active" workbook)
            foreach ($wb in @($xw.Application.Workbooks)) {
                if ($wb.FullName -ieq $path) {
                    $wb.Saved = $true
                    $wb.Close($false)
                    return $true
                }
            }
        }
    } catch {}
    # 2) Fallback: running object table by file path (only reached when the window exists, so it never opens a file)
    try {
        $wb = [System.Runtime.InteropServices.Marshal]::BindToMoniker($path)
        if ($wb) {
            $wb.Saved = $true
            $wb.Close($false)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
            return $true
        }
    } catch {}
    return $false
}

$seenCount = @{}
function Invoke-Pass([bool]$final = $false) {
    # While SAP is handing an export to Excel (sync_engine writes export.busy), never touch Excel:
    # COM calls into Excel at that moment can leave SAP GUI waiting on Excel (export timeout).
    if (-not $final -and $TmpDir -and (Test-Path -LiteralPath (Join-Path $TmpDir 'export.busy'))) { return }
    foreach ($w in (Get-ExcelWindows | Where-Object { $_.Class -eq 'XLMAIN' -and $_.Title -match '^(export_\S+?)(\.MHTML)?\s+-\s+Excel' })) {
        $name = $Matches[1]
        # Close only after the window was seen on two consecutive passes (Excel finished opening it)
        $k = [string]$w.Hwnd
        $seenCount[$k] = 1 + [int]$seenCount[$k]
        if (-not $final -and $seenCount[$k] -lt 2) { continue }
        if ($name -notmatch '\.MHTML$') { $name = "$name.MHTML" }
        $path = Join-Path $ExportDir $name
        if (-not (Test-Path -LiteralPath $path)) { continue }
        if ($TmpDir -and ($name -match '^export_(.+)_\d{10,}\.MHTML$')) {
            if (-not (Test-Path -LiteralPath (Join-Path $TmpDir ($Matches[1] + '.mhtml')))) { continue }
        }
        if (Close-ExportWorkbook $path $w.Hwnd) {
            Start-Sleep -Milliseconds 300
            for ($i = 0; $i -lt 5; $i++) {
                try { Remove-Item -LiteralPath $path -ErrorAction Stop; break } catch { Start-Sleep -Milliseconds 400 }
            }
            Write-Output "closed $name"
        }
    }
}

while ($true) {
    Invoke-Pass
    if (Test-Path -LiteralPath $StopFile) { break }
    Start-Sleep -Milliseconds 1500
}

# Final pass: give Excel a moment to finish any last open, then close again (busy flag ignored: sync is done)
Start-Sleep -Seconds 3
Invoke-Pass $true

# Quit empty Excel instances that SAP started during this sync (no workbook windows left)
$wins = @(Get-ExcelWindows)
foreach ($p in (Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.StartTime -ge $since })) {
    $titled = @($wins | Where-Object { $_.Pid -eq $p.Id -and $_.Class -eq 'XLMAIN' -and $_.Title -and $_.Title -ne 'Excel' })
    if ($titled.Count -eq 0) {
        Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
        Write-Output "quit empty SAP Excel pid $($p.Id)"
    }
}
exit 0
