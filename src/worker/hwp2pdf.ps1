param(
    [Parameter(Mandatory = $true)][string]$JobFile,   # UTF-8 JSON: [{ "id": "...", "src": "C:\...\a.hwpx", "dst": "D:\...\a.pdf" }, ...]
    [Parameter(Mandatory = $true)][string]$WorkDir,   # folder inside the real %TEMP% (see below)
    [string]$Method = 'printer'                       # printer = print to the "Hancom PDF" printer, saveas = Hangul "Save as PDF"
)
# HWPX2PDF worker: converts hwpx/hwp files to PDF with Hancom Office Hangul over COM (HWPFrame.HwpObject).
# One Hangul instance converts the whole list; progress goes to stdout as JSON lines:
#   {"ev":"hwp","pid":"1234"}  {"ev":"start","id":..}  {"ev":"done","id":..,"pages":n,"bytes":n,"ms":n}
#   {"ev":"fail","id":..,"code":"read|open|print|nopdf|dst|copy|error","msg":".."}
#   {"ev":"stuck","id":..,"msg":"..","fg":{pid,name,title}}   the Hancom PDF converter wrote nothing: this file is
#     NOT finished, the worker ends; fg = the foreground window at that moment
#   {"ev":"fatal","code":"nocom","msg":".."}  {"ev":"stopped"}  {"ev":"end"}
# A file named "stop" in WorkDir ends the run after the file in progress (graceful: Hangul is quit, not killed).
#
# Why the detours:
# - The hidden Hangul instance shows no security prompt only for files inside %TEMP%. For other folders (OneDrive)
#   it pops "access to this file" in the invisible window and hangs forever. So each source is copied into WorkDir
#   under an ASCII name, converted there, and the PDF is copied to its destination by this script, not by Hangul.
# - "printer": HAction Print to the "Hancom PDF" printer with PrintToFile=1 + FileName. Hangul passes FileName to the
#   Hancom PDF converter (HNCE2PPRCONVP.exe, started by the printer driver), which writes the PDF there without a save
#   dialog (producer "Hancom PDF"), draws landscape pages completely (table cells, seal images) and leaves memo
#   balloons out. Hangul's SaveAs(..., 'PDF') drops cells/pictures beyond the portrait width on landscape pages of a
#   hidden window and prints memo balloons (measured 2026-12-15, Hangul 2024 13.0.0.4307).
# - The printer keeps printed jobs ("keep printed documents" is set by the Hancom installer); the converter normally
#   deletes the job it converted. While the foreground window belongs to an elevated or protected program (seen
#   2026-12-15: an AhnLab Safe Transaction prompt) the converter starts and quits at once and writes nothing; with a
#   normal window in front it works again. This script then reports "stuck" within seconds, naming the foreground
#   window, instead of waiting, and removes the jobs it left in the queue.
# - Killing Hangul in the middle of printing is avoided (graceful stop file); main kills only on a real hang.
# This file stays ASCII-only: Windows PowerShell 5.1 reads a BOM-less script in the ANSI code page.

$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)
[Console]::OutputEncoding = $utf8
$out = [Console]::Out

function Emit($obj) {
    try {
        $out.WriteLine(($obj | ConvertTo-Json -Compress -Depth 4))
        $out.Flush()
    } catch {}   # main went away: keep going so Hangul still gets a clean Quit
}

$PdfPrinter = 'Hancom PDF'
$runStart = (Get-Date).AddSeconds(-2)
$stopFile = Join-Path $WorkDir 'stop'
# PowerShell 5.1 ConvertFrom-Json emits a JSON array as ONE object: pipe it once more to unroll it
$parsed = ConvertFrom-Json ([System.IO.File]::ReadAllText($JobFile, $utf8))
$jobs = @($parsed | ForEach-Object { $_ })
New-Item -ItemType Directory -Force -Path $WorkDir | Out-Null

$before = @(Get-Process -Name Hwp -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$hwp = $null
try {
    $hwp = New-Object -ComObject 'HWPFrame.HwpObject'
} catch {
    Emit ([ordered]@{ ev = 'fatal'; code = 'nocom'; msg = $_.Exception.Message })
    exit 0
}
# Our instance = a new Hwp.exe started by COM ("Hwp.exe -Automation -Embedding"). A Hangul window the user opens at
# the same moment has no -Automation and is never reported (main kills only the pids reported here).
$new = @()
try {
    $new = @(Get-CimInstance Win32_Process -Filter "Name='Hwp.exe'" -ErrorAction Stop |
        Where-Object { $before -notcontains [int]$_.ProcessId -and [string]$_.CommandLine -match '-Automation' } |
        ForEach-Object { [int]$_.ProcessId })
} catch {
    $new = @(Get-Process -Name Hwp -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id })
    if ($new.Count -gt 1) { $new = @() }
}
Emit ([ordered]@{ ev = 'hwp'; pid = ($new -join ',') })

try { $hwp.XHwpWindows.Item(0).Visible = $false } catch {}
try { [void]$hwp.RegisterModule('FilePathCheckDLL', 'FilePathCheckerModule') } catch {}
# message boxes of the invisible window are answered with OK/Yes so nothing waits for a click
try { [void]$hwp.SetMessageBoxMode(0x2FFF1) } catch {}

function Test-Converter {
    return [bool](Get-Process -Name 'HNCE2PPRCONVP' -ErrorAction SilentlyContinue)
}

function Wait-Pdf([string]$path, [int]$timeoutSec, [bool]$watchConverter) {
    # 'ok' when the PDF has stopped growing and nobody holds it open any more; 'stuck' when the Hancom PDF converter
    # is gone while the file is still empty (broken printer side); 'timeout' otherwise
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $last = -1; $same = 0; $idleSince = $null
    while ($sw.Elapsed.TotalSeconds -lt $timeoutSec) {
        Start-Sleep -Milliseconds 200
        $len = 0
        if (Test-Path -LiteralPath $path) { $len = (Get-Item -LiteralPath $path).Length }
        if ($len -gt 0) {
            $idleSince = $null
            if ($len -eq $last) { $same++ } else { $same = 0 }
            $last = $len
            if ($same -ge 2) {
                try {
                    $fs = [System.IO.File]::Open($path, 'Open', 'Read', 'None')
                    $fs.Close()
                    return 'ok'
                } catch { $same = 0 }
            }
        } elseif ($watchConverter -and $sw.Elapsed.TotalSeconds -gt 2) {
            if (Test-Converter) { $idleSince = $null }
            elseif ($null -eq $idleSince) { $idleSince = $sw.Elapsed.TotalSeconds }
            elseif ($sw.Elapsed.TotalSeconds - $idleSince -gt 8) { return 'stuck' }
        }
    }
    return 'timeout'
}

function Get-ForegroundInfo {
    # the window in front when the converter gave up (compiled only then: Add-Type takes a moment)
    try {
        if (-not ('H2PFg' -as [type])) {
            Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Text;
public static class H2PFg {
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
}
'@
        }
        $h = [H2PFg]::GetForegroundWindow()
        $fgPid = [uint32]0
        [void][H2PFg]::GetWindowThreadProcessId($h, [ref]$fgPid)
        $sb = New-Object System.Text.StringBuilder 256
        [void][H2PFg]::GetWindowText($h, $sb, 256)
        $name = ''
        try { $name = (Get-Process -Id $fgPid -ErrorAction Stop).ProcessName } catch {}
        return [ordered]@{ pid = [int]$fgPid; name = $name; title = $sb.ToString() }
    } catch { return $null }
}

function Test-PdfFile([string]$path) {
    $fs = [System.IO.File]::OpenRead($path)
    try {
        if ($fs.Length -lt 64) { return $false }
        $head = New-Object byte[] 5
        [void]$fs.Read($head, 0, 5)
        if ([System.Text.Encoding]::ASCII.GetString($head) -ne '%PDF-') { return $false }
        $n = [Math]::Min(2048, $fs.Length)
        [void]$fs.Seek(-$n, 'End')
        $tail = New-Object byte[] $n
        [void]$fs.Read($tail, 0, $n)
        return [System.Text.Encoding]::ASCII.GetString($tail).Contains('%%EOF')
    } finally { $fs.Close() }
}

function Remove-OurPrintJobs([string]$docName) {
    # jobs of this run that the converter did not take (it deletes the ones it converts)
    try {
        Get-PrintJob -PrinterName $PdfPrinter -ErrorAction Stop |
            Where-Object { $_.DocumentName -eq $docName -and $_.SubmittedTime -ge $runStart } |
            ForEach-Object { Remove-PrintJob -PrinterName $PdfPrinter -ID $_.Id -Confirm:$false -ErrorAction SilentlyContinue }
    } catch {}
}

function Get-TmFiles {
    # Hangul's "Save as PDF" leaves a copy of every PDF as %TEMP%\$tmXXXX.tmp
    return @(Get-ChildItem -LiteralPath $env:TEMP -Filter '$tm*.tmp' -File -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
}

$i = 0
$stopped = $false
foreach ($job in $jobs) {
    if (Test-Path -LiteralPath $stopFile) { $stopped = $true; break }
    $i++
    $id = [string]$job.id
    $src = [string]$job.src
    $dst = [string]$job.dst
    Emit ([ordered]@{ ev = 'start'; id = $id })
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $ext = [System.IO.Path]::GetExtension($src).ToLowerInvariant()
    $docName = "hwpx2pdf_{0}{1}" -f $i, $ext          # also the job name in the printer queue
    $tmpIn = Join-Path $WorkDir $docName
    $tmpOut = Join-Path $WorkDir ("hwpx2pdf_{0}.pdf" -f $i)
    $code = 'error'
    $isStuck = $false
    $tmBefore = @()
    try {
        $code = 'read'
        Copy-Item -LiteralPath $src -Destination $tmpIn -Force
        if (Test-Path -LiteralPath $tmpOut) { Remove-Item -LiteralPath $tmpOut -Force }

        $code = 'open'
        $fmt = if ($ext -eq '.hwp') { 'HWP' } else { 'HWPX' }
        $opened = $hwp.Open($tmpIn, $fmt, 'forceopen:true')
        if (-not $opened) { throw 'Hangul could not open the file' }
        $pages = [int]$hwp.PageCount

        $code = 'print'
        if ($Method -eq 'saveas') {
            $tmBefore = Get-TmFiles
            if (-not $hwp.SaveAs($tmpOut, 'PDF', '')) { throw 'SaveAs PDF returned false' }
        } else {
            $ps = $hwp.HParameterSet.HPrint
            [void]$hwp.HAction.GetDefault('Print', $ps.HSet)
            $ps.PrinterName = $PdfPrinter
            $ps.PrintToFile = 1
            $ps.FileName = $tmpOut
            $ps.NumCopy = 1
            $ps.Range = 0              # whole document
            try { $ps.UsingPagenum = 0 } catch {}
            if (-not $hwp.HAction.Execute('Print', $ps.HSet)) { throw 'Print to Hancom PDF returned false' }
        }

        $code = 'nopdf'
        $w = Wait-Pdf $tmpOut 600 ($Method -ne 'saveas')
        if ($w -eq 'stuck') { $isStuck = $true; throw 'the Hancom PDF converter ended without writing the PDF' }
        if ($w -ne 'ok') { throw 'no PDF was written' }
        if (-not (Test-PdfFile $tmpOut)) { throw 'the written file is not a complete PDF' }

        $code = 'dst'
        $dir = [System.IO.Path]::GetDirectoryName($dst)
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
        $code = 'copy'
        [System.IO.File]::Copy($tmpOut, $dst, $true)
        $bytes = (Get-Item -LiteralPath $dst).Length
        Emit ([ordered]@{ ev = 'done'; id = $id; pages = $pages; bytes = $bytes; ms = [int]$sw.ElapsedMilliseconds })
    } catch {
        if ($isStuck) {
            Emit ([ordered]@{ ev = 'stuck'; id = $id; msg = $_.Exception.Message; ms = [int]$sw.ElapsedMilliseconds; fg = (Get-ForegroundInfo) })
        } else {
            Emit ([ordered]@{ ev = 'fail'; id = $id; code = $code; msg = $_.Exception.Message; ms = [int]$sw.ElapsedMilliseconds })
        }
    }
    try { [void]$hwp.Clear(1) } catch {}
    if ($Method -eq 'saveas') {
        foreach ($t in (Get-TmFiles)) { if ($tmBefore -notcontains $t) { try { Remove-Item -LiteralPath $t -Force } catch {} } }
    } else {
        Remove-OurPrintJobs $docName
    }
    foreach ($p in @($tmpIn, $tmpOut)) { try { if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force } } catch {} }
    if ($isStuck) { break }
}
if ($stopped) { Emit ([ordered]@{ ev = 'stopped' }) }

# Quit and let Hangul finish shutting down before this process (its COM client) goes away: releasing the object
# while Hangul is still exiting makes Hwp.exe crash in combase.dll on the way out.
try { [void]$hwp.Quit() } catch {}
foreach ($procId in $new) {
    try { Wait-Process -Id $procId -Timeout 15 -ErrorAction SilentlyContinue } catch {}
}
try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($hwp) } catch {}
$hwp = $null
Emit ([ordered]@{ ev = 'end' })
