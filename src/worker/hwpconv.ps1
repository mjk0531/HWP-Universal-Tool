param(
    [Parameter(Mandatory = $true)][string]$JobFile,   # UTF-8 JSON: [{ "id": "...", "src": "C:\...\a.hwpx", "dst": "D:\...\a.pdf" }, ...]
    [Parameter(Mandatory = $true)][string]$WorkDir,   # folder inside the real %TEMP% (see below)
    [string]$Target = 'pdf',                          # pdf | hwp | hwpx: the format every file of the list is converted to
    [string]$Method = 'printer'                       # PDF only: printer = print to the "Hancom PDF" printer, saveas = Hangul "Save as PDF"
)
# HWP Universal Tool worker: converts hwpx/hwp files with Hancom Office Hangul over COM (HWPFrame.HwpObject):
#   to PDF (see below), or to HWP / HWPX with Hangul's own SaveAs, the same as "save as" in Hangul.
# One Hangul instance converts the whole list; progress goes to stdout as JSON lines:
#   {"ev":"hwp","pid":"1234"}  {"ev":"start","id":..}  {"ev":"done","id":..,"pages":n,"bytes":n,"ms":n}
#     HWP/HWPX also give "pages2" and "same": the saved file opened again, its page count and whether its text equals
#     the source's text exactly
#   {"ev":"fail","id":..,"code":"read|open|print|nopdf|save|verify|dst|copy|error","msg":".."}
#   {"ev":"stuck","id":..,"msg":"..","fg":{pid,name,title},"seen":[..],"now":{..}}   the Hancom PDF converter wrote
#     nothing: this file is NOT finished, the worker ends; fg = the window in front when the converter was found gone,
#     seen = every window (one per process) that was in front while printing, now = the one in front when reporting
#   {"ev":"fatal","code":"nocom","msg":".."}  {"ev":"stopped"}  {"ev":"end"}
# A file named "stop" in WorkDir ends the run after the file in progress (graceful: Hangul is quit, not killed).
#
# Why the detours:
# - The hidden Hangul instance shows no security prompt only for files inside %TEMP%. For other folders (OneDrive)
#   it pops "access to this file" in the invisible window and hangs forever. So each source is copied into WorkDir
#   under an ASCII name, converted there, and the result is copied to its destination by this script, not by Hangul.
# - HWP / HWPX: SaveAs(<WorkDir file>, 'HWP' | 'HWPX', ''). A saved HWP stays locked by Hangul (share mode: no other
#   reader) while it is the open document, so the document is closed before the file is checked and copied. The
#   saved file is then opened again: it must open, and its page count and text are compared with the source
#   (2026-12-15, 8 real documents up to 205 pages: pages and text identical both ways and after a round trip).
# - "printer": HAction Print to the "Hancom PDF" printer with PrintToFile=1 + FileName. Hangul passes FileName to the
#   Hancom PDF converter (HNCE2PPRCONVP.exe, started by the printer driver), which writes the PDF there without a save
#   dialog (producer "Hancom PDF"), draws landscape pages completely (table cells, seal images) and leaves memo
#   balloons out. Hangul's SaveAs(..., 'PDF') drops cells/pictures beyond the portrait width on landscape pages of a
#   hidden window and prints memo balloons (measured 2026-12-15, Hangul 2024 13.0.0.4307).
# - The printer keeps printed jobs ("keep printed documents" is set by the Hancom installer); the converter normally
#   deletes the job it converted. While the foreground window belongs to an elevated or protected program (seen
#   2026-12-15: an AhnLab Safe Transaction prompt) the converter starts and quits at once and writes nothing; with a
#   normal window in front it works again. While printing, the hidden Hangul itself takes the foreground for a
#   moment (seen in 5 of 9 runs 3.5 s in); a window of a higher-integrity program in front presumably blocks that.
#   Normal windows in front (Claude, Edge, a WinForms window), even with keys being pressed into them, converted fine
#   in all 15 runs of 2026-12-15. This script reports "stuck" within seconds instead of waiting, naming the windows
#   that were in front (see Wait-Pdf), and removes the jobs it left in the queue.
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
    # While waiting on the printer route it also records the windows that come to the front (fgSeen, by process) and
    # the one in front when the converter is first seen gone with nothing written (fgAtQuit): the window in front
    # seconds later, when "stuck" is reported, can be an innocent one (2026-12-15: a normal Edge window was reported;
    # Edge in front converted fine 7 of 7 times afterwards).
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $last = -1; $same = 0; $idleSince = $null; $lastHwnd = -1
    $script:fgSeen = New-Object System.Collections.ArrayList
    $script:fgAtQuit = $null
    while ($sw.Elapsed.TotalSeconds -lt $timeoutSec) {
        Start-Sleep -Milliseconds 200
        if ($watchConverter) {
            $w = Get-FgWindow
            if ($w -and $w.hwnd -ne $lastHwnd) {
                $lastHwnd = $w.hwnd
                $known = @($script:fgSeen | ForEach-Object { $_.pid })
                if ($script:fgSeen.Count -lt 8 -and $known -notcontains $w.pid) { [void]$script:fgSeen.Add((Get-FgInfo $w)) }
            }
        }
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
            elseif ($null -eq $idleSince) {
                $idleSince = $sw.Elapsed.TotalSeconds
                if ($null -eq $script:fgAtQuit) { $script:fgAtQuit = Get-FgInfo (Get-FgWindow) }
            }
            elseif ($sw.Elapsed.TotalSeconds - $idleSince -gt 8) { return 'stuck' }
        }
    }
    return 'timeout'
}

$fgReady = $false
function Initialize-Fg {
    # compiled once per run (Add-Type costs ~0.3 s): the printer route samples the foreground window while it waits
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
        $script:fgReady = $true
    } catch { $script:fgReady = $false }
}
function Get-FgWindow {
    # handle + pid of the foreground window; cheap enough for every 200 ms tick
    if (-not $script:fgReady) { return $null }
    try {
        $h = [H2PFg]::GetForegroundWindow()
        $p = [uint32]0
        [void][H2PFg]::GetWindowThreadProcessId($h, [ref]$p)
        return @{ hwnd = [long]$h; pid = [int]$p }
    } catch { return $null }
}
function Get-FgInfo($w) {
    if ($null -eq $w) { return $null }
    $sb = New-Object System.Text.StringBuilder 256
    try { [void][H2PFg]::GetWindowText([IntPtr]$w.hwnd, $sb, 256) } catch {}
    $name = ''
    try { $name = (Get-Process -Id $w.pid -ErrorAction Stop).ProcessName } catch {}
    return [ordered]@{ pid = $w.pid; name = $name; title = $sb.ToString() }
}
function Get-ForegroundInfo {
    if (-not $script:fgReady) { Initialize-Fg }
    return (Get-FgInfo (Get-FgWindow))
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

function Test-DocFile([string]$path, [string]$fmt) {
    # hwp = OLE compound file; hwpx = zip whose first entry is "mimetype" holding application/hwp+zip
    $fs = [System.IO.File]::OpenRead($path)
    try {
        if ($fs.Length -lt 512) { return $false }
        $head = New-Object byte[] 128
        $n = $fs.Read($head, 0, 128)
        if ($fmt -eq 'hwp') {
            $sig = [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1)
            for ($k = 0; $k -lt 8; $k++) { if ($head[$k] -ne $sig[$k]) { return $false } }
            return $true
        }
        $s = [System.Text.Encoding]::ASCII.GetString($head, 0, $n)
        return ($s.StartsWith('PK') -and $s.Contains('mimetype') -and $s.Contains('application/hwp+zip'))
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

$Target = $Target.ToLowerInvariant()
if (@('pdf', 'hwp', 'hwpx') -notcontains $Target) { Emit ([ordered]@{ ev = 'fatal'; code = 'target'; msg = "unknown target $Target" }); $Target = '' }
$toPdf = ($Target -eq 'pdf')
$usePrinter = ($toPdf -and $Method -ne 'saveas')
if ($usePrinter) { Initialize-Fg }   # after the function definitions: a script runs top to bottom
$i = 0
$stopped = $false
foreach ($job in $jobs) {
    if (-not $Target) { break }
    if (Test-Path -LiteralPath $stopFile) { $stopped = $true; break }
    $i++
    $id = [string]$job.id
    $src = [string]$job.src
    $dst = [string]$job.dst
    Emit ([ordered]@{ ev = 'start'; id = $id })
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $ext = [System.IO.Path]::GetExtension($src).ToLowerInvariant()
    $docName = "hwput_{0}{1}" -f $i, $ext             # also the job name in the printer queue
    $tmpIn = Join-Path $WorkDir $docName
    $tmpOut = Join-Path $WorkDir ("hwput_{0}_out.{1}" -f $i, $Target)
    $code = 'error'
    $isStuck = $false
    $tmBefore = @()
    $extra = $null
    try {
        $code = 'read'
        Copy-Item -LiteralPath $src -Destination $tmpIn -Force
        if (Test-Path -LiteralPath $tmpOut) { Remove-Item -LiteralPath $tmpOut -Force }

        $code = 'open'
        $fmt = if ($ext -eq '.hwp') { 'HWP' } else { 'HWPX' }
        $opened = $hwp.Open($tmpIn, $fmt, 'forceopen:true')
        if (-not $opened) { throw 'Hangul could not open the file' }
        $pages = [int]$hwp.PageCount

        if (-not $toPdf) {
            # HWP / HWPX: Hangul's own "save as"; then the saved file is opened again and compared with the source
            $fmtOut = $Target.ToUpperInvariant()
            $text = [string]$hwp.GetTextFile('UNICODE', '')
            $code = 'save'
            if (-not $hwp.SaveAs($tmpOut, $fmtOut, '')) { throw "SaveAs $fmtOut returned false" }
            [void]$hwp.Clear(1)                       # a saved HWP is locked while it is the open document
            $code = 'verify'
            if (-not (Test-Path -LiteralPath $tmpOut)) { throw 'no file was written' }
            if (-not (Test-DocFile $tmpOut $Target)) { throw "the written file is not a $fmtOut document" }
            if (-not $hwp.Open($tmpOut, $fmtOut, 'forceopen:true')) { throw 'Hangul cannot open the saved file' }
            $extra = [ordered]@{ pages2 = [int]$hwp.PageCount; same = ($text -ceq [string]$hwp.GetTextFile('UNICODE', '')) }
            [void]$hwp.Clear(1)
        } else {
            $code = 'print'
            if (-not $usePrinter) {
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
            $w = Wait-Pdf $tmpOut 600 $usePrinter
            if ($w -eq 'stuck') { $isStuck = $true; throw 'the Hancom PDF converter ended without writing the PDF' }
            if ($w -ne 'ok') { throw 'no PDF was written' }
            if (-not (Test-PdfFile $tmpOut)) { throw 'the written file is not a complete PDF' }
        }

        $code = 'dst'
        $dir = [System.IO.Path]::GetDirectoryName($dst)
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
        $code = 'copy'
        [System.IO.File]::Copy($tmpOut, $dst, $true)
        $bytes = (Get-Item -LiteralPath $dst).Length
        $done = [ordered]@{ ev = 'done'; id = $id; pages = $pages; bytes = $bytes; ms = [int]$sw.ElapsedMilliseconds }
        if ($extra) { foreach ($k in $extra.Keys) { $done[$k] = $extra[$k] } }
        Emit $done
    } catch {
        if ($isStuck) {
            $fgQuit = if ($script:fgAtQuit) { $script:fgAtQuit } else { Get-ForegroundInfo }
            Emit ([ordered]@{ ev = 'stuck'; id = $id; msg = $_.Exception.Message; ms = [int]$sw.ElapsedMilliseconds
                fg = $fgQuit; seen = @($script:fgSeen.ToArray()); now = (Get-ForegroundInfo) })
        } else {
            Emit ([ordered]@{ ev = 'fail'; id = $id; code = $code; msg = $_.Exception.Message; ms = [int]$sw.ElapsedMilliseconds })
        }
    }
    try { [void]$hwp.Clear(1) } catch {}
    if ($toPdf -and -not $usePrinter) {
        foreach ($t in (Get-TmFiles)) { if ($tmBefore -notcontains $t) { try { Remove-Item -LiteralPath $t -Force } catch {} } }
    } elseif ($usePrinter) {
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
