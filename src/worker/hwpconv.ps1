param(
    [Parameter(Mandatory = $true)][string]$JobFile,   # UTF-8 JSON: [{ "id": "...", "src": "C:\...\a.hwpx", "dst": "D:\...\a.pdf" }, ...]
    [Parameter(Mandatory = $true)][string]$WorkDir,   # folder inside the real %TEMP% (see below)
    [string]$Target = 'pdf',                          # pdf | hwp | hwpx: the format every file of the list is converted to
    [string]$Method = 'printer',                      # PDF only: printer = print to the "Hancom PDF" printer, saveas = Hangul "Save as PDF"
    [string]$PrintFile = ''                           # printer route: UTF-8 JSON of the print options (see Set-PrintOptions)
)
# HWP Universal Tool worker: converts hwpx/hwp files with Hancom Office Hangul over COM (HWPFrame.HwpObject):
#   to PDF (see below), or to HWP / HWPX with Hangul's own SaveAs, the same as "save as" in Hangul.
# One Hangul instance converts the whole list; progress goes to stdout as JSON lines:
#   {"ev":"hwp","pid":"1234"}  {"ev":"start","id":..}  {"ev":"done","id":..,"pages":n,"bytes":n,"ms":n}
#     HWP/HWPX also give "pages2" and "same": the saved file opened again, its page count and whether its text equals
#     the source's text exactly
#     PDF by printer also gives "pm" (print method used) and "docPm" (the one saved in the document)
#   {"ev":"fail","id":..,"code":"read|open|print|nopdf|nopages|save|verify|dst|copy|error","msg":".."}
#     nopages = the page range / odd-even choice left no page of this document to print
#   {"ev":"warn","msg":".."}   an option that could not be applied (the run goes on without it)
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
# - Print settings: GetDefault('Print') fills the parameter set from the document's own print info (a document saved
#   with "2 pages per sheet" prints 2 pages per sheet: hwpx settings.xml PrintInfo/PrintMethod) and from Hangul's
#   defaults. The PDF must not depend on that, so Set-PrintOptions sets every item from the options of the run; only
#   layout "doc" keeps the document's own method and zoom. ZoomX/ZoomY scale even method 0 (50 = content at half
#   size, measured), so they are 100 except for tiling. PrintMethod (ParameterSetTable 2504 + measured 2026-12-18 on
#   a 34-page document): 0 auto, 1 fit to the printer's paper, 2 tile (zoom + overlap), 3 auto n-up, 4..10 = 2, 3, 4,
#   6, 8, 9, 16 pages per sheet, 11 booklet (not in the table: sheet 1 = blank + page 1), 12 and up = same as 0.
#   The Print watermark is left alone unless the run asks for one: the document's own watermark comes in through
#   GetDefault too.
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

# ---------------------------------------------------------------- print options (printer route)
$PrintMethods = @{ single = 0; fit = 1; tile = 2; auto = 3; nup2 = 4; nup3 = 5; nup4 = 6; nup6 = 7; nup8 = 8; nup9 = 9; nup16 = 10; booklet = 11 }
# option name, Print item, default (Hangul's own defaults, read with GetDefault 2026-12-18)
$PrintFlags = @(
    @('image', 'PrintImage', $true), @('drawObj', 'PrintDrawObj', $true), @('formObj', 'PrintFormObj', $true),
    @('clickHere', 'PrintClickHere', $false), @('markPen', 'PrintMarkPen', $false), @('memo', 'PrintMemo', $false),
    @('memoContents', 'PrintMemoContents', $false), @('revision', 'PrintRevision', $true), @('barcode', 'PrintBarcode', $true),
    @('pronounce', 'PrintPronounce', $false), @('wallPaper', 'IdcPrintWallPaper', $false), @('lastBlank', 'LastBlankPage', $false),
    @('withoutBlank', 'PrintWithoutBlank', $false))
$po = $null
$warned = New-Object System.Collections.ArrayList
$wmImage = ''

function Get-Opt([string]$name, $default) {
    if ($null -ne $script:po) {
        $v = $script:po.$name
        if ($null -ne $v) { return $v }
    }
    return $default
}
function Get-Bit([string]$name, $default) { if ([bool](Get-Opt $name $default)) { return 1 } else { return 0 } }

function Set-PrintItem($set, [string]$name, $value) {
    try { $set.$name = $value }
    catch {
        if (-not $script:warned.Contains($name)) {
            [void]$script:warned.Add($name)
            Emit ([ordered]@{ ev = 'warn'; msg = "print option $name not applied: $($_.Exception.Message)" })
        }
    }
}

function Test-PageLimit {
    # true when the options can leave a document with nothing to print
    return (([string](Get-Opt 'range' 'all') -eq 'custom' -and ([string](Get-Opt 'rangeText' '')).Trim()) -or [int](Get-Opt 'evenOdd' 0) -ne 0)
}

function Get-Layout {
    # $null for layout "doc" (keep the document's own), else @{ PrintMethod; ZoomX; ZoomY; OverlapSize }
    $layout = [string](Get-Opt 'layout' 'single')
    if ($layout -eq 'doc') { return $null }
    $m = $PrintMethods[$layout]
    if ($null -eq $m) { $m = 0 }
    $zoom = 100; $overlap = 0
    if ($m -eq 2) {
        $zoom = [Math]::Min(400, [Math]::Max(100, [int](Get-Opt 'zoom' 200)))
        # overlap comes in mm; OverlapSize is in HWPUNIT (1/7200 inch): 2835 = 10 mm, measured on a tiled print
        $mm = [Math]::Min(50, [Math]::Max(0, [double](Get-Opt 'overlap' 0)))
        $overlap = [int][Math]::Round($mm * 7200 / 25.4)
    }
    return [ordered]@{ PrintMethod = $m; ZoomX = $zoom; ZoomY = $zoom; OverlapSize = $overlap }
}

function Get-DocLayout {
    # the open document's own print method and zoom (what GetDefault('Print') starts from)
    $ps = $hwp.HParameterSet.HPrint
    [void]$hwp.HAction.GetDefault('Print', $ps.HSet)
    $r = @{ PrintMethod = -1; ZoomX = 100; ZoomY = 100 }
    try { $r.PrintMethod = [int]$ps.PrintMethod; $r.ZoomX = [int]$ps.ZoomX; $r.ZoomY = [int]$ps.ZoomY } catch {}
    return $r
}

function Set-HwpxPrintInfo([string]$path, $items) {
    # writes the layout into the print info of a hwpx file (settings.xml, config-item-set "PrintInfo"), which is what
    # Hangul's "Save as PDF" lays the pages out by (measured 2026-12-18: PrintMethod 0 / 6 / 11 / 2 all followed)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $z = [System.IO.Compression.ZipFile]::Open($path, 'Update')
    try {
        $e = $z.GetEntry('settings.xml')
        $t = ''
        if ($e) { $r = New-Object System.IO.StreamReader($e.Open(), $utf8); $t = $r.ReadToEnd(); $r.Close(); $e.Delete() }
        if (-not $t) {
            $t = '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><ha:HWPApplicationSetting xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"></ha:HWPApplicationSetting>'
        }
        if ($t -notmatch 'xmlns:config=') { $t = $t -replace '<ha:HWPApplicationSetting ', '<ha:HWPApplicationSetting xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" ' }
        if ($t -notmatch 'name="PrintInfo"') {
            $t = $t.Replace('</ha:HWPApplicationSetting>', '<config:config-item-set name="PrintInfo"></config:config-item-set></ha:HWPApplicationSetting>')
        }
        foreach ($k in $items.Keys) {
            $pat = '(<config:config-item name="' + $k + '" type="short">)-?\d+(<)'
            if ($t -match $pat) { $t = [regex]::Replace($t, $pat, ('${1}' + $items[$k] + '${2}')) }
            else { $t = [regex]::Replace($t, '(<config:config-item-set name="PrintInfo">)', ('${1}<config:config-item name="' + $k + '" type="short">' + $items[$k] + '</config:config-item>')) }
        }
        $n = $z.CreateEntry('settings.xml')
        $w = New-Object System.IO.StreamWriter($n.Open(), $utf8)
        $w.Write($t)
        $w.Close()
    } finally { $z.Dispose() }
}

function Set-SaveAsLayout([string]$inFile, [string]$rtFile, [string]$fmt, $lay) {
    # "Save as PDF": the open document gets the layout through its print info. hwpx: the copy in WorkDir is closed,
    # its settings.xml changed and opened again. hwp (binary print info): saved as hwpx in WorkDir first (Hangul keeps
    # the print info in settings.xml), then the same. $false = could not, the document is open again as it was.
    try {
        $file = $inFile
        if ($fmt -eq 'HWP') {
            if (-not $hwp.SaveAs($rtFile, 'HWPX', '')) { throw 'SaveAs HWPX returned false' }
            $file = $rtFile
        }
        [void]$hwp.Clear(1)
        Set-HwpxPrintInfo $file $lay
        if (-not $hwp.Open($file, 'HWPX', 'forceopen:true')) { throw 'the copy with the new layout does not open' }
        return $true
    } catch {
        if (-not $script:warned.Contains('layout')) {
            [void]$script:warned.Add('layout')
            Emit ([ordered]@{ ev = 'warn'; msg = "page layout not applied to Save as PDF: $($_.Exception.Message)" })
        }
        try { [void]$hwp.Clear(1) } catch {}
        if (-not $hwp.Open($inFile, $fmt, 'forceopen:true')) { throw 'Hangul could not open the file again' }
        return $false
    }
}

function Set-PrintOptions($ps, [string]$srcPath) {
    $script:docPm = -1
    try { $script:docPm = [int]$ps.PrintMethod } catch {}
    $lay = Get-Layout
    if ($lay) { foreach ($k in $lay.Keys) { Set-PrintItem $ps $k $lay[$k] } }
    $rangeText = ([string](Get-Opt 'rangeText' '')).Trim()
    if ([string](Get-Opt 'range' 'all') -eq 'custom' -and $rangeText) {
        Set-PrintItem $ps 'Range' 4                   # 4 = the pages typed in RangeCustom, e.g. "1-3, 5"
        Set-PrintItem $ps 'RangeCustom' $rangeText
        Set-PrintItem $ps 'UsingPagenum' (Get-Bit 'usePageNum' $false)
    } else {
        Set-PrintItem $ps 'Range' 0                   # whole document
    }
    Set-PrintItem $ps 'EvenOddPageType' ([int](Get-Opt 'evenOdd' 0))   # 0 all, 1 odd, 2 even
    Set-PrintItem $ps 'ReverseOrder' (Get-Bit 'reverse' $false)
    foreach ($f in $PrintFlags) { Set-PrintItem $ps $f[1] (Get-Bit $f[0] $f[2]) }
    Set-PrintItem $ps 'PrintCropMark' ([int](Get-Opt 'cropMark' 0))
    Set-PrintItem $ps 'BinderHoleType' ([int](Get-Opt 'binder' 0))
    Set-PrintItem $ps 'PrintColorSet' ([int](Get-Opt 'color' 0))      # 0 as is, 1 gray, 2 light gray

    # automatic header / footer: Hangul codes (measured: ^p page, ^P pages, ^f file name, ^d file path, ^t date and
    # time; ^c ^n ^w ^s are codes too, empty for the documents tried). ^f / ^d would print the copy in WorkDir, so they
    # are replaced by the source's own name and path here.
    Set-PrintItem $ps 'PrintAutoHeadNote' (Get-Bit 'head' $false)
    Set-PrintItem $ps 'PrintAutoFootNote' (Get-Bit 'foot' $false)
    $hat = [string][char]0xFF3E                       # a "^" in a name must not start a code
    $safeName = [System.IO.Path]::GetFileName($srcPath).Replace('^', $hat)
    $safePath = $srcPath.Replace('^', $hat)
    foreach ($k in @('headL', 'headC', 'headR', 'footL', 'footC', 'footR')) {
        $kind = if ($k.StartsWith('head')) { 'Headnote' } else { 'Footnote' }
        $item = 'PrintAuto' + $kind + $k.Substring(4, 1) + 'text'
        $cur = ''
        try { $cur = [string]$ps.$item } catch {}
        $v = [string](Get-Opt $k $cur)
        Set-PrintItem $ps $item $v.Replace('^f', $safeName).Replace('^d', $safePath)
    }

    # watermark: "keep" leaves what GetDefault gave (the document's own watermark, if any)
    $wm = Get-Opt 'wm' $null
    $wmType = [string]$(if ($wm -and $wm.type) { $wm.type } else { 'keep' })
    if ($wmType -eq 'image' -and -not $script:wmImage) { $wmType = 'keep' }   # no usable picture: warned at start
    if ($wmType -eq 'text' -or $wmType -eq 'image') {
        try { $w = $ps.PrintWatermark } catch { $w = $null }
        if ($null -eq $w) {
            if (-not $script:warned.Contains('PrintWatermark')) { [void]$script:warned.Add('PrintWatermark'); Emit ([ordered]@{ ev = 'warn'; msg = 'watermark not available in this Hangul' }) }
        } else {
            $alpha = [int][Math]::Round(255 * [Math]::Min(100, [Math]::Max(0, [double]$wm.transparency)) / 100)
            Set-PrintItem $w 'TextWrap' ([int]$wm.front)          # 0 behind the text, 1 in front
            Set-PrintItem $w 'PosPage' ([int]$wm.posPage)         # 0 paper, 1 page
            # "watermark effect", on by default: the mark prints at about a quarter of its strength (measured: pure red
            # at AlphaText 0 came out 248,192,192 with it, 248,0,0 without it)
            $eff = 1
            if ($null -ne $wm.washout) { $eff = [int]$wm.washout }
            Set-PrintItem $w 'WaterMarkEff' $eff
            if ($wmType -eq 'text') {
                Set-PrintItem $w 'WatermarkType' 2
                Set-PrintItem $w 'String' ([string]$wm.text)
                if ([string]$wm.font) { Set-PrintItem $w 'FontName' ([string]$wm.font) }
                Set-PrintItem $w 'FontSize' ([int]([Math]::Min(254, [Math]::Max(25, [double]$wm.size)) * 100))
                Set-PrintItem $w 'FontColor' ([int]$wm.color)    # COLORREF 0x00BBGGRR
                Set-PrintItem $w 'AlphaText' $alpha
                Set-PrintItem $w 'RotateAngle' ([int]$wm.angle)
            } else {
                Set-PrintItem $w 'WatermarkType' 1
                Set-PrintItem $w 'FileName' $script:wmImage
                Set-PrintItem $w 'PicEffect' ([int]$wm.effect)    # 0 as is, 1 gray scale, 2 black and white
                Set-PrintItem $w 'AlphaImage' $alpha
                Set-PrintItem $w 'Brightness' ([int]$wm.brightness)
                Set-PrintItem $w 'Contrast' ([int]$wm.contrast)
                Set-PrintItem $w 'DrawFillImageType' ([int]$wm.fill)
            }
        }
    }
}

function Test-OurPrintJob([string]$docName) {
    # a job of this run for this document is in the Hancom PDF queue (unknown = yes)
    try {
        return [bool](@(Get-PrintJob -PrinterName $PdfPrinter -ErrorAction Stop |
            Where-Object { $_.DocumentName -eq $docName -and $_.SubmittedTime -ge $runStart }).Count)
    } catch { return $true }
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
if ($toPdf -and $PrintFile) {
    try { $po = ConvertFrom-Json ([System.IO.File]::ReadAllText($PrintFile, $utf8)) }
    catch { Emit ([ordered]@{ ev = 'warn'; msg = "print options unreadable, defaults used: $($_.Exception.Message)" }) }
    $wmOpt = Get-Opt 'wm' $null
    if ($usePrinter -and $wmOpt -and [string]$wmOpt.type -eq 'image') {
        # the picture is read by the hidden Hangul: copied into WorkDir like the documents (see above)
        $pic = [string]$wmOpt.image
        if ($pic -and (Test-Path -LiteralPath $pic -PathType Leaf)) {
            try {
                $wmImage = Join-Path $WorkDir ('hwput_wm' + [System.IO.Path]::GetExtension($pic).ToLowerInvariant())
                Copy-Item -LiteralPath $pic -Destination $wmImage -Force
            } catch { $wmImage = ''; Emit ([ordered]@{ ev = 'warn'; msg = "watermark picture unreadable: $($_.Exception.Message)" }) }
        } else {
            Emit ([ordered]@{ ev = 'warn'; msg = "watermark picture not found: $pic" })
        }
    }
}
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
    $tmpRt = Join-Path $WorkDir ("hwput_{0}_rt.hwpx" -f $i)   # "Save as PDF" of a hwp with another layout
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
                # "Save as PDF" takes none of the print options, but it lays the pages out by the document's own print
                # method (a document saved with 2 pages per sheet comes out 2 per sheet): the layout of the run is
                # written into the document's print info first (Set-SaveAsLayout)
                $doc = Get-DocLayout
                $extra = [ordered]@{ pm = $doc.PrintMethod; docPm = $doc.PrintMethod }
                $lay = Get-Layout
                if ($lay -and ($doc.PrintMethod -ne $lay.PrintMethod -or $doc.ZoomX -ne $lay.ZoomX -or $doc.ZoomY -ne $lay.ZoomY -or $lay.PrintMethod -eq 2)) {
                    if (Set-SaveAsLayout $tmpIn $tmpRt $fmt $lay) { $extra.pm = $lay.PrintMethod }
                }
                $tmBefore = Get-TmFiles
                if (-not $hwp.SaveAs($tmpOut, 'PDF', '')) { throw 'SaveAs PDF returned false' }
            } else {
                $ps = $hwp.HParameterSet.HPrint
                [void]$hwp.HAction.GetDefault('Print', $ps.HSet)
                $ps.Device = 0             # printer: GetDefault returns the Device of the last Print in this Hangul
                $ps.PrinterName = $PdfPrinter
                $ps.PrintToFile = 1
                $ps.FileName = $tmpOut
                $ps.NumCopy = 1
                $ps.Collate = 1
                $ps.Pause = 0
                Set-PrintOptions $ps $src
                $extra = [ordered]@{ pm = -1; docPm = $script:docPm }
                try { $extra.pm = [int]$ps.PrintMethod } catch {}
                if (-not $hwp.HAction.Execute('Print', $ps.HSet)) {
                    if (Test-PageLimit) { $code = 'nopages'; throw 'nothing to print in the chosen pages' }
                    throw 'Print to Hancom PDF returned false'
                }
            }

            $code = 'nopdf'
            $w = Wait-Pdf $tmpOut 600 $usePrinter
            if ($w -eq 'stuck' -and (Test-PageLimit) -and -not (Test-OurPrintJob $docName)) {
                # the page range / odd-even choice can leave nothing to print: then Hangul makes no print job at all
                # (a converter that quits at once leaves its job in the queue)
                $code = 'nopages'; throw 'nothing was printed: no page of this document matches the chosen pages'
            }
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
    foreach ($p in @($tmpIn, $tmpOut, $tmpRt)) { try { if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force } } catch {} }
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
