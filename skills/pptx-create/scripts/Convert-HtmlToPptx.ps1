#requires -Version 5.1
<#
.SYNOPSIS
  Convert a slide-style HTML file into a PowerPoint .pptx, offline, with no installs.
.DESCRIPTION
  Renders the HTML in the Edge (or Chrome) that is already on the PC, headless, and writes a
  .pptx made of objects PowerPoint can edit: boxes become shapes, <table> becomes a table,
  text becomes text boxes, a box and what it holds become a group. Only what has no shape
  equivalent (img, svg, image backgrounds, pseudo-elements) is inserted as a picture.
  Uses only Windows PowerShell 5.1 and .NET Framework classes.

  Messages are ASCII on purpose: Windows PowerShell 5.1 reads BOM-less scripts as ANSI.
.PARAMETER Path
  The HTML file.
.PARAMETER OutFile
  The .pptx to write. Default: next to the HTML, same base name.
.PARAMETER Mode
  native (default): shapes, tables, groups, text boxes; pictures only where needed.
  hybrid: one background picture of the whole slide + editable text boxes. Closest look,
          but only the text can be edited.
  image: picture only, nothing editable, exact look.
.PARAMETER SlideSelector
  CSS selector of the slide elements. Default: auto-detect (.slide, [data-slide], ...).
.PARAMETER Width
.PARAMETER Height
  Browser viewport in CSS px used for rendering. Default 1280x720 (16:9).
.PARAMETER Scale
  Picture sharpness multiplier (1-4). Default 2.
.PARAMETER BrowserPath
  Full path of msedge.exe or chrome.exe when auto-detection fails.
.PARAMETER DefaultFont
  Font used when none of the CSS font families is installed. Default 'Malgun Gothic'.
.PARAMETER TimeBudgetMs
  How long each page load may run its scripts before it is measured. Default 2000.
.PARAMETER LayoutJson
  Optional path: also save the extracted layout as JSON (for debugging).
.PARAMETER KeepTemp
  Keep the temporary working folder and print its path.
.OUTPUTS
  Console report ending in a line that starts with "RESULT: OK" or "RESULT: FAIL".
  Exit codes: 0 ok, 2 no browser, 3 bad input / no slides, 4 browser run failed, 5 write failed.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true, Position = 0)][string]$Path,
    [string]$OutFile,
    [ValidateSet('native', 'hybrid', 'image')][string]$Mode = 'native',
    [string]$SlideSelector,
    [ValidateRange(320, 7680)][int]$Width = 1280,
    [ValidateRange(240, 4320)][int]$Height = 720,
    [ValidateRange(1, 4)][int]$Scale = 2,
    [string]$BrowserPath,
    [string]$DefaultFont = 'Malgun Gothic',
    [ValidateRange(200, 60000)][int]$TimeBudgetMs = 2000,
    [string]$LayoutJson,
    [switch]$KeepTemp
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$script:Warnings = New-Object System.Collections.Generic.List[string]
function Add-Warning([string]$Text) { $script:Warnings.Add($Text); Write-Host "WARN: $Text" }
function Stop-Run([int]$Code, [string]$Text) {
    Write-Host "ERROR: $Text"
    Write-Host "RESULT: FAIL code=$Code"
    if ($script:TempDir -and (Test-Path -LiteralPath $script:TempDir) -and -not $KeepTemp) {
        Remove-Item -LiteralPath $script:TempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    exit $Code
}
$script:TempDir = $null

# Anything unexpected still ends with a RESULT line and no temp folder left behind.
trap {
    $where = ''
    if ($_.InvocationInfo) { $where = " (script line $($_.InvocationInfo.ScriptLineNumber))" }
    Stop-Run 1 ("Unexpected failure: " + $_.Exception.Message + $where)
}

# ------------------------------------------------------------------------------------------
# 1. input and browser
# ------------------------------------------------------------------------------------------
if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { Stop-Run 3 "HTML file not found: $Path" }
$htmlFile = (Resolve-Path -LiteralPath $Path).ProviderPath
if ([IO.Path]::GetExtension($htmlFile) -notmatch '^\.x?html?$') {
    Stop-Run 3 "Not an HTML file (expected .html/.htm): $htmlFile"
}
if (-not $OutFile) { $OutFile = [IO.Path]::ChangeExtension($htmlFile, '.pptx') }
$OutFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutFile)
if ([IO.Path]::GetExtension($OutFile) -ne '.pptx') { Stop-Run 3 "OutFile must end in .pptx: $OutFile" }
$outDir = [IO.Path]::GetDirectoryName($OutFile)
if (-not (Test-Path -LiteralPath $outDir -PathType Container)) { Stop-Run 3 "Output folder does not exist: $outDir" }

$extractor = Join-Path $PSScriptRoot 'extract-layout.js'
if (-not (Test-Path -LiteralPath $extractor)) { Stop-Run 3 "Missing skill file: $extractor" }

function Find-Browser {
    if ($BrowserPath) {
        if (Test-Path -LiteralPath $BrowserPath -PathType Leaf) { return (Resolve-Path -LiteralPath $BrowserPath).ProviderPath }
        Stop-Run 2 "BrowserPath does not exist: $BrowserPath"
    }
    $roots = @(${env:ProgramFiles(x86)}, $env:ProgramFiles, $env:LOCALAPPDATA) | Where-Object { $_ }
    $tails = @('Microsoft\Edge\Application\msedge.exe', 'Google\Chrome\Application\chrome.exe')
    foreach ($t in $tails) {
        foreach ($r in $roots) {
            $c = Join-Path $r $t
            if (Test-Path -LiteralPath $c -PathType Leaf) { return $c }
        }
    }
    return $null
}
$browser = Find-Browser
if (-not $browser) {
    Stop-Run 2 ("No Edge or Chrome found in Program Files / LocalAppData. " +
        "Pass -BrowserPath <full path to msedge.exe or chrome.exe>.")
}
$browserVersion = (Get-Item -LiteralPath $browser).VersionInfo.ProductVersion
Write-Host "browser : $browser ($browserVersion)"
Write-Host "input   : $htmlFile"

# ------------------------------------------------------------------------------------------
# 2. temp page builder
# ------------------------------------------------------------------------------------------
$script:TempDir = Join-Path ([IO.Path]::GetTempPath()) ('html-to-pptx-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $script:TempDir | Out-Null
$profileDir = Join-Path $script:TempDir 'profile'

function Read-HtmlText([string]$File) {
    $bytes = [IO.File]::ReadAllBytes($File)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return [Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) {
        return [Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) {
        return [Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2)
    }
    $enc = [Text.Encoding]::UTF8
    $head = [Text.Encoding]::ASCII.GetString($bytes, 0, [Math]::Min(4096, $bytes.Length))
    $m = [regex]::Match($head, 'charset\s*=\s*["'']?\s*([A-Za-z0-9_\-]+)', 'IgnoreCase')
    if ($m.Success) {
        try { $enc = [Text.Encoding]::GetEncoding($m.Groups[1].Value) }
        catch { Add-Warning "Unknown charset '$($m.Groups[1].Value)' in the HTML; reading as UTF-8." }
    }
    return $enc.GetString($bytes)
}

$htmlText = Read-HtmlText $htmlFile
$jsText = [IO.File]::ReadAllText($extractor, [Text.Encoding]::UTF8)
$baseHref = (New-Object Uri(([IO.Path]::GetDirectoryName($htmlFile) + '\'))).AbsoluteUri
$utf8Bom = New-Object Text.UTF8Encoding($true)
$ser = $null
Add-Type -AssemblyName System.Web.Extensions
$ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$ser.MaxJsonLength = [int]::MaxValue
$ser.RecursionLimit = 200

function New-Page([hashtable]$Config, [string]$Name) {
    $cfgJson = $ser.Serialize($Config)
    $inject = "<script>window.__PPTX_CFG=$cfgJson;</script>`n<script>`n$jsText`n</script>`n"
    $t = $htmlText
    if ($t -notmatch '(?i)<base\s') {
        $hm = [regex]::Match($t, '(?i)<head[^>]*>')
        $tag = "<base href=`"$baseHref`">"
        if ($hm.Success) { $t = $t.Insert($hm.Index + $hm.Length, $tag) } else { $t = $tag + $t }
    }
    $bi = $t.LastIndexOf('</body>', [StringComparison]::OrdinalIgnoreCase)
    if ($bi -ge 0) { $t = $t.Insert($bi, $inject) } else { $t = $t + $inject }
    $file = Join-Path $script:TempDir $Name
    [IO.File]::WriteAllText($file, $t, $utf8Bom)
    return $file
}

function Invoke-Browser([string]$PageFile, [string[]]$Extra, [string]$StdOutFile) {
    $url = (New-Object Uri($PageFile)).AbsoluteUri
    $list = @(
        '--headless', '--disable-gpu', '--hide-scrollbars', '--no-first-run', '--no-default-browser-check',
        '--disable-extensions', '--disable-sync', '--disable-background-networking',
        '--allow-file-access-from-files', '--run-all-compositor-stages-before-draw',
        "--user-data-dir=`"$profileDir`"", "--virtual-time-budget=$TimeBudgetMs"
    ) + $Extra + @("`"$url`"")
    $p = Start-Process -FilePath $browser -ArgumentList ($list -join ' ') -PassThru -WindowStyle Hidden `
        -RedirectStandardOutput $StdOutFile -RedirectStandardError ($StdOutFile + '.err')
    $limit = 60000 + $TimeBudgetMs * 4
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $done = $p.WaitForExit($limit)
    # The launcher can exit before its child processes release the output file: wait until the
    # file can be opened exclusively, which only happens once every writer is gone.
    while ($done -and $clock.ElapsedMilliseconds -lt $limit) {
        try {
            $fs = [IO.File]::Open($StdOutFile, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::None)
            $fs.Dispose()
            return $true
        } catch { Start-Sleep -Milliseconds 100 }
    }
    Stop-BrowserTree
    return $false
}

function Stop-BrowserTree {
    # only processes started with our private profile folder, never the user's own browser
    $needle = [IO.Path]::GetFileName($script:TempDir)
    Get-CimInstance Win32_Process -ErrorAction SilentlyContinue |
        Where-Object { $_.CommandLine -and $_.CommandLine.Contains($needle) -and $_.ProcessId -ne $PID } |
        ForEach-Object { try { Stop-Process -Id $_.ProcessId -Force -ErrorAction Stop } catch { } }
}

function Read-Result([string]$StdOutFile) {
    if (-not (Test-Path -LiteralPath $StdOutFile)) { return $null }
    $dom = [IO.File]::ReadAllText($StdOutFile, [Text.Encoding]::UTF8)
    $m = [regex]::Match($dom, '<pre id="__pptx_out__"[^>]*>\s*([A-Za-z0-9+/=]+)\s*</pre>')
    if (-not $m.Success) { return $null }
    $json = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($m.Groups[1].Value))
    return @{ Json = $json; Data = $ser.DeserializeObject($json) }
}

function Get-ErrTail([string]$StdOutFile) {
    $f = $StdOutFile + '.err'
    if (Test-Path -LiteralPath $f) {
        $lines = @(Get-Content -LiteralPath $f -ErrorAction SilentlyContinue | Where-Object { $_ } | Select-Object -Last 3)
        if ($lines.Count) { return ($lines -join ' | ') }
    }
    return '(no stderr output)'
}

# ------------------------------------------------------------------------------------------
# 3. extract pass (measures every slide at an exact viewport)
# ------------------------------------------------------------------------------------------
function Invoke-Extract([int]$W, [int]$H, [ref]$Dw, [ref]$Dh) {
    $page = New-Page @{ mode = 'extract'; native = ($Mode -eq 'native'); selector = $(if ($SlideSelector) { $SlideSelector } else { $null }) } 'extract.html'
    $res = $null
    for ($try = 0; $try -lt 3; $try++) {
        $out = Join-Path $script:TempDir "extract-$try.txt"
        $ok = Invoke-Browser $page @("--window-size=$($W + $Dw.Value),$($H + $Dh.Value)", '--dump-dom') $out
        if (-not $ok) { Stop-Run 4 "The browser did not finish within the time limit while measuring the page." }
        $res = Read-Result $out
        if (-not $res) {
            Stop-Run 4 ("The browser returned no layout. Headless mode may be blocked by policy, or the page " +
                "script crashed. Browser said: " + (Get-ErrTail $out))
        }
        $iw = [int]$res.Data['inner']['w']; $ih = [int]$res.Data['inner']['h']
        if ($iw -eq $W -and $ih -eq $H) { return $res }
        # headless windows lose some pixels to the (invisible) window frame: compensate and retry
        $Dw.Value = $Dw.Value + ($W - $iw)
        $Dh.Value = $Dh.Value + ($H - $ih)
    }
    Add-Warning "Could not get an exact ${W}x${H} viewport (got $($res.Data['inner']['w'])x$($res.Data['inner']['h'])); positions may be slightly off."
    return $res
}

$dw = 0; $dh = 0
$res = Invoke-Extract $Width $Height ([ref]$dw) ([ref]$dh)
$data = $res.Data
if (-not $data['ok']) {
    if ($data['error'] -eq 'NO_SLIDES') {
        Write-Host ("No slide elements found. Tried selectors: " + (@($data['tried']) -join ', '))
        Write-Host "Top-level elements in <body>:"
        foreach ($t in @($data['top'])) { Write-Host "  $t" }
        Stop-Run 3 ("Mark each slide, e.g. <section class=`"slide`">...</section>, " +
            "or pass -SlideSelector '<css selector>'.")
    }
    Stop-Run 4 ("Page script failed: " + $data['error'] + " " + $data['message'])
}

$slides = @($data['slides'])
$w0 = [double]$slides[0]['w']; $h0 = [double]$slides[0]['h']
if ($w0 -lt 50 -or $h0 -lt 50) { Stop-Run 3 "The first slide is only ${w0}x${h0} px; it does not look like a slide." }

# Fixed-size slides (e.g. 1920x1080) that do not match the viewport: measure again at slide size
if ([Math]::Abs($w0 - $Width) -gt 1 -or [Math]::Abs($h0 - $Height) -gt 1) {
    $nw = [int][Math]::Round($w0); $nh = [int][Math]::Round($h0)
    Write-Host "slide size ${w0}x${h0} differs from the ${Width}x${Height} viewport; measuring again at ${nw}x${nh}"
    $Width = $nw; $Height = $nh
    $res = Invoke-Extract $Width $Height ([ref]$dw) ([ref]$dh)
    $data = $res.Data
    if (-not $data['ok']) { Stop-Run 4 ("Page script failed on the second pass: " + $data['error']) }
    $slides = @($data['slides'])
    $w0 = [double]$slides[0]['w']; $h0 = [double]$slides[0]['h']
}
if ($LayoutJson) {
    $lj = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LayoutJson)
    [IO.File]::WriteAllText($lj, $res.Json, (New-Object Text.UTF8Encoding($false)))
}
Write-Host ("slides  : {0} (selector '{1}', {2}x{3} px)" -f $slides.Count, $data['selector'], $w0, $h0)
$ratio = $w0 / $h0
if ($ratio -lt 1.2 -or $ratio -gt 2.4) {
    Add-Warning ("Slide 1 is {0}x{1} px, which is not a slide shape. This HTML looks like a document page, not a deck; rewrite it as 1280x720 slides for a usable result." -f $w0, $h0)
}
for ($i = 1; $i -lt $slides.Count; $i++) {
    $dwS = [Math]::Abs(([double]$slides[$i]['w']) - $w0); $dhS = [Math]::Abs(([double]$slides[$i]['h']) - $h0)
    if ($dwS -gt 1 -or $dhS -gt 1) {
        Add-Warning ("Slide {0} is {1}x{2} px, not the size of slide 1; it is fitted inside the page with empty margins." -f ($i + 1), $slides[$i]['w'], $slides[$i]['h'])
    }
}
if ($data.ContainsKey('outside') -and [int]$data['outside']['chars'] -gt 0) {
    Add-Warning ("{0} characters of visible text are outside the slide elements and are NOT in the .pptx. Starts with: {1}" -f $data['outside']['chars'], $data['outside']['sample'])
}

# ------------------------------------------------------------------------------------------
# 4. screenshot pass (one browser run per slide)
# ------------------------------------------------------------------------------------------
Add-Type -AssemblyName System.Drawing

function Limit-Png([string]$File, [int]$MaxW, [int]$MaxH) {
    $bmp = New-Object System.Drawing.Bitmap($File)
    try {
        if ($bmp.Width -le $MaxW -and $bmp.Height -le $MaxH) { return }
        $rect = New-Object System.Drawing.Rectangle(0, 0, [Math]::Min($bmp.Width, $MaxW), [Math]::Min($bmp.Height, $MaxH))
        $crop = $bmp.Clone($rect, $bmp.PixelFormat)
    } finally { $bmp.Dispose() }
    try { $crop.Save($File, [System.Drawing.Imaging.ImageFormat]::Png) } finally { $crop.Dispose() }
}

# native mode: pictures are only made for what has no shape equivalent (img, svg, image
# backgrounds, pseudo-elements). The page is captured once with everything else blanked on a
# transparent background, and each picture is cut out of that capture.
$slideMedia = New-Object System.Collections.ArrayList     # per slide: .png files, rId2 onward
$alphaOk = $false
if ($Mode -eq 'native') {
    if (-not ('H2PAlpha' -as [type])) {
        try {
            Add-Type -ReferencedAssemblies System.Drawing -ErrorAction Stop -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
public static class H2PAlpha {
    // bounding box of the non-transparent pixels inside a region; null when the region is empty
    public static int[] Bounds(Bitmap b, int x, int y, int w, int h) {
        Rectangle r = Rectangle.Intersect(new Rectangle(x, y, w, h), new Rectangle(0, 0, b.Width, b.Height));
        if (r.Width <= 0 || r.Height <= 0) { return null; }
        BitmapData d = b.LockBits(r, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        try {
            byte[] row = new byte[r.Width * 4];
            int minX = int.MaxValue, minY = int.MaxValue, maxX = -1, maxY = -1;
            for (int j = 0; j < r.Height; j++) {
                Marshal.Copy(new IntPtr(d.Scan0.ToInt64() + (long)j * d.Stride), row, 0, row.Length);
                for (int i = 0; i < r.Width; i++) {
                    if (row[i * 4 + 3] > 8) {
                        if (i < minX) { minX = i; }
                        if (i > maxX) { maxX = i; }
                        if (j < minY) { minY = j; }
                        if (j > maxY) { maxY = j; }
                    }
                }
            }
            if (maxX < 0) { return null; }
            return new int[] { r.X + minX, r.Y + minY, maxX - minX + 1, maxY - minY + 1 };
        } finally { b.UnlockBits(d); }
    }
}
'@
        } catch { }
    }
    $alphaOk = [bool]('H2PAlpha' -as [type])
}

function Add-PicItems($Items, $List) {
    foreach ($it in @($Items)) {
        if (-not $it -or -not $it.ContainsKey('k')) { continue }
        if ($it['k'] -eq 'pic') { [void]$List.Add($it) }
        elseif ($it['k'] -eq 'g') { Add-PicItems $it['items'] $List }
    }
}

$shots = @()
for ($i = 0; $Mode -eq 'native' -and $i -lt $slides.Count; $i++) {
    $sw = [double]$slides[$i]['w']; $sh = [double]$slides[$i]['h']
    $media = New-Object System.Collections.ArrayList
    $pics = New-Object System.Collections.ArrayList
    $bg = $slides[$i]['bg']
    if ($bg -and $bg.ContainsKey('pic')) { [void]$pics.Add($bg['pic']) }
    Add-PicItems $slides[$i]['items'] $pics
    if ($pics.Count -gt 0) {
        $cfg = @{
            mode = 'shot'; native = $true; index = $i; w = $sw; h = $sh
            selector = $(if ($SlideSelector) { $SlideSelector } else { $null })
        }
        $page = New-Page $cfg "shot-$i.html"
        $png = Join-Path $script:TempDir "slide-$i.png"
        $out = Join-Path $script:TempDir "shot-$i.txt"
        $ww = [int][Math]::Ceiling($sw); $wh = [int][Math]::Ceiling($sh)
        $ok = Invoke-Browser $page @("--window-size=$ww,$wh", "--force-device-scale-factor=$Scale",
            '--default-background-color=00000000', "--screenshot=`"$png`"", '--dump-dom') $out
        if (-not $ok -or -not (Test-Path -LiteralPath $png)) {
            Stop-Run 4 ("No picture was produced for slide $($i + 1). Browser said: " + (Get-ErrTail $out))
        }
        $bmp = New-Object System.Drawing.Bitmap($png)
        try {
            $n = 0
            foreach ($p in $pics) {
                $rx = [int][Math]::Floor(([double]$p['x']) * $Scale); $ry = [int][Math]::Floor(([double]$p['y']) * $Scale)
                $rw = [int][Math]::Ceiling(([double]$p['w']) * $Scale); $rh = [int][Math]::Ceiling(([double]$p['h']) * $Scale)
                $b = $null
                if ($alphaOk) { $b = [H2PAlpha]::Bounds($bmp, $rx, $ry, $rw, $rh) }
                else {
                    $x1 = [Math]::Max(0, $rx); $y1 = [Math]::Max(0, $ry)
                    $x2 = [Math]::Min($bmp.Width, $rx + $rw); $y2 = [Math]::Min($bmp.Height, $ry + $rh)
                    if ($x2 -gt $x1 -and $y2 -gt $y1) { $b = @($x1, $y1, ($x2 - $x1), ($y2 - $y1)) }
                }
                if (-not $b) { $p['skip'] = 1; continue }      # nothing painted there
                $crop = $bmp.Clone((New-Object System.Drawing.Rectangle($b[0], $b[1], $b[2], $b[3])), [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
                $f = Join-Path $script:TempDir "pic-$i-$n.png"
                try { $crop.Save($f, [System.Drawing.Imaging.ImageFormat]::Png) } finally { $crop.Dispose() }
                $p['x'] = $b[0] / $Scale; $p['y'] = $b[1] / $Scale; $p['w'] = $b[2] / $Scale; $p['h'] = $b[3] / $Scale
                [void]$media.Add($f)
                $p['rid'] = "rId$(1 + $media.Count)"
                $n++
            }
        } finally { $bmp.Dispose() }
    }
    [void]$slideMedia.Add($media)
    Write-Host ("  slide {0,3}: pictures {1}" -f ($i + 1), $media.Count)
}
for ($i = 0; $Mode -ne 'native' -and $i -lt $slides.Count; $i++) {
    $sw = [double]$slides[$i]['w']; $sh = [double]$slides[$i]['h']
    $cfg = @{
        mode = 'shot'; index = $i; hideText = ($Mode -eq 'hybrid'); w = $sw; h = $sh
        selector = $(if ($SlideSelector) { $SlideSelector } else { $null })
    }
    $page = New-Page $cfg "shot-$i.html"
    $png = Join-Path $script:TempDir "slide-$i.png"
    $out = Join-Path $script:TempDir "shot-$i.txt"
    $ww = [int][Math]::Ceiling($sw); $wh = [int][Math]::Ceiling($sh)
    $ok = Invoke-Browser $page @("--window-size=$ww,$wh", "--force-device-scale-factor=$Scale",
        "--screenshot=`"$png`"", '--dump-dom') $out
    if (-not $ok -or -not (Test-Path -LiteralPath $png)) {
        Stop-Run 4 ("No picture was produced for slide $($i + 1). Browser said: " + (Get-ErrTail $out))
    }
    $sr = Read-Result $out
    if ($sr -and $sr.Data['ok'] -and $Mode -eq 'hybrid') {
        $n1 = @($slides[$i]['items']).Count; $n2 = [int]$sr.Data['shot']['items']
        if ($n1 -ne $n2) {
            Add-Warning "Slide $($i + 1): text block count differs between measuring ($n1) and capturing ($n2); some text may show twice or be missing."
        }
    } elseif ($sr -and -not $sr.Data['ok']) {
        Add-Warning "Slide $($i + 1): page script reported $($sr.Data['error']) while capturing."
    }
    Limit-Png $png ([int][Math]::Round($sw * $Scale)) ([int][Math]::Round($sh * $Scale))
    $shots += $png
    $one = New-Object System.Collections.ArrayList
    [void]$one.Add($png)
    [void]$slideMedia.Add($one)
    Write-Host ("  slide {0,3}: picture ok, text boxes {1}" -f ($i + 1), $(if ($Mode -eq 'hybrid') { @($slides[$i]['items']).Count } else { 0 }))
}

# ------------------------------------------------------------------------------------------
# 5. PPTX writer
# ------------------------------------------------------------------------------------------
Add-Type -AssemblyName WindowsBase

$NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
$NSDECL = "xmlns:a=`"$NS_A`" xmlns:r=`"$NS_R`" xmlns:p=`"$NS_P`""
$REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$CT = 'application/vnd.openxmlformats-officedocument.presentationml'
$XMLHEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n"

$SLIDE_CX = 12192000
$emuPerPx = $SLIDE_CX / $w0
$SLIDE_CY = [long][Math]::Round($h0 * $emuPerPx)
if ($SLIDE_CY -lt 914400 -or $SLIDE_CY -gt 51206400) {
    Stop-Run 3 "Slide aspect ratio ${w0}x${h0} is outside what PowerPoint supports."
}

function ConvertTo-XmlText([string]$s) {
    if ($null -eq $s) { return '' }
    $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', '')
    return [Security.SecurityElement]::Escape($s)
}

$installed = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
$fc = New-Object System.Drawing.Text.InstalledFontCollection
# (a Korean, Japanese or Chinese Windows reports a family by its local name, such as the
# Korean name of Malgun Gothic; the English name is asked for too)
foreach ($fam in $fc.Families) { [void]$installed.Add($fam.Name); try { [void]$installed.Add($fam.GetName(1033)) } catch { } }
$fc.Dispose()
if (-not $installed.Contains($DefaultFont)) { Add-Warning "DefaultFont '$DefaultFont' is not installed on this PC." }
$fontCache = @{}
$missingFonts = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
function Resolve-Font([string]$CssFamily) {
    if ($fontCache.ContainsKey($CssFamily)) { return $fontCache[$CssFamily] }
    $pick = $null
    foreach ($raw in ($CssFamily -split ',')) {
        $n = $raw.Trim().Trim('"', "'").Trim()
        if (-not $n) { continue }
        if ($n -match '^(monospace|ui-monospace)$') { if ($installed.Contains('Consolas')) { $pick = 'Consolas' }; break }
        if ($n -match '^(sans-serif|serif|system-ui|ui-sans-serif|ui-serif|cursive|fantasy|emoji|math|-apple-system|BlinkMacSystemFont)$') { break }
        if ($installed.Contains($n)) { $pick = $n; break }
        [void]$missingFonts.Add($n)
    }
    if (-not $pick) { $pick = $DefaultFont }
    $fontCache[$CssFamily] = $pick
    return $pick
}

function Get-RunProps($run, [string]$Tag, [double]$k) {
    $sz = [int][Math]::Round(([double]$run['sz']) * $k / 127.0)
    if ($sz -lt 100) { $sz = 100 }
    if ($sz -gt 400000) { $sz = 400000 }
    $attr = "lang=`"ko-KR`" altLang=`"en-US`" sz=`"$sz`""
    if ([int]$run['b']) { $attr += ' b="1"' } else { $attr += ' b="0"' }
    if ([int]$run['i']) { $attr += ' i="1"' }
    if ([int]$run['u']) { $attr += ' u="sng"' }
    if ([int]$run['st']) { $attr += ' strike="sngStrike"' }
    $ls = [int][Math]::Round(([double]$run['ls']) * $k / 127.0)
    if ($ls -ne 0) { $attr += " spc=`"$ls`"" }
    $va = [int]$run['va']
    if ($va -gt 0) { $attr += ' baseline="30000"' } elseif ($va -lt 0) { $attr += ' baseline="-25000"' }
    $attr += ' dirty="0"'
    $alpha = [double]$run['a']
    $clr = "<a:srgbClr val=`"$($run['c'])`"/>"
    if ($alpha -lt 0.995) {
        $clr = "<a:srgbClr val=`"$($run['c'])`"><a:alpha val=`"$([int][Math]::Round($alpha * 100000))`"/></a:srgbClr>"
    }
    $font = ConvertTo-XmlText (Resolve-Font ([string]$run['f']))
    if ($run.ContainsKey('grad')) {
        return "<a:$Tag $attr>$(Get-FillXml @{ grad = $run['grad'] })<a:latin typeface=`"$font`"/><a:ea typeface=`"$font`"/><a:cs typeface=`"$font`"/></a:$Tag>"
    }
    return "<a:$Tag $attr><a:solidFill>$clr</a:solidFill><a:latin typeface=`"$font`"/><a:ea typeface=`"$font`"/><a:cs typeface=`"$font`"/></a:$Tag>"
}

function Get-ParasXml($item, [double]$k, [string]$Align, $Fallback) {
    # paragraphs of one text item: runs are split into paragraphs at <br>
    $ppr = "algn=`"$Align`""
    if ($item.ContainsKey('bu')) {
        $marL = [long][Math]::Round(([double]$item['ind']) * $k)
        $ppr += " marL=`"$marL`" indent=`"-$marL`""
    }
    $lnSpc = ''
    $lh = [double]$item['lh']
    if ($lh -gt 0) {
        $pts = [int][Math]::Round($lh * $k / 127.0)
        if ($pts -gt 158400) { $pts = 158400 }
        if ($pts -gt 0) { $lnSpc = "<a:lnSpc><a:spcPts val=`"$pts`"/></a:lnSpc>" }
    }
    $sb = New-Object Text.StringBuilder
    $paras = New-Object System.Collections.ArrayList
    $cur = New-Object System.Collections.ArrayList
    foreach ($r in @($item['runs'])) {
        if ($r.ContainsKey('br')) { [void]$paras.Add($cur); $cur = New-Object System.Collections.ArrayList }
        else { [void]$cur.Add($r) }
    }
    [void]$paras.Add($cur)
    $lastRun = $Fallback
    foreach ($r in @($item['runs'])) { if (-not $r.ContainsKey('br')) { $lastRun = $r; break } }
    $pi = 0
    foreach ($p in $paras) {
        $bu = '<a:buNone/>'
        if ($pi -eq 0 -and $item.ContainsKey('bu')) {
            $b = $item['bu']
            if ($b.ContainsKey('num')) {
                $start = [int]$b['num']; if ($start -lt 1) { $start = 1 }; if ($start -gt 32767) { $start = 32767 }
                $bu = "<a:buFont typeface=`"+mj-lt`"/><a:buAutoNum type=`"$($b['kind'])`" startAt=`"$start`"/>"
            } else {
                $bu = "<a:buFont typeface=`"Arial`"/><a:buChar char=`"$(ConvertTo-XmlText ([string]$b['ch']))`"/>"
            }
        }
        [void]$sb.Append("<a:p><a:pPr $ppr>$lnSpc$bu</a:pPr>")
        foreach ($r in $p) {
            $lastRun = $r
            [void]$sb.Append('<a:r>').Append((Get-RunProps $r 'rPr' $k)).Append('<a:t>').Append((ConvertTo-XmlText ([string]$r['t']))).Append('</a:t></a:r>')
        }
        if ($lastRun) { [void]$sb.Append((Get-RunProps $lastRun 'endParaRPr' $k)) }
        [void]$sb.Append('</a:p>')
        $pi++
    }
    return $sb.ToString()
}

function Get-TextBoxXml($item, [int]$ShapeId, [double]$k, [long]$OffX, [long]$OffY) {
    # $k = EMU per CSS px for this slide; $OffX/$OffY = where the slide starts on the page
    $x = $OffX + [long][Math]::Round(([double]$item['x']) * $k); $y = $OffY + [long][Math]::Round(([double]$item['y']) * $k)
    $cx = [long][Math]::Max(1, [Math]::Round(([double]$item['w']) * $k)); $cy = [long][Math]::Max(1, [Math]::Round(([double]$item['h']) * $k))
    $wrap = 'none'; if ([int]$item['wrap']) { $wrap = 'square' }
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append("<p:sp><p:nvSpPr><p:cNvPr id=`"$ShapeId`" name=`"Text $ShapeId`"/><p:cNvSpPr txBox=`"1`"/><p:nvPr/></p:nvSpPr>")
    [void]$sb.Append("<p:spPr><a:xfrm><a:off x=`"$x`" y=`"$y`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>")
    [void]$sb.Append("<p:txBody><a:bodyPr wrap=`"$wrap`" lIns=`"0`" tIns=`"0`" rIns=`"0`" bIns=`"0`" anchor=`"$($item['anc'])`" rtlCol=`"0`"><a:noAutofit/></a:bodyPr><a:lstStyle/>")
    [void]$sb.Append((Get-ParasXml $item $k ([string]$item['al']) $null))
    [void]$sb.Append('</p:txBody></p:sp>')
    return $sb.ToString()
}

# ---- native objects: shapes, tables, groups, pictures ----------------------------------------
$script:NextId = 2
$script:Stat = @{ text = 0; shape = 0; table = 0; pic = 0; group = 0 }
function New-Id { $id = $script:NextId; $script:NextId++; return $id }
function Get-Emu([double]$Px, [double]$k) { return [long][Math]::Round($Px * $k) }

function Get-ClrXml([string]$Hex, [double]$Alpha) {
    if ($Alpha -lt 0.995) {
        return "<a:srgbClr val=`"$Hex`"><a:alpha val=`"$([int][Math]::Round([Math]::Max(0.0, $Alpha) * 100000))`"/></a:srgbClr>"
    }
    return "<a:srgbClr val=`"$Hex`"/>"
}

function Get-FillXml($Fill) {
    if (-not $Fill) { return '<a:noFill/>' }
    if ($Fill.ContainsKey('grad')) {
        $g = $Fill['grad']
        $sb = New-Object Text.StringBuilder
        [void]$sb.Append('<a:gradFill rotWithShape="1"><a:gsLst>')
        $prev = 0
        foreach ($st in @($g['stops'])) {
            $pos = [int][Math]::Round(([double]$st['p']) * 1000)
            if ($pos -lt $prev) { $pos = $prev }
            if ($pos -gt 100000) { $pos = 100000 }
            $prev = $pos
            [void]$sb.Append("<a:gs pos=`"$pos`">").Append((Get-ClrXml ([string]$st['c']) ([double]$st['a']))).Append('</a:gs>')
        }
        $ang = [int][Math]::Round(([double]$g['ang']) * 60000)
        [void]$sb.Append("</a:gsLst><a:lin ang=`"$ang`" scaled=`"0`"/></a:gradFill>")
        return $sb.ToString()
    }
    return "<a:solidFill>$(Get-ClrXml ([string]$Fill['c']) ([double]$Fill['a']))</a:solidFill>"
}

function Get-LnXml($Ln, [double]$k, [string]$Tag) {
    if (-not $Ln) { return "<a:$Tag><a:noFill/></a:$Tag>" }
    $w = [long][Math]::Max(3175, (Get-Emu ([double]$Ln['w']) $k))
    $dash = ''
    if ($Ln['d']) { $dash = "<a:prstDash val=`"$($Ln['d'])`"/>" }
    return "<a:$Tag w=`"$w`"><a:solidFill>$(Get-ClrXml ([string]$Ln['c']) ([double]$Ln['a']))</a:solidFill>$dash</a:$Tag>"
}

function Get-ShapeXml($it, [double]$k, [long]$OffX, [long]$OffY) {
    $id = New-Id
    $script:Stat.shape++
    $w = [double]$it['w']; $h = [double]$it['h']
    $x = $OffX + (Get-Emu ([double]$it['x']) $k); $y = $OffY + (Get-Emu ([double]$it['y']) $k)
    $cx = [long][Math]::Max(1, (Get-Emu $w $k)); $cy = [long][Math]::Max(1, (Get-Emu $h $k))
    $rad = [double]$it['rad']; $min = [Math]::Min($w, $h)
    $geom = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    if ($rad -ge 0.75 -and $min -gt 0) {
        if ($rad -ge ($min / 2 - 0.6) -and [Math]::Abs($w - $h) -lt 1.5) {
            $geom = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        } else {
            $adj = [int][Math]::Min(50000, [Math]::Round($rad / $min * 100000))
            $geom = "<a:prstGeom prst=`"roundRect`"><a:avLst><a:gd name=`"adj`" fmla=`"val $adj`"/></a:avLst></a:prstGeom>"
        }
    }
    $fill = Get-FillXml $it['fill']
    $ln = '<a:ln><a:noFill/></a:ln>'
    if ($it.ContainsKey('ln')) { $ln = Get-LnXml $it['ln'] $k 'ln' }
    $fx = ''
    if ($it.ContainsKey('sh')) {
        $s = $it['sh']
        $dx = [double]$s['x']; $dy = [double]$s['y']
        $dist = Get-Emu ([Math]::Sqrt($dx * $dx + $dy * $dy)) $k
        $deg = [Math]::Atan2($dy, $dx) * 180 / [Math]::PI
        if ($deg -lt 0) { $deg += 360 }
        $dir = [int][Math]::Round($deg * 60000)
        $blur = Get-Emu ([double]$s['blur']) $k
        $fx = "<a:effectLst><a:outerShdw blurRad=`"$blur`" dist=`"$dist`" dir=`"$dir`" algn=`"ctr`" rotWithShape=`"0`">$(Get-ClrXml ([string]$s['c']) ([double]$s['a']))</a:outerShdw></a:effectLst>"
    }
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append("<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Shape $id`"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>")
    [void]$sb.Append("<p:spPr><a:xfrm><a:off x=`"$x`" y=`"$y`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm>$geom$fill$ln$fx</p:spPr>")
    if ($it.ContainsKey('text')) {
        # the text keeps the place it has in the HTML: insets are the measured gaps to the box
        $tx = $it['text']
        $l = [Math]::Max(0.0, ([double]$tx['x']) - ([double]$it['x']))
        $t = [Math]::Max(0.0, ([double]$tx['y']) - ([double]$it['y']))
        $r = [Math]::Max(0.0, ([double]$it['x']) + $w - ([double]$tx['x']) - ([double]$tx['w']))
        $b = [Math]::Max(0.0, ([double]$it['y']) + $h - ([double]$tx['y']) - ([double]$tx['h']))
        $wrap = 'none'; if ([int]$tx['wrap']) { $wrap = 'square' }
        $al = [string]$tx['al']
        $anc = [string]$tx['anc']
        if ([int]$tx['vc']) { $anc = 'ctr'; $t = 0; $b = 0 }
        if ([int]$tx['hc'] -and $wrap -eq 'none') { $al = 'ctr'; $l = 0; $r = 0 }
        [void]$sb.Append("<p:txBody><a:bodyPr wrap=`"$wrap`" lIns=`"$(Get-Emu $l $k)`" tIns=`"$(Get-Emu $t $k)`" rIns=`"$(Get-Emu $r $k)`" bIns=`"$(Get-Emu $b $k)`" anchor=`"$anc`" rtlCol=`"0`"><a:noAutofit/></a:bodyPr><a:lstStyle/>")
        [void]$sb.Append((Get-ParasXml $tx $k $al $null))
        [void]$sb.Append('</p:txBody>')
    }
    [void]$sb.Append('</p:sp>')
    return $sb.ToString()
}

function Get-PicXml($it, [double]$k, [long]$OffX, [long]$OffY) {
    if ($it.ContainsKey('skip') -or -not $it.ContainsKey('rid')) { return '' }
    $id = New-Id
    $script:Stat.pic++
    $x = $OffX + (Get-Emu ([double]$it['x']) $k); $y = $OffY + (Get-Emu ([double]$it['y']) $k)
    $cx = [long][Math]::Max(1, (Get-Emu ([double]$it['w']) $k)); $cy = [long][Math]::Max(1, (Get-Emu ([double]$it['h']) $k))
    return "<p:pic><p:nvPicPr><p:cNvPr id=`"$id`" name=`"Picture $id`"/><p:cNvPicPr><a:picLocks noChangeAspect=`"1`"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>" +
        "<p:blipFill><a:blip r:embed=`"$($it['rid'])`"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>" +
        "<p:spPr><a:xfrm><a:off x=`"$x`" y=`"$y`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></p:spPr></p:pic>"
}

function Get-TableXml($it, [double]$k, [long]$OffX, [long]$OffY) {
    $id = New-Id
    $script:Stat.table++
    $x = $OffX + (Get-Emu ([double]$it['x']) $k); $y = $OffY + (Get-Emu ([double]$it['y']) $k)
    $defRun = $null
    foreach ($row in @($it['rows'])) {
        foreach ($c in @($row['cells'])) {
            if ($defRun -or -not $c.ContainsKey('runs')) { continue }
            foreach ($r in @($c['runs'])) { if (-not $r.ContainsKey('br')) { $defRun = $r; break } }
        }
    }
    $emptyP = '<a:p><a:endParaRPr lang="ko-KR" sz="1200"/></a:p>'
    if ($defRun) { $emptyP = '<a:p>' + (Get-RunProps $defRun 'endParaRPr' $k) + '</a:p>' }
    $grid = New-Object Text.StringBuilder
    $cx = [long]0
    foreach ($cw in @($it['cols'])) {
        $e = [long][Math]::Max(1, (Get-Emu ([double]$cw) $k)); $cx += $e
        [void]$grid.Append("<a:gridCol w=`"$e`"/>")
    }
    $body = New-Object Text.StringBuilder
    $cy = [long]0
    foreach ($row in @($it['rows'])) {
        $rh = [long][Math]::Max(1, (Get-Emu ([double]$row['h']) $k)); $cy += $rh
        [void]$body.Append("<a:tr h=`"$rh`">")
        foreach ($c in @($row['cells'])) {
            if ($c.ContainsKey('empty')) {
                [void]$body.Append("<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>$emptyP</a:txBody><a:tcPr><a:lnL><a:noFill/></a:lnL><a:lnR><a:noFill/></a:lnR><a:lnT><a:noFill/></a:lnT><a:lnB><a:noFill/></a:lnB><a:noFill/></a:tcPr></a:tc>")
                continue
            }
            if ($c.ContainsKey('hm')) {
                $at = ''
                if ([int]$c['gs'] -gt 1) { $at += " gridSpan=`"$([int]$c['gs'])`"" }
                if ([int]$c['hm']) { $at += ' hMerge="1"' }
                if ([int]$c['vm']) { $at += ' vMerge="1"' }
                [void]$body.Append("<a:tc$at><a:txBody><a:bodyPr/><a:lstStyle/>$emptyP</a:txBody><a:tcPr/></a:tc>")
                continue
            }
            $at = ''
            if ([int]$c['cs'] -gt 1) { $at += " gridSpan=`"$([int]$c['cs'])`"" }
            if ([int]$c['rs'] -gt 1) { $at += " rowSpan=`"$([int]$c['rs'])`"" }
            $paras = $emptyP
            if (@($c['runs']).Count -gt 0) { $paras = Get-ParasXml $c $k ([string]$c['al']) $defRun }
            $pad = @($c['pad'])
            # one pixel less top and bottom: a PowerPoint row grows when its text does not fit
            $mL = Get-Emu ([double]$pad[0]) $k; $mR = Get-Emu ([double]$pad[2]) $k
            $mT = Get-Emu ([Math]::Max(0.0, ([double]$pad[1]) - 1)) $k; $mB = Get-Emu ([Math]::Max(0.0, ([double]$pad[3]) - 1)) $k
            [void]$body.Append("<a:tc$at><a:txBody><a:bodyPr/><a:lstStyle/>$paras</a:txBody>")
            [void]$body.Append("<a:tcPr marL=`"$mL`" marR=`"$mR`" marT=`"$mT`" marB=`"$mB`" anchor=`"$($c['anc'])`">")
            [void]$body.Append((Get-LnXml $c['bL'] $k 'lnL')).Append((Get-LnXml $c['bR'] $k 'lnR'))
            [void]$body.Append((Get-LnXml $c['bT'] $k 'lnT')).Append((Get-LnXml $c['bB'] $k 'lnB'))
            [void]$body.Append((Get-FillXml $c['fill'])).Append('</a:tcPr></a:tc>')
        }
        [void]$body.Append('</a:tr>')
    }
    return "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=`"$id`" name=`"Table $id`"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=`"1`"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>" +
        "<p:xfrm><a:off x=`"$x`" y=`"$y`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></p:xfrm>" +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>' +
        "<a:tblGrid>$($grid.ToString())</a:tblGrid>$($body.ToString())</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"
}

function Add-Bounds($it, $B) {
    if ($it.ContainsKey('k') -and $it['k'] -eq 'g') { foreach ($c in @($it['items'])) { Add-Bounds $c $B }; return }
    if ($it.ContainsKey('k') -and $it['k'] -eq 'pic' -and ($it.ContainsKey('skip') -or -not $it.ContainsKey('rid'))) { return }
    $x = [double]$it['x']; $y = [double]$it['y']
    $B.x1 = [Math]::Min($B.x1, $x); $B.y1 = [Math]::Min($B.y1, $y)
    $B.x2 = [Math]::Max($B.x2, $x + [double]$it['w']); $B.y2 = [Math]::Max($B.y2, $y + [double]$it['h'])
}

function Get-ItemXml($it, [double]$k, [long]$OffX, [long]$OffY) {
    if (-not $it.ContainsKey('k')) {
        $script:Stat.text++
        return (Get-TextBoxXml $it (New-Id) $k $OffX $OffY)
    }
    $kind = [string]$it['k']
    if ($kind -eq 's') { return (Get-ShapeXml $it $k $OffX $OffY) }
    if ($kind -eq 'tbl') { return (Get-TableXml $it $k $OffX $OffY) }
    if ($kind -eq 'pic') { return (Get-PicXml $it $k $OffX $OffY) }
    if ($kind -ne 'g') { return '' }
    $parts = New-Object System.Collections.ArrayList
    foreach ($c in @($it['items'])) {
        $px = Get-ItemXml $c $k $OffX $OffY
        if ($px) { [void]$parts.Add($px) }
    }
    if ($parts.Count -eq 0) { return '' }
    if ($parts.Count -eq 1) { return [string]$parts[0] }
    $B = @{ x1 = [double]::MaxValue; y1 = [double]::MaxValue; x2 = [double]::MinValue; y2 = [double]::MinValue }
    Add-Bounds $it $B
    $gx = $OffX + (Get-Emu $B.x1 $k); $gy = $OffY + (Get-Emu $B.y1 $k)
    $gw = [long][Math]::Max(1, (Get-Emu ($B.x2 - $B.x1) $k)); $gh = [long][Math]::Max(1, (Get-Emu ($B.y2 - $B.y1) $k))
    $id = New-Id
    $script:Stat.group++
    return "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=`"$id`" name=`"Group $id`"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
        "<p:grpSpPr><a:xfrm><a:off x=`"$gx`" y=`"$gy`"/><a:ext cx=`"$gw`" cy=`"$gh`"/><a:chOff x=`"$gx`" y=`"$gy`"/><a:chExt cx=`"$gw`" cy=`"$gh`"/></a:xfrm></p:grpSpPr>" +
        ($parts -join '') + '</p:grpSp>'
}

function Get-NativeSlideXml($slide) {
    $sw = [double]$slide['w']; $sh = [double]$slide['h']
    $k = [Math]::Min($SLIDE_CX / $sw, $SLIDE_CY / $sh)
    $pw = [long][Math]::Round($sw * $k); $ph = [long][Math]::Round($sh * $k)
    $offX = [long][Math]::Round(($SLIDE_CX - $pw) / 2); $offY = [long][Math]::Round(($SLIDE_CY - $ph) / 2)
    $full = ($offX -lt 9525 -and $offY -lt 9525)
    if ($full) { $offX = 0; $offY = 0 }
    $script:NextId = 2
    $bg = $slide['bg']
    $bgPic = $null; $bgFill = ''
    if ($bg -and $bg.ContainsKey('pic')) {
        if ($bg['pic'].ContainsKey('rid') -and -not $bg['pic'].ContainsKey('skip')) { $bgPic = $bg['pic'] }
    } elseif ($bg) {
        if ($bg.ContainsKey('a')) { $bg['a'] = 1 }
        $bgFill = Get-FillXml $bg
    }
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append($XMLHEAD).Append("<p:sld $NSDECL><p:cSld>")
    if ($full -and $bgPic) {
        [void]$sb.Append("<p:bg><p:bgPr><a:blipFill dpi=`"0`" rotWithShape=`"1`"><a:blip r:embed=`"$($bgPic['rid'])`"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>")
    } elseif ($full -and $bgFill) {
        [void]$sb.Append("<p:bg><p:bgPr>$bgFill<a:effectLst/></p:bgPr></p:bg>")
    }
    [void]$sb.Append('<p:spTree>').Append($GRP)
    if (-not $full) {
        # a slide of another shape sits centered on the page: its backdrop becomes an object
        if ($bgPic) {
            $bgPic['x'] = 0; $bgPic['y'] = 0; $bgPic['w'] = $sw; $bgPic['h'] = $sh
            [void]$sb.Append((Get-PicXml $bgPic $k $offX $offY))
        } elseif ($bgFill) {
            $id = New-Id
            [void]$sb.Append("<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Backdrop $id`"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=`"$offX`" y=`"$offY`"/><a:ext cx=`"$pw`" cy=`"$ph`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom>$bgFill<a:ln><a:noFill/></a:ln></p:spPr></p:sp>")
        }
    }
    foreach ($it in @($slide['items'])) { [void]$sb.Append((Get-ItemXml $it $k $offX $offY)) }
    [void]$sb.Append('</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')
    return $sb.ToString()
}

$GRP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'

function Get-SlideXml($slide) {
    # Fit the slide picture inside the page without changing its shape. A slide with the same
    # shape as the page becomes the page background; any other is centered as a picture.
    $sw = [double]$slide['w']; $sh = [double]$slide['h']
    $k = [Math]::Min($SLIDE_CX / $sw, $SLIDE_CY / $sh)
    $pw = [long][Math]::Round($sw * $k); $ph = [long][Math]::Round($sh * $k)
    $offX = [long][Math]::Round(($SLIDE_CX - $pw) / 2); $offY = [long][Math]::Round(($SLIDE_CY - $ph) / 2)
    $full = ($offX -lt 9525 -and $offY -lt 9525)
    if ($full) { $offX = 0; $offY = 0 }
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append($XMLHEAD).Append("<p:sld $NSDECL><p:cSld>")
    if ($full) {
        [void]$sb.Append('<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>')
    }
    [void]$sb.Append('<p:spTree>').Append($GRP)
    $id = 2
    if (-not $full) {
        [void]$sb.Append("<p:pic><p:nvPicPr><p:cNvPr id=`"$id`" name=`"Slide picture`"/><p:cNvPicPr><a:picLocks noChangeAspect=`"1`"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>")
        [void]$sb.Append('<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>')
        [void]$sb.Append("<p:spPr><a:xfrm><a:off x=`"$offX`" y=`"$offY`"/><a:ext cx=`"$pw`" cy=`"$ph`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></p:spPr></p:pic>")
        $id++
    }
    if ($Mode -eq 'hybrid') {
        foreach ($it in @($slide['items'])) { [void]$sb.Append((Get-TextBoxXml $it $id $k $offX $offY)); $id++ }
    }
    [void]$sb.Append('</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')
    return $sb.ToString()
}

$fontX = ConvertTo-XmlText $DefaultFont
$themeXml = $XMLHEAD + "<a:theme xmlns:a=`"$NS_A`" name=`"pptx-create-html`"><a:themeElements>" +
    '<a:clrScheme name="pptx-create-html"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
    "<a:fontScheme name=`"pptx-create-html`"><a:majorFont><a:latin typeface=`"$fontX`"/><a:ea typeface=`"$fontX`"/><a:cs typeface=`"`"/></a:majorFont>" +
    "<a:minorFont><a:latin typeface=`"$fontX`"/><a:ea typeface=`"$fontX`"/><a:cs typeface=`"`"/></a:minorFont></a:fontScheme>" +
    '<a:fmtScheme name="pptx-create-html"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
    '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
    '</a:fmtScheme></a:themeElements></a:theme>'

$masterXml = $XMLHEAD + "<p:sldMaster $NSDECL><p:cSld><p:bg><p:bgRef idx=`"1001`"><a:schemeClr val=`"bg1`"/></p:bgRef></p:bg><p:spTree>$GRP</p:spTree></p:cSld>" +
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
    '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
    '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>'

$layoutXml = $XMLHEAD + "<p:sldLayout $NSDECL type=`"blank`" preserve=`"1`"><p:cSld name=`"Blank`"><p:spTree>$GRP</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"

$sldIds = New-Object Text.StringBuilder
for ($i = 0; $i -lt $slides.Count; $i++) { [void]$sldIds.Append("<p:sldId id=`"$(256 + $i)`" r:id=`"rId$(3 + $i)`"/>") }
$presXml = $XMLHEAD + "<p:presentation $NSDECL saveSubsetFonts=`"1`"><p:sldMasterIdLst><p:sldMasterId id=`"2147483648`" r:id=`"rId1`"/></p:sldMasterIdLst>" +
    "<p:sldIdLst>$($sldIds.ToString())</p:sldIdLst><p:sldSz cx=`"$SLIDE_CX`" cy=`"$SLIDE_CY`"/><p:notesSz cx=`"6858000`" cy=`"9144000`"/></p:presentation>"

function New-Uri([string]$s) { return New-Object Uri($s, [UriKind]::Relative) }
$utf8 = New-Object Text.UTF8Encoding($false)
function Add-XmlPart($Pkg, [string]$Uri, [string]$ContentType, [string]$Xml) {
    $part = $Pkg.CreatePart((New-Uri $Uri), $ContentType, [System.IO.Packaging.CompressionOption]::Normal)
    $bytes = $utf8.GetBytes($Xml)
    $st = $part.GetStream([IO.FileMode]::Create, [IO.FileAccess]::Write)
    try { $st.Write($bytes, 0, $bytes.Length) } finally { $st.Dispose() }
    return $part
}
$INTERNAL = [System.IO.Packaging.TargetMode]::Internal

$tmpOut = Join-Path $script:TempDir 'out.pptx'
$textBoxTotal = 0
$mediaNo = 0
try {
    $pkg = [System.IO.Packaging.Package]::Open($tmpOut, [IO.FileMode]::Create, [IO.FileAccess]::ReadWrite)
    try {
        $pres = Add-XmlPart $pkg '/ppt/presentation.xml' "$CT.presentation.main+xml" $presXml
        [void]$pkg.CreateRelationship((New-Uri 'ppt/presentation.xml'), $INTERNAL, "$REL/officeDocument", 'rId1')
        $master = Add-XmlPart $pkg '/ppt/slideMasters/slideMaster1.xml' "$CT.slideMaster+xml" $masterXml
        $layout = Add-XmlPart $pkg '/ppt/slideLayouts/slideLayout1.xml' "$CT.slideLayout+xml" $layoutXml
        [void](Add-XmlPart $pkg '/ppt/theme/theme1.xml' 'application/vnd.openxmlformats-officedocument.theme+xml' $themeXml)
        [void]$pres.CreateRelationship((New-Uri 'slideMasters/slideMaster1.xml'), $INTERNAL, "$REL/slideMaster", 'rId1')
        [void]$pres.CreateRelationship((New-Uri 'theme/theme1.xml'), $INTERNAL, "$REL/theme", 'rId2')
        [void]$master.CreateRelationship((New-Uri '../slideLayouts/slideLayout1.xml'), $INTERNAL, "$REL/slideLayout", 'rId1')
        [void]$master.CreateRelationship((New-Uri '../theme/theme1.xml'), $INTERNAL, "$REL/theme", 'rId2')
        [void]$layout.CreateRelationship((New-Uri '../slideMasters/slideMaster1.xml'), $INTERNAL, "$REL/slideMaster", 'rId1')
        for ($i = 0; $i -lt $slides.Count; $i++) {
            $n = $i + 1
            $xml = $(if ($Mode -eq 'native') { Get-NativeSlideXml $slides[$i] } else { Get-SlideXml $slides[$i] })
            $sp = Add-XmlPart $pkg "/ppt/slides/slide$n.xml" "$CT.slide+xml" $xml
            [void]$sp.CreateRelationship((New-Uri '../slideLayouts/slideLayout1.xml'), $INTERNAL, "$REL/slideLayout", 'rId1')
            $m = 0
            foreach ($file in $slideMedia[$i]) {
                $mediaNo++
                [void]$sp.CreateRelationship((New-Uri "../media/image$mediaNo.png"), $INTERNAL, "$REL/image", "rId$(2 + $m)")
                $img = $pkg.CreatePart((New-Uri "/ppt/media/image$mediaNo.png"), 'image/png', [System.IO.Packaging.CompressionOption]::NotCompressed)
                $bytes = [IO.File]::ReadAllBytes($file)
                $st = $img.GetStream([IO.FileMode]::Create, [IO.FileAccess]::Write)
                try { $st.Write($bytes, 0, $bytes.Length) } finally { $st.Dispose() }
                $m++
            }
            [void]$pres.CreateRelationship((New-Uri "slides/slide$n.xml"), $INTERNAL, "$REL/slide", "rId$(3 + $i)")
            if ($Mode -eq 'hybrid') { $textBoxTotal += @($slides[$i]['items']).Count }
        }
    } finally { $pkg.Close() }

    # self-check: reopen, every XML part must parse, slide count must match
    $chk = [System.IO.Packaging.Package]::Open($tmpOut, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try {
        $slideParts = 0
        foreach ($part in $chk.GetParts()) {
            if ($part.ContentType -like '*xml') {
                $xd = New-Object Xml.XmlDocument
                $ps = $part.GetStream([IO.FileMode]::Open, [IO.FileAccess]::Read)
                try { $xd.Load($ps) } finally { $ps.Dispose() }
            }
            if ($part.Uri.OriginalString -like '/ppt/slides/slide*.xml') { $slideParts++ }
        }
        if ($slideParts -ne $slides.Count) { throw "self-check: expected $($slides.Count) slide parts, found $slideParts" }
    } finally { $chk.Close() }

    Copy-Item -LiteralPath $tmpOut -Destination $OutFile -Force
} catch {
    Stop-Run 5 ("Could not write the .pptx: " + $_.Exception.Message +
        " (is the file open in PowerPoint, or the folder read-only?)")
}

# ------------------------------------------------------------------------------------------
# 6. report
# ------------------------------------------------------------------------------------------
$keptClip = 0; $keptOut = 0
foreach ($s in $slides) { $keptClip += [int]$s['kept']['clipText']; $keptOut += [int]$s['kept']['outside'] }
if ($Mode -eq 'native' -and $keptClip -gt 0) { Write-Host "note    : $keptClip gradient-filled text block(s) use a gradient this tool cannot copy; they became plain-colored text." }
if ($Mode -eq 'hybrid' -and $keptClip -gt 0) { Write-Host "note    : $keptClip gradient-filled text block(s) were left in the picture (not editable)." }
if ($missingFonts.Count -gt 0) {
    Write-Host ("note    : CSS fonts not installed on this PC, replaced by a fallback: " + (@($missingFonts) -join ', '))
}
$size = (Get-Item -LiteralPath $OutFile).Length
if ($KeepTemp) { Write-Host "temp    : $script:TempDir" }
else { Remove-Item -LiteralPath $script:TempDir -Recurse -Force -ErrorAction SilentlyContinue }
Write-Host "output  : $OutFile ($([Math]::Round($size / 1KB)) KB)"
if ($Mode -eq 'native') {
    $textBoxTotal = $script:Stat.text
    Write-Host ("objects : shapes {0}, tables {1}, pictures {2}, text boxes {3}, groups {4}" -f $script:Stat.shape, $script:Stat.table, $script:Stat.pic, $script:Stat.text, $script:Stat.group)
    Write-Host ("RESULT: OK mode=native slides={0} shapes={1} tables={2} pictures={3} textboxes={4} warnings={5}" -f $slides.Count, $script:Stat.shape, $script:Stat.table, $script:Stat.pic, $textBoxTotal, $script:Warnings.Count)
    exit 0
}
Write-Host ("RESULT: OK mode={0} slides={1} textboxes={2} warnings={3}" -f $Mode, $slides.Count, $textBoxTotal, $script:Warnings.Count)
exit 0
