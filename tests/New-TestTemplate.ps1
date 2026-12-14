#requires -Version 5.1
<#
.SYNOPSIS
    Builds a synthetic "company template" for the template tests. The public repository holds
    no real company template, so the tests make their own: a deck built by New-Pptx.ps1, then
    changed the ways real templates differ (slide size, layout names, placeholder numbers, a
    logo on the master, theme fonts and colors, example slides left in).

    Keep this file ASCII-only (Windows PowerShell 5.1 reads it as ANSI).

.PARAMETER Out        Target file: .zip (holds one .pptx), .pptx or .potx.
.PARAMETER Aspect     '16:9' (960 x 540 pt) or '4:3' (720 x 540 pt).
.PARAMETER KoreanNames  Give the layouts Korean names.
.PARAMETER BodyIdx    Placeholder number of the first body placeholder in the layouts (2nd is +1).
.PARAMETER Logo       Put a picture on the master (top right).
.PARAMETER NoContent  Remove every body placeholder from every layout.
.PARAMETER Font       Theme font (latin and east asian).
.PARAMETER Accent     Theme accent1 color as RRGGBB.
.PARAMETER TitleSize  Title size (pt) in the master title style.
.PARAMETER ContentTop Top (pt) of the body placeholders, e.g. a template with a tall header.
#>
param(
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$Aspect = '16:9',
    [switch]$KoreanNames,
    [int]$BodyIdx = 1,
    [switch]$Logo,
    [switch]$NoContent,
    [string]$Font = 'Arial',
    [string]$Accent = '00A651',
    [int]$TitleSize = 32,
    [double]$ContentTop = 0
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName WindowsBase
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$tool = Join-Path $here '..\skills\pptx-create\scripts\New-Pptx.ps1'
$work = Join-Path ([IO.Path]::GetTempPath()) ('pptxc-tpl-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
try {
    # 1. a base deck with example slides (they must not show up in decks made from the template)
    $deck = Join-Path $work 'base.md'
    [IO.File]::WriteAllText($deck, "# TEMPLATE EXAMPLE COVER`n`nexample subtitle`n`n## TEMPLATE EXAMPLE CONTENT`n`n- example bullet`n", (New-Object Text.UTF8Encoding($false)))
    $base = Join-Path $work 'base.pptx'
    & powershell -NoProfile -ExecutionPolicy Bypass -File $tool -Path $deck -OutFile $base | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "base deck failed ($LASTEXITCODE)" }

    $sx = $(if ($Aspect -eq '4:3') { 0.75 } else { 1.0 })
    $ko = @{
        'Title Slide' = -join ([char[]](0xC81C, 0xBAA9, 0x20, 0xC2AC, 0xB77C, 0xC774, 0xB4DC))
        'Section Header' = -join ([char[]](0xAD6C, 0xC5ED, 0x20, 0xBA38, 0xB9AC, 0xAE00))
        'Title and Content' = -join ([char[]](0xC81C, 0xBAA9, 0x20, 0xBC0F, 0x20, 0xB0B4, 0xC6A9))
        'Two Content' = -join ([char[]](0xCF58, 0xD150, 0xCE20, 0x20, 0x32, 0xAC1C))
        'Title Only' = -join ([char[]](0xC81C, 0xBAA9, 0xB9CC))
        'Blank' = -join ([char[]](0xBE48, 0x20, 0xD654, 0xBA74))
    }
    $pkg = [System.IO.Packaging.Package]::Open($base, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite)
    # a template is not a deck this tool made
    $pkg.PackageProperties.Identifier = $null
    try {
        function Read-Part($u) { $p = $pkg.GetPart((New-Object Uri($u, [UriKind]::Relative))); $s = $p.GetStream(); try { return (New-Object IO.StreamReader($s)).ReadToEnd() } finally { $s.Dispose() } }
        function Write-Part($u, [string]$x) {
            $p = $pkg.GetPart((New-Object Uri($u, [UriKind]::Relative)))
            $s = $p.GetStream([IO.FileMode]::Create, [IO.FileAccess]::Write)
            try { $b = (New-Object Text.UTF8Encoding($false)).GetBytes($x); $s.Write($b, 0, $b.Length) } finally { $s.Dispose() }
        }
        $scaleX = { param([string]$x)
            if ($sx -eq 1.0) { return $x }
            $x = [regex]::Replace($x, '<a:off x="(\d+)"', { param($m) '<a:off x="' + [long]([double]$m.Groups[1].Value * $sx) + '"' })
            return [regex]::Replace($x, '<a:ext cx="(\d+)"', { param($m) '<a:ext cx="' + [long]([double]$m.Groups[1].Value * $sx) + '"' })
        }
        $pres = Read-Part '/ppt/presentation.xml'
        if ($sx -ne 1.0) { $pres = $pres.Replace('<p:sldSz cx="12192000"', '<p:sldSz cx="9144000"'); Write-Part '/ppt/presentation.xml' $pres }

        $m = Read-Part '/ppt/slideMasters/slideMaster1.xml'
        $m = & $scaleX $m
        $m = [regex]::Replace($m, '(<p:titleStyle><a:lvl1pPr[^>]*>(?:(?!</a:lvl1pPr>).)*?<a:defRPr[^>]*?) sz="\d+"', ('$1 sz="' + ($TitleSize * 100) + '"'))
        if ($Logo) {
            $bmp = New-Object Drawing.Bitmap(40, 40)
            $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::FromArgb(0, 166, 81)); $g.Dispose()
            $ms = New-Object IO.MemoryStream; $bmp.Save($ms, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
            $ip = $pkg.CreatePart((New-Object Uri('/ppt/media/image1.png', [UriKind]::Relative)), 'image/png')
            $s = $ip.GetStream(); try { $b = $ms.ToArray(); $s.Write($b, 0, $b.Length) } finally { $s.Dispose() }
            $mp = $pkg.GetPart((New-Object Uri('/ppt/slideMasters/slideMaster1.xml', [UriKind]::Relative)))
            [void]$mp.CreateRelationship((New-Object Uri('../media/image1.png', [UriKind]::Relative)), [System.IO.Packaging.TargetMode]::Internal, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', 'rIdLogo')
            $w = [long](960 * $sx * 12700)
            $pic = '<p:pic><p:nvPicPr><p:cNvPr id="90" name="Company Logo"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr userDrawn="1"/></p:nvPicPr>' +
                '<p:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
                "<p:spPr><a:xfrm><a:off x=`"$($w - 50 * 12700)`" y=`"$(10 * 12700)`"/><a:ext cx=`"$(30 * 12700)`" cy=`"$(30 * 12700)`"/></a:xfrm><a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></p:spPr></p:pic>"
            $m = $m.Replace('</p:spTree>', $pic + '</p:spTree>')
        }
        # a real template names its fonts through the theme (+mn-lt), so -Font below is what counts
        $m = [regex]::Replace($m, '<a:latin typeface="[^"+]*"', '<a:latin typeface="+mn-lt"')
        $m = [regex]::Replace($m, '<a:ea typeface="[^"+]*"', '<a:ea typeface="+mn-ea"')
        Write-Part '/ppt/slideMasters/slideMaster1.xml' $m

        $th = Read-Part '/ppt/theme/theme1.xml'
        $th = [regex]::Replace($th, '(<a:(?:latin|ea) typeface=")[^"]*(")', ('${1}' + $Font + '${2}'))
        $th = [regex]::Replace($th, '<a:accent1><a:srgbClr val="[0-9A-Fa-f]{6}"/>', "<a:accent1><a:srgbClr val=`"$Accent`"/>")
        $th = $th.Replace('name="pptx-create"', 'name="Test Company"')
        Write-Part '/ppt/theme/theme1.xml' $th

        for ($i = 1; $i -le 6; $i++) {
            $u = "/ppt/slideLayouts/slideLayout$i.xml"
            $x = & $scaleX (Read-Part $u)
            if ($KoreanNames) { foreach ($k in $ko.Keys) { $x = $x.Replace("<p:cSld name=`"$k`"", "<p:cSld name=`"$($ko[$k])`"") } }
            if ($BodyIdx -ne 1) { $x = $x.Replace('idx="2"', "idx=`"$($BodyIdx + 1)`"").Replace('idx="1"', "idx=`"$BodyIdx`"") }
            if ($ContentTop -gt 0 -and $i -in @(3, 4)) {
                $x = [regex]::Replace($x, '(<p:ph (?:sz="half" )?idx="\d+"/>(?:(?!</p:sp>).)*?<a:off x="\d+" y=")(\d+)("/><a:ext cx="\d+" cy=")(\d+)', {
                        param($mm) $mm.Groups[1].Value + [long]($ContentTop * 12700) + $mm.Groups[3].Value + [long]([double]$mm.Groups[4].Value - ($ContentTop * 12700 - [double]$mm.Groups[2].Value)) })
                if ($i -eq 3 -and $x -notmatch 'idx="\d+"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm>') {
                    # layout 3 inherits its body box from the master: give it its own
                    $x = [regex]::Replace($x, '(<p:ph idx="\d+"/></p:nvPr></p:nvSpPr>)(?:<p:spPr/>|<p:spPr></p:spPr>)', ('$1<p:spPr><a:xfrm><a:off x="' + [long](48 * $sx * 12700) + '" y="' + [long]($ContentTop * 12700) + '"/><a:ext cx="' + [long](864 * $sx * 12700) + '" cy="' + [long]((512 - $ContentTop) * 12700) + '"/></a:xfrm></p:spPr>'))
                }
            }
            if ($NoContent) { $x = [regex]::Replace($x, '<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="[^"]*"/><p:cNvSpPr>(?:(?!</p:sp>).)*?<p:ph (?:type="(?:body|subTitle)" )?(?:sz="half" )?idx="\d+"/>(?:(?!</p:sp>).)*</p:sp>', '') }
            Write-Part $u $x
        }
    } finally { $pkg.Close() }

    $ext = [IO.Path]::GetExtension($Out).ToLowerInvariant()
    if ($ext -eq '.zip') {
        if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Force }
        $fs = [IO.File]::Open($Out, [IO.FileMode]::CreateNew)
        try {
            $z = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
            try {
                $e = $z.CreateEntry('company-template.pptx')
                $es = $e.Open(); try { $b = [IO.File]::ReadAllBytes($base); $es.Write($b, 0, $b.Length) } finally { $es.Dispose() }
            } finally { $z.Dispose() }
        } finally { $fs.Dispose() }
    } else { Copy-Item -LiteralPath $base -Destination $Out -Force }
    Write-Host "template: $Out"
} finally { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }
