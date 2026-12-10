#requires -Version 5.1
<#
.SYNOPSIS
  End-to-end checks for skills/pptx-create/scripts/Convert-HtmlToPptx.ps1: positive paths on real fixtures and negative paths
  that must fail with a specific exit code and message. Needs Edge or Chrome on this PC.
  Outputs go to %TEMP% only. ASCII only (Windows PowerShell 5.1 reads BOM-less files as ANSI).
#>
[CmdletBinding()]
param([switch]$KeepOutput)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$repo = Split-Path -Parent $PSScriptRoot
$script = Join-Path $repo 'skills\pptx-create\scripts\Convert-HtmlToPptx.ps1'
$sample = Join-Path $repo 'skills\pptx-create\assets\samples\sample-deck.html'
$fx = Join-Path $repo 'tests\fixtures\html-to-pptx'
$work = Join-Path ([IO.Path]::GetTempPath()) ('html-to-pptx-tests-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
Add-Type -AssemblyName WindowsBase

$tempBefore = @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'html-to-pptx-*' | ForEach-Object { $_.Name })

$script:Failed = 0
function Assert([bool]$Cond, [string]$Name) {
    if ($Cond) { Write-Host "  PASS  $Name" } else { Write-Host "  FAIL  $Name"; $script:Failed++ }
}

function Invoke-Convert([string[]]$ScriptArgs) {
    $psi = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $script) + $ScriptArgs
    $out = & powershell.exe @psi 2>&1 | ForEach-Object { "$_" }
    return @{ Code = $LASTEXITCODE; Text = ($out -join "`n") }
}

# Reads the produced package back: slide count, text per slide, picture sizes.
function Read-Pptx([string]$File) {
    $pkg = [System.IO.Packaging.Package]::Open($File, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try {
        $info = @{ Slides = 0; Texts = @{}; Boxes = @{}; Images = 0; Cx = 0; Cy = 0; Xml = @{}; Ns = @{} }
        foreach ($part in $pkg.GetParts()) {
            $u = $part.Uri.OriginalString
            if ($u -match '^/ppt/slides/slide(\d+)\.xml$') {
                $n = [int]$Matches[1]
                $xd = New-Object Xml.XmlDocument
                $st = $part.GetStream(); try { $xd.Load($st) } finally { $st.Dispose() }
                $ns = New-Object Xml.XmlNamespaceManager($xd.NameTable)
                $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
                $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
                $info.Slides++
                $info.Boxes[$n] = $xd.SelectNodes('//p:sp', $ns).Count
                $info.Xml[$n] = $xd; $info.Ns[$n] = $ns
                $info.Texts[$n] = (@($xd.SelectNodes('//a:t', $ns) | ForEach-Object { $_.InnerText }) -join '|')
            } elseif ($u -match '^/ppt/media/') {
                $info.Images++
            } elseif ($u -eq '/ppt/presentation.xml') {
                $xd = New-Object Xml.XmlDocument
                $st = $part.GetStream(); try { $xd.Load($st) } finally { $st.Dispose() }
                $ns = New-Object Xml.XmlNamespaceManager($xd.NameTable)
                $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
                $sz = $xd.SelectSingleNode('//p:sldSz', $ns)
                $info.Cx = [long]$sz.GetAttribute('cx'); $info.Cy = [long]$sz.GetAttribute('cy')
            }
        }
        return $info
    } finally { $pkg.Close() }
}

function Count-Nodes($Info, [int]$Slide, [string]$XPath) { return $Info.Xml[$Slide].SelectNodes($XPath, $Info.Ns[$Slide]).Count }

Write-Host '[0] sample deck, native mode (default): editable shapes, table, groups'
$o0 = Join-Path $work 'sample-native.pptx'
$r = Invoke-Convert @('-Path', $sample, '-OutFile', $o0)
Assert ($r.Code -eq 0) 'exit code 0'
Assert ($r.Text -match 'RESULT: OK mode=native slides=4 shapes=\d+ tables=1 pictures=3 textboxes=\d+ warnings=0') 'RESULT line: 4 slides, 1 table, 3 pictures, no warnings'
if (Test-Path -LiteralPath $o0) {
    $p = Read-Pptx $o0
    Assert ($p.Slides -eq 4 -and $p.Images -eq 3) '4 slide parts, only 3 picture files (no slide-sized pictures)'
    Assert ((Count-Nodes $p 1 '//p:bg//a:gradFill') -eq 1 -and (Count-Nodes $p 1 '//p:pic') -eq 0) 'slide 1: gradient is the slide background format, not a picture'
    Assert ((Count-Nodes $p 1 "//p:sp[p:spPr/a:prstGeom/@prst='roundRect'][p:txBody]") -eq 2) 'slide 1: the two tags are rounded shapes holding their text'
    Assert ((Count-Nodes $p 3 '//p:graphicFrame//a:tbl') -eq 1 -and (Count-Nodes $p 3 '//a:tbl/a:tr') -eq 3 -and (Count-Nodes $p 3 '//a:tbl/a:tr[1]/a:tc') -eq 3) 'slide 3: a real 3x3 PowerPoint table'
    Assert ((Count-Nodes $p 3 '//a:tbl/a:tr[1]/a:tc/a:tcPr/a:solidFill') -eq 3) 'slide 3: header cells keep their fill'
    Assert ((Count-Nodes $p 3 '//p:spTree/p:grpSp') -eq 3) 'slide 3: each of the 3 cards is one group'
    Assert ((Count-Nodes $p 3 '//p:grpSp//p:sp/p:spPr/a:effectLst/a:outerShdw') -ge 3) 'slide 3: card shadows are shape effects'
    Assert ((Count-Nodes $p 3 '//p:pic') -eq 0) 'slide 3: no pictures at all'
    Assert ($p.Texts[3] -match '16:9' -and $p.Texts[3] -match 'PowerPoint') 'slide 3: card and table text is real text'
    Assert ((Count-Nodes $p 4 '//p:pic') -eq 3) 'slide 4: two check marks and the SVG are separate pictures'
    Assert ((Count-Nodes $p 4 '//a:rPr/a:gradFill') -ge 1) 'slide 4: gradient text is text with a gradient fill'
    Assert ($p.Texts[4] -notmatch 'SVG') 'slide 4: SVG text stays inside its picture'
    Assert ((Count-Nodes $p 2 '//a:buChar') -eq 3 -and (Count-Nodes $p 2 '//a:buAutoNum') -eq 3) 'slide 2: bullets and numbers are native'
    $ids = @($p.Xml[3].SelectNodes('//p:cNvPr', $p.Ns[3]) | ForEach-Object { $_.GetAttribute('id') })
    Assert (@($ids | Sort-Object -Unique).Count -eq $ids.Count) 'slide 3: every object id is unique'
} else { Assert $false 'output file exists' }

Write-Host '[1] sample deck, hybrid mode'
$o1 = Join-Path $work 'sample.pptx'
$r = Invoke-Convert @('-Path', $sample, '-OutFile', $o1, '-Mode', 'hybrid')
Assert ($r.Code -eq 0) 'exit code 0'
Assert ($r.Text -match 'RESULT: OK mode=hybrid slides=4 textboxes=\d+ warnings=0') 'RESULT line: 4 slides, no warnings'
if (Test-Path -LiteralPath $o1) {
    $p = Read-Pptx $o1
    Assert ($p.Slides -eq 4 -and $p.Images -eq 4) '4 slide parts and 4 pictures'
    Assert ($p.Cx -eq 12192000 -and $p.Cy -eq 6858000) 'slide size is 16:9 (12192000 x 6858000 EMU)'
    Assert ($p.Texts[1] -match 'HTML') 'slide 1 title text is editable text'
    Assert ($p.Texts[3] -match '16:9' -and $p.Boxes[3] -ge 15) 'slide 3 cards and table cells became text boxes'
    Assert ($p.Texts[4] -notmatch 'SVG') 'slide 4: SVG text stays in the picture'
    Assert ($r.Text -match '1 gradient-filled text block') 'gradient text reported as left in the picture'
} else { Assert $false 'output file exists' }

Write-Host '[2] sample deck, image mode'
$o2 = Join-Path $work 'sample-image.pptx'
$r = Invoke-Convert @('-Path', $sample, '-OutFile', $o2, '-Mode', 'image', '-Scale', '1')
Assert ($r.Code -eq 0 -and $r.Text -match 'RESULT: OK mode=image slides=4 textboxes=0') 'image mode: 4 slides, 0 text boxes'
if (Test-Path -LiteralPath $o2) { $p = Read-Pptx $o2; Assert ($p.Boxes[2] -eq 0) 'no text boxes in the package' }

Write-Host '[3] deck that shows one slide at a time (display:none), viewport-sized'
$o3 = Join-Path $work 'hidden.pptx'
$r = Invoke-Convert @('-Path', (Join-Path $fx 'deck-hidden-slides.html'), '-OutFile', $o3)
Assert ($r.Code -eq 0 -and $r.Text -match 'slides=3') 'all 3 slides converted, including hidden ones'
if (Test-Path -LiteralPath $o3) {
    $p = Read-Pptx $o3
    Assert ($p.Boxes[2] -eq 2 -and $p.Boxes[3] -eq 2) 'hidden slides have their 2 text boxes each'
    Assert ((Count-Nodes $p 3 '//p:bg//a:solidFill') -eq 1) 'backdrop painted by an outer element becomes the slide background color'
    Assert ($p.Texts[1] -notmatch [char]0x25B6) 'navigation button outside the slide is not converted'
}

Write-Host '[4] fixed 1920x1080 slides with a custom selector'
$o4 = Join-Path $work 'big.pptx'
$r = Invoke-Convert @('-Path', (Join-Path $fx 'deck-1080.html'), '-OutFile', $o4, '-SlideSelector', '.frame')
Assert ($r.Code -eq 0 -and $r.Text -match 'measuring again at 1920x1080' -and $r.Text -match 'slides=2') 're-measured at slide size, 2 slides'
if (Test-Path -LiteralPath $o4) { $p = Read-Pptx $o4; Assert ($p.Cx -eq 12192000 -and $p.Cy -eq 6858000) 'still a 16:9 standard-width deck' }

Write-Host '[5] Korean folder and file name with spaces'
$kdir = Join-Path $work ("{0}{1} {2}{3}" -f [char]0xD55C, [char]0xAE00, [char]0xD3F4, [char]0xB354)
New-Item -ItemType Directory -Path $kdir | Out-Null
$khtml = Join-Path $kdir ("{0}{1} deck.html" -f [char]0xC2DC, [char]0xC548)
Copy-Item -LiteralPath $sample -Destination $khtml
$r = Invoke-Convert @('-Path', $khtml)
$kout = [IO.Path]::ChangeExtension($khtml, '.pptx')
Assert ($r.Code -eq 0 -and (Test-Path -LiteralPath $kout)) 'default output written next to the HTML'

Write-Host '[6] negative: page without slide markers'
$r = Invoke-Convert @('-Path', (Join-Path $fx 'no-slides.html'), '-OutFile', (Join-Path $work 'none.pptx'))
Assert ($r.Code -eq 3) 'exit code 3'
Assert ($r.Text -match 'No slide elements found' -and $r.Text -match 'div#report\.wrap' -and $r.Text -match 'RESULT: FAIL') 'explains what was tried and lists top-level elements'
Assert (-not (Test-Path -LiteralPath (Join-Path $work 'none.pptx'))) 'no output file left behind'

Write-Host '[7] negative: missing file, wrong extension, bad browser path'
$r = Invoke-Convert @('-Path', (Join-Path $work 'nope.html'))
Assert ($r.Code -eq 3 -and $r.Text -match 'HTML file not found') 'missing file -> exit 3'
$txt = Join-Path $work 'a.txt'; Set-Content -LiteralPath $txt -Value 'x'
$r = Invoke-Convert @('-Path', $txt)
Assert ($r.Code -eq 3 -and $r.Text -match 'Not an HTML file') 'wrong extension -> exit 3'
$r = Invoke-Convert @('-Path', $sample, '-OutFile', (Join-Path $work 'b.pptx'), '-BrowserPath', (Join-Path $work 'no-browser.exe'))
Assert ($r.Code -eq 2 -and $r.Text -match 'BrowserPath does not exist') 'bad browser path -> exit 2'

Write-Host '[8] document page mistaken for a deck: converts, but says what is wrong'
$o8 = Join-Path $work 'doc.pptx'
$r = Invoke-Convert @('-Path', (Join-Path $fx 'doc-page.html'), '-OutFile', $o8)
Assert ($r.Code -eq 0 -and $r.Text -match 'warnings=3') 'exit 0 with 3 warnings'
Assert ($r.Text -match 'looks like a document page') 'warns that slide 1 is not a slide shape'
Assert ($r.Text -match 'Slide 2 is .* not the size of slide 1') 'warns about the differently sized slide'
Assert ($r.Text -match 'characters of visible text are outside the slide elements') 'warns about text left out of the .pptx'
if (Test-Path -LiteralPath $o8) {
    $p = Read-Pptx $o8
    Assert ($p.Cx -eq 12192000 -and $p.Cy -gt 6858000) 'page keeps the shape of slide 1 (taller than 16:9)'
}

Write-Host '[9] no temp folders left behind'
$left = @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'html-to-pptx-*' |
    Where-Object { $tempBefore -notcontains $_.Name })
Assert ($left.Count -eq 0) 'working folders are cleaned up'

if ($KeepOutput) { Write-Host "outputs kept in: $work" }
else { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }

if ($script:Failed -gt 0) { Write-Host "html-to-pptx fixtures: $($script:Failed) FAILED"; exit 1 }
Write-Host 'html-to-pptx fixtures: all passed'
exit 0
