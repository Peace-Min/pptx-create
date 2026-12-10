#requires -Version 5.1
<#
.SYNOPSIS
  End-to-end checks for skills/pptx-create/scripts/New-Pptx.ps1: positive paths on real deck
  files and negative paths that must fail with a specific exit code and message.
  Needs no browser and no Office. Outputs go to %TEMP% only.
  ASCII only (Windows PowerShell 5.1 reads BOM-less files as ANSI).
#>
[CmdletBinding()]
param([switch]$KeepOutput)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$repo = Split-Path -Parent $PSScriptRoot
$script = Join-Path $repo 'skills\pptx-create\scripts\New-Pptx.ps1'
$sample = Join-Path $repo 'skills\pptx-create\assets\samples\sample-deck.md'
$fx = Join-Path $repo 'tests\fixtures\pptx-create'
$work = Join-Path ([IO.Path]::GetTempPath()) ('pptx-create-tests-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
Add-Type -AssemblyName WindowsBase

$script:Failed = 0
function Assert([bool]$Cond, [string]$Name) {
    if ($Cond) { Write-Host "  PASS  $Name" } else { Write-Host "  FAIL  $Name"; $script:Failed++ }
}
function U([string]$s) { return [regex]::Unescape($s) }
$utf8 = New-Object Text.UTF8Encoding($false)
function Write-Deck([string]$Name, [string]$Text) {
    $f = Join-Path $work $Name
    [IO.File]::WriteAllText($f, $Text, $utf8)
    return $f
}

function Invoke-Tool([string[]]$ScriptArgs) {
    $psi = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $script) + $ScriptArgs
    $out = & powershell.exe @psi 2>&1 | ForEach-Object { "$_" }
    return @{ Code = $LASTEXITCODE; Text = ($out -join "`n") }
}

function Read-Xml($Part) {
    $xd = New-Object Xml.XmlDocument
    $st = $Part.GetStream(); try { $xd.Load($st) } finally { $st.Dispose() }
    return $xd
}
# Reads the produced package back: every slide's XML, its layout, its links, and the fixed parts.
function Read-Pptx([string]$File) {
    $pkg = [System.IO.Packaging.Package]::Open($File, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try {
        $info = @{ Slides = 0; Xml = @{}; Ns = @{}; Layout = @{}; Links = @{}; Media = 0; Notes = 0; Layouts = 0; Parts = @{} }
        foreach ($part in $pkg.GetParts()) {
            $u = $part.Uri.OriginalString
            if ($u -match '^/ppt/slides/slide(\d+)\.xml$') {
                $n = [int]$Matches[1]
                $xd = Read-Xml $part
                $ns = New-Object Xml.XmlNamespaceManager($xd.NameTable)
                $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
                $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
                $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
                $info.Slides++; $info.Xml[$n] = $xd; $info.Ns[$n] = $ns
                $links = 0
                foreach ($rel in $part.GetRelationships()) {
                    if ($rel.RelationshipType -like '*/slideLayout') { $info.Layout[$n] = $rel.TargetUri.OriginalString }
                    if ($rel.RelationshipType -like '*/hyperlink' -and $rel.TargetMode -eq 'External') { $links++ }
                }
                $info.Links[$n] = $links
            } elseif ($u -match '^/ppt/media/') { $info.Media++ }
            elseif ($u -match '^/ppt/notesSlides/notesSlide\d+\.xml$') { $info.Notes++ }
            elseif ($u -match '^/ppt/slideLayouts/slideLayout\d+\.xml$') { $info.Layouts++ }
            elseif ($u -match '^/ppt/(presentation|slideMasters/slideMaster1|theme/theme1)\.xml$') { $info.Parts[$Matches[1]] = (Read-Xml $part).OuterXml }
        }
        return $info
    } finally { $pkg.Close() }
}
function Count-Nodes($Info, [int]$Slide, [string]$XPath) { return $Info.Xml[$Slide].SelectNodes($XPath, $Info.Ns[$Slide]).Count }
function Get-Texts($Info, [int]$Slide, [string]$XPath = '//a:t') { return (@($Info.Xml[$Slide].SelectNodes($XPath, $Info.Ns[$Slide]) | ForEach-Object { $_.InnerText }) -join '|') }
function Test-IdsUnique($Info) {
    foreach ($n in $Info.Xml.Keys) {
        $ids = @($Info.Xml[$n].SelectNodes('//p:cNvPr/@id', $Info.Ns[$n]) | ForEach-Object { $_.Value })
        if (@($ids | Select-Object -Unique).Count -ne $ids.Count) { return $false }
    }
    return $true
}
# Every object must sit inside the 12192000 x 6858000 slide.
function Test-InsideSlide($Info) {
    foreach ($n in $Info.Xml.Keys) {
        foreach ($x in $Info.Xml[$n].SelectNodes('//a:xfrm | //p:xfrm', $Info.Ns[$n])) {
            $off = $x.SelectSingleNode('a:off', $Info.Ns[$n]); $ext = $x.SelectSingleNode('a:ext', $Info.Ns[$n])
            if ($null -eq $off -or $null -eq $ext) { continue }
            $l = [long]$off.GetAttribute('x'); $t = [long]$off.GetAttribute('y')
            $r = $l + [long]$ext.GetAttribute('cx'); $b = $t + [long]$ext.GetAttribute('cy')
            if ($l -lt 0 -or $t -lt 0 -or $r -gt 12192000 + 200 -or $b -gt 6858000 + 200) { Write-Host "    outside: slide $n ($l,$t)-($r,$b)"; return $false }
        }
    }
    return $true
}
$BODY1 = "//p:sp[p:nvSpPr/p:nvPr/p:ph[@idx='1']]"

Write-Host '[0] sample deck: placeholders, one body box with levels, table, cards, picture, diagram, notes'
$o0 = Join-Path $work 'sample.pptx'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o0)
Assert ($r.Code -eq 0) 'exit code 0'
Assert ($r.Text -match 'RESULT: OK slides=8 placeholders=13 tables=1 pictures=1 shapes=\d+ connectors=5 notes=1 warnings=0') 'RESULT line: 8 slides, 1 table, 1 picture, 5 connectors, 1 notes page, no warnings'
if (Test-Path -LiteralPath $o0) {
    $p = Read-Pptx $o0
    Assert ($p.Slides -eq 8) 'package has 8 slide parts'
    Assert ($p.Layouts -eq 6) 'package has 6 slide layouts'
    Assert ($p.Parts['slideMasters/slideMaster1'] -match 'type="title"' -and $p.Parts['slideMasters/slideMaster1'] -match 'type="body"') 'the master has a title and a body placeholder'
    Assert ($p.Layout[1] -like '*slideLayout1.xml' -and (Count-Nodes $p 1 "//p:ph[@type='ctrTitle']") -eq 1 -and (Count-Nodes $p 1 "//p:ph[@type='subTitle']") -eq 1) 'slide 1 is a Title Slide with title and subtitle placeholders'
    Assert ((Count-Nodes $p 1 "//p:sp[p:nvSpPr/p:nvPr/p:ph[@type='subTitle']]//a:p") -eq 2) 'the two cover lines stay two lines'
    Assert ($p.Layout[2] -like '*slideLayout3.xml' -and (Count-Nodes $p 2 "//p:ph[@type='title']") -eq 1) 'slide 2 is Title and Content with a title placeholder'
    Assert ((Count-Nodes $p 2 "$BODY1") -eq 1 -and (Count-Nodes $p 2 "$BODY1//a:p") -eq 5) 'the whole list is ONE body placeholder with 5 paragraphs'
    Assert ((Count-Nodes $p 2 "$BODY1//a:pPr[@lvl='1']") -eq 2 -and (Count-Nodes $p 2 "$BODY1//a:pPr[@lvl='0']") -eq 3) 'bullet levels are kept (3 at level 0, 2 at level 1)'
    Assert ((Count-Nodes $p 2 "//p:sp[p:nvSpPr/p:cNvSpPr[@txBox='1']]") -eq 0) 'slide 2 has no loose text boxes'
    Assert ((Count-Nodes $p 2 "//a:rPr[@b='1']") -ge 1) 'bold text is kept'
    Assert ((Count-Nodes $p 3 '//a:tbl') -eq 1 -and (Count-Nodes $p 3 '//a:tbl/a:tr') -eq 4 -and (Count-Nodes $p 3 '//a:tblGrid/a:gridCol') -eq 4) 'slide 3 holds a real 4 x 4 table'
    Assert ((Count-Nodes $p 3 "//a:tbl/a:tr[1]/a:tc/a:tcPr/a:solidFill/a:schemeClr[@val='accent1']") -eq 4) 'the table header uses the accent color'
    Assert ((Count-Nodes $p 3 "//a:tbl/a:tr[2]/a:tc[2]//a:pPr[@algn='r']") -eq 1) 'a column of numbers is right-aligned'
    Assert ((Count-Nodes $p 3 '//p:pic') -eq 0) 'the table is not a picture'
    Assert ((Count-Nodes $p 4 "//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]") -eq 3) 'slide 4 has 3 card shapes'
    Assert ((Count-Nodes $p 5 '//p:pic') -eq 1 -and $p.Media -eq 1) 'slide 5 embeds the picture file'
    Assert ((Count-Nodes $p 5 '//p:pic/p:nvPicPr/p:cNvPr[@descr != ""]') -eq 1) 'the picture carries its alt text'
    Assert ((Count-Nodes $p 5 '//a:hlinkClick') -eq 1 -and $p.Links[5] -eq 1) 'the link is a real hyperlink'
    $bodyX = [long]$p.Xml[5].SelectSingleNode("$BODY1/p:spPr/a:xfrm/a:off/@x", $p.Ns[5]).Value
    $picX = [long]$p.Xml[5].SelectSingleNode('//p:pic/p:spPr/a:xfrm/a:off/@x', $p.Ns[5]).Value
    Assert ($bodyX -lt $picX) 'text sits left of the picture (side=right)'
    Assert ((Count-Nodes $p 6 '//p:cxnSp') -eq 5 -and (Count-Nodes $p 6 "//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]") -eq 6) 'slide 6 has 6 node shapes and 5 connectors'
    $glued = $true
    $nodeIds = @($p.Xml[6].SelectNodes("//p:sp/p:nvSpPr/p:cNvPr/@id", $p.Ns[6]) | ForEach-Object { $_.Value })
    foreach ($c in $p.Xml[6].SelectNodes('//p:cxnSp/p:nvCxnSpPr/p:cNvCxnSpPr', $p.Ns[6])) {
        $a = $c.SelectSingleNode('a:stCxn/@id', $p.Ns[6]); $b = $c.SelectSingleNode('a:endCxn/@id', $p.Ns[6])
        if ($null -eq $a -or $null -eq $b -or $nodeIds -notcontains $a.Value -or $nodeIds -notcontains $b.Value) { $glued = $false }
    }
    Assert $glued 'every connector is attached to two shapes on the slide'
    Assert ($p.Layout[7] -like '*slideLayout2.xml') 'slide 7 is a Section Header'
    Assert ((Count-Nodes $p 8 '//a:buAutoNum') -eq 3) 'the numbered list uses automatic numbering'
    Assert ($p.Notes -eq 1 -and $p.Parts['presentation'] -match 'notesMasterIdLst') 'speaker notes are a notes page with a notes master'
    Assert (Test-IdsUnique $p) 'shape ids are unique on every slide'
    Assert (Test-InsideSlide $p) 'every object is inside the slide'
    Assert ($p.Parts['theme/theme1'] -match 'accent1><a:srgbClr val="2563EB"') 'default accent color is in the theme'
}

Write-Host '[1] stress deck: overflow is split and reported, nothing is dropped silently'
$o1 = Join-Path $work 'stress.pptx'
$r = Invoke-Tool @('-Path', (Join-Path $fx 'stress.md'), '-OutFile', $o1)
Assert ($r.Code -eq 0) 'exit code 0'
Assert ($r.Text -match 'RESULT: OK slides=15 ') '15 slides (two source slides were split)'
Assert (([regex]::Matches($r.Text, 'split into 2 slides')).Count -eq 2) 'both splits are reported with a fix hint'
Assert ($r.Text -match 'WARN line \d+ slide \d+: picture not found: no-such-file\.png') 'a missing picture is reported with its line and slide'
Assert ($r.Text -match 'a web picture cannot be fetched') 'a web picture is reported'
Assert ($r.Text -match 'deeper than 3 levels') 'too-deep lists are reported'
Assert ($r.Text -match 'only Mermaid flowcharts') 'an unsupported Mermaid diagram is reported'
if (Test-Path -LiteralPath $o1) {
    $p = Read-Pptx $o1
    Assert ((Count-Nodes $p 2 "$BODY1//a:p") + (Count-Nodes $p 3 "$BODY1//a:p") -eq 26) 'all 26 list paragraphs survive the split'
    Assert ((Get-Texts $p 3 "//p:sp[p:nvSpPr/p:nvPr/p:ph[@type='title']]//a:t") -match '\(2\)$') 'the continuation slide title ends with (2)'
    Assert ((Count-Nodes $p 2 "//a:pPr[@lvl='3']") -eq 0 -and (Count-Nodes $p 2 "//a:pPr[@lvl='2']") -eq 2) 'level 4 was lifted to level 3'
    Assert ((Count-Nodes $p 4 '//a:tbl/a:tr') + (Count-Nodes $p 5 '//a:tbl/a:tr') -eq 20) 'all 18 table rows survive, plus one header per slide'
    Assert ((Get-Texts $p 4 '//a:tbl/a:tr[1]//a:t') -eq (Get-Texts $p 5 '//a:tbl/a:tr[1]//a:t')) 'the table header is repeated on the continuation slide'
    Assert ((Count-Nodes $p 4 "//a:tbl/a:tr[2]/a:tc[1]//a:pPr[@algn='ctr']") -eq 1) 'column alignment from the separator row is kept'
    Assert ((Count-Nodes $p 6 "//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]") -eq 7) '7 cards'
    Assert ((Count-Nodes $p 7 '//p:pic') -eq 0 -and (Count-Nodes $p 7 "//a:prstDash[@val='dash']") -eq 2) 'missing pictures became 2 placeholder boxes'
    Assert ((Count-Nodes $p 9 "//a:latin[@typeface='Consolas']") -ge 5) 'the code block is monospaced, one paragraph per line'
    Assert ((Count-Nodes $p 10 '//p:cxnSp') -eq 3 -and (Count-Nodes $p 10 '//p:sp/p:spPr/a:custGeom') -eq 1) 'a return arrow between two joined boxes is a curve, not a line on top of the first arrow'
    Assert ((Count-Nodes $p 11 '//p:cxnSp') -eq 3 -and (Count-Nodes $p 11 '//p:sp/p:spPr/a:custGeom') -eq 1) 'the Mermaid diagram has 3 connectors and 1 curved return arrow'
    Assert ((Count-Nodes $p 12 '//p:cxnSp') -eq 0) 'the unsupported Mermaid block stayed code'
    $bw = [long]$p.Xml[13].SelectSingleNode("$BODY1/p:spPr/a:xfrm/a:ext/@cx", $p.Ns[13]).Value
    $tx = [long]$p.Xml[13].SelectSingleNode('//p:graphicFrame/p:xfrm/a:off/@x', $p.Ns[13]).Value
    Assert ($bw -lt 6096000 -and $tx -gt 6000000) 'layout: two-column puts the list left and the table right'
    Assert ((Count-Nodes $p 14 "//a:rPr[@i='1']") -ge 1 -and (Count-Nodes $p 14 "//a:rPr[@strike='sngStrike']") -ge 1 -and (Count-Nodes $p 14 "//a:rPr/a:latin[@typeface='Consolas']") -ge 1) 'italic, strike-through and inline code are kept'
    Assert ($p.Links[14] -eq 2) 'a Markdown link and a bare URL both become hyperlinks'
    Assert ((Get-Texts $p 14) -match 'snake_case_name' -and (Get-Texts $p 14) -match '2 \* 3 \* 4') 'underscores and asterisks inside plain text are untouched'
    Assert ((Get-Texts $p 14) -notmatch '<b>' -and (Get-Texts $p 14) -match '<') 'an HTML tag is stripped, an escaped angle bracket is text'
    Assert ($p.Layout[15] -like '*slideLayout6.xml' -and (Count-Nodes $p 15 '//p:ph') -eq 0) 'a slide without a title uses the Blank layout'
    Assert ($p.Parts['theme/theme1'] -match 'accent1><a:srgbClr val="0F766E"') 'accent from the front matter is in the theme'
    Assert (Test-IdsUnique $p) 'shape ids are unique on every slide'
    Assert (Test-InsideSlide $p) 'every object is inside the slide'
}

Write-Host '[2] JSON deck: same result path as Markdown'
$o2 = Join-Path $work 'deck-json.pptx'
$r = Invoke-Tool @('-Path', (Join-Path $fx 'deck.json'), '-OutFile', $o2)
Assert ($r.Code -eq 0) 'exit code 0'
Assert ($r.Text -match 'RESULT: OK slides=5 placeholders=7 tables=1 pictures=0 shapes=\d+ connectors=2 notes=1 warnings=0') 'RESULT line: 5 slides, 1 table, 2 connectors, 1 notes page'
if (Test-Path -LiteralPath $o2) {
    $p = Read-Pptx $o2
    Assert ((Count-Nodes $p 2 "$BODY1//a:p") -eq 5 -and (Count-Nodes $p 2 "$BODY1//a:pPr[@lvl='1']") -eq 2) 'nested items become bullet levels'
    Assert ((Count-Nodes $p 2 '//a:tbl/a:tr') -eq 3) 'table rows'
    Assert ((Count-Nodes $p 3 "//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]") -eq 2) '2 cards'
    Assert ((Count-Nodes $p 4 "//p:cxnSp//a:prstDash[@val='dash']") -eq 1) 'a dashed link stays dashed'
    Assert ($p.Layout[5] -like '*slideLayout2.xml') 'type "section" gives a Section Header'
    Assert ($p.Parts['theme/theme1'] -match 'val="7C3AED"') 'accent from meta is in the theme'
}

Write-Host '[3] -Check reports without writing a file'
$o3 = Join-Path $work 'check.pptx'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o3, '-Check')
Assert ($r.Code -eq 0 -and $r.Text -match 'RESULT: OK check-only slides=8 ') 'exit code 0 and a check-only RESULT line'
Assert (-not (Test-Path -LiteralPath $o3)) 'no file was written'
Assert ($r.Text -match 'slide 3\s*: \[Title Only\].*table\(4x4\)') 'the plan lists each slide with its layout and content'

Write-Host '[4] options'
$o4 = Join-Path $work 'opt.pptx'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o4, '-Accent', '#c2410c', '-Font', 'Arial')
Assert ($r.Code -eq 0) 'exit code 0'
if (Test-Path -LiteralPath $o4) {
    $p = Read-Pptx $o4
    Assert ($p.Parts['theme/theme1'] -match 'accent1><a:srgbClr val="C2410C"') '-Accent sets the theme accent'
    Assert ($p.Parts['slideMasters/slideMaster1'] -match 'typeface="Arial"') '-Font sets the master font'
}
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o4, '-Accent', 'blue')
Assert ($r.Code -eq 0 -and $r.Text -match "accent 'BLUE' is not a RRGGBB color") 'a bad accent falls back with a warning'
$d = Write-Deck 'default-name.md' "## A`n- b`n"
$r = Invoke-Tool @('-Path', $d)
Assert ($r.Code -eq 0 -and (Test-Path -LiteralPath (Join-Path $work 'default-name.pptx'))) 'without -OutFile the .pptx lands next to the deck file'

Write-Host '[5] input files in other encodings'
$title = U '\uD55C\uAE00 \uC81C\uBAA9'
$body = "## $title`n- " + (U '\uD56D\uBAA9') + "`n"
$f = Join-Path $work 'bom.md'; [IO.File]::WriteAllText($f, $body, (New-Object Text.UTF8Encoding($true)))
$o = Join-Path $work 'bom.pptx'; $r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
Assert ($r.Code -eq 0 -and (Get-Texts (Read-Pptx $o) 1).Contains($title)) 'UTF-8 with BOM'
$f = Join-Path $work 'utf16.md'; [IO.File]::WriteAllText($f, $body, [Text.Encoding]::Unicode)
$o = Join-Path $work 'utf16.pptx'; $r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
Assert ($r.Code -eq 0 -and (Get-Texts (Read-Pptx $o) 1).Contains($title)) 'UTF-16'
if ([Text.Encoding]::Default.CodePage -eq 949) {
    $f = Join-Path $work 'cp949.md'; [IO.File]::WriteAllBytes($f, [Text.Encoding]::GetEncoding(949).GetBytes($body))
    $o = Join-Path $work 'cp949.pptx'; $r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
    Assert ($r.Code -eq 0 -and $r.Text -match 'not UTF-8' -and (Get-Texts (Read-Pptx $o) 1).Contains($title)) 'CP949 is read, with a warning'
} else { Write-Host '  SKIP  CP949 (this PC does not use code page 949)' }

Write-Host '[6] loosely written Markdown still gives a deck'
$f = Write-Deck 'loose.md' @'
# Cover
# Second
- a
- b

# Third
plain line

Text before any ## heading is fine.

| k | v |
| a | 1 |
| b | 2 |

```
never closed
'@
$o = Join-Path $work 'loose.pptx'
$r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
Assert ($r.Code -eq 0) 'exit code 0'
Assert ($r.Text -match 'code fence is never closed') 'an unclosed code fence is reported'
if (Test-Path -LiteralPath $o) {
    $p = Read-Pptx $o
    Assert ($p.Slides -eq 3) 'three # headings give three slides'
    Assert ($p.Layout[1] -like '*slideLayout1.xml' -and $p.Layout[2] -like '*slideLayout3.xml') 'the first # is the cover, a # with a list is a content slide'
    Assert ((Count-Nodes $p 3 '//a:tbl/a:tr') -eq 3) 'a table without the |---| row is still a table'
}
$f = Write-Deck 'no-heading.md' "just a line`n`n- one`n- two`n"
$o = Join-Path $work 'no-heading.pptx'
$r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
Assert ($r.Code -eq 0 -and (Read-Pptx $o).Slides -eq 1) 'a file with no heading at all gives one slide'
$f = Write-Deck 'front.md' "---`ntitle: From front matter`nauthor: QA`n---`n`n## One`n- a`n"
$o = Join-Path $work 'front.pptx'
$r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
Assert ($r.Code -eq 0 -and (Read-Pptx $o).Slides -eq 2 -and (Get-Texts (Read-Pptx $o) 1) -match 'From front matter\|QA') 'a front-matter title becomes the cover slide'

Write-Host '[6b] state machine: name[CODE] nodes, labels with parentheses, return arrows, a self loop'
$o = Join-Path $work 'state.pptx'
$r = Invoke-Tool @('-Path', (Join-Path $fx 'state.md'), '-OutFile', $o)
Assert ($r.Code -eq 0 -and $r.Text -match 'diagram\(4 nodes, 7 links\)') '4 states and 7 transitions are read (no state is doubled)'
if (Test-Path -LiteralPath $o) {
    $p = Read-Pptx $o
    Assert ((Count-Nodes $p 1 "//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]") -eq 4) '4 state boxes'
    $nodeText = Get-Texts $p 1 "//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]//a:t"
    Assert ($nodeText -match 'IDLE' -and $nodeText -match 'STOPPING' -and $nodeText -notmatch '[\[\]:]') 'the code in brackets is a second line in the box; no bracket or label text leaks into a box'
    Assert ((Get-Texts $p 1) -match 'start\(\)' -and (Get-Texts $p 1) -match 'stop\(\)') 'a label that ends in parentheses stays a label'
    Assert ((Count-Nodes $p 1 '//p:cxnSp') -eq 5) '5 first arrows are connectors attached to the boxes'
    Assert ((Count-Nodes $p 1 '//p:sp/p:spPr/a:custGeom') -eq 2) 'the return arrow and the self loop are curves'
    Assert ((Count-Nodes $p 1 "//a:prstDash[@val='dash']") -eq 2) 'dashed arrows stay dashed'
    $xs = @($p.Xml[1].SelectNodes("//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]/p:spPr/a:xfrm/a:off/@x", $p.Ns[1]) | ForEach-Object { $_.Value } | Select-Object -Unique)
    $ys = @($p.Xml[1].SelectNodes("//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]/p:spPr/a:xfrm/a:off/@y", $p.Ns[1]) | ForEach-Object { $_.Value } | Select-Object -Unique)
    Assert ($xs.Count -eq 2 -and $ys.Count -eq 2) 'a closed loop of 4 states is laid out as a 2 x 2 ring'
    Assert (Test-IdsUnique $p) 'shape ids are unique'
    Assert (Test-InsideSlide $p) 'every object is inside the slide'
}

Write-Host '[7] failures end with RESULT: FAIL and the right exit code'
$r = Invoke-Tool @('-Path', (Join-Path $work 'nope.md'))
Assert ($r.Code -eq 3 -and $r.Text -match 'Deck file not found' -and $r.Text -match 'RESULT: FAIL code=3') 'missing file -> 3'
$f = Write-Deck 'page.html' '<html><body>x</body></html>'
$r = Invoke-Tool @('-Path', $f)
Assert ($r.Code -eq 3 -and $r.Text -match 'Convert-HtmlToPptx\.ps1') 'an HTML file -> 3, pointing at the HTML converter'
$f = Write-Deck 'data.csv' 'a,b'
$r = Invoke-Tool @('-Path', $f)
Assert ($r.Code -eq 3 -and $r.Text -match 'Unsupported deck file type') 'unsupported file type -> 3'
$f = Write-Deck 'empty.md' "`n`n"
$r = Invoke-Tool @('-Path', $f)
Assert ($r.Code -eq 3 -and $r.Text -match 'has no content') 'an empty deck -> 3'
$f = Write-Deck 'bad.json' '{ "slides": [ { "title": "x" '
$r = Invoke-Tool @('-Path', $f)
Assert ($r.Code -eq 3 -and $r.Text -match 'JSON deck could not be read') 'broken JSON -> 3'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', (Join-Path $work 'out.ppt'))
Assert ($r.Code -eq 3 -and $r.Text -match 'must end in \.pptx') 'OutFile without .pptx -> 3'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', (Join-Path $work 'no-such-folder\out.pptx'))
Assert ($r.Code -eq 3 -and $r.Text -match 'Output folder does not exist') 'missing output folder -> 3'
$locked = Join-Path $work 'locked.pptx'
[IO.File]::WriteAllText($locked, 'x')
$fs = [IO.File]::Open($locked, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
try { $r = Invoke-Tool @('-Path', $sample, '-OutFile', $locked) } finally { $fs.Dispose() }
Assert ($r.Code -eq 5 -and $r.Text -match 'RESULT: FAIL code=5') 'a locked output file -> 5'

Write-Host '[8] housekeeping'
$bytes = [IO.File]::ReadAllBytes($script)
Assert (@($bytes | Where-Object { $_ -gt 127 }).Count -eq 0) 'New-Pptx.ps1 is ASCII only'
Assert (@(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -File -Filter 'pptx-create-*.pptx').Count -eq 0) 'no temporary .pptx is left in %TEMP%'

if (-not $KeepOutput) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue } else { Write-Host "output kept: $work" }
if ($script:Failed -gt 0) { Write-Host "`n$($script:Failed) check(s) FAILED"; exit 1 }
Write-Host "`nall passed"
exit 0
