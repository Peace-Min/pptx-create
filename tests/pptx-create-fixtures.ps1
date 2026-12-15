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
Assert ($r.Text -notmatch 'only Mermaid flowchart') 'a Mermaid sequenceDiagram is no longer refused'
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
    Assert ((Count-Nodes $p 12 "//p:cNvPr[starts-with(@name,'Participant')]") -eq 2 -and (Count-Nodes $p 12 "//p:cNvPr[starts-with(@name,'Message')]") -eq 1) 'the Mermaid sequenceDiagram is drawn: 2 participants, 1 message arrow'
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

# Boxes, labels and notes of a drawing must not cover each other (1 pt of slack).
function Test-NoOverlap($Info) {
    foreach ($n in $Info.Xml.Keys) {
        $rects = New-Object System.Collections.ArrayList
        foreach ($sp in $Info.Xml[$n].SelectNodes("//p:sp[p:nvSpPr/p:cNvPr[starts-with(@name,'Node ') or starts-with(@name,'Label ') or starts-with(@name,'Participant ') or starts-with(@name,'Note ') or starts-with(@name,'Start ') or starts-with(@name,'End ')]]", $Info.Ns[$n])) {
            $off = $sp.SelectSingleNode('p:spPr/a:xfrm/a:off', $Info.Ns[$n]); $ext = $sp.SelectSingleNode('p:spPr/a:xfrm/a:ext', $Info.Ns[$n])
            $name = $sp.SelectSingleNode('p:nvSpPr/p:cNvPr/@name', $Info.Ns[$n]).Value
            [void]$rects.Add(@{ n = $name; l = [long]$off.GetAttribute('x') / 12700.0; t = [long]$off.GetAttribute('y') / 12700.0; r = ([long]$off.GetAttribute('x') + [long]$ext.GetAttribute('cx')) / 12700.0; b = ([long]$off.GetAttribute('y') + [long]$ext.GetAttribute('cy')) / 12700.0 })
        }
        for ($i = 0; $i -lt $rects.Count; $i++) {
            for ($j = $i + 1; $j -lt $rects.Count; $j++) {
                $a = $rects[$i]; $b = $rects[$j]
                if ($a.l -lt $b.r - 1 -and $b.l -lt $a.r - 1 -and $a.t -lt $b.b - 1 -and $b.t -lt $a.b - 1) { Write-Host "    overlap: slide $n '$($a.n)' and '$($b.n)'"; return $false }
            }
        }
    }
    return $true
}

Write-Host '[6c] sequence diagrams: participants, lifelines, messages, notes, numbering, split'
$f = Write-Deck 'seq.md' ("## Login`n``````sequence`nautonumber`nparticipant U as User`nparticipant W as Web server`nparticipant A as Auth`nU -> W: login request`nW -> A: check token`nA --> W: ok`nNote over W,A: tokens live 10 minutes`nW -> W: write log`nW --> U: welcome`n``````")
$o = Join-Path $work 'seq.pptx'
$r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
Assert ($r.Code -eq 0 -and $r.Text -match 'sequence\(3 participants, 6 rows\)' -and $r.Text -match 'warnings=0') 'a sequence block is read: 3 participants, 5 messages and 1 note, no warnings'
if (Test-Path -LiteralPath $o) {
    $p = Read-Pptx $o
    Assert ((Count-Nodes $p 1 "//p:cNvPr[starts-with(@name,'Participant')]") -eq 3) '3 participant boxes'
    Assert ((Count-Nodes $p 1 "//p:cxnSp[p:nvCxnSpPr/p:cNvPr[starts-with(@name,'Lifeline')]]/p:nvCxnSpPr/p:cNvCxnSpPr/a:stCxn") -eq 3) 'each lifeline is glued under its participant box'
    Assert ((Count-Nodes $p 1 "//p:cNvPr[starts-with(@name,'Message')]") -eq 4 -and (Count-Nodes $p 1 '//p:sp/p:spPr/a:custGeom') -eq 1) '4 message arrows and 1 loop for the message to itself'
    Assert ((Count-Nodes $p 1 "//p:cxnSp[p:nvCxnSpPr/p:cNvPr[starts-with(@name,'Message')]]//a:prstDash") -eq 2) 'replies are dashed'
    Assert ((Get-Texts $p 1) -match '1\. login request' -and (Get-Texts $p 1) -match '5\. welcome') 'autonumber numbers the messages'
    Assert ((Get-Texts $p 1) -match 'Web server' -and (Count-Nodes $p 1 "//p:cNvPr[starts-with(@name,'Note')]") -eq 1) 'the participant alias and the note are drawn'
    Assert (Test-NoOverlap $p) 'nothing covers anything else'
}
$long = "## Long`n``````mermaid`nsequenceDiagram`nautonumber`n" + ((1..24 | ForEach-Object { "A->>B: step $_" }) -join "`n") + "`n``````"
$r = Invoke-Tool @('-Path', (Write-Deck 'seqlong.md' $long), '-OutFile', (Join-Path $work 'seqlong.pptx'))
Assert ($r.Code -eq 0 -and $r.Text -match 'split into 2 slides') 'a long sequence is split over slides and reported'
if ($r.Code -eq 0) {
    $p = Read-Pptx (Join-Path $work 'seqlong.pptx')
    Assert ((Count-Nodes $p 2 "//p:cNvPr[starts-with(@name,'Participant')]") -eq 2 -and ((Count-Nodes $p 1 "//p:cNvPr[starts-with(@name,'Message')]") + (Count-Nodes $p 2 "//p:cNvPr[starts-with(@name,'Message')]")) -eq 24) 'the header is drawn again and all 24 messages survive'
    Assert ((Get-Texts $p 2) -match '24\. step 24') 'the numbers run on over the split'
}
$j = '{ "slides": [ { "title": "J", "blocks": [ { "type": "sequence", "participants": ["A", "B"], "messages": [ { "from": "A", "to": "B", "text": "ask" }, { "from": "B", "to": "A", "text": "answer", "reply": true } ] } ] } ] }'
$r = Invoke-Tool @('-Path', (Write-Deck 'seq.json' $j), '-Check')
Assert ($r.Code -eq 0 -and $r.Text -match 'sequence\(2 participants, 2 rows\)') 'a JSON sequence block gives the same drawing'

Write-Host '[6d] Mermaid state diagram and flowchart extras'
$f = Write-Deck 'st.md' ("## S`n``````mermaid`nstateDiagram-v2`n[*] --> Idle`nIdle --> Busy : job`nBusy --> Done : finish`nDone --> Idle : reset`nBusy : works on one job`nDone --> [*]`n``````")
$o = Join-Path $work 'st.pptx'
$r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
Assert ($r.Code -eq 0 -and $r.Text -match 'warnings=0') 'a Mermaid state diagram is read without warnings'
if (Test-Path -LiteralPath $o) {
    $p = Read-Pptx $o
    Assert ((Count-Nodes $p 1 "//p:cNvPr[starts-with(@name,'Start')]") -eq 1 -and (Count-Nodes $p 1 "//p:cNvPr[starts-with(@name,'End')]") -eq 1) '[*] becomes a start dot and an end dot'
    Assert ((Count-Nodes $p 1 "//p:sp[p:spPr/a:prstGeom[@prst='roundRect']]") -eq 3) '3 state boxes, the dots are not boxes'
    Assert ((Get-Texts $p 1) -match 'works on one job' -and (Get-Texts $p 1) -match 'job\|' -or (Get-Texts $p 1) -match 'job') 'the state description and the labels are kept'
    Assert (Test-NoOverlap $p) 'nothing covers anything else'
}
$f = Write-Deck 'fl.md' ("## F`n``````mermaid`nflowchart LR`n  A[Collect] -- raw --> B[Clean]`n  B --> C[Load]`n  C --> D[Report]`n  A --> D`n``````")
$o = Join-Path $work 'fl.pptx'
$r = Invoke-Tool @('-Path', $f, '-OutFile', $o)
Assert ($r.Code -eq 0 -and $r.Text -match 'diagram\(4 nodes, 4 links\)' -and $r.Text -match 'warnings=0') 'A -- text --> B is a labelled arrow, not a box called text'
if (Test-Path -LiteralPath $o) {
    $p = Read-Pptx $o
    Assert ((Count-Nodes $p 1 '//p:sp/p:spPr/a:custGeom') -eq 1) 'the arrow that would run over two boxes is routed round them'
    Assert ((Get-Texts $p 1) -match 'raw' -and (Test-NoOverlap $p)) 'its label is kept and nothing overlaps'
}

Write-Host '[6e] self-check: what was misread or will look wrong is reported (and good input is not)'
$cases = @(
    @{ n = 'a box name that holds arrow text'; d = "## X`n``````diagram`nA -> B | C`n``````"; w = 'still holds arrow text' },
    @{ n = 'a label without a space after the colon'; d = "## X`n``````diagram`nA -> B:label`n``````"; w = 'holds a colon' },
    @{ n = 'one state written two ways'; d = "## X`n``````diagram`nStart -> Run`nRun -> start`n``````"; w = 'differ only in spaces or case' },
    @{ n = 'a box with no arrow'; d = "## X`n``````diagram`nA -> B`nC`n``````"; w = "'C' has no arrow" },
    @{ n = 'a sequence line that was not understood'; d = "## X`n``````sequence`nA -> B: hi`nA => B hi`n``````"; w = 'was not understood' },
    @{ n = 'a participant that sends nothing'; d = "## X`n``````sequence`nparticipant Zed`nA -> B: hi`n``````"; w = "'Zed' sends and receives nothing" },
    @{ n = 'a table row with too many cells'; d = "## X`n| a | b |`n|---|---|`n| 1 | x | y |`n"; w = 'has 3 cells but the header has 2' },
    @{ n = 'an unpaired bold mark'; d = "## X`n- **open bold`n"; w = 'unpaired \*\*' },
    @{ n = 'a last card that swallowed the lines after it'; d = "## X`n### A`n- a`n### B`n- b`n- c`n- d`n- e`n- f`n"; w = 'last ### card holds 5 lines' },
    @{ n = 'an unsupported Mermaid kind'; d = "## X`n``````mermaid`npie`n  ""a"" : 1`n``````"; w = 'kept as code' }
)
foreach ($c in $cases) {
    $r = Invoke-Tool @('-Path', (Write-Deck 'lint.md' $c.d), '-Check')
    Assert ($r.Code -eq 0 -and $r.Text -match ('WARN line \d+.*' + $c.w)) ("reported: " + $c.n)
}
$clean = @(
    @{ n = 'name[CODE] boxes and labels with colons and brackets'; d = "## X`n``````diagram`nIdle[IDLE] -> Run[RUN]: start(): go`nRun -> Idle: stop [now]`n``````" },
    @{ n = 'escaped marks and a pipe inside a cell'; d = "## X`n- 2 \*\* 3 and a \`` tick`n`n| a | b |`n|---|---|`n| x \| y | z |`n" },
    @{ n = 'cards closed with <!-- /cards -->'; d = "## X`n### A`n- a`n### B`n- b`n<!-- /cards -->`n- c`n- d`n- e`n- f`n" }
)
foreach ($c in $clean) {
    $r = Invoke-Tool @('-Path', (Write-Deck 'clean.md' $c.d), '-Check')
    Assert ($r.Code -eq 0 -and $r.Text -match 'warnings=0') ("not reported: " + $c.n)
}

Write-Host '[6f] corpus: every deck in tests\corpus\pptx-create (and below) keeps the common rules'
# A corpus deck names the warnings it expects in comments: <!-- expect-warn: regex -->. Every
# expected warning must appear, and no other. The review\ folder holds the decks of the outside
# review: sloppy input that must be reported, and drawings that once came out wrong silently.
$script:CorpusOut = @{}
foreach ($deckFile in (Get-ChildItem -LiteralPath (Join-Path $repo 'tests\corpus\pptx-create') -File -Recurse | Where-Object { $_.Extension -in '.md', '.json' } | Sort-Object FullName)) {
    $o = Join-Path $work ($deckFile.BaseName + '-corpus.pptx')
    $r = Invoke-Tool @('-Path', $deckFile.FullName, '-OutFile', $o)
    $script:CorpusOut[$deckFile.BaseName] = @{ r = $r; o = $o }
    $allow = @([regex]::Matches([IO.File]::ReadAllText($deckFile.FullName), '<!--\s*expect-warn:\s*(.+?)\s*-->') | ForEach-Object { $_.Groups[1].Value })
    $warns = @(($r.Text -split "`n") | Where-Object { $_ -match '^WARN ' })
    $bad = @($warns | Where-Object { $line = $_; -not @($allow | Where-Object { $line -match $_ }).Count })
    $missing = @($allow | Where-Object { $rx = $_; -not @($warns | Where-Object { $_ -match $rx }).Count })
    foreach ($b in $bad) { Write-Host "    unexpected: $b" }
    foreach ($m in $missing) { Write-Host "    expected but not reported: $m" }
    Assert ($r.Code -eq 0 -and $bad.Count -eq 0 -and $missing.Count -eq 0) "$($deckFile.Name): reports exactly the warnings it expects"
    if (Test-Path -LiteralPath $o) {
        $p = Read-Pptx $o
        # a deck that expects 'covers' warnings has labels that are known to overlap
        $noOverlap = @($allow | Where-Object { $_ -match 'covers' }).Count -gt 0 -or (Test-NoOverlap $p)
        # a deck that expects a diagram taller than the slide knows it runs past the edge
    $inside = @($allow | Where-Object { $_ -match 'taller than one slide' }).Count -gt 0 -or (Test-InsideSlide $p)
    Assert ((Test-IdsUnique $p) -and $inside -and $noOverlap) "$($deckFile.Name): ids unique, everything inside the slide, nothing covers anything else"
    }
}

Write-Host '[6h] outside review: each defect it found stays fixed'
function Get-Corpus([string]$Name) { return $script:CorpusOut[$Name] }
$c = Get-Corpus 'r10-back-edge-curve'
Assert ($c.r.Text -match 'diagram\(5 nodes, 5 links\)' -and $c.r.Text -match 'warnings=0') 'C1: a long return arrow goes round the boxes in its way (the drawing check confirms its head is on the target)'
if (Test-Path -LiteralPath $c.o) { $p = Read-Pptx $c.o; Assert ((Count-Nodes $p 1 '//p:sp/p:spPr/a:custGeom') -eq 1) 'C1: the return arrow is one curve' }
$c = Get-Corpus 'd02-mermaid-state'
if (Test-Path -LiteralPath $c.o) {
    $p = Read-Pptx $c.o
    $dots = @(); foreach ($n in $p.Xml.Keys) { foreach ($sp in $p.Xml[$n].SelectNodes("//p:sp[p:nvSpPr/p:cNvPr[starts-with(@name,'Start ') or starts-with(@name,'End ')]]", $p.Ns[$n])) { $off = $sp.SelectSingleNode('p:spPr/a:xfrm/a:off', $p.Ns[$n]); $dots += "$n|$($off.GetAttribute('x'))|$($off.GetAttribute('y'))" } }
    Assert ($dots.Count -ge 2 -and @($dots | Select-Object -Unique).Count -eq $dots.Count) 'C2: start and end dots never share a spot'
}
$c = Get-Corpus 'r6-overlap-return'
Assert ($c.r.Text -match 'warnings=0') 'I3: the two arrows between the same two states are drawn apart (the drawing check finds no arrows on top of each other)'
$c = Get-Corpus 'r5-selfloop-tb'
Assert ($c.r.Text -match 'warnings=0') 'I5: an arrow back to the same box goes round a free side'
$c = Get-Corpus 'r2-arrow-typo'
if (Test-Path -LiteralPath $c.o) { $p = Read-Pptx $c.o; Assert (-not ((Get-Texts $p 1) -match '(^|\s)[<>]($|\s)') -and $c.r.Text -match 'diagram\(4 nodes, 3 links\)') 'I2: ->> and <-- are arrows, not part of a box name' }
$c = Get-Corpus 'r3-table-extra-cell'
Assert ($c.r.Text -match 'table\(4x3\)') 'I6: a row with an extra cell keeps the table at the header width, and the label says so'
$c = Get-Corpus 'r4-cards-paragraph'
Assert ($c.r.Text -match 'cards\(2\) \+ text\(1\)') 'I4: the closing sentence after the cards is laid out below them'
$c = Get-Corpus 'r7-cards-table'
Assert ($c.r.Text -match 'cards\(2\) \+ table') 'M1: cards followed by a table stay cards, with the table below'
$c = Get-Corpus 'r9-alt-branches'
if (Test-Path -LiteralPath $c.o) { $p = Read-Pptx $c.o; Assert (@(((Get-Texts $p 1) -split '\|') | Where-Object { $_ -match '^\[' }).Count -ge 2) 'M3: each message in an alt branch starts with its condition' }
$r = Invoke-Tool @('-Path', (Write-Deck 'num.md' "## X`n| team | ms |`n|---|---|`n| 1team | 100ms |`n| 2team | 85ms |`n"), '-OutFile', (Join-Path $work 'num.pptx'))
if ($r.Code -eq 0) {
    $p = Read-Pptx (Join-Path $work 'num.pptx')
    $algn = @($p.Xml[1].SelectNodes('//a:tbl/a:tr[2]/a:tc/a:txBody/a:p/a:pPr', $p.Ns[1]) | ForEach-Object { $_.GetAttribute('algn') })
    Assert ($algn.Count -eq 2 -and $algn[0] -ne 'r' -and $algn[1] -eq 'r') 'M5: 1team is a name (left), 100ms is an amount (right)'
}
$r = Invoke-Tool @('-Path', (Write-Deck 'as.md' "## X`n``````sequence`nparticipant Web server as W`nW -> W: tick`n``````"), '-Check')
Assert ($r.Text -match 'sequence\(1 participants, 1 rows\)' -and $r.Text -match 'warnings=0') 'M6: participant Long name as Id is understood'
$entry = [IO.File]::ReadAllText((Join-Path $repo '.claude\skills\pptx-create\SKILL.md'), [Text.Encoding]::UTF8)
$canon = [IO.File]::ReadAllText((Join-Path $repo 'skills\pptx-create\SKILL.md'), [Text.Encoding]::UTF8)
$d1 = [regex]::Match($entry, '(?m)^description: .*$').Value; $d2 = [regex]::Match($canon, '(?m)^description: .*$').Value
Assert ($d1 -and $d1 -eq $d2) 'M8: the folder entrypoint has the same description as the plugin skill'

Write-Host '[6i] second outside review (2.2.0): each defect it found stays fixed'
$r = Invoke-Tool @('-Path', (Write-Deck 'amp.md' "## A`n``````mermaid`ngraph LR`n  A[Start] --> B[Step 1] & C[Step 2]`n  B & C --> D[Join]`n``````"), '-OutFile', (Join-Path $work 'amp.pptx'))
Assert ($r.Text -match 'diagram\(4 nodes, 4 links\)' -and $r.Text -match 'warnings=0') 'N1: Mermaid A --> B & C joins A to both, B & C --> D joins both to D'
if ($r.Code -eq 0) { $p = Read-Pptx (Join-Path $work 'amp.pptx'); Assert (-not ((Get-Texts $p 1) -match '&')) 'N1: no box is named after the & line' }
$r = Invoke-Tool @('-Path', (Write-Deck 'amp2.md' "## A`n``````diagram`nR&D -> Design & build`n``````"), '-Check')
Assert ($r.Text -match 'diagram\(2 nodes, 1 links\)' -and $r.Text -match 'warnings=0') 'N1: in a plain diagram block, Design & build stays one name'
foreach ($n in @('n02-lr-return', 'n17-curve-vs-text', 'n01-tb-return', 'n06-selfloop-crowded')) {
    Assert ((Get-Corpus $n).r.Text -match 'warnings=0') "N2/N3: $n draws its return arrows with no text on another arrow and nothing outside the diagram"
}
$c = Get-Corpus 'n17-curve-vs-text'
if (Test-Path -LiteralPath $c.o) {
    $p = Read-Pptx $c.o; $high = 0
    foreach ($n in $p.Xml.Keys) { foreach ($sp in $p.Xml[$n].SelectNodes("//p:sp[p:nvSpPr/p:cNvPr[starts-with(@name,'Curve ')]]", $p.Ns[$n])) { if ([long]$sp.SelectSingleNode('p:spPr/a:xfrm/a:off', $p.Ns[$n]).GetAttribute('y') -lt 1270000) { $high++ } } }
    Assert ($high -eq 0) 'N3/S7: no curve or round-the-boxes line reaches up into the title'
}
Assert ((Get-Corpus 'n12-cards').r.Text -match 'cards\(2\) \+ text\(1\)') 'N4: a closing sentence after cards that hold only sentences goes below them'
Assert ((Get-Corpus 'n12-cards').r.Text -match '(?m)cards\(3\)\r?$') 'S2: a closing note in every card is a format, kept inside each card'
foreach ($n in @('n03-ring3', 'n04-ring5', 'n05-ring6', 'n18-ring-border')) {
    Assert ((Get-Corpus $n).r.Text -match 'warnings=0') "N5/N6: $n keeps start and end dots clear of their text and arrows off the box edges"
}
Assert ((Get-Corpus 'n10-good-input').r.Text -match 'warnings=0') 'N7: yes/no arrow text in a long left-to-right flow has room between the boxes'
$r = Invoke-Tool @('-Path', (Write-Deck 'pipe.md' "## A`nchoose a | b`n---`n## B`n- x`n"), '-Check')
Assert ($r.Text -match 'slides=2' -and $r.Text -match 'tables=0') 'S1: a sentence with | followed by --- is a slide break, not a table'
Assert ((Get-Corpus 'n15-mermaid-real').r.Text -match 'subgraph frames are not drawn') 'S3: a Mermaid subgraph is reported, not dropped silently'
$leak = 0; foreach ($v in $script:CorpusOut.Values) { if ($v.r.Text -match '\[\*\](start|end)') { $leak++ } }
Assert ($leak -eq 0) 'S4: warnings name a start or end dot as [*], never by its inside name'
$twice = 0
foreach ($v in $script:CorpusOut.Values) {
    $per = @{}
    foreach ($l in ($v.r.Text -split "`n")) { if ($l -match 'slide (\d+): .*drawn on top of each other') { $per[$Matches[1]] = 1 + [int]$per[$Matches[1]] } }
    foreach ($x in $per.Values) { if ($x -gt 1) { $twice++ } }
}
Assert ($twice -eq 0) 'S5: arrows on top of each other are reported once per diagram, never once per pair'
Assert ((Get-Corpus 'n11-silent-bad').r.Text -match 'warnings=1') 'four arrows between the same two boxes are all drawn apart'
Assert ((Get-Corpus 'd01-state-codes').r.Text -notmatch 'drawn on top of each other') 'two arrows round the boxes take separate lanes'

Write-Host '[6g] documentation: every Markdown example in the skill builds without a warning'
# the examples name a picture chart.png; give them one
Copy-Item -LiteralPath (Join-Path $repo 'skills\pptx-create\assets\samples\sample-chart.png') -Destination (Join-Path $work 'chart.png')
foreach ($doc in @('skills\pptx-create\SKILL.md', 'skills\pptx-create\references\deck-markdown.md')) {
    $lines = [IO.File]::ReadAllLines((Join-Path $repo $doc), [Text.Encoding]::UTF8)
    $k = 0; $no = 0
    while ($k -lt $lines.Count) {
        if ($lines[$k] -match '^(`{3,})markdown\s*$') {
            $fence = $Matches[1]; $start = $k + 1; $body = New-Object System.Collections.ArrayList; $k++
            while ($k -lt $lines.Count -and $lines[$k] -ne $fence) { [void]$body.Add($lines[$k]); $k++ }
            $no++
            $text = $body -join "`n"
            # a front matter example makes the cover by itself; anything else goes on a slide of its own
            if ($text -match '^---') { $text = $text + "`n`n## Example`n- body`n" }
            elseif ($text -notmatch '(?m)^#{1,2}\s') { $text = "## Example`n" + $text }
            $r = Invoke-Tool @('-Path', (Write-Deck 'doc-example.md' $text), '-Check')
            Assert ($r.Code -eq 0 -and $r.Text -match 'warnings=0') "$doc example $no (line $start) builds with no warning"
            if ($r.Text -notmatch 'warnings=0') { ($r.Text -split "`n") | Where-Object { $_ -match '^WARN' } | ForEach-Object { Write-Host "    $_" } }
        }
        $k++
    }
}

Write-Host '[6j] third outside review (2.3.0): each defect it found stays fixed'
$c = Get-Corpus 'v3-f01-label-swap'
Assert ($c.r.Text -match 'diagram\(4 nodes, 4 links\)' -and $c.r.Text -match 'warnings=0') 'C1: crossing arrows keep each text nearer its own arrow than any other'
$hits = 0; foreach ($v in $script:CorpusOut.Values) { if ($v.r.Text -match 'touches the start of') { $hits++ } }
Assert ((Get-Corpus 'v3-f02-shared-end').r.Text -match 'warnings=0' -and (Get-Corpus 'v3-f06-tb-decisions').r.Text -match 'warnings=0') 'I1: an arrowhead never lands where another arrow starts (3-state ring, decisions)'
Assert ($hits -eq 0) 'I1: no corpus deck has an arrowhead on another arrow''s start'
$c = Get-Corpus 'v3-f04-mermaid-o-x'
Assert ($c.r.Text -match 'diagram\(3 nodes, 2 links\)' -and $c.r.Text -match 'cross end') 'I2: --o and --x are arrow ends, not part of a box name'
if (Test-Path -LiteralPath $c.o) {
    $p = Read-Pptx $c.o; $oval = 0; $bad = 0
    foreach ($n in $p.Xml.Keys) {
        $oval += $p.Xml[$n].SelectNodes("//a:ln/a:tailEnd[@type='oval'] | //a:ln/a:headEnd[@type='oval']", $p.Ns[$n]).Count
        foreach ($tx in $p.Xml[$n].SelectNodes("//p:sp[starts-with(p:nvSpPr/p:cNvPr/@name,'Node')]//a:t", $p.Ns[$n])) { if ($tx.InnerText -match '^[ox]\s|\s[ox]$') { $bad++ } }
    }
    Assert ($oval -ge 1 -and $bad -eq 0) 'I2: the --o end is drawn as a circle'
}
$c = Get-Corpus 'v3-f03-midword'
Assert ($c.r.Text -match 'warnings=0') 'I3: a long left-to-right line wraps onto more rows instead of breaking box names'
foreach ($nm in @('v3-f03-midword', 'v3-f09-font-mix')) {
    $c = Get-Corpus $nm
    if (Test-Path -LiteralPath $c.o) {
        $p = Read-Pptx $c.o; $mixed = 0
        foreach ($n in $p.Xml.Keys) {
            $sizes = @{}; foreach ($rp in $p.Xml[$n].SelectNodes("//p:sp[starts-with(p:nvSpPr/p:cNvPr/@name,'Node')]//a:rPr[@sz]", $p.Ns[$n])) { $sizes[$rp.GetAttribute('sz')] = 1 }
            if ($sizes.Count -gt 2) { $mixed++ }
        }
        Assert ($mixed -eq 0) "I3: $nm boxes in one diagram share one text size"
    }
}
Assert ((Get-Corpus 'v3-f05-card-numbered').r.Text -match 'cards\(2\) \+ text\(2\)') 'I4: a numbered list after a blank line goes below the cards'
# (2.5.0: its one remaining warning is a long arrow text over its own arrowhead, which 2.4.0 hid
# silently; shortening the text fixes it)
$w5 = @(((Get-Corpus 'v3-d02-flow-tb-decision').r.Text -split "`n") | Where-Object { $_ -match '^WARN' })
Assert (@($w5 | Where-Object { $_ -notmatch 'Shorten it' }).Count -eq 0) 'I5: a 12-step top-down flow with decisions builds without warnings the writer cannot fix'
$r = (Get-Corpus 'v3-f07-empty-heading').r.Text
Assert ($r -match 'slides=3' -and $r -match 'has no title') 'S2: an empty ## heading still starts a slide, and is reported'
$c = Get-Corpus 'v3-f08-emphasis'
if (Test-Path -LiteralPath $c.o) {
    $p = Read-Pptx $c.o; $all = ''
    foreach ($n in $p.Xml.Keys) { foreach ($tx in $p.Xml[$n].SelectNodes('//a:t', $p.Ns[$n])) { $all += $tx.InnerText + "`n" } }
    Assert ($all.Contains('__init__.py') -and $all.Contains('2*3*4')) 'S3: __init__.py and 2*3*4 stay as written'
}
$r = (Get-Corpus 'v3-d11-empty-sections').r.Text
Assert ($r -match 'code block is empty' -and $r -match 'nothing under it') 'S4: an empty code block and an empty slide are reported'
$r = (Get-Corpus 'v3-d06-tables').r.Text
Assert (@([regex]::Matches($r, 'table\(11x9\)')).Count -eq 3) 'S5: a 30-row table splits 10, 10, 10'
$fence = '```'; $seq = "## S`n$($fence)sequence`n" + ((1..40 | ForEach-Object { "A -> B: m$_" }) -join "`n") + "`nNote over A: n1`nNote over B: n2`n$fence`n"
$r = Invoke-Tool @('-Path', (Write-Deck 'seqnotes.md' $seq), '-Check')
$pages = @(($r.Text -split "`n") | Where-Object { $_ -match '^slide .*sequence' })
$ok = $pages.Count -ge 2; foreach ($pg in $pages) { if ($pg -match 'sequence\(\d+ participants, (\d+) rows\)' -and [int]$Matches[1] -lt 2) { $ok = $false } }
Assert $ok 'S6: a split sequence never leaves the notes alone on the last page'
$c = Get-Corpus 'v3-d14-state-v2-features'
if (Test-Path -LiteralPath $c.o) { $p = Read-Pptx $c.o; $dm = 0; foreach ($n in $p.Xml.Keys) { $dm += $p.Xml[$n].SelectNodes("//a:prstGeom[@prst='diamond']", $p.Ns[$n]).Count }; Assert ($dm -ge 1) 'S7: a <<choice>> state is a diamond' }
$bez = 0
foreach ($v in $script:CorpusOut.Values) { if (Test-Path -LiteralPath $v.o) { $p = Read-Pptx $v.o; foreach ($n in $p.Xml.Keys) { $bez += $p.Xml[$n].SelectNodes('//a:quadBezTo | //a:cubicBezTo', $p.Ns[$n]).Count } } }
Assert ($bez -eq 0) 'S8: curves are written as points inside their frame (no control point outside it)'

Write-Host '[6k] fourth outside review (2.4.0) and the random stress test'
$c = Get-Corpus 'v4-m01-mermaid-dotted-text'
Assert ($c.r.Text -match 'warnings=0' -and $c.r.Text -notmatch 'diagram\(\d+ nodes, 0 links\)') 'N1: Mermaid link text written without spaces (A-.text.->B) is read as the arrow text'
$f = Write-Deck 'k-mermaid-forms.md' ("## m`n" + '```mermaid' + "`nflowchart LR`n    A[one]:::warn -.again.-> B[/two/]`n    B --done--> C[\three\]`n    C ==ok==> D[four]`n" + '```' + "`n")
$r = Invoke-Tool @('-Path', $f, '-OutFile', (Join-Path $work 'k-mermaid-forms.pptx'))
Assert ($r.Text -match 'diagram\(4 nodes, 3 links\)' -and $r.Text -match 'warnings=0') 'N1: :::class, [/slanted/] boxes and --text--> / ==text==> links are read, not made into box names'
if (Test-Path -LiteralPath (Join-Path $work 'k-mermaid-forms.pptx')) {
    $p = Read-Pptx (Join-Path $work 'k-mermaid-forms.pptx'); $names = @()
    foreach ($n in $p.Xml.Keys) { foreach ($tx in $p.Xml[$n].SelectNodes("//p:sp[starts-with(p:nvSpPr/p:cNvPr/@name,'Node')]//a:t", $p.Ns[$n])) { $names += $tx.InnerText } }
    Assert ((($names | Sort-Object) -join ',') -eq 'four,one,three,two') 'N1: the box names lose the class and the slashes'
}
$c = Get-Corpus 'v4-m03-heading-nospace'
Assert ($c.r.Text -match "line starts with # but has no space") 'N3: #Title with no space is reported instead of passing as text in silence'
$c = Get-Corpus 'v4-m02-wrap-branch'
Assert ($c.r.Text -match 'warnings=0') 'N2: a wrapped flow with a side branch does not cross itself'
$f = Write-Deck 'k-cards-num.md' "# t`n`n## c`n### a`n- one`n- two`n### b`n- three`n1. first`n2. second`n"
$r = Invoke-Tool @('-Path', $f, '-Check')
Assert ($r.Text -match 'a numbered list starts right after the bullets of the last ### card' -and $r.Text -match 'warnings=1') 'N5: a numbered list run into the last card is reported once'
$c = Get-Corpus 'v4-n09-lr-branchy'
Assert ($c.r.Text -match 'warnings=0') 'N6: a straight arrow with text among three branches keeps its text on it'
# the random stress test: fixed seeds, every drawing it makes is either clean or warned about
$fz = Join-Path $repo 'tests\pptx-create-fuzz.ps1'
$fo = Join-Path $work 'fuzz'
$out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $fz -Seed 7 -Count 24 -OutDir $fo 2>&1 | ForEach-Object { "$_" }
$sum = @($out | Where-Object { $_ -match '^FUZZ ' }) -join ''
if ($LASTEXITCODE -ne 0) { $out | Select-Object -Last 15 | ForEach-Object { Write-Host "    $_" } }
Assert ($LASTEXITCODE -eq 0 -and $sum -match 'silent=0') "fuzz seed 7: no diagram is wrong without a warning ($sum)"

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

Write-Host '[7b] templates: a company template kept as a zip, read in memory'
$savedLayouts = $env:PPTX_LAYOUTS
$savedTemplates = $env:PPTX_TEMPLATES
try {
$env:PPTX_LAYOUTS = Join-Path $work 'layouts'
$registered = @{}
function Register-Fixture([string]$File) {
    if ($registered.ContainsKey($File)) { return }
    $reg = Invoke-Tool @('-Template', $File, '-RegisterTemplate', 'suggested')
    if ($reg.Code -ne 0) { throw "Fixture registration failed for $File : $($reg.Text)" }
    $registered[$File] = $true
}
$mkTpl = Join-Path $repo 'tests\New-TestTemplate.ps1'
function New-Tpl([string]$Name, [string[]]$More) {
    $o = Join-Path $work $Name
    $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $mkTpl, '-Out', $o) + $More
    & powershell.exe @a | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "test template $Name could not be built" }
    return $o
}
# every slide placeholder must exist in its layout, every object must sit on the slide, and
# every object placed by the tool must start at or below MinTop (the template's content top)
function Test-TplDeck([string]$File, [double]$MinTop) {
    $pkg = [System.IO.Packaging.Package]::Open($File, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try {
        $px = Read-Xml ($pkg.GetPart((New-Object Uri('/ppt/presentation.xml', [UriKind]::Relative))))
        $sz = $px.DocumentElement.SelectSingleNode('*[local-name()="sldSz"]')
        $W = [long]$sz.GetAttribute('cx'); $H = [long]$sz.GetAttribute('cy')
        $res = @{ ok = $true; msg = ''; slides = 0; texts = ''; layouts = @() }
        foreach ($part in $pkg.GetParts()) {
            if ($part.Uri.OriginalString -notmatch '^/ppt/slides/slide\d+\.xml$') { continue }
            $res.slides++
            $sx = Read-Xml $part
            $res.texts += ' ' + $sx.InnerText
            $rel = @($part.GetRelationships() | Where-Object { $_.RelationshipType -like '*/slideLayout' })[0]
            $lu = [System.IO.Packaging.PackUriHelper]::ResolvePartUri($part.Uri, $rel.TargetUri)
            $lx = Read-Xml ($pkg.GetPart($lu))
            $res.layouts += $lu.OriginalString
            $have = @{}
            foreach ($ph in $lx.SelectNodes('//*[local-name()="ph"]')) { $have[$(if ($ph.HasAttribute('idx')) { $ph.GetAttribute('idx') } else { '0' })] = 1 }
            foreach ($ph in $sx.SelectNodes('//*[local-name()="ph"]')) {
                $i = $(if ($ph.HasAttribute('idx')) { $ph.GetAttribute('idx') } else { '0' })
                if (-not $have.ContainsKey($i)) { $res.ok = $false; $res.msg += " $($part.Uri.OriginalString): placeholder idx $i is not in $($lu.OriginalString)" }
            }
            foreach ($x in $sx.SelectNodes('//*[local-name()="xfrm"]')) {
                $off = $x.SelectSingleNode('*[local-name()="off"]'); $ext = $x.SelectSingleNode('*[local-name()="ext"]')
                if ($null -eq $off -or $null -eq $ext -or [long]$ext.GetAttribute('cx') -eq 0) { continue }
                $l = [long]$off.GetAttribute('x'); $t = [long]$off.GetAttribute('y')
                $r = $l + [long]$ext.GetAttribute('cx'); $b = $t + [long]$ext.GetAttribute('cy')
                if ($l -lt 0 -or $r -gt $W + 200 -or $b -gt $H + 200) { $res.ok = $false; $res.msg += " $($part.Uri.OriginalString): outside the slide ($l,$t)-($r,$b)" }
                if ($t -lt [long](($MinTop - 1) * 12700)) { $res.ok = $false; $res.msg += " $($part.Uri.OriginalString): above the content area at y=$([Math]::Round($t / 12700))pt" }
            }
        }
        $res.W = $W; $res.H = $H
        $res.logo = ((Read-Xml ($pkg.GetPart((New-Object Uri('/ppt/slideMasters/slideMaster1.xml', [UriKind]::Relative))))).OuterXml -match 'Company Logo')
        $res.theme = ((Read-Xml ($pkg.GetPart((New-Object Uri('/ppt/theme/theme1.xml', [UriKind]::Relative))))).OuterXml -match 'Test Company')
        return $res
    } finally { $pkg.Close() }
}
$t1 = New-Tpl 't1.zip' @('-Aspect', '4:3', '-KoreanNames', '-BodyIdx', '13', '-Logo')
$o = Join-Path $work 'tpl1.pptx'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o, '-Template', $t1)
Assert ($r.Code -eq 6 -and -not (Test-Path -LiteralPath $o)) 'an unregistered template fails closed, leaving no output'
$r = Invoke-Tool @('-Template', $t1, '-InspectTemplate')
Assert ($r.Code -eq 0) 'template candidates can be inspected before registration'
$r = Invoke-Tool @('-Path', $sample, '-Check', '-Template', $t1)
Assert ($r.Code -eq 6) 'inspection alone does not register a template, even for -Check'
Register-Fixture $t1
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o, '-Template', $t1, '-Accent', 'C00000')
Assert ($r.Code -eq 0 -and $r.Text -match 'template: t1 ') '4:3 zip template: exit 0 and the template is named in the result'
$d = Test-TplDeck $o 100
Assert ($d.W -eq 9144000 -and $d.H -eq 6858000) 'the slide size is the template size (4:3)'
Assert ($d.slides -eq 8 -and $d.texts -notmatch 'TEMPLATE EXAMPLE') 'the example slides of the template are not in the deck'
Assert ($d.logo -and $d.theme) "the template's master (logo) and theme are used"
Assert $d.ok "placeholders match the template layouts (idx 13) and nothing leaves the slide or the content area:$($d.msg)"
Assert ($r.Text -match 'accent is ignored with a template') 'an accent asked for with -Accent is reported as ignored'
$f = Write-Deck 'tpl-cols.md' "<!-- layout: two-column -->`n## two columns`n`n- left one`n- left two`n`n| a | b |`n|---|---|`n| 1 | 2 |`n"
$o = Join-Path $work 'tpl-cols.pptx'
$r = Invoke-Tool @('-Path', $f, '-OutFile', $o, '-Template', $t1)
$d = Test-TplDeck $o 100
$p = [System.IO.Packaging.Package]::Open($o, [IO.FileMode]::Open, [IO.FileAccess]::Read)
try { $sx = (Read-Xml ($p.GetPart((New-Object Uri('/ppt/slides/slide1.xml', [UriKind]::Relative))))).OuterXml } finally { $p.Close() }
Assert ($r.Code -eq 0 -and $d.ok -and $sx -match '<p:ph idx="13"' -and $sx -match '<a:tbl>' -and $d.layouts[0] -match 'slideLayout3') "two columns on a template: the list is the template's body placeholder (idx 13) beside a real table:$($d.msg)"

$t2 = New-Tpl 't2.pptx' @('-ContentTop', '150', '-Font', 'No Such Font Test')
Register-Fixture $t2
$o = Join-Path $work 'tpl2.pptx'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o, '-Template', $t2)
$d = Test-TplDeck $o 150
Assert ($r.Code -eq 0 -and $d.ok) "a .pptx template with a tall header: content starts at its body top (150pt):$($d.msg)"
Assert ($r.Text -match "the template font 'No Such Font Test' is not installed") 'a template font missing on this PC is reported'
$r = Invoke-Tool @('-Path', $sample, '-Check', '-Template', $t2)
Assert ($r.Code -eq 0 -and $r.Text -match 'template: t2 ' -and $r.Text -match 'RESULT: OK check-only') '-Check with a template names the template'

$tdir = Join-Path $work 'tpls'; New-Item -ItemType Directory -Path $tdir | Out-Null
Copy-Item $t1 (Join-Path $tdir 'Company Report.zip'); Copy-Item $t1 (Join-Path $tdir 'Company Report EN.zip'); Copy-Item $t1 (Join-Path $tdir 'Sales_Deck.zip')
$oldEnv = $env:PPTX_TEMPLATES
$env:PPTX_TEMPLATES = $tdir
try {
    $o = Join-Path $work 'byname.pptx'
    $r = Invoke-Tool @('-Path', $sample, '-OutFile', $o, '-Template', 'sales deck')
    Assert ($r.Code -eq 0 -and $r.Text -match 'template: Sales_Deck ') 'a name is looked up in the template folder (spaces, _ and case ignored)'
    $r = Invoke-Tool @('-Path', $sample, '-OutFile', $o, '-Template', 'company report')
    Assert ($r.Code -eq 0 -and $r.Text -match 'template: Company Report \(') 'an exact name wins over a longer one'
    $o2 = Join-Path $work 'none.pptx'
    $r = Invoke-Tool @('-Path', $sample, '-OutFile', $o2, '-Template', 'company')
    Assert ($r.Code -eq 6 -and $r.Text -match 'matches more than one template' -and $r.Text -match 'Company Report EN\.zip' -and -not (Test-Path $o2)) 'several matches -> 6 with the candidates, and no file'
    $r = Invoke-Tool @('-Path', $sample, '-OutFile', $o2, '-Template', 'budget')
    Assert ($r.Code -eq 6 -and $r.Text -match "Template 'budget' not found" -and $r.Text -match 'Sales_Deck\.zip' -and -not (Test-Path $o2)) 'no match -> 6 with the list, and no file (never the default look)'
    $r = Invoke-Tool @('-ListTemplates')
    Assert ($r.Code -eq 0 -and $r.Text -match 'RESULT: OK templates=3' -and $r.Text -match 'size=720x540pt') '-ListTemplates lists the folder with sizes'
    $env:PPTX_TEMPLATES = (Join-Path $work 'no-such-dir')
    $r = Invoke-Tool @('-Path', $sample, '-OutFile', $o2, '-Template', 'sales')
    Assert ($r.Code -eq 6 -and $r.Text -match 'holds no \.zip' -and -not (Test-Path $o2)) 'an empty template folder -> 6'
} finally { $env:PPTX_TEMPLATES = $oldEnv }

$o2 = Join-Path $work 'none.pptx'
$t3 = New-Tpl 't3.zip' @('-NoContent')
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o2, '-Template', $t3)
Assert ($r.Code -eq 6 -and $r.Text -match 'no layout with both a title and a content placeholder' -and -not (Test-Path $o2)) 'a template that cannot hold content -> 6'
Add-Type -AssemblyName System.IO.Compression
function New-Zip([string]$Name, [string[]]$Entries) {
    $z = Join-Path $work $Name
    $fs = [IO.File]::Open($z, [IO.FileMode]::CreateNew)
    try { $za = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try { foreach ($e in $Entries) { $es = $za.CreateEntry($e).Open(); try { $b = [IO.File]::ReadAllBytes($t2); $es.Write($b, 0, $b.Length) } finally { $es.Dispose() } } } finally { $za.Dispose() }
    } finally { $fs.Dispose() }
    return $z
}
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o2, '-Template', (New-Zip 'two.zip' @('a.pptx', 'b.potx')))
Assert ($r.Code -eq 6 -and $r.Text -match 'more than one presentation') 'a zip with two templates -> 6'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o2, '-Template', (New-Zip 'none.zip' @('readme.txt')))
Assert ($r.Code -eq 6 -and $r.Text -match 'holds no \.pptx or \.potx') 'a zip without a template -> 6'
$fake = Write-Deck 'locked.pptx' 'this is not a zip (as a DRM-protected file would be)'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o2, '-Template', $fake)
Assert ($r.Code -eq 6 -and $r.Text -match 'could not be read as a presentation') 'a template file that is not a presentation (DRM) -> 6'
$r = Invoke-Tool @('-Path', $sample, '-OutFile', $o2, '-Template', (Join-Path $work 'nope\x.zip'))
Assert ($r.Code -eq 6 -and $r.Text -match 'Template file not found' -and -not (Test-Path $o2)) 'a missing template path -> 6'

Write-Host '[7c] templates made outside this tool (2.6.0 review cases)'
# Templates built with python-pptx, LibreOffice and by hand, kept in tests/corpus/pptx-create/templates.
# They have the shapes the tool's own derived templates never have: layouts all 'cust', the company
# design on a second master, footers, 150% line spacing, a slide link on a layout, idx 4294967295.
$tc = Join-Path $repo 'tests\corpus\pptx-create\templates'
$rmin = Join-Path $tc 'r-min.md'; $rlong = Join-Path $tc 'r-long.md'
function Invoke-Tpl([string]$Tpl, [string]$Deck = $rmin) {
    $o = Join-Path $work ("c-" + [IO.Path]::GetFileNameWithoutExtension($Tpl) + '-' + [IO.Path]::GetFileNameWithoutExtension($Deck) + '.pptx')
    if (Test-Path -LiteralPath $o) { Remove-Item -LiteralPath $o }
    $tplFile = Join-Path $tc $Tpl
    if ($Tpl -ne 'T21-strict.pptx') { Register-Fixture $tplFile }
    $r = Invoke-Tool @('-Path', $Deck, '-OutFile', $o, '-Template', $tplFile)
    $r.Out = $o
    return $r
}
function Get-SlideXml([string]$File, [int]$N) {
    $p = [System.IO.Packaging.Package]::Open($File, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try { return (Read-Xml ($p.GetPart((New-Object Uri("/ppt/slides/slide$N.xml", [UriKind]::Relative))))).OuterXml } finally { $p.Close() }
}
function Get-PartText([string]$File, [string]$Uri) {
    $p = [System.IO.Packaging.Package]::Open($File, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try { return (Read-Xml ($p.GetPart((New-Object Uri($Uri, [UriKind]::Relative))))).OuterXml } finally { $p.Close() }
}

# C1: layouts all 'cust' (PowerPoint "Insert Layout"): content goes on the body layout, not the cover
$r = Invoke-Tpl 'T22-pp-custom-layouts.pptx'
$d = Test-TplDeck $r.Out 0
Assert ($r.Code -eq 0 -and $d.slides -eq 4) "cust-only template: the 4-slide deck stays 4 slides (2.6.0 made 8)"
Assert ($d.layouts[0] -match 'slideLayout1\.xml$' -and $d.layouts[1] -match 'slideLayout2\.xml$') "cust-only template: the cover is on the cover layout and the content on the body layout ($($d.layouts -join ', '))"
Assert ($d.ok -and $r.Text -notmatch 'content area is only') "cust-only template: placeholders match and no small-area warning:$($d.msg)"
$r = Invoke-Tpl 'T22-pp-custom-layouts.pptx' $sample
Assert ($r.Code -eq 0 -and (Test-TplDeck $r.Out 0).slides -eq 8) 'cust-only template: the sample deck stays 8 slides (2.6.0 made 28)'
$r = Invoke-Tpl 'T03-all-cust.pptx'
$d = Test-TplDeck $r.Out 0
Assert ($r.Code -eq 0 -and $d.slides -eq 4 -and $d.ok -and $d.layouts[1] -ne $d.layouts[0]) "an 11-layout cust template: content is not on the cover layout:$($d.msg)"
$r = Invoke-Tpl 'T23-body-plus-source.pptx'
$sx = Get-SlideXml $r.Out 2
Assert ($r.Code -eq 0 -and (Test-TplDeck $r.Out 0).layouts[1] -match 'slideLayout2\.xml$' -and $sx -match 'idx="13"') 'a body layout with an extra source box is still the content layout, and the text goes into the large body'
$r = Invoke-Tpl 'T24-big-idx.pptx'
Assert ($r.Code -eq 0 -and (Test-TplDeck $r.Out 0).ok) 'a placeholder idx of 4294967295 (PowerPoint writes it) is read'

# I2: the company design on the second master is the one the example slides use
$r = Invoke-Tpl 'T05b-design-on-2nd-master.pptx'
Assert ($r.Code -eq 0 -and $r.Text -match '= Dark Title and Content' -and $r.Text -notmatch '= Title and Content') 'the master the template slides use (the second one) is used'

# I1: no accent in the deck, no accent warning
$r = Invoke-Tpl 'T01-pyd-default.pptx'
Assert ($r.Code -eq 0 -and $r.Text -match 'warnings=0' -and $r.Text -notmatch 'accent is ignored') 'a template run without an accent gives no accent warning'

# I3: the template body line spacing (150%) is measured, so the long list is split, not squeezed
$r = Invoke-Tpl 'T17-linespacing150.pptx' $rlong
Assert ($r.Code -eq 0 -and (Test-TplDeck $r.Out 0).slides -ge 3 -and $r.Text -match 'split into') 'a 150% line spacing template: the 14-item list is split over slides'
$r = Invoke-Tpl 'T01-pyd-default.pptx' $rlong
Assert ($r.Code -eq 0) 'the same list on a single-spaced template runs'

# I4: footer text (a classification), date and slide number are on every slide
$r = Invoke-Tpl 'T08-footers.pptx'
$ok = $true
foreach ($n in 1..4) { $sx = Get-SlideXml $r.Out $n; if ($sx -notmatch 'type="ftr"' -or $sx -notmatch 'COMPANY CONFIDENTIAL FOOTER' -or $sx -notmatch 'type="slidenum"' -or $sx -notmatch 'type="dt"') { $ok = $false } }
Assert ($r.Code -eq 0 -and $ok) 'the template footer text, date and slide number are on every slide'
$r = Invoke-Tpl 'T01-pyd-default.pptx'
Assert ((Get-SlideXml $r.Out 2) -notmatch 'type="ftr"') 'a template without footers switched on gets none'

# I5: a dark template with a sequence chart warns
$r = Invoke-Tpl 'T06-dark-bgpic.pptx'
Assert ($r.Code -eq 0 -and $r.Text -match 'the template has a dark background') 'a dark template with a sequence chart warns about contrast'
$f = Write-Deck 'c-dark-text.md' "# t`n`n## a`n- one`n- two`n"
$r = Invoke-Tool @('-Path', $f, '-OutFile', (Join-Path $work 'c-dark-text.pptx'), '-Template', (Join-Path $tc 'T06-dark-bgpic.pptx'))
Assert ($r.Code -eq 0 -and $r.Text -notmatch 'dark background') 'a dark template with text only does not warn'

# I6: a link from a layout to a template slide does not dangle
$r = Invoke-Tpl 'T16-layout-slide-link.pptx'
$lx = Get-PartText $r.Out '/ppt/slideLayouts/slideLayout2.xml'
Assert ($r.Code -eq 0 -and $lx -notmatch 'hlinksldjump' -and $lx -match 'HOME') 'the jump-to-slide link is removed and the button shape stays'

# M1: a theme font named in Korean is found when installed
$r = Invoke-Tpl 'T14c-font-korean-name.pptx'
Assert ($r.Code -eq 0 -and $r.Text -notmatch "not installed on this PC") 'a theme font written in Korean is found on this PC'

# M3: Strict Open XML gets its own message
$r = Invoke-Tpl 'T21-strict.pptx'
Assert ($r.Code -eq 6 -and $r.Text -match 'Strict Open XML' -and -not (Test-Path -LiteralPath $r.Out)) 'a Strict Open XML template exits 6 with a message saying so'

# M4: an Office lock file (~$...) in the zip is ignored
$r = Invoke-Tpl 'Z4-lockfile.zip'
Assert ($r.Code -eq 0) 'a zip with an Office lock file beside the template is read'

# M5: a LibreOffice template runs and warns that its body area is small
$r = Invoke-Tpl 'T02-libreoffice.pptx'
Assert ($r.Code -eq 0 -and $r.Text -match "content area is only .*% of the slide" -and (Test-TplDeck $r.Out 0).ok) 'a LibreOffice template: exit 0 and a warning about its small body area'

# I8, I7, M6: empty name, dotted names, decks saved in the template folder
$r = Invoke-Tool @('-Path', $rmin, '-OutFile', (Join-Path $work 'c-empty.pptx'), '-Template', '""')
Assert ($r.Code -eq 6 -and $r.Text -match 'No template name was given' -and -not (Test-Path -LiteralPath (Join-Path $work 'c-empty.pptx'))) 'an empty -Template exits 6 instead of building the default look'
$cdir = Join-Path $work 'c-folder'
New-Item -ItemType Directory -Force $cdir | Out-Null
Copy-Item (Join-Path $tc 'T01-pyd-default.pptx') (Join-Path $cdir 'Corp 2026.pptx')
Copy-Item (Join-Path $tc 'T08-footers.pptx') (Join-Path $cdir 'Corp 2026.1.pptx')
Copy-Item (Join-Path $work 'c-T01-pyd-default-r-min.pptx') (Join-Path $cdir 'Corp 2026 result.pptx')
$oldEnv = $env:PPTX_TEMPLATES
$env:PPTX_TEMPLATES = $cdir
try {
    $r = Invoke-Tool @('-Path', $rmin, '-OutFile', (Join-Path $work 'c-dot.pptx'), '-Template', 'Corp 2026.1')
    Assert ($r.Code -eq 0 -and $r.Text -match 'template: Corp 2026\.1 ') "'Corp 2026.1' picks Corp 2026.1, not Corp 2026"
    $r = Invoke-Tool @('-ListTemplates')
    Assert ($r.Code -eq 0 -and $r.Text -match 'templates=3' -and $r.Text -match 'Corp 2026 result.*made by this tool') 'a deck this tool made, saved in the template folder, is listed and marked as made by this tool'
    Assert ($r.Text -match "content='Title and Content'" -and $r.Text -match 'footers=') '-ListTemplates shows the suggested layouts and the footers'
} finally { $env:PPTX_TEMPLATES = $oldEnv }

Write-Host '[7d] templates of the 2.6.1 review (layout order, cover master, fixed spacing, dark art)'
$dtwo = Join-Path $tc 'd-two.md'
function Get-Picks([string]$Tpl) {
    $f = Join-Path $work 'picks'; if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Recurse -Force }
    New-Item -ItemType Directory -Force $f | Out-Null
    Copy-Item -LiteralPath (Join-Path $tc $Tpl) -Destination $f
    $env:PPTX_TEMPLATES = $f
    try { $r = Invoke-Tool @('-ListTemplates') } finally { Remove-Item Env:PPTX_TEMPLATES }
    return $r.Text
}
function Get-LayoutName([string]$File, [int]$N) {
    $p = [System.IO.Packaging.Package]::Open($File, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try {
        $s = $p.GetPart((New-Object Uri("/ppt/slides/slide$N.xml", [UriKind]::Relative)))
        $rel = @($s.GetRelationshipsByType('http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'))[0]
        $lx = Read-Xml ($p.GetPart([System.IO.Packaging.PackUriHelper]::ResolvePartUri($s.Uri, $rel.TargetUri)))
        return $lx.DocumentElement.SelectSingleNode('*[local-name()="cSld"]').GetAttribute('name')
    } finally { $p.Close() }
}
# Korean layout names, written as char codes (this file is ASCII)
function K([int[]]$C) { return -join ($C | ForEach-Object { [char]$_ }) }
$kCover = K @(0xD45C, 0xC9C0); $kSec = K @(0xAC04, 0xC9C0); $kTwoNarrow = K @(0x32, 0xB2E8)

# N1: cust layouts in another order: the cover is the cover layout, not the narrow two-column one
$r = Invoke-Tpl 'N02-order-content-first.pptx' $dtwo
Assert ($r.Code -eq 0 -and (Get-LayoutName $r.Out 1) -eq $kCover -and (Get-LayoutName $r.Out 5) -eq $kSec) "layouts in another order: cover on the cover layout, section on the divider ($(Get-LayoutName $r.Out 1), $(Get-LayoutName $r.Out 5))"
$r = Invoke-Tpl 'N03-closing-before-section.pptx' $dtwo
Assert ($r.Code -eq 0 -and (Get-LayoutName $r.Out 5) -eq $kSec) "a closing layout listed before the divider: the section slide is on the divider ($(Get-LayoutName $r.Out 5))"
$r = Invoke-Tpl 'N15-cover-big-description.pptx'
Assert ($r.Code -eq 0 -and (Get-LayoutName $r.Out 1) -like "$kCover*") "a cover layout with a large description box is still the cover ($(Get-LayoutName $r.Out 1))"
# N2: cover and divider on their own master
$r = Invoke-Tpl 'N06-cover-master-body-master.pptx' $dtwo
Assert ($r.Code -eq 0 -and (Get-LayoutName $r.Out 1) -eq "M1 $kCover" -and (Get-LayoutName $r.Out 5) -eq "M1 $kSec" -and (Get-LayoutName $r.Out 4) -like 'M2*') "a cover master beside the body master: cover and section use the cover master ($(Get-LayoutName $r.Out 1), $(Get-LayoutName $r.Out 5))"
$lt = Get-Picks 'N06-cover-master-body-master.pptx'
Assert ($lt -match "cover='M1 " -and $lt -match "section='M1 ") "-ListTemplates names the cover and divider on the cover master"
# N3: the design master wins when there are no example slides
$r = Invoke-Tpl 'N18-design-on-2nd-master-no-slides.pptx'
Assert ($r.Code -eq 0 -and $r.Text -match '= Dark Title and Content' -and $r.Text -match 'dark background') 'no example slides: the master with the company design is used, and its dark background is reported'
# N4: a fixed line spacing in points is measured
$r = Invoke-Tpl 'N19-linespacing-points.pptx' $rlong
Assert ($r.Code -eq 0 -and (Test-TplDeck $r.Out 0).slides -ge 4 -and $r.Text -match 'split into') "a fixed 42 pt line spacing: the 14-item list is split over slides ($((Test-TplDeck $r.Out 0).slides) slides)"
# N5: a key-message box under the body is not a second column
$r = Invoke-Tpl 'N04b-keybox-styled.pptx' $dtwo
$sx = Get-SlideXml $r.Out 2
Assert ($r.Code -eq 0 -and $sx -notmatch 'idx="12"' -and $r.Text -notmatch 'Two Content') 'a key-message box under the body is never filled as a column'
# N6: a dark gradient background is reported
$r = Invoke-Tpl 'N13-dark-gradient-normal-clrmap.pptx'
Assert ($r.Code -eq 0 -and $r.Text -match 'dark background') 'a dark gradient background (normal color map) gives the dark-template warning'
# N7: a zip and a pptx of the same name: the file name with its extension picks one
$f = Join-Path $work 'dup'; if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Recurse -Force }
New-Item -ItemType Directory -Force $f | Out-Null
Copy-Item -LiteralPath (Join-Path $tc 'T01-pyd-default.pptx') -Destination (Join-Path $f 'Report.pptx')
Compress-Archive -Path (Join-Path $f 'Report.pptx') -DestinationPath (Join-Path $f 'Report.zip') -Force
$env:PPTX_TEMPLATES = $f
try {
    $r1 = Invoke-Tool @('-Path', $rmin, '-Check', '-Template', 'Report')
    $r2 = Invoke-Tool @('-Path', $rmin, '-Check', '-Template', 'Report.zip')
} finally { Remove-Item Env:PPTX_TEMPLATES }
Assert ($r1.Code -eq 6 -and $r1.Text -match 'extension') 'the same name as zip and pptx: exit 6 asks for the name with its extension'
Assert ($r2.Code -eq 0) 'the same name as zip and pptx: Report.zip then picks the zip'
# m1: a deck made by this tool is listed and used when named in full, never by part of a name
$f = Join-Path $work 'made'; if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Recurse -Force }
New-Item -ItemType Directory -Force $f | Out-Null
[void](Invoke-Tool @('-Path', $rmin, '-OutFile', (Join-Path $f 'Team style.pptx')))
$env:PPTX_TEMPLATES = $f
try {
    Register-Fixture (Join-Path $f 'Team style.pptx')
    $l = Invoke-Tool @('-ListTemplates')
    $r1 = Invoke-Tool @('-Path', $rmin, '-Check', '-Template', 'Team style')
    $r2 = Invoke-Tool @('-Path', $rmin, '-Check', '-Template', 'Team')
} finally { Remove-Item Env:PPTX_TEMPLATES }
Assert ($l.Text -match 'Team style' -and $l.Text -match 'made by this tool') '-ListTemplates shows a deck made by this tool, marked as such'
Assert ($r1.Code -eq 0 -and $r2.Code -eq 6) 'such a deck is used by its full name, not by part of it'
# m2: an embedded template font goes with the deck
$r = Invoke-Tpl 'N14-embedded-font.pptx'
$px = Get-PartText $r.Out '/ppt/presentation.xml'
Assert ($r.Code -eq 0 -and $px -match 'embeddedFontLst' -and $px -match 'embedTrueTypeFonts="1"' -and $r.Text -match 'embeds the font') 'a font embedded in the template is kept in the deck'
Assert ((Test-TplDeck $r.Out 0).ok) "the deck with the embedded font passes the package check:$((Test-TplDeck $r.Out 0).msg)"
# m3: a date typed on the example slide becomes a date field
$r = Invoke-Tpl 'N08-hf-off-on-cover-fixed-date.pptx'
$sx = Get-SlideXml $r.Out 2
Assert ($r.Code -eq 0 -and $sx -match 'type="datetime' -and $sx -notmatch '2023\.01\.01') 'a fixed old date on the example slide becomes a date field'
Assert ((Get-SlideXml $r.Out 1) -notmatch 'type="dt"') 'a cover layout that switches footers off gets none'
# m4: a vertical-text layout is never the title-only layout
$r = Invoke-Tpl 'N16-vertical-first.pptx'
Assert ($r.Code -eq 0 -and $r.Text -notmatch '= \S*vert' -and (Get-LayoutName $r.Out 3) -notmatch '(?i)vert') "a vertical-text layout is not used for title-only slides ($(Get-LayoutName $r.Out 3))"
# m5: a section description does not go into a small number box
$r = Invoke-Tpl 'N04-body-plus-keybox.pptx' $dtwo
$sx = Get-SlideXml $r.Out 5
Assert ($r.Code -eq 0 -and $sx -match 'Subtitle' -and $sx -notmatch '<p:ph [^>]*idx="11"[^>]*/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r') 'the section description is not folded into the small number box'
# m7: a body that spans only part of the width is reported
$r = Invoke-Tpl 'N10-picture-placeholders.pptx'
Assert ($r.Code -eq 0 -and $r.Text -match 'covers only') 'a body placeholder narrower than the title is reported'
# m8: footers switched on only in the layouts
$r = Invoke-Tpl 'N07-footers-on-layouts-only.pptx'
Assert ($r.Code -eq 0 -and (Get-SlideXml $r.Out 2) -match 'type="sldNum"') 'footers switched on only in the layouts are added'

} finally {
    $env:PPTX_LAYOUTS = $savedLayouts
    $env:PPTX_TEMPLATES = $savedTemplates
}

Write-Host '[8] housekeeping'
$bytes = [IO.File]::ReadAllBytes($script)
Assert (@($bytes | Where-Object { $_ -gt 127 }).Count -eq 0) 'New-Pptx.ps1 is ASCII only'
# the warning tables in the skill docs must quote what the tool really prints
$src = [IO.File]::ReadAllText($script)
$registration = Join-Path (Split-Path -Parent $script) 'TemplateRegistration.ps1'
Assert (@([IO.File]::ReadAllBytes($registration) | Where-Object { $_ -gt 127 }).Count -eq 0) 'TemplateRegistration.ps1 is ASCII only'
$src += [IO.File]::ReadAllText($registration)
$miss = New-Object System.Collections.ArrayList
$bt = [string][char]96
foreach ($doc in @('skills\pptx-create\SKILL.md', 'skills\pptx-create\references\template.md', 'skills\pptx-create\references\deck-markdown.md')) {
    $on = $false
    foreach ($l in [IO.File]::ReadAllLines((Join-Path $repo $doc), [Text.Encoding]::UTF8)) {
        if ($l -match '^\|\s*\uACBD\uACE0\s*\|') { $on = $true; continue }
        if ($on -and -not $l.StartsWith('|')) { $on = $false }
        if (-not $on -or $l.StartsWith('|---')) { continue }
        $cell = ($l -split '(?<!\\)\|')[1]
        foreach ($m in [regex]::Matches($cell, ($bt + $bt + '\s*(.+?)\s*' + $bt + $bt + '|' + $bt + '([^' + $bt + ']+)' + $bt))) {
            $q = $(if ($m.Groups[1].Success) { $m.Groups[1].Value } else { $m.Groups[2].Value })
            foreach ($fr in ($q -split ("\bN\b|'\.\.\.'|\.\.\.|\*+|\\|" + $bt))) {
                $fr = $fr.Trim()
                if ($fr.Length -ge 4 -and -not $src.Contains($fr)) { [void]$miss.Add("$doc : $fr") }
            }
        }
    }
}
Assert ($miss.Count -eq 0) "every phrase in the docs' warning tables is printed by the tool$(if ($miss.Count) { ': ' + ($miss -join '; ') })"
$pj = Get-Content -Raw -LiteralPath (Join-Path $repo '.claude-plugin\plugin.json') | ConvertFrom-Json
$mj = Get-Content -Raw -LiteralPath (Join-Path $repo '.claude-plugin\marketplace.json') | ConvertFrom-Json
$mv = @($mj.plugins | Where-Object { $_.name -eq 'pptx-create' })[0].version
Assert ($pj.version -eq $mv) "plugin.json and marketplace.json give the same version ($($pj.version) / $mv)"
$d1 = ([IO.File]::ReadAllText((Join-Path $repo 'skills\pptx-create\SKILL.md'), [Text.Encoding]::UTF8) -split "`n" | Where-Object { $_ -match '^description:' })
$d2 = ([IO.File]::ReadAllText((Join-Path $repo '.claude\skills\pptx-create\SKILL.md'), [Text.Encoding]::UTF8) -split "`n" | Where-Object { $_ -match '^description:' })
Assert ($d1 -eq $d2 -and [Text.Encoding]::UTF8.GetByteCount($d1) -le 1024 + 13) 'the entry-point skill has the same description as the skill, within 1024 bytes'
Assert (@([IO.File]::ReadAllBytes((Join-Path $repo 'tests\New-TestTemplate.ps1')) | Where-Object { $_ -gt 127 }).Count -eq 0) 'New-TestTemplate.ps1 is ASCII only'
Assert (@(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -File -Filter 'pptx-create-*.pptx').Count -eq 0) 'no temporary .pptx is left in %TEMP%'

if (-not $KeepOutput) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue } else { Write-Host "output kept: $work" }
if ($script:Failed -gt 0) { Write-Host "`n$($script:Failed) check(s) FAILED"; exit 1 }
Write-Host "`nall passed"
exit 0
