#requires -Version 5.1
<#
.SYNOPSIS
  Random diagram decks for skills/pptx-create/scripts/New-Pptx.ps1, checked by geometry that
  does not trust the tool's own drawing check.

.DESCRIPTION
  Builds random diagrams of the kinds people write (chains left to right and top down, state
  machines with return arrows and self loops, fan-outs from a decision, branchy flows, Mermaid
  flowcharts and state diagrams), runs the tool, reads the slides back and checks:

    edges     every arrow of the deck is drawn once, from its box to its box, head at the target
    boxes     no two boxes (or dots) overlap
    texts     no arrow text covers a box or another arrow text
    owner     every arrow text sits on or beside its own arrow, clearly nearer it than any other
    through   no arrow runs through a box that is not one of its ends
    touch     no arrowhead lands where another arrow starts or ends (they read as one arrow)
    along     no two arrows run on top of each other (a shared trunk from one point is allowed)
    inside    everything stays on the slide and below the title

  A slide the tool warned about is not held to these rules: the tool told the writer. A slide
  that breaks a rule with no warning is a SILENT failure, and the script exits 1.

  ASCII only (Windows PowerShell 5.1 reads BOM-less files as ANSI).

.PARAMETER Seed
  Random seed. The same seed gives the same decks.

.PARAMETER Count
  How many diagrams to make.

.PARAMETER OutDir
  Folder for the decks and the .pptx files (kept). Default: a new folder under %TEMP%.
#>
[CmdletBinding()]
param([int]$Seed = 1, [int]$Count = 60, [string]$OutDir = '', [switch]$ShowAll, [string]$Deck = '')

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$tool = Join-Path $repo 'skills\pptx-create\scripts\New-Pptx.ps1'
if (-not $OutDir) { $OutDir = Join-Path ([IO.Path]::GetTempPath()) ('pptx-create-fuzz-' + $Seed) }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
Add-Type -AssemblyName WindowsBase
$utf8 = New-Object Text.UTF8Encoding($false)
$rnd = New-Object Random($Seed)
function Rn([int]$a, [int]$b) { return $rnd.Next($a, $b + 1) }
function Pick($arr) { return $arr[$rnd.Next(0, $arr.Count)] }
function U([string]$s) { return [regex]::Unescape($s) }

# ---------------------------------------------------------------- words
$SYL = @(0xAC00, 0xB098, 0xB2E4, 0xB77C, 0xB9C8, 0xBC14, 0xC0AC, 0xC544, 0xC790, 0xCC28, 0xCE74, 0xD0C0, 0xD30C, 0xD558, 0xAC80, 0xC218, 0xC2E0, 0xCC98, 0xB9AC, 0xC2B9, 0xC778, 0xBC18, 0xB824, 0xC815, 0xC9C0, 0xC7AC, 0xC2DC, 0xC791, 0xC644, 0xB8CC, 0xB300, 0xAE30, 0xD655, 0xC6B4, 0xC804, 0xC810, 0xC694, 0xCCAD, 0xBCF4, 0xACE0, 0xD3B8, 0xC9D1) | ForEach-Object { [string][char]$_ }
$EN = @('Idle', 'Ready', 'Run', 'Stop', 'Fault', 'Check', 'Load', 'Save', 'Retry', 'Done', 'Init', 'Sync', 'Wait', 'Send', 'Parse')
function New-Word([int]$min, [int]$max) { $n = Rn $min $max; $s = ''; for ($i = 0; $i -lt $n; $i++) { $s += Pick $SYL }; return $s }
function New-Name {
    $k = Rn 0 9
    if ($k -le 5) { return New-Word 2 4 }
    if ($k -le 7) { return (New-Word 2 3) + ' ' + (New-Word 2 3) }
    return (Pick $EN) + (Rn 1 9)
}
function New-Label {
    $k = Rn 0 9
    if ($k -le 3) { return '' }
    if ($k -le 6) { return New-Word 2 3 }
    if ($k -le 8) { return (New-Word 2 3) + ' ' + (New-Word 2 3) }
    return (New-Word 2 3) + ' ' + (New-Word 2 4) + ' ' + (New-Word 2 3)
}
function New-Names([int]$n) {
    $set = @{}; $out = New-Object System.Collections.ArrayList
    while ($out.Count -lt $n) { $x = New-Name; if (-not $set.ContainsKey($x)) { $set[$x] = 1; [void]$out.Add($x) } }
    return , $out
}

# ---------------------------------------------------------------- diagram families
# Each returns @{ kind; lines (deck lines inside the block); fence; nodes (names); edges (a, b) }
function Add-E($e, [string]$a, [string]$b) { [void]$e.Add(@($a, $b)) }
function Get-Arrow([string]$a, [string]$b, [string]$lab) { if ($lab) { return "$a -> ${b}: $lab" } else { return "$a -> $b" } }

function New-Chain([string]$dir, [int]$n, [int]$returns) {
    $nm = New-Names $n; $lines = New-Object System.Collections.ArrayList; $e = New-Object System.Collections.ArrayList
    [void]$lines.Add("direction: $dir")
    for ($i = 0; $i -lt $n - 1; $i++) { [void]$lines.Add((Get-Arrow $nm[$i] $nm[$i + 1] (New-Label))); Add-E $e $nm[$i] $nm[$i + 1] }
    for ($r = 0; $r -lt $returns; $r++) { $i = Rn 1 ($n - 1); $j = Rn 0 ($i - 1); [void]$lines.Add((Get-Arrow $nm[$i] $nm[$j] (New-Label))); Add-E $e $nm[$i] $nm[$j] }
    return @{ kind = "chain-$dir-$n-r$returns"; lines = $lines; fence = 'diagram'; nodes = $nm; edges = $e }
}
function New-Ring([int]$n, [int]$extra, [int]$loops) {
    $nm = New-Names $n; $lines = New-Object System.Collections.ArrayList; $e = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $n; $i++) { $j = ($i + 1) % $n; [void]$lines.Add((Get-Arrow $nm[$i] $nm[$j] (New-Label))); Add-E $e $nm[$i] $nm[$j] }
    $seen = @{}; foreach ($x in $e) { $seen["$($x[0])|$($x[1])"] = 1 }
    for ($r = 0; $r -lt $extra; $r++) {
        $i = Rn 0 ($n - 1); $j = Rn 0 ($n - 1)
        if ($i -eq $j -or $seen.ContainsKey("$($nm[$i])|$($nm[$j])")) { continue }
        $seen["$($nm[$i])|$($nm[$j])"] = 1
        [void]$lines.Add((Get-Arrow $nm[$i] $nm[$j] (New-Label))); Add-E $e $nm[$i] $nm[$j]
    }
    for ($r = 0; $r -lt $loops; $r++) { $i = Rn 0 ($n - 1); if ($seen.ContainsKey("$($nm[$i])|$($nm[$i])")) { continue }; $seen["$($nm[$i])|$($nm[$i])"] = 1; [void]$lines.Add((Get-Arrow $nm[$i] $nm[$i] (New-Label))); Add-E $e $nm[$i] $nm[$i] }
    return @{ kind = "ring-$n-x$extra-l$loops"; lines = $lines; fence = 'diagram'; nodes = $nm; edges = $e }
}
function New-Fan([string]$dir, [int]$k, [bool]$merge) {
    $nm = New-Names ($k + 3); $lines = New-Object System.Collections.ArrayList; $e = New-Object System.Collections.ArrayList
    [void]$lines.Add("direction: $dir")
    [void]$lines.Add((Get-Arrow $nm[0] $nm[1] '')); Add-E $e $nm[0] $nm[1]
    for ($i = 0; $i -lt $k; $i++) {
        $lab = $(if ((Rn 0 3) -gt 0) { New-Word 2 3 } else { '' })
        [void]$lines.Add((Get-Arrow $nm[1] $nm[2 + $i] $lab)); Add-E $e $nm[1] $nm[2 + $i]
        if ($merge) { [void]$lines.Add((Get-Arrow $nm[2 + $i] $nm[$k + 2] '')); Add-E $e $nm[2 + $i] $nm[$k + 2] }
    }
    $used = @($nm[0..($k + 1)]); if ($merge) { $used += $nm[$k + 2] }
    return @{ kind = "fan-$dir-$k-$merge"; lines = $lines; fence = 'diagram'; nodes = $used; edges = $e }
}
function New-Branchy([string]$dir, [int]$n) {
    # a main line with a few side branches, some coming back
    $nm = New-Names $n; $lines = New-Object System.Collections.ArrayList; $e = New-Object System.Collections.ArrayList
    [void]$lines.Add("direction: $dir")
    $main = [Math]::Max(3, $n - (Rn 1 3)); for ($i = 0; $i -lt $main - 1; $i++) { [void]$lines.Add((Get-Arrow $nm[$i] $nm[$i + 1] (New-Label))); Add-E $e $nm[$i] $nm[$i + 1] }
    for ($s = $main; $s -lt $n; $s++) {
        $from = Rn 0 ($main - 2); [void]$lines.Add((Get-Arrow $nm[$from] $nm[$s] (New-Label))); Add-E $e $nm[$from] $nm[$s]
        if ((Rn 0 1) -eq 1) { $to = Rn ($from + 1) ($main - 1); [void]$lines.Add((Get-Arrow $nm[$s] $nm[$to] '')); Add-E $e $nm[$s] $nm[$to] }
    }
    return @{ kind = "branchy-$dir-$n"; lines = $lines; fence = 'diagram'; nodes = $nm; edges = $e }
}
function New-MermaidFlow([int]$n) {
    $nm = New-Names $n; $ids = @(); for ($i = 0; $i -lt $n; $i++) { $ids += ('n' + $i) }
    $lines = New-Object System.Collections.ArrayList; $e = New-Object System.Collections.ArrayList
    [void]$lines.Add((Pick @('flowchart TD', 'flowchart LR', 'graph TD', 'graph LR')))
    for ($i = 0; $i -lt $n - 1; $i++) {
        $a = $ids[$i]; $b = $ids[$i + 1]
        $sa = $(if ($i -eq 0) { "$a[$($nm[$i])]" } else { $a }); $sb = "$b[$($nm[$i + 1])]"
        $lab = New-Label
        $arrow = $(switch (Rn 0 4) { 0 { "-->" } 1 { if ($lab) { "-- $lab -->" } else { '-->' } } 2 { if ($lab) { "-->|$lab|" } else { '-->' } } 3 { if ($lab) { "-. $lab .->" } else { '-.->' } } default { '==>' } })
        [void]$lines.Add("    $sa $arrow $sb"); Add-E $e $nm[$i] $nm[$i + 1]
    }
    if ($n -ge 4) { $i = Rn 2 ($n - 1); $j = Rn 0 ($i - 2); [void]$lines.Add("    $($ids[$i]) --> $($ids[$j])"); Add-E $e $nm[$i] $nm[$j] }
    return @{ kind = "mermaid-flow-$n"; lines = $lines; fence = 'mermaid'; nodes = $nm; edges = $e }
}
function New-MermaidState([int]$n) {
    $nm = New-Names $n
    $ids = @(); for ($i = 0; $i -lt $n; $i++) { $ids += ('S' + $i) }
    $lines = New-Object System.Collections.ArrayList; $e = New-Object System.Collections.ArrayList
    [void]$lines.Add('stateDiagram-v2')
    for ($i = 0; $i -lt $n; $i++) { [void]$lines.Add("    state `"$($nm[$i])`" as $($ids[$i])") }
    [void]$lines.Add("    [*] --> $($ids[0])"); Add-E $e '[*]' $nm[0]
    for ($i = 0; $i -lt $n - 1; $i++) { $lab = New-Label; $suf = $(if ($lab) { " : $lab" } else { '' }); [void]$lines.Add("    $($ids[$i]) --> $($ids[$i + 1])$suf"); Add-E $e $nm[$i] $nm[$i + 1] }
    if ($n -ge 3) { $i = Rn 1 ($n - 1); $j = Rn 0 ($i - 1); [void]$lines.Add("    $($ids[$i]) --> $($ids[$j]) : $(New-Word 2 3)"); Add-E $e $nm[$i] $nm[$j] }
    [void]$lines.Add("    $($ids[$n - 1]) --> [*]"); Add-E $e $nm[$n - 1] '[*]'
    return @{ kind = "mermaid-state-$n"; lines = $lines; fence = 'mermaid'; nodes = $nm; edges = $e }
}
function New-Diagram {
    switch (Rn 0 11) {
        0 { return New-Chain 'LR' (Rn 3 16) (Rn 0 2) }
        1 { return New-Chain 'TB' (Rn 3 9) (Rn 0 2) }
        2 { return New-Ring (Rn 3 8) (Rn 0 3) (Rn 0 2) }
        3 { return New-Ring (Rn 3 5) (Rn 0 2) (Rn 0 1) }
        4 { return New-Fan 'TB' (Rn 2 5) ((Rn 0 1) -eq 1) }
        5 { return New-Fan 'LR' (Rn 2 4) ((Rn 0 1) -eq 1) }
        6 { return New-Branchy 'LR' (Rn 5 11) }
        7 { return New-Branchy 'TB' (Rn 4 8) }
        8 { return New-MermaidFlow (Rn 3 9) }
        9 { return New-Branchy 'LR' (Rn 8 13) }
        10 { return New-Chain 'LR' (Rn 6 14) (Rn 0 1) }
        default { return New-MermaidState (Rn 3 7) }
    }
}

# ---------------------------------------------------------------- reading the slides back
function Read-Slides([string]$File) {
    $pkg = [System.IO.Packaging.Package]::Open($File, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    $res = @{}
    try {
        foreach ($part in $pkg.GetParts()) {
            if ($part.Uri.OriginalString -notmatch '^/ppt/slides/slide(\d+)\.xml$') { continue }
            $n = [int]$Matches[1]; $xd = New-Object Xml.XmlDocument
            $st = $part.GetStream(); try { $xd.Load($st) } finally { $st.Dispose() }
            $res[$n] = $xd
        }
    } finally { $pkg.Close() }
    return $res
}
$NSA = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$NSP = 'http://schemas.openxmlformats.org/presentationml/2006/main'
function Get-Ns($xd) { $ns = New-Object Xml.XmlNamespaceManager($xd.NameTable); $ns.AddNamespace('a', $NSA); $ns.AddNamespace('p', $NSP); return , $ns }
function Get-Frame($node, $ns) {
    $off = $node.SelectSingleNode('.//a:xfrm/a:off', $ns); $ext = $node.SelectSingleNode('.//a:xfrm/a:ext', $ns)
    if ($null -eq $off) { return $null }
    $xf = $node.SelectSingleNode('.//a:xfrm', $ns)
    return @{ x = [double]$off.GetAttribute('x') / 12700; y = [double]$off.GetAttribute('y') / 12700; w = [double]$ext.GetAttribute('cx') / 12700; h = [double]$ext.GetAttribute('cy') / 12700
        fh = ($xf.GetAttribute('flipH') -eq '1'); fv = ($xf.GetAttribute('flipV') -eq '1') }
}
# points of a connector or a freeform path, in slide pt
function Get-PathPts($node, $ns) {
    $f = Get-Frame $node $ns; $pts = New-Object System.Collections.ArrayList
    if ($node.LocalName -eq 'cxnSp') {
        $x1 = $(if ($f.fh) { $f.x + $f.w } else { $f.x }); $y1 = $(if ($f.fv) { $f.y + $f.h } else { $f.y })
        $x2 = $(if ($f.fh) { $f.x } else { $f.x + $f.w }); $y2 = $(if ($f.fv) { $f.y } else { $f.y + $f.h })
        $L = [Math]::Sqrt(($x2 - $x1) * ($x2 - $x1) + ($y2 - $y1) * ($y2 - $y1)); $k = [Math]::Max(2, [int][Math]::Ceiling($L / 3))
        for ($i = 0; $i -le $k; $i++) { [void]$pts.Add(@(($x1 + ($x2 - $x1) * $i / $k), ($y1 + ($y2 - $y1) * $i / $k))) }
        return , $pts
    }
    $path = $node.SelectSingleNode('.//a:path', $ns)
    $pw = [double]$path.GetAttribute('w'); $ph = [double]$path.GetAttribute('h')
    $sx = $(if ($pw -gt 0) { $f.w * 12700 / $pw } else { 1 }); $sy = $(if ($ph -gt 0) { $f.h * 12700 / $ph } else { 1 })
    $raw = New-Object System.Collections.ArrayList
    foreach ($pt in $path.SelectNodes('.//a:pt', $ns)) { [void]$raw.Add(@(($f.x + [double]$pt.GetAttribute('x') * $sx / 12700), ($f.y + [double]$pt.GetAttribute('y') * $sy / 12700))) }
    for ($q = 0; $q -lt $raw.Count - 1; $q++) {
        $a = $raw[$q]; $b = $raw[$q + 1]; $L = [Math]::Sqrt(($b[0] - $a[0]) * ($b[0] - $a[0]) + ($b[1] - $a[1]) * ($b[1] - $a[1])); $k = [Math]::Max(1, [int][Math]::Ceiling($L / 3))
        for ($i = 0; $i -lt $k; $i++) { [void]$pts.Add(@(($a[0] + ($b[0] - $a[0]) * $i / $k), ($a[1] + ($b[1] - $a[1]) * $i / $k))) }
    }
    [void]$pts.Add($raw[$raw.Count - 1])
    return , $pts
}
function Get-Dist($p, $q) { return [Math]::Sqrt(($p[0] - $q[0]) * ($p[0] - $q[0]) + ($p[1] - $q[1]) * ($p[1] - $q[1])) }
function Get-RectDist($r, $p) {
    $dx = [Math]::Max(0, [Math]::Max($r.x - $p[0], $p[0] - ($r.x + $r.w))); $dy = [Math]::Max(0, [Math]::Max($r.y - $p[1], $p[1] - ($r.y + $r.h)))
    return [Math]::Sqrt($dx * $dx + $dy * $dy)
}
function Get-RectPath($r, $pts) { $m = 1e9; foreach ($p in $pts) { $d = Get-RectDist $r $p; if ($d -lt $m) { $m = $d } }; return $m }
function Test-Overlap($a, $b, [double]$pad) { return ($a.x + $pad -lt $b.x + $b.w -and $b.x + $pad -lt $a.x + $a.w -and $a.y + $pad -lt $b.y + $b.h -and $b.y + $pad -lt $a.y + $a.h) }
function Test-Inside($r, $p, [double]$inset) { return ($p[0] -gt $r.x + $inset -and $p[0] -lt $r.x + $r.w - $inset -and $p[1] -gt $r.y + $inset -and $p[1] -lt $r.y + $r.h - $inset) }

# arrows that go back: found by a walk in the deck's order, as the tool does
function Get-BackEdges($edges) {
    $adj = @{}; $nodes = New-Object System.Collections.ArrayList
    foreach ($e in $edges) { foreach ($n in $e) { if (-not $adj.ContainsKey($n)) { $adj[$n] = New-Object System.Collections.ArrayList; [void]$nodes.Add($n) } }; [void]$adj[$e[0]].Add($e[1]) }
    $state = @{}; $back = @{}
    $visit = $null
    $visit = { param($n) $state[$n] = 1; foreach ($m in $adj[$n]) { if ($state[$m] -eq 1 -or $m -eq $n) { $back["$n -> $m"] = 1 } elseif (-not $state.ContainsKey($m)) { & $visit $m } }; $state[$n] = 2 }
    foreach ($n in $nodes) { if (-not $state.ContainsKey($n)) { & $visit $n } }
    return $back
}
function Test-SegX($p, $q, $r, $s) {
    $d1 = ($s[0] - $r[0]) * ($p[1] - $r[1]) - ($s[1] - $r[1]) * ($p[0] - $r[0])
    $d2 = ($s[0] - $r[0]) * ($q[1] - $r[1]) - ($s[1] - $r[1]) * ($q[0] - $r[0])
    $d3 = ($q[0] - $p[0]) * ($r[1] - $p[1]) - ($q[1] - $p[1]) * ($r[0] - $p[0])
    $d4 = ($q[0] - $p[0]) * ($s[1] - $p[1]) - ($q[1] - $p[1]) * ($s[0] - $p[0])
    return (($d1 * $d2 -lt 0) -and ($d3 * $d4 -lt 0))
}
function Test-Cross($P, $Q) {
    $a = @(for ($i = 0; $i -lt $P.Count; $i += 3) { , $P[$i] }) + @(, $P[$P.Count - 1])
    $b = @(for ($i = 0; $i -lt $Q.Count; $i += 3) { , $Q[$i] }) + @(, $Q[$Q.Count - 1])
    for ($i = 0; $i -lt $a.Count - 1; $i++) {
        $x0 = [Math]::Min($a[$i][0], $a[$i + 1][0]); $x1 = [Math]::Max($a[$i][0], $a[$i + 1][0]); $y0 = [Math]::Min($a[$i][1], $a[$i + 1][1]); $y1 = [Math]::Max($a[$i][1], $a[$i + 1][1])
        for ($j = 0; $j -lt $b.Count - 1; $j++) {
            if ([Math]::Max($b[$j][0], $b[$j + 1][0]) -lt $x0 -or [Math]::Min($b[$j][0], $b[$j + 1][0]) -gt $x1 -or [Math]::Max($b[$j][1], $b[$j + 1][1]) -lt $y0 -or [Math]::Min($b[$j][1], $b[$j + 1][1]) -gt $y1) { continue }
            if (Test-SegX $a[$i] $a[$i + 1] $b[$j] $b[$j + 1]) { return $true }
        }
    }
    return $false
}
function Test-Slide($xd, $dg) {
    $ns = Get-Ns $xd; $bad = New-Object System.Collections.ArrayList
    $boxes = New-Object System.Collections.ArrayList; $paths = New-Object System.Collections.ArrayList; $labels = New-Object System.Collections.ArrayList
    foreach ($sp in $xd.SelectNodes('//p:spTree/*', $ns)) {
        $nmA = $sp.SelectSingleNode('.//p:cNvPr', $ns); if ($null -eq $nmA) { continue }
        $nm = $nmA.GetAttribute('name'); $id = $nmA.GetAttribute('id')
        if ($nm -match '^(Node|Start|End) ') {
            $f = Get-Frame $sp $ns; $tx = ''
            $p0 = $sp.SelectSingleNode('.//a:p', $ns); if ($null -ne $p0) { foreach ($t in $p0.SelectNodes('.//a:t', $ns)) { $tx += $t.InnerText } }
            if ($nm -match '^(Start|End) ') { $tx = '[*]' }
            $f['name'] = $tx.Trim(); $f['id'] = $id; [void]$boxes.Add($f)
        } elseif ($nm -match '^(Connector|Curve) ') {
            $ln = $sp.SelectSingleNode('.//a:ln', $ns)
            $tail = $ln.SelectSingleNode('a:tailEnd', $ns); $head = $ln.SelectSingleNode('a:headEnd', $ns)
            $tEnd = ($null -ne $tail -and $tail.GetAttribute('type') -ne 'none'); $hEnd = ($null -ne $head -and $head.GetAttribute('type') -ne 'none')
            [void]$paths.Add(@{ id = $id; pts = (Get-PathPts $sp $ns); t = $tEnd; h = $hEnd })
        } elseif ($nm -match '^Label \d+ of (\d+)') {
            $f = Get-Frame $sp $ns; $f['own'] = $Matches[1]; $tx = ''; foreach ($t in $sp.SelectNodes('.//a:t', $ns)) { $tx += $t.InnerText }; $f['text'] = $tx; [void]$labels.Add($f)
        }
    }
    # which box an end point sits on
    $boxAt = { param($p) $best = $null; $bd = 4.0; foreach ($b in $boxes) { $d = Get-RectDist $b $p; if ($d -le $bd) { $bd = $d; $best = $b } }; return $best }
    # edges: compare the drawn arrows with the deck's arrows
    $want = @{}; foreach ($e in $dg.edges) { $k = "$($e[0]) -> $($e[1])"; $want[$k] = 1 + [int]$want[$k] }
    $got = @{}
    foreach ($p in $paths) {
        $s = & $boxAt $p.pts[0]; $t = & $boxAt $p.pts[$p.pts.Count - 1]
        $sn = $(if ($s) { $s.name } else { '?' }); $tn = $(if ($t) { $t.name } else { '?' })
        if ($p.h -and -not $p.t) { $x = $sn; $sn = $tn; $tn = $x }
        $p['from'] = $s; $p['to'] = $t
        $k = "$sn -> $tn"; $got[$k] = 1 + [int]$got[$k]
    }
    foreach ($k in $want.Keys) { if ([int]$got[$k] -ne [int]$want[$k]) { [void]$bad.Add("edges: '$k' wanted $($want[$k]), drawn $([int]$got[$k])") } }
    foreach ($k in $got.Keys) { if (-not $want.ContainsKey($k)) { [void]$bad.Add("edges: drew '$k' that the deck does not have") } }
    if ($boxes.Count -eq 0) { [void]$bad.Add('no boxes drawn'); return , $bad }
    # boxes
    for ($i = 0; $i -lt $boxes.Count; $i++) { for ($j = $i + 1; $j -lt $boxes.Count; $j++) { if (Test-Overlap $boxes[$i] $boxes[$j] 1) { [void]$bad.Add("boxes: '$($boxes[$i].name)' and '$($boxes[$j].name)' overlap") } } }
    # texts
    foreach ($l in $labels) {
        foreach ($b in $boxes) { if (Test-Overlap $l $b 1.5) { [void]$bad.Add("texts: '$($l.text)' covers box '$($b.name)'") } }
        foreach ($m in $labels) { if ([object]::ReferenceEquals($l, $m)) { continue }; if ($l.x -lt $m.x -or ($l.x -eq $m.x -and $l.y -lt $m.y)) { if (Test-Overlap $l $m 1) { [void]$bad.Add("texts: '$($l.text)' and '$($m.text)' overlap") } } }
        foreach ($p in $paths) {
            $hd = @(); if ($p.t) { $hd += , $p.pts[$p.pts.Count - 1] }; if ($p.h) { $hd += , $p.pts[0] }
            foreach ($q in $hd) { if ((Get-RectDist $l $q) -lt 2) { [void]$bad.Add("texts: '$($l.text)' hides an arrowhead"); break } }
        }
        $own = @($paths | Where-Object { $_.id -eq $l.own })
        if ($own.Count -ne 1) { [void]$bad.Add("owner: text '$($l.text)' has no arrow"); continue }
        $dOwn = Get-RectPath $l $own[0].pts
        if ($dOwn -gt 14) { [void]$bad.Add("owner: text '$($l.text)' is $([int]$dOwn)pt away from its arrow") }
        foreach ($p in $paths) {
            if ($p.id -eq $l.own) { continue }
            $d = Get-RectPath $l $p.pts
            $need = $(if ($dOwn -lt 1) { 2.0 } else { $dOwn + 3 })
            if ($d -lt $need) { [void]$bad.Add("owner: text '$($l.text)' is $([Math]::Round($d,1))pt from another arrow, $([Math]::Round($dOwn,1))pt from its own") ; break }
        }
    }
    # arrows through boxes, arrowheads on other ends, arrows on top of each other
    foreach ($p in $paths) {
        foreach ($b in $boxes) {
            if ([object]::ReferenceEquals($b, $p.from) -or [object]::ReferenceEquals($b, $p.to)) { continue }
            $hit = $false; foreach ($q in $p.pts) { if (Test-Inside $b $q 2) { $hit = $true; break } }
            if ($hit) { [void]$bad.Add("through: an arrow from '$(if ($p.from) { $p.from.name })' to '$(if ($p.to) { $p.to.name })' runs through '$($b.name)'"); break }
        }
    }
    for ($i = 0; $i -lt $paths.Count; $i++) {
        $pi = $paths[$i]; $headI = $(if ($pi.t) { $pi.pts[$pi.pts.Count - 1] } elseif ($pi.h) { $pi.pts[0] } else { $null })
        for ($j = 0; $j -lt $paths.Count; $j++) {
            if ($i -eq $j) { continue }
            $pj = $paths[$j]
            if ($null -ne $headI) {
                $tailJ = $(if ($pj.t) { $pj.pts[0] } elseif ($pj.h) { $pj.pts[$pj.pts.Count - 1] } else { $pj.pts[0] })
                if ((Get-Dist $headI $tailJ) -lt 4) { [void]$bad.Add("touch: an arrowhead lands on the start of another arrow at $([int]$headI[0]),$([int]$headI[1])") }
            }
            if ($j -gt $i) {
                $sameStart = (Get-Dist $pi.pts[0] $pj.pts[0]) -lt 1.5; $sameEnd = (Get-Dist $pi.pts[$pi.pts.Count - 1] $pj.pts[$pj.pts.Count - 1]) -lt 1.5
                if ($sameStart -or $sameEnd) { continue }
                $run = 0; $best = 0
                foreach ($q in $pi.pts) { $near = $false; foreach ($r in $pj.pts) { if ((Get-Dist $q $r) -lt 2.0) { $near = $true; break } }; if ($near) { $run++; if ($run -gt $best) { $best = $run } } else { $run = 0 } }
                if ($best * 3 -gt 24) { [void]$bad.Add("along: two arrows run on top of each other for about $($best * 3)pt") }
            }
        }
    }
    # forward arrows that cross each other: a flow with no way back can be drawn without any
    # crossing, so a crossing there means the layout went wrong (arrows going back, and rings
    # with chords, may cross)
    # (only where the flow is wrapped onto rows: boxes on two or more rows of a left-to-right
    # flow; elsewhere some flows cannot be drawn without a crossing)
    $rowsY = @{}; foreach ($b in $boxes) { $rowsY[[int]([Math]::Round($b.y / 20))] = 1 }
    $wrapped = ([string]$dg.kind -match '^(chain-LR|branchy-LR|deck)') -and $rowsY.Count -ge 3
    # (a wrapped flow runs right to left on its second row: some forward arrow goes leftwards.
    # Boxes on three heights from branches alone are one row, where long skips may cross.)
    $back = Get-BackEdges $dg.edges
    if ($wrapped) {
        $left = $false
        foreach ($p in $paths) {
            if (-not $p.from -or -not $p.to -or $back.ContainsKey("$($p.from.name) -> $($p.to.name)")) { continue }
            if (($p.to.x + $p.to.w / 2) -lt ($p.from.x + $p.from.w / 2) - 20) { $left = $true; break }
        }
        $wrapped = $left
    }
    if ($wrapped) {
        $fwd = @($paths | Where-Object { $_.from -and $_.to -and -not $back.ContainsKey("$($_.from.name) -> $($_.to.name)") -and -not $back.ContainsKey("$($_.to.name) -> $($_.from.name)") })
        for ($i = 0; $i -lt $fwd.Count; $i++) {
            for ($j = $i + 1; $j -lt $fwd.Count; $j++) {
                $A = $fwd[$i]; $B = $fwd[$j]
                if ([object]::ReferenceEquals($A.from, $B.from) -or [object]::ReferenceEquals($A.from, $B.to) -or [object]::ReferenceEquals($A.to, $B.from) -or [object]::ReferenceEquals($A.to, $B.to)) { continue }
                if (Test-Cross $A.pts $B.pts) { [void]$bad.Add("cross: the arrow '$($A.from.name)' -> '$($A.to.name)' crosses '$($B.from.name)' -> '$($B.to.name)'") }
            }
        }
    }
    # inside the slide, below the title
    foreach ($r in @($boxes) + @($labels)) { if ($r.x -lt 0 -or $r.y -lt 100 -or $r.x + $r.w -gt 960 -or $r.y + $r.h -gt 540) { [void]$bad.Add("inside: '$(if ($r.ContainsKey('name')) { $r.name } else { $r.text })' is outside the diagram area") } }
    foreach ($p in $paths) { foreach ($q in $p.pts) { if ($q[0] -lt 0 -or $q[0] -gt 960 -or $q[1] -lt 100 -or $q[1] -gt 540) { [void]$bad.Add('inside: an arrow leaves the diagram area'); break } } }
    return , $bad
}

# ---------------------------------------------------------------- one given deck
# -Deck checks the plain ```diagram blocks of a deck file (one per ## slide, written as
# "a -> b", "a -> b -> c" or "a -> b: text") with the same rules.
if ($Deck) {
    $txt = [IO.File]::ReadAllText($Deck, [Text.Encoding]::UTF8) -split "`r?`n"
    $chunk = New-Object System.Collections.ArrayList; $cur = $null; $in = $false; $ln = 0
    foreach ($l in $txt) {
        $ln++
        if ($l -match '^## (.+)$' -and -not $in) { $cur = @{ kind = 'deck'; nodes = @(); edges = (New-Object System.Collections.ArrayList); first = $ln; last = $ln; title = $Matches[1] }; [void]$chunk.Add($cur); continue }
        if ($l -match '^```diagram') { $in = $true; continue }
        if ($l -match '^```' -and $in) { $in = $false; continue }
        if ($null -ne $cur) { $cur.last = $ln }
        if (-not $in -or $null -eq $cur) { continue }
        $body = ($l -replace '^\s+', '')
        if ($body -match '^direction') { continue }
        $lab = ''; if ($body -match '^(.*?->\s*[^:]+?):\s*(.*)$') { $body = $Matches[1] }
        $parts = @($body -split '\s*->\s*' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        for ($q = 0; $q -lt $parts.Count - 1; $q++) { Add-E $cur.edges $parts[$q] $parts[$q + 1] }
    }
    $pptx = Join-Path $OutDir ([IO.Path]::GetFileNameWithoutExtension($Deck) + '.pptx')
    $out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $tool -Path $Deck -OutFile $pptx 2>&1 | ForEach-Object { "$_" }
    $out | Where-Object { $_ -match '^(WARN|RESULT)' } | ForEach-Object { Write-Host "  tool: $_" }
    $slides = Read-Slides $pptx; $fail = 0
    foreach ($k in ($slides.Keys | Sort-Object)) {
        $ns = Get-Ns $slides[$k]; $t = $slides[$k].SelectSingleNode("//p:sp[.//p:ph[@type='title']]//a:t", $ns)
        if ($null -eq $t) { continue }
        $dg = @($chunk | Where-Object { $_.title -eq $t.InnerText -and $_.edges.Count -gt 0 }); if ($dg.Count -eq 0) { continue }
        $bad = Test-Slide $slides[$k] $dg[0]
        if ($bad.Count) { $fail++; Write-Host "slide ${k}: $(@($bad | Select-Object -Unique) -join '; ')" } else { Write-Host "slide ${k}: clean" }
    }
    if ($fail) { exit 1 } else { exit 0 }
}

# ---------------------------------------------------------------- run
$perDeck = 12
$diagrams = New-Object System.Collections.ArrayList
for ($i = 0; $i -lt $Count; $i++) { [void]$diagrams.Add((New-Diagram)) }
$silent = 0; $warned = 0; $clean = 0; $report = New-Object System.Collections.ArrayList
for ($d0 = 0; $d0 -lt $diagrams.Count; $d0 += $perDeck) {
    $chunk = @($diagrams[$d0..([Math]::Min($diagrams.Count, $d0 + $perDeck) - 1)])
    $lines = New-Object System.Collections.ArrayList; $slideLines = @{}
    [void]$lines.Add("# fuzz seed $Seed part $($d0 / $perDeck)"); [void]$lines.Add('')
    $sn = 1
    foreach ($dg in $chunk) {
        $sn++; $first = $lines.Count + 1
        [void]$lines.Add("## D$($d0 + $sn - 1) $($dg.kind)"); [void]$lines.Add('```' + $dg.fence)
        foreach ($l in $dg.lines) { [void]$lines.Add($l) }
        [void]$lines.Add('```'); [void]$lines.Add('')
        $dg['slide'] = $sn; $dg['first'] = $first; $dg['last'] = $lines.Count
    }
    $deck = Join-Path $OutDir ("fuzz-$Seed-$($d0 / $perDeck).md"); $pptx = [IO.Path]::ChangeExtension($deck, '.pptx')
    [IO.File]::WriteAllText($deck, ($lines -join "`n"), $utf8)
    $out = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $tool -Path $deck -OutFile $pptx 2>&1 | ForEach-Object { "$_" }
    if ($LASTEXITCODE -ne 0) { [void]$report.Add("TOOL FAILED on $deck"); $silent++; continue }
    # a warning belongs to the diagram whose deck lines hold its line number
    $warnedDg = @{}
    foreach ($w in ($out | Where-Object { $_ -match '^WARN line (\d+)' })) {
        $ln = [int]($w -replace '^WARN line (\d+).*$', '$1')
        foreach ($dg in $chunk) { if ($ln -ge $dg.first -and $ln -le $dg.last) { $warnedDg[[int]$dg.slide] = 1 } }
    }
    # a split slide moves the slide numbers on: map by title instead
    $slides = Read-Slides $pptx
    $byTitle = @{}
    foreach ($k in $slides.Keys) {
        $ns = Get-Ns $slides[$k]; $t = $slides[$k].SelectSingleNode("//p:sp[.//p:ph[@type='title']]//a:t", $ns)
        if ($null -ne $t -and $t.InnerText -match '^D(\d+) ') { $byTitle[[int]$Matches[1]] = $k }
    }
    foreach ($dg in $chunk) {
        $no = $d0 + $dg.slide - 1
        if (-not $byTitle.ContainsKey($no)) { [void]$report.Add("SILENT  $([IO.Path]::GetFileName($deck)) D$no $($dg.kind): slide not found"); $silent++; continue }
        $k = $byTitle[$no]
        $bad = Test-Slide $slides[$k] $dg
        $isWarned = $warnedDg.ContainsKey([int]$dg.slide)
        if ($bad.Count -eq 0) { $clean++; continue }
        if ($isWarned) { $warned++; if ($ShowAll) { [void]$report.Add("warned  D$no $($dg.kind): " + ($bad -join '; ')) }; continue }
        $silent++
        [void]$report.Add("SILENT  $([IO.Path]::GetFileName($deck)) slide $k D$no $($dg.kind): " + (@($bad | Select-Object -Unique) -join '; '))
    }
}
foreach ($r in $report) { Write-Host $r }
Write-Host ("FUZZ seed={0} diagrams={1} clean={2} warned={3} silent={4} out={5}" -f $Seed, $diagrams.Count, $clean, $warned, $silent, $OutDir)
if ($silent -gt 0) { exit 1 } else { exit 0 }
