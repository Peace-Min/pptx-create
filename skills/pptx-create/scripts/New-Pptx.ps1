#requires -Version 5.1
<#
.SYNOPSIS
    Builds an editable PowerPoint file (.pptx) from a content-only deck file (.md or .json).

.DESCRIPTION
    The deck file says WHAT goes on each slide (title, lists, tables, cards, pictures, a
    diagram, speaker notes). This tool decides WHERE it goes: it picks the layout, sizes the
    text, and splits a slide that is too full. No browser, no Office, no install: only Windows
    PowerShell 5.1 and the .NET Framework that ships with Windows.

    The result uses real PowerPoint structures: a title placeholder, ONE body placeholder that
    holds the whole list with bullet levels, real tables, shapes, connectors glued to the boxes
    they join, embedded pictures and speaker notes.

    Keep this file ASCII-only. Windows PowerShell 5.1 reads a script without a byte order mark
    as ANSI, so any non-ASCII character here would break the script on a Korean PC.

.PARAMETER Path     Deck file: .md / .markdown / .txt (Markdown deck) or .json (deck model).
.PARAMETER OutFile  Target .pptx. Default: next to the deck file, same name.
.PARAMETER Accent   Accent color as RRGGBB. Overrides "accent:" in the deck file.
.PARAMETER Font     Font family. Overrides "font:" in the deck file. Default: Malgun Gothic.
.PARAMETER Check    Report the slides and warnings without writing a file.
.PARAMETER Template A company template: a .zip holding one .pptx/.potx (read in memory, never
                    unpacked to disk), a .pptx/.potx, or a name looked up in the template folder
                    ($env:PPTX_TEMPLATES, else %USERPROFILE%\pptx-templates).
.PARAMETER ListTemplates  List templates with suggested layouts.
.PARAMETER InspectTemplate  Show numbered layouts without writing a file.
.PARAMETER RegisterTemplate  Save a user-approved role map, or 'suggested' after review.
.PARAMETER TemplateHash  Reject registration if the inspected presentation has changed.

.OUTPUTS
    Exit code 0 and a last line "RESULT: OK ..." on success.
    Exit code 3 bad input, 5 could not write, 6 template not found or not readable (no file is
    written), 1 unexpected; last line "RESULT: FAIL code=N".
#>
param(
    [Parameter(Position = 0)][string]$Path,
    [string]$OutFile,
    [string]$Accent,
    [string]$Font,
    [string]$Template,
    [switch]$ListTemplates,
    [switch]$InspectTemplate,
    [string]$RegisterTemplate,
    [string]$TemplateHash,
    [switch]$Check
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object Text.UTF8Encoding($false) } catch { }

$script:Warnings = New-Object System.Collections.Generic.List[string]
$script:PageNo = 0
function Add-Warning([int]$Line, [string]$Text) {
    $where = ''
    if ($Line -gt 0) { $where += "line $Line " }
    if ($script:PageNo -gt 0) { $where += "slide $($script:PageNo) " }
    $msg = ($where.Trim() + ': ' + $Text).TrimStart(':', ' ')
    $script:Warnings.Add($msg)
    Write-Host "WARN $msg"
}
function Stop-Run([int]$Code, [string]$Text) {
    Write-Host "ERROR: $Text"
    Write-Host "RESULT: FAIL code=$Code"
    exit $Code
}
trap {
    $where = ''
    if ($_.InvocationInfo) { $where = " (script line $($_.InvocationInfo.ScriptLineNumber))" }
    Stop-Run 1 ("Unexpected failure: " + $_.Exception.Message + $where)
}

# ------------------------------------------------------------------------------------------
# 0. templates: a company template kept as a .zip (or a .pptx / .potx), read in memory
# ------------------------------------------------------------------------------------------
# The original .pptx of a company template gets the company DRM on disk, so templates are
# kept zipped and read straight from the zip: nothing of the template is written to disk.
# A template that cannot be found or read ends the run with exit code 6 and no file: a deck
# asked for in a template never comes out in the default look without anyone noticing.
$TPL_NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$TPL_SKIP = @('slide', 'notesSlide', 'notesMaster', 'handoutMaster', 'presProps', 'viewProps', 'tableStyles', 'commentAuthors')
function Get-TemplateFolder {
    if ($env:PPTX_TEMPLATES) { return $env:PPTX_TEMPLATES }
    return (Join-Path $env:USERPROFILE 'pptx-templates')
}
function Get-TemplateKey([string]$s) {
    # only a template extension is cut, so 'Corp 2026.1' keeps its '.1'
    $s = $s -replace '\.(zip|pptx|potx)$', ''
    return ($s.ToLowerInvariant() -replace '[\s_\-\.]', '')
}
function Get-TemplateFiles {
    $dir = Get-TemplateFolder
    if (-not (Test-Path -LiteralPath $dir -PathType Container)) { return @() }
    return @(Get-ChildItem -LiteralPath $dir -File | Where-Object { $_.Extension.ToLowerInvariant() -in @('.zip', '.pptx', '.potx') -and $_.Name -notlike '~$*' } | Sort-Object Name)
}
function Test-MadeByTool([string]$File) {
    # decks this tool wrote carry its notes theme (template mode) or its own theme name
    if ([IO.Path]::GetExtension($File).ToLowerInvariant() -ne '.pptx') { return $false }
    try {
        Add-Type -AssemblyName WindowsBase
        $pk = [System.IO.Packaging.Package]::Open($File, [IO.FileMode]::Open, [IO.FileAccess]::Read)
        try { if ($pk.PackageProperties.Identifier -eq 'pptx-create') { return $true } } finally { $pk.Close() }
    } catch { }
    try {
        Add-Type -AssemblyName System.IO.Compression
        $fs = [IO.File]::OpenRead($File)
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
            if ($null -ne $zip.GetEntry('ppt/theme/pptxc-notes-theme.xml')) { return $true }
            $e = $zip.GetEntry('ppt/theme/theme1.xml')
            if ($null -eq $e) { return $false }
            $sr = New-Object IO.StreamReader($e.Open())
            try { $head = $sr.ReadToEnd() } finally { $sr.Dispose() }
            return ($head -match '<a:theme [^>]*name="pptx-create"')
        } finally { $fs.Dispose() }
    } catch { return $false }
}
function Resolve-Template([string]$Spec) {
    $s = $Spec.Trim().Trim('"').Trim()
    $dir = Get-TemplateFolder
    $files = @(Get-TemplateFiles)
    $names = $(if ($files.Count) { ($files | ForEach-Object { $_.Name }) -join ', ' } else { '(none)' })
    if (-not $s) { Stop-Run 6 "No template name was given (-Template is empty). Templates in ${dir}: $names" }
    if (Test-Path -LiteralPath $s -PathType Leaf) { return (Resolve-Path -LiteralPath $s).ProviderPath }
    if ($s -match '[\\/]') {
        Stop-Run 6 "Template file not found: $s. Templates in ${dir}: $names"
    }
    $byName = @($files | Where-Object { $_.Name -eq [IO.Path]::GetFileName($s) })
    if ($byName.Count -eq 1) { return $byName[0].FullName }
    $key = Get-TemplateKey ([IO.Path]::GetFileName($s))
    if (-not $key) { Stop-Run 6 "No template name was given. Templates in ${dir}: $names" }
    $exact = @($files | Where-Object { (Get-TemplateKey $_.Name) -eq $key })
    if ($exact.Count -eq 1) { return $exact[0].FullName }
    # a deck this tool wrote and saved in the folder is not picked by part of a name
    $part = @($files | Where-Object { (Get-TemplateKey $_.Name).Contains($key) -and -not (Test-MadeByTool $_.FullName) })
    if ($exact.Count -eq 0 -and $part.Count -eq 1) { return $part[0].FullName }
    if (-not $files.Count) { Stop-Run 6 "Template '$s' not found: the template folder $dir holds no .zip, .pptx or .potx file. Put the template there (zipped), or give its full path." }
    $cand = @($(if ($exact.Count -gt 1) { $exact } elseif ($part.Count -gt 1) { $part }))
    if ($cand.Count -gt 1) { Stop-Run 6 "Template '$s' matches more than one template: $(($cand | ForEach-Object { $_.Name }) -join ', '). Ask the user which one, then give its file name with the extension (e.g. $($cand[0].Name)) or its full path." }
    Stop-Run 6 "Template '$s' not found in ${dir}. Templates there: $names. Ask the user which one to use."
}
function Read-TemplateBytes([string]$File) {
    # the template .pptx / .potx as bytes, from the zip when it is one
    $e = [IO.Path]::GetExtension($File).ToLowerInvariant()
    if ($e -in @('.pptx', '.potx')) { return @{ bytes = [IO.File]::ReadAllBytes($File); inner = [IO.Path]::GetFileName($File) } }
    if ($e -ne '.zip') { throw "A template must be a .zip, .pptx or .potx file: $File" }
    Add-Type -AssemblyName System.IO.Compression
    $fs = [IO.File]::OpenRead($File)
    try {
        try { $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read) }
        catch { throw "The template zip could not be opened: $File ($($_.Exception.Message))" }
        # Office lock files (~$name.pptx) and Mac folder junk are not templates
        $hits = @($zip.Entries | Where-Object { $_.FullName -notmatch '(^|/)__MACOSX/' -and $_.Name -notmatch '^\._' -and $_.Name -notlike '~$*' -and $_.Name -match '\.(pptx|potx)$' })
        if ($hits.Count -eq 0) { throw "The template zip holds no .pptx or .potx file: $File" }
        if ($hits.Count -gt 1) { throw "The template zip holds more than one presentation ($(($hits | ForEach-Object { $_.FullName }) -join ', ')). Keep one template per zip: $File" }
        $ms = New-Object IO.MemoryStream
        $st = $hits[0].Open()
        try { $st.CopyTo($ms) } finally { $st.Dispose() }
        return @{ bytes = $ms.ToArray(); inner = $hits[0].FullName }
    } finally { $fs.Dispose() }
}
function Get-TplXml($Part) {
    $xd = New-Object Xml.XmlDocument
    $st = $Part.GetStream([IO.FileMode]::Open, [IO.FileAccess]::Read)
    try { $xd.Load($st) } finally { $st.Dispose() }
    return $xd
}
function Get-TplNs($Xd) {
    $ns = New-Object Xml.XmlNamespaceManager($Xd.NameTable)
    $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main')
    $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
    $ns.AddNamespace('r', $TPL_NS_R)
    return , $ns
}
function Get-TplPhs($Xd) {
    # the placeholders of a master, layout or slide: type, idx, the attributes to copy, the box if it has one, its text
    $ns = Get-TplNs $Xd
    $out = New-Object System.Collections.ArrayList
    foreach ($sp in $Xd.SelectNodes('//p:cSld/p:spTree/p:sp[p:nvSpPr/p:nvPr/p:ph]', $ns)) {
        $ph = $sp.SelectSingleNode('p:nvSpPr/p:nvPr/p:ph', $ns)
        $type = $(if ($ph.HasAttribute('type')) { $ph.GetAttribute('type') } else { 'obj' })
        $idx = $(if ($ph.HasAttribute('idx')) { [long]$ph.GetAttribute('idx') } else { 0 })
        $attr = ''
        foreach ($an in @('type', 'orient', 'sz', 'idx')) { if ($an -eq 'idx' -and $idx -eq 0 -and $type -in @('title','ctrTitle')) { continue }; if ($ph.HasAttribute($an)) { $attr += " $an=`"$($ph.GetAttribute($an))`"" } }
        $box = $null
        $off = $sp.SelectSingleNode('p:spPr/a:xfrm/a:off', $ns); $ext = $sp.SelectSingleNode('p:spPr/a:xfrm/a:ext', $ns)
        if ($null -ne $off -and $null -ne $ext) { $box = @{ x = [double]$off.GetAttribute('x') / 12700; y = [double]$off.GetAttribute('y') / 12700; w = [double]$ext.GetAttribute('cx') / 12700; h = [double]$ext.GetAttribute('cy') / 12700 } }
        $fld = $sp.SelectSingleNode('.//a:fld', $ns)
        $txt = (@($sp.SelectNodes('.//a:t', $ns) | ForEach-Object { $_.InnerText }) -join '').Trim()
        [void]$out.Add(@{ type = $type; idx = $idx; attr = $attr.Trim(); box = $box; text = $txt; fld = $(if ($null -ne $fld) { $fld.GetAttribute('type') } else { '' }) })
    }
    return , $out
}
function Get-TplRole([string]$Type) {
    # 'title', 'content' (body text the tool fills), 'sub' (a cover subtitle), 'foot', or ''
    if ($Type -in @('title', 'ctrTitle')) { return 'title' }
    if ($Type -in @('body', 'obj')) { return 'content' }
    if ($Type -eq 'subTitle') { return 'sub' }
    if ($Type -in @('dt', 'ftr', 'sldNum')) { return 'foot' }
    return ''
}
function Get-TplArea($Ph) { if ($null -eq $Ph -or $null -eq $Ph['box']) { return 0.0 }; return [double]$Ph['box']['w'] * [double]$Ph['box']['h'] }
function Get-TplSize($Xd, [string]$Path) {
    # the size (pt) of the level-1 text of a text style, or 0
    $ns = Get-TplNs $Xd
    $n = $Xd.SelectSingleNode($Path, $ns)
    if ($null -ne $n -and $n.HasAttribute('sz')) { return [double]$n.GetAttribute('sz') / 100 }
    return 0.0
}
function Get-TplLnSpc($Xd, [string]$Path) {
    # the line spacing (1.0 = single) of a level-1 paragraph style, or 0 when it is not given in percent
    $ns = Get-TplNs $Xd
    $n = $Xd.SelectSingleNode($Path + '/a:lnSpc/a:spcPct', $ns)
    if ($null -ne $n -and $n.HasAttribute('val')) { return [double]$n.GetAttribute('val') / 100000 }
    return 0.0
}
function Get-TplLnPts($Xd, [string]$Path) {
    # a fixed line spacing in points (Format Paragraph, line spacing "Exactly"), or 0
    $ns = Get-TplNs $Xd
    $n = $Xd.SelectSingleNode($Path + '/a:lnSpc/a:spcPts', $ns)
    if ($null -ne $n -and $n.HasAttribute('val')) { return [double]$n.GetAttribute('val') / 100 }
    return 0.0
}
function Get-HexLum([string]$v) {
    if ($v -notmatch '^[0-9A-Fa-f]{6}$') { return -1.0 }
    $r = [Convert]::ToInt32($v.Substring(0, 2), 16); $g = [Convert]::ToInt32($v.Substring(2, 2), 16); $b = [Convert]::ToInt32($v.Substring(4, 2), 16)
    return (0.299 * $r + 0.587 * $g + 0.114 * $b) / 255
}
function Get-PictureLum([byte[]]$Bytes) {
    # the mean brightness of a background picture (0 dark .. 1 light), or -1 when it cannot be read
    try {
        Add-Type -AssemblyName System.Drawing
        $img = [System.Drawing.Image]::FromStream((New-Object IO.MemoryStream(, $Bytes)))
        try {
            $bm = New-Object System.Drawing.Bitmap($img, 24, 24)
            $sum = 0.0
            for ($y = 0; $y -lt 24; $y++) { for ($x = 0; $x -lt 24; $x++) { $c = $bm.GetPixel($x, $y); $sum += (0.299 * $c.R + 0.587 * $c.G + 0.114 * $c.B) / 255 } }
            $bm.Dispose()
            return $sum / 576
        } finally { $img.Dispose() }
    } catch { return -1.0 }
}
function Get-TplColorLum($Color, $Map, $Palette, [double]$Placeholder = -1) {
    if ($null -eq $Color) { return -1.0 }
    $v = $Color.GetAttribute('val')
    if ($Color.LocalName -eq 'schemeClr') {
        if ($Map.ContainsKey($v)) { $v = $Map[$v] }
        if ($v -eq 'phClr') { $lum = $Placeholder }
        elseif ($Palette.ContainsKey($v)) { $lum = $Palette[$v] }
        else { return -1.0 }
    } elseif ($Color.LocalName -eq 'sysClr') { $lum = Get-HexLum $Color.GetAttribute('lastClr') }
    elseif ($Color.LocalName -eq 'srgbClr') { $lum = Get-HexLum $v }
    else { return -1.0 }
    if ($lum -lt 0) { return -1.0 }
    # Approximate lightness transforms in document order for the contrast warning.
    foreach ($op in $Color.SelectNodes('*[@val]')) {
        if ($op.GetAttribute('val') -notmatch '^-?[0-9]+$') { continue }
        $k = [double]$op.GetAttribute('val') / 100000
        switch ($op.LocalName) {
            'lumMod' { $lum *= $k }
            'lumOff' { $lum += $k }
            'shade' { $lum *= $k }
            'tint' { $lum = 1 - (1 - $lum) * $k }
        }
        $lum = [Math]::Min(1.0, [Math]::Max(0.0, $lum))
    }
    return $lum
}
function Get-TplRelatedPart($Pkg, $Part, $Type) {
    foreach ($rel in $Part.GetRelationshipsByType("$TPL_NS_R/$Type")) {
        if ($rel.TargetMode -eq [System.IO.Packaging.TargetMode]::Internal) {
            return $Pkg.GetPart([System.IO.Packaging.PackUriHelper]::ResolvePartUri($Part.Uri, $rel.TargetUri))
        }
    }
}
function Test-TplDark($Xd, $PartUri, $Pkg) {
    $ns = Get-TplNs $Xd
    $part = $(if ($PartUri -is [Uri]) { $Pkg.GetPart($PartUri) } else { $PartUri })
    $master = $part
    $mx = $Xd
    $bg = $Xd.SelectSingleNode('/*/p:cSld/p:bg', $ns)
    if ($Xd.DocumentElement.LocalName -eq 'sldLayout') {
        $master = Get-TplRelatedPart $Pkg $part 'slideMaster'
        if ($null -ne $master) {
            $mx = Get-TplXml $master
            if ($null -eq $bg) {
                $bg = $mx.SelectSingleNode('/*/p:cSld/p:bg', $ns)
                $part = $master
            }
        }
    }
    $map = @{ bg1='lt1'; bg2='lt2'; tx1='dk1'; tx2='dk2' }
    $palette = @{ dk1=0.0; dk2=0.2; lt1=1.0; lt2=0.9 }
    $theme = $null
    if ($null -ne $master) {
        $themePart = Get-TplRelatedPart $Pkg $master 'theme'
        if ($null -ne $themePart) {
            $theme = Get-TplXml $themePart
            foreach ($slot in $theme.SelectNodes('//a:themeElements/a:clrScheme/*', $ns)) {
                $value = Get-TplColorLum $slot.SelectSingleNode('*') $map $palette
                if ($value -ge 0) { $palette[$slot.LocalName] = $value }
            }
        }
    }
    foreach ($cm in @($mx.SelectSingleNode('/*/p:clrMap', $ns), $Xd.SelectSingleNode('/*/p:clrMapOvr/a:overrideClrMapping', $ns))) {
        if ($null -ne $cm) { foreach ($a in $cm.Attributes) { $map[$a.LocalName] = $a.Value } }
    }
    if ($null -ne $bg) {
        $fill = $bg.SelectSingleNode('p:bgPr/*[1]', $ns)
        $ref = $bg.SelectSingleNode('p:bgRef', $ns)
        $ph = -1.0
        if ($null -ne $ref) {
            $ph = Get-TplColorLum $ref.SelectSingleNode('*') $map $palette
            if ($null -ne $theme) {
                $idx = [long]$ref.GetAttribute('idx')
                $list = 'fillStyleLst'
                if ($idx -gt 1000) { $list = 'bgFillStyleLst'; $idx -= 1000 }
                $fill = $theme.SelectSingleNode("//a:fmtScheme/a:$list/*[$idx]", $ns)
                $part = $themePart
            }
        }
        if ($null -ne $fill) {
            if ($fill.LocalName -eq 'blipFill') {
                try {
                    $blip = $fill.SelectSingleNode('a:blip', $ns)
                    $rel = $part.GetRelationship($blip.GetAttribute('embed', $TPL_NS_R))
                    $ip = $Pkg.GetPart([System.IO.Packaging.PackUriHelper]::ResolvePartUri($part.Uri, $rel.TargetUri))
                    $bs = New-Object IO.MemoryStream
                    $st = $ip.GetStream([IO.FileMode]::Open, [IO.FileAccess]::Read)
                    try { $st.CopyTo($bs); $lum = Get-PictureLum $bs.ToArray() } finally { $st.Dispose(); $bs.Dispose() }
                    if ($lum -ge 0) { return ($lum -lt 0.4) }
                } catch { }
            }
            $sum = 0.0; $count = 0
            foreach ($color in $fill.SelectNodes('self::a:solidFill/* | a:gsLst/a:gs/*', $ns)) {
                $lum = Get-TplColorLum $color $map $palette $ph
                if ($lum -ge 0) { $sum += $lum; $count++ }
            }
            if ($count) { return ($sum / $count -lt 0.4) }
        }
        if ($ph -ge 0) { return ($ph -lt 0.4) }
    }
    # A bright title can sit on a separate header bar. Only use body text as fallback.
    $body = $mx.SelectSingleNode('/p:sldMaster/p:txStyles/p:bodyStyle/a:lvl1pPr/a:defRPr/a:solidFill/*', $ns)
    return ((Get-TplColorLum $body $map $palette) -gt 0.8 -or $palette[$map['bg1']] -lt 0.4)
}
function Repair-TplRefs([byte[]]$Bytes, $KeptIds) {
    # a link to a slide of the template is dropped with the slide; its r:id in the XML must not dangle
    $xd = New-Object Xml.XmlDocument; $xd.PreserveWhitespace = $true
    $xd.Load((New-Object IO.MemoryStream(, $Bytes)))
    $changed = $false
    foreach ($at in @($xd.SelectNodes('//@*'))) {
        if ($at.NamespaceURI -ne $TPL_NS_R -or -not $at.Value -or $KeptIds.ContainsKey($at.Value)) { continue }
        $own = $at.OwnerElement
        # the shape stays, only its link (or the dangling picture reference) goes
        [void]$own.ParentNode.RemoveChild($own); $changed = $true
    }
    if (-not $changed) { return $Bytes }
    $out = New-Object IO.MemoryStream
    $xd.Save($out)
    return $out.ToArray()
}
function Read-Template([string]$File, [bool]$UseRegistration = $false) {
    Add-Type -AssemblyName WindowsBase
    $raw = Read-TemplateBytes $File
    $ms = New-Object IO.MemoryStream(, [byte[]]$raw['bytes'])
    try { $tp = [System.IO.Packaging.Package]::Open($ms, [IO.FileMode]::Open, [IO.FileAccess]::Read) }
    catch { throw "The template '$($raw['inner'])' could not be read as a presentation: it may be damaged, or locked by a security program (DRM). Zip the original before it is locked, or save it again in PowerPoint: $File" }
    try {
        $t = @{ file = $File; name = [IO.Path]::GetFileNameWithoutExtension($File); inner = $raw['inner']; parts = [ordered]@{}; masters = (New-Object System.Collections.ArrayList); layouts = (New-Object System.Collections.ArrayList); pick = @{}; foot = @{}; lnSpc = 1.0; dark = $false }
        $root = @($tp.GetRelationshipsByType("$TPL_NS_R/officeDocument"))
        if (-not $root.Count) {
            if (@($tp.GetRelationshipsByType('http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument')).Count) { throw "The template '$($raw['inner'])' is saved as Strict Open XML, which this tool does not read. Open it in PowerPoint and save it again as a normal PowerPoint presentation (.pptx): $File" }
            throw "The template '$($raw['inner'])' is not a PowerPoint presentation (it has no presentation part): $File"
        }
        $presUri = [System.IO.Packaging.PackUriHelper]::ResolvePartUri((New-Object Uri('/', [UriKind]::Relative)), $root[0].TargetUri)
        $presPart = $tp.GetPart($presUri)
        $px = Get-TplXml $presPart; $pns = Get-TplNs $px
        $sz = $px.SelectSingleNode('/p:presentation/p:sldSz', $pns)
        $t['sw'] = $(if ($null -ne $sz) { [double]$sz.GetAttribute('cx') / 12700 } else { 960.0 })
        $t['sh'] = $(if ($null -ne $sz) { [double]$sz.GetAttribute('cy') / 12700 } else { 540.0 })
        $dts = $px.SelectSingleNode('/p:presentation/p:defaultTextStyle', $pns)
        $t['dts'] = $(if ($null -ne $dts) { $dts.OuterXml } else { '' })
        $queue = New-Object System.Collections.Queue
        foreach ($mid in $px.SelectNodes('/p:presentation/p:sldMasterIdLst/p:sldMasterId', $pns)) {
            $rid = $mid.GetAttribute('id', $TPL_NS_R)
            $rel = $presPart.GetRelationship($rid)
            $u = [System.IO.Packaging.PackUriHelper]::ResolvePartUri($presUri, $rel.TargetUri)
            [void]$t['masters'].Add(@{ uri = $u.OriginalString; id = $mid.GetAttribute('id') })
            $queue.Enqueue($u)
        }
        if (-not $t['masters'].Count) { throw "The template '$($raw['inner'])' has no slide master: $File" }
        # the template's example slides say which master is the company design and which
        # footer placeholders (classification, page number) are switched on
        $useCount = @{}; $slideFoot = @{}
        foreach ($sid in $px.SelectNodes('/p:presentation/p:sldIdLst/p:sldId', $pns)) {
            try {
                $sr = $presPart.GetRelationship($sid.GetAttribute('id', $TPL_NS_R))
                $su = [System.IO.Packaging.PackUriHelper]::ResolvePartUri($presUri, $sr.TargetUri)
                $spart = $tp.GetPart($su)
                foreach ($ph in (Get-TplPhs (Get-TplXml $spart))) {
                    if ((Get-TplRole $ph['type']) -eq 'foot' -and -not $slideFoot.ContainsKey($ph['type'])) { $slideFoot[$ph['type']] = $(if ($ph['type'] -eq 'dt') { '' } else { $ph['text'] }) }
                }
                foreach ($lr in $spart.GetRelationshipsByType("$TPL_NS_R/slideLayout")) {
                    $lpart = $tp.GetPart([System.IO.Packaging.PackUriHelper]::ResolvePartUri($su, $lr.TargetUri))
                    foreach ($mr in $lpart.GetRelationshipsByType("$TPL_NS_R/slideMaster")) {
                        $mu = ([System.IO.Packaging.PackUriHelper]::ResolvePartUri($lpart.Uri, $mr.TargetUri)).OriginalString
                        $useCount[$mu] = 1 + $(if ($useCount.ContainsKey($mu)) { $useCount[$mu] } else { 0 })
                    }
                }
            } catch { }
        }
        $t['used'] = $useCount
        $t['master'] = [string]$t['masters'][0]['uri']
        $best = 0
        foreach ($m in $t['masters']) { $c = $(if ($useCount.ContainsKey($m['uri'])) { $useCount[$m['uri']] } else { 0 }); if ($c -gt $best) { $best = $c; $t['master'] = [string]$m['uri'] } }
        if ($best -eq 0 -and $t['masters'].Count -gt 1) {
            # no example slides: the master with the company design (own theme name, background,
            # logo or other drawings) beats a leftover Office master
            $top = -1
            foreach ($m in $t['masters']) {
                $mp = $tp.GetPart((New-Object Uri($m['uri'], [UriKind]::Relative)))
                $mx = Get-TplXml $mp; $mns = Get-TplNs $mx
                $sc = 0
                if ($null -ne $mx.SelectSingleNode('/p:sldMaster/p:cSld/p:bg/p:bgPr', $mns)) { $sc += 2 }
                $sc += @($mx.SelectNodes('/p:sldMaster/p:cSld/p:spTree/p:pic | /p:sldMaster/p:cSld/p:spTree/p:sp[not(p:nvSpPr/p:nvPr/p:ph)]', $mns)).Count
                foreach ($r in $mp.GetRelationshipsByType("$TPL_NS_R/theme")) {
                    $th = Get-TplXml ($tp.GetPart([System.IO.Packaging.PackUriHelper]::ResolvePartUri($mp.Uri, $r.TargetUri)))
                    if ($th.DocumentElement.GetAttribute('name') -notmatch '^(Office|$)') { $sc += 2 }
                }
                if ($sc -gt $top) { $top = $sc; $t['master'] = [string]$m['uri'] }
            }
        }
        # fonts embedded in the template go with it, or PCs without them show another font
        $t['fonts'] = New-Object System.Collections.ArrayList; $t['fontLst'] = ''
        $efl = $px.SelectSingleNode('/p:presentation/p:embeddedFontLst', $pns)
        if ($null -ne $efl) {
            $k = 0
            foreach ($at in @($efl.SelectNodes('.//@*'))) {
                if ($at.NamespaceURI -ne $TPL_NS_R) { continue }
                try {
                    $fr = $presPart.GetRelationship($at.Value)
                    $fu = [System.IO.Packaging.PackUriHelper]::ResolvePartUri($presUri, $fr.TargetUri)
                    $fp = $tp.GetPart($fu)
                    $fs = New-Object IO.MemoryStream; $st = $fp.GetStream([IO.FileMode]::Open, [IO.FileAccess]::Read)
                    try { $st.CopyTo($fs) } finally { $st.Dispose() }
                    $k++; $nid = "rIdFont$k"
                    [void]$t['fonts'].Add(@{ uri = $fu.OriginalString; ct = $fp.ContentType; bytes = $fs.ToArray(); id = $nid; type = $fr.RelationshipType })
                    $at.Value = $nid
                } catch { [void]$at.OwnerElement.ParentNode.RemoveChild($at.OwnerElement) }
            }
            if ($t['fonts'].Count) { $t['fontLst'] = $efl.OuterXml }
        }
        # every part the masters lead to (layouts, themes, pictures), but no slide of the template
        while ($queue.Count) {
            $u = $queue.Dequeue()
            if ($t['parts'].Contains($u.OriginalString) -or -not $tp.PartExists($u)) { continue }
            $part = $tp.GetPart($u)
            $bs = New-Object IO.MemoryStream
            $st = $part.GetStream([IO.FileMode]::Open, [IO.FileAccess]::Read)
            try { $st.CopyTo($bs) } finally { $st.Dispose() }
            $rels = New-Object System.Collections.ArrayList
            $kept = @{}; $dropped = $false
            foreach ($r in $part.GetRelationships()) {
                $kind = ($r.RelationshipType -split '/')[-1]
                if ($kind -in $TPL_SKIP) { $dropped = $true; continue }
                [void]$rels.Add(@{ id = $r.Id; type = $r.RelationshipType; target = $r.TargetUri; mode = $r.TargetMode })
                $kept[$r.Id] = 1
                if ($r.TargetMode -eq [System.IO.Packaging.TargetMode]::Internal) { $queue.Enqueue([System.IO.Packaging.PackUriHelper]::ResolvePartUri($u, $r.TargetUri)) }
            }
            $bytes = $bs.ToArray()
            if ($dropped -and $part.ContentType -like '*xml') { $bytes = Repair-TplRefs $bytes $kept }
            $t['parts'][$u.OriginalString] = @{ ct = $part.ContentType; bytes = $bytes; rels = $rels }
        }
        # the chosen master: its placeholders (a layout placeholder without its own box takes the
        # master's), title size, fonts, line spacing, footer switches and background
        $mph = @{}; $t['titleSz'] = 0.0; $t['fontLatin'] = ''; $t['fontEa'] = ''; $hf = $null
        foreach ($m in $t['masters']) {
            $mp = $tp.GetPart((New-Object Uri($m['uri'], [UriKind]::Relative)))
            $mx = Get-TplXml $mp
            $mph[$m['uri']] = Get-TplPhs $mx
        }
        foreach ($k in @($t['parts'].Keys)) {
            if ($t['parts'][$k]['ct'] -notlike '*slideLayout+xml') { continue }
            $lx = New-Object Xml.XmlDocument; $lx.Load((New-Object IO.MemoryStream(, [byte[]]$t['parts'][$k]['bytes'])))
            $lns = Get-TplNs $lx
            $root2 = $lx.DocumentElement
            $ltype = $(if ($root2.HasAttribute('type')) { $root2.GetAttribute('type') } else { 'cust' })
            $cs = $lx.SelectSingleNode('/p:sldLayout/p:cSld', $lns)
            $lname = $(if ($null -ne $cs -and $cs.HasAttribute('name')) { $cs.GetAttribute('name') } else { [IO.Path]::GetFileName($k) })
            $masterUri = ''
            foreach ($r in $t['parts'][$k]['rels']) { if ($r['type'] -like '*/slideMaster') { $masterUri = ([System.IO.Packaging.PackUriHelper]::ResolvePartUri((New-Object Uri($k, [UriKind]::Relative)), $r['target'])).OriginalString } }
            $phs = Get-TplPhs $lx
            foreach ($ph in $phs) {
                if ($null -ne $ph['box'] -or -not $mph.ContainsKey($masterUri)) { continue }
                $role = Get-TplRole $ph['type']
                $want = $(if ($role -eq 'title') { 'title' } elseif ($role -in @('content', 'sub')) { 'body' } else { $ph['type'] })
                foreach ($q in $mph[$masterUri]) { if ($q['type'] -eq $want -and $null -ne $q['box']) { $ph['box'] = $q['box']; break } }
            }
            $ctr = 0.0
            if ($ltype -eq 'title') { $ctr = Get-TplSize $lx "//p:sp[p:nvSpPr/p:nvPr/p:ph[@type='ctrTitle']]/p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr" }
            $lhf = $lx.SelectSingleNode('/p:sldLayout/p:hf', $lns)
            $lls = Get-TplLnSpc $lx "//p:sp[p:nvSpPr/p:nvPr/p:ph[not(@type) or @type='body' or @type='obj']]/p:txBody/a:lstStyle/a:lvl1pPr"
            $llp = Get-TplLnPts $lx "//p:sp[p:nvSpPr/p:nvPr/p:ph[not(@type) or @type='body' or @type='obj']]/p:txBody/a:lstStyle/a:lvl1pPr"
            [void]$t['layouts'].Add(@{ uri = $k; type = $ltype; name = $lname; phs = $phs; ctrSz = $ctr; master = $masterUri; hf = $lhf; lnSpc = $lls; lnPts = $llp; dark = (Test-TplDark $lx (New-Object Uri($k, [UriKind]::Relative)) $tp) })
        }
        Set-TplPicks $t
        if ($UseRegistration) {
            $sha = [Security.Cryptography.SHA256]::Create()
            try { $t['hash'] = [BitConverter]::ToString($sha.ComputeHash([byte[]]$raw['bytes'])).Replace('-', '') }
            finally { $sha.Dispose() }
            if ($TemplateHash -and $TemplateHash -ne $t['hash']) { throw 'The inspected template changed. Run -InspectTemplate again.' }
            if (-not $InspectTemplate -and $null -eq (Select-TplLayout $t 3) -and -not $RegisterTemplate -and
                -not @($t['layouts'] | Where-Object { try { Assert-TplBody $t $_; $true } catch { $false } }).Count) {
                throw "The template '$($t['name'])' has no layout with both a title and a content placeholder suitable for the body: $File"
            }
            Invoke-TemplateRegistration $t $InspectTemplate.IsPresent $RegisterTemplate
            if ($InspectTemplate -or $RegisterTemplate) { return $t }
        }
        # Measure with the selected body master, even if another master has more examples.
        if ($t['pick'].ContainsKey(3) -and $null -ne $t['pick'][3]) { $t['master'] = $t['pick'][3]['master'] }
        foreach ($m in $t['masters']) {
            if ($m['uri'] -ne $t['master']) { continue }
            $mp = $tp.GetPart((New-Object Uri($m['uri'], [UriKind]::Relative)))
            $mx = Get-TplXml $mp
            $mns = Get-TplNs $mx
            $t['titleSz'] = Get-TplSize $mx '/p:sldMaster/p:txStyles/p:titleStyle/a:lvl1pPr/a:defRPr'
            $ls = Get-TplLnSpc $mx '/p:sldMaster/p:txStyles/p:bodyStyle/a:lvl1pPr'
            if ($ls -gt 0) { $t['lnSpc'] = $ls }
            $t['lnPts'] = Get-TplLnPts $mx '/p:sldMaster/p:txStyles/p:bodyStyle/a:lvl1pPr'
            $hf = $mx.SelectSingleNode('/p:sldMaster/p:hf', $mns)
            $t['dark'] = Test-TplDark $mx $mp $tp
            # a font written straight into the master's body style wins over the theme font
            $dl = $mx.SelectSingleNode('/p:sldMaster/p:txStyles/p:bodyStyle/a:lvl1pPr/a:defRPr/a:latin', $mns)
            $de = $mx.SelectSingleNode('/p:sldMaster/p:txStyles/p:bodyStyle/a:lvl1pPr/a:defRPr/a:ea', $mns)
            if ($null -ne $dl -and $dl.GetAttribute('typeface') -notmatch '^\+|^$') { $t['fontLatin'] = $dl.GetAttribute('typeface') }
            if ($null -ne $de -and $de.GetAttribute('typeface') -notmatch '^\+|^$') { $t['fontEa'] = $de.GetAttribute('typeface') }
            foreach ($r in $mp.GetRelationshipsByType("$TPL_NS_R/theme")) {
                $th = Get-TplXml ($tp.GetPart([System.IO.Packaging.PackUriHelper]::ResolvePartUri($mp.Uri, $r.TargetUri)))
                $tns = Get-TplNs $th
                $lat = $th.SelectSingleNode('//a:fontScheme/a:minorFont/a:latin', $tns); $ea = $th.SelectSingleNode('//a:fontScheme/a:minorFont/a:ea', $tns)
                if (-not $t['fontLatin'] -and $null -ne $lat) { $t['fontLatin'] = $lat.GetAttribute('typeface') }
                if (-not $t['fontEa'] -and $null -ne $ea) { $t['fontEa'] = $ea.GetAttribute('typeface') }
            }
        }
        # footers: shown when the template switches them on (hf) or its example slides carry them
        foreach ($ft in @('dt', 'ftr', 'sldNum')) {
            $on = $slideFoot.ContainsKey($ft)
            if (-not $on -and $null -ne $hf) { $on = ($hf.GetAttribute($ft) -ne '0') }
            if ($on) { $t['foot'][$ft] = $(if ($slideFoot.ContainsKey($ft)) { [string]$slideFoot[$ft] } else { '' }) }
        }
        return $t
    } finally { $tp.Close(); $ms.Dispose() }
}
function Get-TplLayoutInfo($L) {
    # title, the body placeholders the tool fills (largest first), the two largest left to right
    # (for two columns), the cover subtitles, and the footers
    $titles = @($L['phs'] | Where-Object { (Get-TplRole $_['type']) -eq 'title' })
    # a vertical-text body (orient="vert", vertical layouts) never holds the tool's text
    $vert = ($L['type'] -in @('vertTx', 'vertTitleAndTx', 'vertTitleAndTxOverChart'))
    $conts = @($L['phs'] | Where-Object { (Get-TplRole $_['type']) -eq 'content' -and -not $vert -and $_['attr'] -notmatch 'orient="vert"' } | Sort-Object { - (Get-TplArea $_) }, { $_['idx'] })
    $cols = @($conts | Select-Object -First 2 | Sort-Object { if ($null -ne $_['box']) { $_['box']['x'] } else { 0 } })
    $subs = @($L['phs'] | Where-Object { (Get-TplRole $_['type']) -eq 'sub' })
    $foots = @($L['phs'] | Where-Object { (Get-TplRole $_['type']) -eq 'foot' })
    return @{ title = $(if ($titles.Count) { $titles[0] } else { $null }); contents = $conts; cols = $cols; subs = $subs; foots = $foots; main = $(if ($conts.Count) { $conts[0] } else { $null }) }
}
function Get-KoWord([int[]]$Codes) { return -join ($Codes | ForEach-Object { [char]$_ }) }
# words in layout names that say what a layout is for (Korean written as char codes: this file is ASCII)
$script:TplWords = @{
    cover   = '(?i)cover|title slide|^title$|' + (Get-KoWord @(0xD45C, 0xC9C0)) + '|' + (Get-KoWord @(0xD0C0, 0xC774, 0xD2C0))
    section = '(?i)section|divider|chapter|' + (Get-KoWord @(0xAC04, 0xC9C0)) + '|' + (Get-KoWord @(0xAD6C, 0xBD84)) + '|' + (Get-KoWord @(0xC139, 0xC158)) + '|' + (Get-KoWord @(0xCC55, 0xD130))
    closing = '(?i)closing|thank|the end|^end$|q\s*&\s*a|contact|' + (Get-KoWord @(0xB9FA, 0xC74C)) + '|' + (Get-KoWord @(0xAC10, 0xC0AC)) + '|' + (Get-KoWord @(0xB9C8, 0xBB34, 0xB9AC)) + '|' + (Get-KoWord @(0xB05D))
    toc     = '(?i)agenda|contents|table of contents|' + (Get-KoWord @(0xBAA9, 0xCC28))
}
function Test-TplSideBySide($A, $B) {
    # two body boxes next to each other (left and right), not one above the other
    if ($null -eq $A -or $null -eq $B -or $null -eq $A['box'] -or $null -eq $B['box']) { return $false }
    $a = $A['box']; $b = $B['box']
    $l = $(if ($a['x'] -le $b['x']) { $a } else { $b }); $r = $(if ($a['x'] -le $b['x']) { $b } else { $a })
    if ($r['x'] -lt $l['x'] + 0.8 * $l['w']) { return $false }
    $ov = [Math]::Min($a['y'] + $a['h'], $b['y'] + $b['h']) - [Math]::Max($a['y'], $b['y'])
    return ($ov -ge 0.5 * [Math]::Min($a['h'], $b['h']))
}
function Assert-TplBody($T, $L) {
    $i = Get-TplLayoutInfo $L
    if ($null -eq $i['title'] -or $null -eq $i['main'] -or $null -eq $i['main']['box'] -or
        $L['type'] -in @('title','secHead','blank','titleOnly') -or $L['type'] -like 'vert*' -or
        $i['title']['attr'] -match 'orient="vert"') { throw 'Select a horizontal content layout with a title and a measurable body.' }
    $b = $i['main']['box']
    if ($b['w'] -lt 200 -or $b['h'] -lt 120 -or $b['x'] -lt -0.5 -or $b['y'] -lt -0.5 -or
        ($b['x'] + $b['w']) -gt ($T['sw'] + 0.5) -or ($b['y'] + $b['h']) -gt ($T['sh'] + 0.5)) {
        throw 'The body must be on the slide and at least 200 x 120 pt. Inspect another layout.'
    }
}
function Set-TplPicks($T) {
    # the template layout for each of the tool's six slide kinds, chosen once by scoring every
    # layout: its type when the template keeps it, the words in its name, and the shape of its
    # placeholders (templates made with "Insert Layout" call every layout 'cust', in any order)
    $info = @{}; foreach ($x in $T['layouts']) { $info[$x['uri']] = Get-TplLayoutInfo $x }
    $hasContent = { param($x)
        if ($x['name'] -match $script:TplWords['toc'] -or $x['name'] -match $script:TplWords['closing']) { return $false }
        try { Assert-TplBody $T $x; return $true } catch { return $false }
    }
    $L = @($T['layouts'] | Where-Object { $_['master'] -eq $T['master'] })
    if (-not @($L | Where-Object { & $hasContent $_ }).Count) { $L = @($T['layouts']) }
    # other masters the template's slides use (a cover master beside a body master), then the rest
    $others = @($T['layouts'] | Where-Object { $_['master'] -ne $T['master'] } | Sort-Object { -[int]$T['used'].ContainsKey($_['master']) }, { $_['uri'] })
    $W = $script:TplWords
    $SlideH = [double]$T['sh']
    $isVert = { param($x) return ($x['type'] -like 'vert*' -or @($x['phs'] | Where-Object { $_['attr'] -match 'orient="vert"' }).Count -gt 0) }
    $isTwo = { param($x, [double]$Min) $i = $info[$x['uri']]; return ($i['cols'].Count -ge 2 -and (Test-TplSideBySide $i['cols'][0] $i['cols'][1]) -and (Get-TplArea $i['cols'][0]) -ge $Min -and (Get-TplArea $i['cols'][1]) -ge $Min) }
    $titleMid = { param($x) $tt = $info[$x['uri']]['title']; if ($null -eq $tt -or $null -eq $tt['box']) { return $false }; $b = $tt['box']; return (($b['y'] + $b['h'] / 2) -gt 0.3 * $SlideH) }
    $best = {
        param($Cands, [scriptblock]$Score)
        $pick = $null; $top = 0.0
        foreach ($x in $Cands) { $s = [double](& $Score $x); if ($s -gt $top) { $top = $s; $pick = $x } }
        return $pick
    }

    # content: a title and the largest body; a layout typed obj/tx or named for body text wins when
    # its body is not much smaller. Vertical-text layouts never hold the tool's text.
    $content = $null; $bestA = 0.0
    foreach ($x in $L) { if (-not (& $hasContent $x) -or (& $isVert $x)) { continue }; $a = Get-TplArea $info[$x['uri']]['main']; if ($null -eq $content -or $a -gt $bestA) { $bestA = $a; $content = $x } }
    foreach ($x in $L) {
        if (-not (& $hasContent $x) -or (& $isVert $x) -or $x['name'] -match $W['cover'] -or $x['name'] -match $W['closing']) { continue }
        if ($x['type'] -in @('obj', 'tx') -and (Get-TplArea $info[$x['uri']]['main']) -ge 0.6 * $bestA) { $content = $x; break }
    }
    $T['pick'][3] = $content
    if ($null -eq $content) { return }
    $cTitle = $info[$content['uri']]['title']
    $cTop = $(if ($null -ne $cTitle -and $null -ne $cTitle['box']) { [double]$cTitle['box']['y'] } else { 0.0 })

    # cover
    $coverScore = {
        param($x)
        $i = $info[$x['uri']]
        if ($x['uri'] -eq $content['uri'] -or $null -eq $i['title'] -or (& $isVert $x)) { return 0 }
        $s = 1.0
        if ($x['type'] -eq 'title') { $s += 20 }
        if (@($x['phs'] | Where-Object { $_['type'] -eq 'ctrTitle' }).Count) { $s += 8 }
        if ($x['name'] -match $W['cover']) { $s += 12 }
        if ($x['name'] -match $W['section']) { $s -= 6 }
        if ($x['name'] -match $W['closing'] -or $x['name'] -match $W['toc']) { $s -= 15 }
        if ($x['type'] -in @('secHead', 'titleOnly', 'blank', 'obj', 'tx', 'twoObj', 'twoTxTwoObj', 'objTx', 'picTx')) { $s -= 6 }
        if ($i['subs'].Count) { $s += 4 }
        if (& $isTwo $x 0.0) { $s -= 12 }
        if ($i['contents'].Count + $i['subs'].Count -eq 0) { $s -= 2 }
        if ((Get-TplArea $i['main']) -ge 0.5 * $bestA) { $s -= 3 }
        if (& $titleMid $x) { $s += 1 }
        return $s
    }
    $cover = & $best $L $coverScore
    if ($null -eq $cover -or (& $coverScore $cover) -lt 4) { $o = & $best $others $coverScore; if ($null -ne $o -and (& $coverScore $o) -ge 4) { $cover = $o } }
    if ($null -eq $cover) { $cover = $content }
    $T['pick'][1] = $cover
    # section divider
    $secScore = {
        param($x)
        $i = $info[$x['uri']]
        if ($x['uri'] -in @($content['uri'], $cover['uri']) -or $null -eq $i['title'] -or (& $isVert $x)) { return 0 }
        $s = 0.5
        if ($x['type'] -eq 'secHead') { $s += 20 }
        if ($x['name'] -match $W['section']) { $s += 12 }
        if ($x['name'] -match $W['cover']) { $s -= 6 }
        if ($x['name'] -match $W['closing'] -or $x['name'] -match $W['toc']) { $s -= 15 }
        if ($x['type'] -in @('title', 'titleOnly', 'blank', 'obj', 'tx', 'twoObj', 'twoTxTwoObj', 'objTx', 'picTx')) { $s -= 6 }
        if (& $isTwo $x 0.0) { $s -= 12 }
        if ((Get-TplArea $i['main']) -ge 0.5 * $bestA) { $s -= 4 }
        if (& $titleMid $x) { $s += 2 }
        return $s
    }
    $sec = & $best $L $secScore
    if ($null -eq $sec -or (& $secScore $sec) -lt 2) { $o = & $best $others $secScore; if ($null -ne $o -and (& $secScore $o) -ge 2) { $sec = $o } elseif ($null -ne $sec -and (& $secScore $sec) -lt 2) { $sec = $null } }
    if ($null -eq $sec) { $sec = $cover }
    $T['pick'][2] = $sec
    # two columns: two bodies side by side, each at least a quarter of the content body, starting
    # where the content body starts (column heading boxes above them would sit under the tool's text)
    $two = $null
    $cMain = $info[$content['uri']]['main']
    $cTopBody = $(if ($null -ne $cMain -and $null -ne $cMain['box']) { [double]$cMain['box']['y'] } else { 0.0 })
    $cands = New-Object System.Collections.ArrayList
    foreach ($x in $L) { if ($x['type'] -in @('twoObj', 'twoTxTwoObj')) { [void]$cands.Add($x) } }
    foreach ($x in $L) { if ($x['type'] -notin @('twoObj', 'twoTxTwoObj')) { [void]$cands.Add($x) } }
    foreach ($x in $cands) {
        $i = $info[$x['uri']]
        if ($null -eq $i['title'] -or (& $isVert $x) -or -not (& $isTwo $x (0.25 * $bestA))) { continue }
        $ct = [Math]::Min([double]$i['cols'][0]['box']['y'], [double]$i['cols'][1]['box']['y'])
        if ([Math]::Abs($ct - $cTopBody) -gt 15) { continue }
        $two = $x; break
    }
    $T['hasTwo'] = ($null -ne $two)
    $T['pick'][4] = $(if ($null -ne $two) { $two } else { $content })
    # title only: no body, not vertical, title where the content layout's title is
    $toScore = {
        param($x)
        $i = $info[$x['uri']]
        if ($x['uri'] -in @($cover['uri'], $sec['uri']) -or $null -eq $i['title'] -or (& $isVert $x)) { return 0 }
        if ($i['contents'].Count -or $i['subs'].Count -or @($x['phs'] | Where-Object { $_['type'] -in @('body', 'obj') }).Count) { return 0 }
        $s = 1.0
        if ($x['type'] -eq 'titleOnly') { $s += 20 }
        if ($x['name'] -match $W['closing'] -or $x['name'] -match $W['section'] -or $x['name'] -match $W['cover']) { $s -= 10 }
        $b = $i['title']['box']
        if ($null -ne $b -and [Math]::Abs([double]$b['y'] - $cTop) -le 30) { $s += 5 } elseif ($x['type'] -ne 'titleOnly') { return 0 }
        return $s
    }
    $to = & $best $L $toScore
    $T['pick'][5] = $(if ($null -ne $to) { $to } else { $content })
    $bl = $null
    foreach ($x in $L) { if ($x['type'] -eq 'blank') { $bl = $x; break } }
    if ($null -eq $bl) { foreach ($x in $L) { $i = $info[$x['uri']]; if ($null -eq $i['title'] -and $i['contents'].Count -eq 0 -and $i['subs'].Count -eq 0 -and -not (& $isVert $x) -and $x['name'] -notmatch $W['closing']) { $bl = $x; break } } }
    $T['pick'][6] = $(if ($null -ne $bl) { $bl } else { $T['pick'][5] })
}
function Select-TplLayout($T, [int]$Kind) {
    # the template layout for one of the tool's six slide kinds (see Set-TplPicks)
    if ($T['pick'].ContainsKey($Kind)) { return $T['pick'][$Kind] }
    return $null
}
function Test-FontInstalled([string]$Name) {
    if (-not $Name) { return $false }
    Add-Type -AssemblyName System.Drawing
    $fc = New-Object System.Drawing.Text.InstalledFontCollection
    try {
        foreach ($fam in $fc.Families) {
            if ($fam.Name -eq $Name) { return $true }
            # a Korean font name is found whatever the display language of Windows
            foreach ($lc in @(1033, 1042)) { try { if ($fam.GetName($lc) -eq $Name) { return $true } } catch { } }
        }
    } finally { $fc.Dispose() }
    return $false
}
function Get-TplFooterXml([int]$Kind) {
    # the template's footer placeholders (date, footer text such as a classification, slide number)
    # on a slide: PowerPoint draws a layout footer only when the slide has the same placeholder
    if ($null -eq $script:Tpl) { return '' }
    $L = Select-TplLayout $script:Tpl $Kind
    if ($null -eq $L) { return '' }
    if ($script:Tpl['foot'].Count -eq 0 -and $null -eq $L['hf']) { return '' }
    $xml = ''
    foreach ($ph in (Get-TplLayoutInfo $L)['foots']) {
        $ft = [string]$ph['type']
        # on when the template switches it on, or this layout does (a layout <p:hf/> shows all three)
        if (-not $script:Tpl['foot'].ContainsKey($ft) -and ($null -eq $L['hf'] -or $L['hf'].GetAttribute($ft) -eq '0')) { continue }
        $lhf = $L['hf']
        if ($null -ne $lhf -and $lhf.GetAttribute($ft) -eq '0') { continue }
        $text = $(if ($script:Tpl['foot'].ContainsKey($ft) -and $script:Tpl['foot'][$ft]) { [string]$script:Tpl['foot'][$ft] } else { [string]$ph['text'] })
        $guid = '{' + [Guid]::NewGuid().ToString().ToUpperInvariant() + '}'
        if ($ft -eq 'sldNum') { $run = "<a:fld id=`"$guid`" type=`"slidenum`"><a:rPr lang=`"en-US`"/><a:t>$($script:PageNo)</a:t></a:fld>" }
        elseif ($ft -eq 'dt') {
            # a date typed as plain text on the template's example slide would be months old in every
            # deck; the date is a field that shows today's date
            $fty = $(if ($ph['fld']) { [string]$ph['fld'] } else { 'datetime1' })
            $run = "<a:fld id=`"$guid`" type=`"$(X $fty)`"><a:rPr lang=`"en-US`"/><a:t>$((Get-Date).ToString('yyyy-MM-dd'))</a:t></a:fld>"
        }
        elseif ($text) { $run = "<a:r><a:rPr lang=`"ko-KR`" altLang=`"en-US`"/><a:t>$(X $text)</a:t></a:r>" }
        else { continue }
        $id = Next-Id
        $xml += "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Footer $id`"/><p:cNvSpPr><a:spLocks noGrp=`"1`"/></p:cNvSpPr><p:nvPr><p:ph $($ph['attr'])/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>$run</a:p></p:txBody></p:sp>"
    }
    return $xml
}
function Show-Templates {
    $dir = Get-TemplateFolder
    $files = @(Get-TemplateFiles)
    Write-Host "template folder: $dir$(if (-not (Test-Path -LiteralPath $dir -PathType Container)) { ' (does not exist)' })"
    $n = 0
    foreach ($f in $files) {
        $n++
        $line = "template $($n): $($f.BaseName)  file=$($f.FullName)"
        if (Test-MadeByTool $f.FullName) { $line += '  (a deck made by this tool; used only when named in full)' }
        try {
            $t = Read-Template $f.FullName
            $kinds = @($t['layouts'] | ForEach-Object { $_['type'] } | Select-Object -Unique) -join ','
            $line += ("  size={0}x{1}pt  layouts={2} ({3})" -f [Math]::Round($t['sw']), [Math]::Round($t['sh']), $t['layouts'].Count, $kinds)
            $nm = { param($k) $x = Select-TplLayout $t $k; if ($null -ne $x) { "'" + $x['name'] + "'" } else { '(none)' } }
            $line += ("  suggested: cover={0} content={1} section={2} titleOnly={3}" -f (& $nm 1), (& $nm 3), (& $nm 2), (& $nm 5))
            if ($t['foot'].Count) { $line += "  footers=" + (@($t['foot'].Keys) -join ',') }
        } catch { $line += "  (could not be read: $($_.Exception.Message))" }
        Write-Host $line
    }
    Write-Host "RESULT: OK templates=$n folder=$dir"
    exit 0
}

# ------------------------------------------------------------------------------------------
# 1. input
# ------------------------------------------------------------------------------------------
$registering = $PSBoundParameters.ContainsKey('RegisterTemplate')
if ($ListTemplates -and ($InspectTemplate -or $registering -or $TemplateHash)) { Stop-Run 6 'Choose only one template action.' }
if ($ListTemplates) { Show-Templates }
if ($PSBoundParameters.ContainsKey('TemplateHash') -and (-not $registering -or $TemplateHash -notmatch '^[0-9A-F]{64}$')) { Stop-Run 6 'Use -TemplateHash with registration and the inspected SHA256.' }
if ($PSBoundParameters.ContainsKey('Template') -or $InspectTemplate -or $registering) {
    try { . (Join-Path $PSScriptRoot 'TemplateRegistration.ps1') } catch { Stop-Run 6 "Cannot load TemplateRegistration.ps1: $($_.Exception.Message)" }
}
if ($InspectTemplate -or $registering) {
    if (-not $Template -or $Path -or $OutFile -or $Check -or ($registering -and ($InspectTemplate -or -not $RegisterTemplate.Trim()))) {
        Stop-Run 6 'Use -Template with either -InspectTemplate or -RegisterTemplate and no deck arguments.'
    }
    $tplFile = Resolve-Template $Template
    try { $null = Read-Template $tplFile $true } catch { Stop-Run 6 $_.Exception.Message }
    Write-Host "RESULT: OK template=$tplFile"
    exit 0
}
if (-not $Path) { Stop-Run 3 'Give the deck file with -Path.' }
if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { Stop-Run 3 "Deck file not found: $Path" }
$deckFile = (Resolve-Path -LiteralPath $Path).ProviderPath
$deckDir = [IO.Path]::GetDirectoryName($deckFile)
$ext = [IO.Path]::GetExtension($deckFile).ToLowerInvariant()
if ($ext -match '^\.x?html?$') {
    Stop-Run 3 "This is an HTML file. Use Convert-HtmlToPptx.ps1 for slide-style HTML, or rewrite the content as a Markdown deck."
}
if ($ext -notin @('.md', '.markdown', '.txt', '.json')) {
    Stop-Run 3 "Unsupported deck file type '$ext' (expected .md or .json): $deckFile"
}
if (-not $OutFile) { $OutFile = [IO.Path]::ChangeExtension($deckFile, '.pptx') }
$OutFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutFile)
if ([IO.Path]::GetExtension($OutFile) -ne '.pptx') { Stop-Run 3 "OutFile must end in .pptx: $OutFile" }
$outDir = [IO.Path]::GetDirectoryName($OutFile)
if (-not $Check -and -not (Test-Path -LiteralPath $outDir -PathType Container)) { Stop-Run 3 "Output folder does not exist: $outDir" }

function Read-DeckText([string]$File) {
    $bytes = [IO.File]::ReadAllBytes($File)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
        return (New-Object Text.UTF8Encoding($false)).GetString($bytes, 3, $bytes.Length - 3)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { return [Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2) }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) { return [Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2) }
    try { return (New-Object Text.UTF8Encoding($false, $true)).GetString($bytes) }
    catch {
        Add-Warning 0 'the deck file is not UTF-8; it was read with the Windows ANSI code page. Save it as UTF-8 if characters look wrong.'
        return [Text.Encoding]::Default.GetString($bytes)
    }
}

function New-List { return , (New-Object System.Collections.ArrayList) }
function New-Slide([int]$H, [string]$Title, [int]$Line) {
    return @{ h = $H; title = $Title; line = $Line; blocks = (New-List); notes = (New-List); layout = ''; kind = '' }
}

# ------------------------------------------------------------------------------------------
# 2. diagram source (arrow lines, or a Mermaid flowchart) -> nodes and edges
# ------------------------------------------------------------------------------------------
# ->> (a sequence arrow) is read as ->, and <- / <-- / <= point backwards
# Mermaid --o and --x (a circle or a cross at the end, o--o / x--x at both) are links too
$script:ArrowRx = New-Object Text.RegularExpressions.Regex('\s*(?<ar>(?<=\s)[ox]-{2,}[ox](?=\s|$)|<-+>|<=+>|-\.+->?|=+>>?|-+>>?|<-+|<=+|-{2,}[ox](?=\s|$)|-{2,}|\u2192|\u2194|\u2190)\s*(?:\|(?<lb>[^|]*)\|\s*)?')
$script:NodeRx = New-Object Text.RegularExpressions.Regex('^\s*(?<id>[^\[\(\{]+?)\s*(?:\(\[|\[\(|\[\[|\(\(|\{\{|\[|\(|\{)\s*"?(?<lb>.*?)"?\s*(?:\]\)|\)\]|\]\]|\)\)|\}\}|\]|\)|\})\s*$')

function Add-DiagramNode($Dg, [string]$Token, [int]$Ln = 0, [string]$Role = '') {
    $t = $Token.Trim().TrimEnd(';').Trim()
    if (-not $t) { return $null }
    # [*] is the start (as a source) or the end (as a target) of a state machine
    if ($t -eq '[*]') {
        $id = $(if ($Role -eq 'src') { '[*]start' } else { '[*]end' })
        if (-not $Dg['nodes'].Contains($id)) { $Dg['nodes'][$id] = ''; $Dg['kinds'][$id] = $(if ($Role -eq 'src') { 'start' } else { 'end' }); $Dg['nline'][$id] = $Ln }
        return $id
    }
    # Mermaid styling (A:::warn) is not drawn: the class name is no part of the box name
    $t = [regex]::Replace($t, ':::[\w-]+\s*$', '').Trim()
    if (-not $t) { return $null }
    $id = $t; $label = $t
    $m = $script:NodeRx.Match($t)
    if ($m.Success) {
        $id = $m.Groups['id'].Value.Trim(); $label = $m.Groups['lb'].Value.Trim(); if (-not $label) { $label = $id }
        # Mermaid slanted boxes [/text/], [\text\], [/text\], [\text/]: the slashes are the shape
        if ($label -match '^[/\\](.+)[/\\]$') { $label = $Matches[1].Trim() }
        if ($label -ne $id -and $id -notmatch '^[A-Za-z0-9_.\-]+$') { $Dg['subs'][$id] = $label.Trim('"'); $label = $id }
    }
    $label = $label.Trim('"')
    if (-not $Dg['nodes'].Contains($id)) { $Dg['nodes'][$id] = $label; $Dg['nline'][$id] = $Ln }
    elseif ($m.Success) { $Dg['nodes'][$id] = $label }
    return $id
}

# Mermaid writes a link label in the middle of the arrow: A -- text --> B, A -. text .-> B, A == text ==> B
function Repair-ArrowText([string]$s) {
    # (the spaces round the text are optional: A-.text.->B is the same link)
    $s = [regex]::Replace($s, '(?<=[^\s-])\s*--\s*(?<t>[^\s|>.=-][^|>]*?)\s*-->', ' -->|${t}| ')
    $s = [regex]::Replace($s, '(?<=\S)\s*-\.\s*(?<t>[^\s|>.-][^|>]*?)\s*\.->', ' -.->|${t}| ')
    $s = [regex]::Replace($s, '(?<=\S)\s*==\s*(?<t>[^\s|>=][^|>=]*?)\s*==>', ' ==>|${t}| ')
    return $s
}

# "B[Step 1] & C[Step 2]" -> two tokens; an & inside brackets or quotes stays part of the name
function Split-AmpToken([string]$Token, [bool]$On = $true) {
    # (the pieces go out one by one into the pipeline that reads them)
    if (-not $On) { return $Token }
    $out = New-List; $depth = 0; $q = $false; $startAt = 0
    for ($i = 0; $i -lt $Token.Length; $i++) {
        $ch = $Token[$i]
        if ($ch -eq '"') { $q = -not $q }
        elseif (-not $q -and ($ch -eq '[' -or $ch -eq '(' -or $ch -eq '{')) { $depth++ }
        elseif (-not $q -and ($ch -eq ']' -or $ch -eq ')' -or $ch -eq '}')) { if ($depth -gt 0) { $depth-- } }
        elseif (-not $q -and $depth -eq 0 -and $ch -eq '&' -and $i -gt 0 -and [char]::IsWhiteSpace($Token[$i - 1]) -and $i + 1 -lt $Token.Length -and [char]::IsWhiteSpace($Token[$i + 1])) {
            [void]$out.Add($Token.Substring($startAt, $i - $startAt)); $startAt = $i + 1
        }
    }
    [void]$out.Add($Token.Substring($startAt))
    return $out.ToArray()
}

function ConvertTo-Diagram([string[]]$Lines, [int]$Line) {
    $dg = @{ t = 'diagram'; dir = 'LR'; nodes = (New-Object System.Collections.Specialized.OrderedDictionary); edges = (New-List); subs = @{}; kinds = @{}; shape = @{}; nline = @{}; line = $Line }
    $inNote = $false; $warned = @{}; $outer = New-List
    # & joins boxes only in Mermaid; in a plain block 'Design & build' is one name
    $amp = $false
    foreach ($x in $Lines) { if (([string]$x).Trim() -match '^(graph|flowchart)\b') { $amp = $true; break } }
    for ($li = 0; $li -lt $Lines.Count; $li++) {
        $raw = [string]$Lines[$li]; $ln = $Line + 1 + $li
        $s = $raw.Trim()
        if (-not $s) { continue }
        if ($inNote) { if ($s -match '^end\s+note\b') { $inNote = $false }; continue }
        if ($s -match '^\}\s*$') { if ($outer.Count -gt 0) { $outer.RemoveAt($outer.Count - 1) }; continue }
        if ($outer.Count -gt 0) {
            # inside "state X { }": [*] -> A means "entering X starts at A"; A -> [*] leaves X
            $box = [string]$outer[$outer.Count - 1]
            if ($s -match '^\[\*\]\s*(-+>|=+>)') { $s = $box + $s.Substring(3) }
            elseif ($s -match '(-+>|=+>)\s*\[\*\]\s*(:.*)?$') { continue }
        }
        if ($s -match '^subgraph\b' -and -not $warned.ContainsKey('subgraph')) { Add-Warning $ln 'subgraph frames are not drawn: the boxes and arrows inside are drawn as usual, without the frame and its name. Name the group in the slide text if it matters.'; $warned['subgraph'] = 1 }
        if ($s -match '^(%%|//|subgraph\b|end\s*;?$|classDef\b|class\b|style\b|linkStyle\b|click\b|stateDiagram(-v2)?\b|title\b|accTitle\b|accDescr\b|\}\s*$)') { continue }
        if ($s -match '^note\b') {
            if ($s -notmatch ':') { $inNote = $true }
            if (-not $warned.ContainsKey('note')) { Add-Warning $ln 'notes inside a diagram are not drawn. Put the note text on the slide as a sentence or in Note: speaker notes.'; $warned['note'] = 1 }
            continue
        }
        if ($s -match '^state\s+"(?<lb>[^"]+)"\s+as\s+(?<id>[^\s{]+)') { $id = $Matches['id']; $dg['nodes'][$id] = $Matches['lb']; if (-not $dg['nline'].ContainsKey($id)) { $dg['nline'][$id] = $ln }; continue }
        if ($s -match '^state\s+(?:"(?<lb>[^"]+)"\s+as\s+)?(?<id>[^\s{]+)\s*\{') {
            if (-not $warned.ContainsKey('nest')) { Add-Warning $ln "a state inside a state is drawn flat: the inner states become ordinary boxes, and an arrow from '$($Matches['id'])' points to the state it starts in." ; $warned['nest'] = 1 }
            $cid = Add-DiagramNode $dg $Matches['id'] $ln
            if ($Matches['lb']) { $dg['nodes'][$cid] = $Matches['lb'] }
            [void]$outer.Add($cid)
            continue
        }
        if ($s -match '^state\s+(?<id>[^\s{<]+)\s*(?:<<(?<st>\w+)>>)?\s*$') {
            # <<choice>> is drawn as a diamond, <<fork>> and <<join>> as a bar
            $sid = Add-DiagramNode $dg $Matches['id'] $ln
            if ($Matches['st'] -in @('choice', 'fork', 'join')) { $dg['shape'][$sid] = $Matches['st'].ToLower() }
            continue
        }
        if ($s -match '^(?:direction\s*[:=]?\s*|graph\s+|flowchart\s+)(LR|RL|TB|TD|BT)\b') {
            $dg['dir'] = $(if ($Matches[1] -in @('LR', 'RL')) { 'LR' } else { 'TB' })
            continue
        }
        if ($s -match '^(graph|flowchart)\s*;?$') { continue }
        $s = Repair-ArrowText $s
        $ms = $script:ArrowRx.Matches($s)
        if ($ms.Count -eq 0) {
            # "Name : what it does" describes a state (Mermaid state diagram)
            if ($s -match '^(?<id>[^:\[\]\(\)]+?)\s*:\s+(?<d>.+)$' -or $s -match '^(?<id>[A-Za-z0-9_.\-]+)\s*:\s+(?<d>.+)$') {
                $id = Add-DiagramNode $dg $Matches['id'] $ln
                $dg['subs'][$id] = $Matches['d'].Trim()
                continue
            }
            [void](Add-DiagramNode $dg $s $ln); continue
        }
        $tokens = New-List; $arrows = New-List; $pos = 0
        foreach ($m in $ms) {
            [void]$tokens.Add($s.Substring($pos, $m.Index - $pos))
            [void]$arrows.Add($m)
            $pos = $m.Index + $m.Length
        }
        $last = $s.Substring($pos)
        $tail = ''
        $depth = 0
        for ($ci = 0; $ci -lt $last.Length - 1; $ci++) {
            $ch = $last[$ci]
            if ($ch -eq '[' -or $ch -eq '(' -or $ch -eq '{') { $depth++ }
            elseif ($ch -eq ']' -or $ch -eq ')' -or $ch -eq '}') { if ($depth -gt 0) { $depth-- } }
            elseif ($ch -eq ':' -and $depth -eq 0 -and [char]::IsWhiteSpace($last[$ci + 1])) { $tail = $last.Substring($ci + 1).Trim(); $last = $last.Substring(0, $ci); break }
        }
        [void]$tokens.Add($last)
        # Mermaid "A --> B & C" and "B & C --> D": each side may be several boxes joined by &
        $prev = @(Split-AmpToken ([string]$tokens[0]) $amp | ForEach-Object { Add-DiagramNode $dg $_ $ln 'src' } | Where-Object { $null -ne $_ })
        for ($k = 0; $k -lt $arrows.Count; $k++) {
            $cur = @(Split-AmpToken ([string]$tokens[$k + 1]) $amp | ForEach-Object { Add-DiagramNode $dg $_ $ln 'dst' } | Where-Object { $null -ne $_ })
            if ($prev.Count -eq 0 -or $cur.Count -eq 0) { $prev = $cur; continue }
            $ar = $arrows[$k].Groups['ar'].Value
            $lb = $arrows[$k].Groups['lb'].Value.Trim()
            if (-not $lb -and $k -eq ($arrows.Count - 1)) { $lb = $tail }
            foreach ($pa in $prev) {
                foreach ($cu in $cur) {
                    $kind = 'end'; $from = $pa; $to = $cu; $tip = ''
                    if ($ar -match '^[ox]-+[ox]$') { $kind = 'both'; $tip = $ar.Substring($ar.Length - 1) }
                    elseif ($ar -match '^-+[ox]$') { $tip = $ar.Substring($ar.Length - 1) }
                    elseif (($ar -match '^<' -and $ar -match '>$') -or $ar -eq [string][char]0x2194) { $kind = 'both' }
                    elseif ($ar -match '^<' -or $ar -eq [string][char]0x2190) { $from = $cu; $to = $pa }
                    elseif ($ar -notmatch '>$' -and $ar -ne [string][char]0x2192) { $kind = 'none' }
                    if ($tip -eq 'x' -and -not $warned.ContainsKey('xend')) { Add-Warning $ln "a cross end (--x) is drawn as an ordinary arrowhead. If the cross means 'blocked' or 'stops', say so in the arrow text."; $warned['xend'] = 1 }
                    [void]$dg['edges'].Add(@{ a = $from; b = $to; label = $lb; dashed = [bool]($ar -match '\.'); arrow = $kind; tip = $tip; line = $ln })
                }
            }
            $prev = $cur
        }
    }
    Test-Diagram $dg
    return $dg
}

# Self-check of what was read: a box whose name still holds arrow text, a code, or a colon is
# nearly always a line the parser misread, and two names that differ only in spaces or case are
# nearly always one state written two ways. Both used to come out silently as extra boxes.
function Test-Diagram($Dg) {
    $seen = @{}
    foreach ($id in @($Dg['nodes'].Keys)) {
        if ($Dg['kinds'].ContainsKey($id)) { continue }
        $ln = $(if ($Dg['nline'].ContainsKey($id)) { [int]$Dg['nline'][$id] } else { [int]$Dg['line'] })
        $name = [string]$Dg['nodes'][$id]
        if ($id -match '->|-->|=>|<-|\||^[<>=]|[<>=]$|\]\s*&\s*\S|^[ox]\s|\s[ox]$' -or $name -match '->|=>|\||\]\s*&|&\s*\w+\[') {
            Add-Warning $ln "diagram box '$name' still holds arrow text, so one line was read as a box. Write each link as 'A -> B: label'."
        } elseif ($id -match ':') {
            Add-Warning $ln "diagram box '$name' holds a colon. If the part after it is the arrow text, put a space after the colon: 'A -> B: label'."
        } elseif ($id -match '[\[\]\(\)\{\}]') {
            Add-Warning $ln "diagram box '$name' holds a bracket. Write a box as 'Name' or 'Name[CODE]' with nothing after the closing bracket."
        }
        $key = ($id -replace '\s+', '').ToLowerInvariant()
        if ($seen.ContainsKey($key)) { Add-Warning $ln "diagram boxes '$($seen[$key])' and '$id' differ only in spaces or case, so they became two boxes. Write the name the same way every time." }
        else { $seen[$key] = $id }
    }
    if ($Dg['edges'].Count -gt 0) {
        $linked = @{}
        foreach ($e in $Dg['edges']) { $linked[[string]$e['a']] = 1; $linked[[string]$e['b']] = 1 }
        foreach ($id in @($Dg['nodes'].Keys)) {
            if (-not $linked.ContainsKey($id) -and -not $Dg['kinds'].ContainsKey($id)) {
                $ln = $(if ($Dg['nline'].ContainsKey($id)) { [int]$Dg['nline'][$id] } else { [int]$Dg['line'] })
                Add-Warning $ln "diagram box '$($Dg['nodes'][$id])' has no arrow. Check the spelling of its name in the arrow lines."
            }
        }
    }
}

# ------------------------------------------------------------------------------------------
# 2b. sequence diagram source -> participants and message rows
# ------------------------------------------------------------------------------------------
$script:SeqMsgRx = New-Object Text.RegularExpressions.Regex('^(?<a>.+?)\s*(?<ar>-->>|->>|-->|->|--x(?=\s)|-x(?=\s)|--\)|-\)|\u2192)\s*(?<pm>[+-]?)\s*(?<b>[^:]+?)\s*(?::\s*(?<m>.*))?$')
function Add-SeqPart($Sq, [string]$Id, [string]$Label, [int]$Ln) {
    $Id = $Id.Trim().Trim('"')
    if (-not $Id) { return $null }
    if (-not $Sq['parts'].Contains($Id)) { $Sq['parts'][$Id] = $(if ($Label) { $Label } else { $Id }); $Sq['pline'][$Id] = $Ln }
    elseif ($Label) { $Sq['parts'][$Id] = $Label }
    return $Id
}
function ConvertTo-Sequence([string[]]$Lines, [int]$Line) {
    $sq = @{ t = 'sequence'; parts = (New-Object System.Collections.Specialized.OrderedDictionary); pline = @{}; rows = (New-List); line = $Line }
    $num = $false; $no = 0; $warned = @{}; $declared = @{}; $undeclared = @{}; $groups = New-List
    for ($li = 0; $li -lt $Lines.Count; $li++) {
        $ln = $Line + 1 + $li
        $s = ([string]$Lines[$li]).Trim()
        if (-not $s -or $s -match '^(%%|//)') { continue }
        if ($s -match '^(sequenceDiagram|title\b|accTitle\b|accDescr\b|activate\b|deactivate\b|create\b|destroy\b|links?\b|properties\b|details\b)') { continue }
        if ($s -match '^autonumber\b') { $num = $true; continue }
        if ($s -match '^(participant|actor)\s+(?<rest>.+?)\s*$') {
            # "participant ID as Long name"; a model also writes "participant Long name as ID"
            $rest = $Matches['rest']; $id = $rest.Trim('"'); $lb = ''
            $pp = [regex]::Split($rest, '\s+as\s+')
            if ($pp.Count -eq 2) {
                $l = $pp[0].Trim().Trim('"'); $r = $pp[1].Trim().Trim('"')
                if ($l -match '\s' -and $r -notmatch '\s') { $id = $r; $lb = $l } else { $id = $l; $lb = $r }
            }
            [void](Add-SeqPart $sq $id $lb $ln); $declared[$id] = 1; continue
        }
        if ($s -match '^(?<k>loop|alt|else|opt|par|and|critical|option|break|rect|box|end)\b\s*(?<c>.*)$') {
            # the boxes are not drawn; each message inside carries the condition of its box in [ ]
            $k = $Matches['k']; $c = $Matches['c'].Trim()
            if ($k -eq 'end') { if ($groups.Count -gt 0) { $groups.RemoveAt($groups.Count - 1) } }
            elseif ($k -in @('else', 'and', 'option')) { if ($groups.Count -gt 0) { $groups[$groups.Count - 1] = $c } else { [void]$groups.Add($c) } }
            elseif ($k -in @('rect', 'box')) { [void]$groups.Add('') }
            else { [void]$groups.Add($(if ($c) { $c } else { $k })) }
            if (-not $warned.ContainsKey('grp') -and $k -notin @('rect', 'box', 'end')) { Add-Warning $ln 'loop / alt / opt boxes are not drawn in a sequence diagram; each message inside starts with its condition in [ ], so the branches of an alt stay apart.'; $warned['grp'] = 1 }
            continue
        }
        if ($s -match '^note\s+(?<w>over|left\s+of|right\s+of)\s+(?<p>[^:]+?)\s*:\s*(?<t>.*)$') {
            $ps = @($Matches['p'].Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            $ids = New-List; foreach ($p in $ps) { [void]$ids.Add((Add-SeqPart $sq $p '' $ln)) }
            $w = ($Matches['w'] -replace '\s+', ' ').ToLower()
            [void]$sq['rows'].Add(@{ k = 'note'; w = $w; ids = $ids; text = $Matches['t'].Trim(); line = $ln })
            continue
        }
        $m = $script:SeqMsgRx.Match($s)
        if ($m.Success) {
            $a = Add-SeqPart $sq $m.Groups['a'].Value '' $ln
            $b = Add-SeqPart $sq $m.Groups['b'].Value '' $ln
            $ar = $m.Groups['ar'].Value
            $txt = $m.Groups['m'].Value.Trim()
            $cond = ''; foreach ($g in $groups) { if ($g) { $cond = $g } }
            if ($cond) { $txt = "[$cond] $txt" }
            foreach ($who in @($a, $b)) {
                if (-not $who) { continue }
                if ($declared.Count -gt 0 -and -not $declared.ContainsKey($who) -and -not $undeclared.ContainsKey($who)) {
                    $undeclared[$who] = 1
                    $hint = ''
                    foreach ($d in $declared.Keys) { if ($who.StartsWith("$d ")) { $hint = " It starts with '$d': the ':' before the message text may be missing." } }
                    Add-Warning $ln "sequence participant '$who' was not declared with 'participant', so it became a new column.$hint Check the spelling, or declare it."
                }
            }
            if (-not $m.Groups['m'].Success -and $declared.Count -eq 0) {
                foreach ($d in @($sq['parts'].Keys)) { if ($d -ne $b -and $b.StartsWith("$d ")) { Add-Warning $ln "sequence participant '$b' starts with '$d': the ':' before the message text may be missing." } }
            }
            $n = 0; if ($num) { $no++; $n = $no }
            [void]$sq['rows'].Add(@{ k = 'msg'; a = $a; b = $b; text = $txt; dashed = [bool]($ar.StartsWith('--')); open = [bool]($ar -match '[x)]$'); n = $n; line = $ln })
            continue
        }
        Add-Warning $ln "this sequence line was not understood and was left out: '$s'. Write a message as 'A -> B: text' (dashed reply: 'B --> A: text')."
    }
    # self-check: a participant nobody talks to is nearly always a misspelt name
    $used = @{}
    foreach ($r in $sq['rows']) { if ($r['k'] -eq 'msg') { $used[[string]$r['a']] = 1; $used[[string]$r['b']] = 1 } else { foreach ($x in $r['ids']) { $used[[string]$x] = 1 } } }
    foreach ($id in @($sq['parts'].Keys)) {
        if (-not $used.ContainsKey($id)) { Add-Warning ([int]$sq['pline'][$id]) "sequence participant '$id' sends and receives nothing. Check the spelling of its name in the message lines." }
        if ($id -match '->|:') { Add-Warning ([int]$sq['pline'][$id]) "sequence participant '$id' holds arrow text or a colon, so a message line was misread. Write 'A -> B: text'." }
    }
    if ($sq['parts'].Count -gt 7) { Add-Warning $Line "the sequence diagram has $($sq['parts'].Count) participants; the columns will be narrow. Keep it to 6 or fewer." }
    return $sq
}

# ------------------------------------------------------------------------------------------
# 3. Markdown deck -> deck model
# ------------------------------------------------------------------------------------------
$NOTE_RX = '^\s*(?:\*\*)?(?:speaker\s*notes?|notes?|\uBC1C\uD45C\uC790\s*\uB178\uD2B8|\uB178\uD2B8)(?:\*\*)?\s*[:\uFF1A]\s*(?:\*\*)?\s*(.*)$'
$SEP_RX = '^\s*\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?\s*$'

function Split-TableRow([string]$Line) {
    $s = $Line.Trim()
    if ($s.StartsWith('|')) { $s = $s.Substring(1) }
    if ($s.EndsWith('|') -and -not $s.EndsWith('\|')) { $s = $s.Substring(0, $s.Length - 1) }
    $cells = New-List
    foreach ($c in [regex]::Split($s, '(?<!\\)\|')) { [void]$cells.Add($c.Trim().Replace('\|', '|')) }
    return , $cells
}

function ConvertFrom-DeckMarkdown([string]$Text) {
    $lines = [regex]::Split($Text, "\r\n|\n|\r")
    $deck = @{ meta = @{}; slides = (New-List) }
    $i = 0
    if ($lines.Count -gt 0 -and $lines[0].Trim() -eq '---') {
        $j = 1; $closed = $false
        while ($j -lt $lines.Count -and $j -lt 60) { if ($lines[$j].Trim() -eq '---') { $closed = $true; break }; $j++ }
        if ($closed) {
            for ($k = 1; $k -lt $j; $k++) {
                if ($lines[$k] -match '^\s*([A-Za-z_][\w-]*)\s*:\s*(.*?)\s*$') { $deck['meta'][$Matches[1].ToLower()] = $Matches[2].Trim('"', "'") }
            }
            $i = $j + 1
        }
    }
    $cur = $null; $inNotes = $false; $lastPara = $null; $blank = $true
    $indents = New-List; $deepWarned = $false; $inComment = $false; $pendingLayout = ''
    for (; $i -lt $lines.Count; $i++) {
        $ln = $i + 1
        $line = $lines[$i].Replace("`t", '    ').TrimEnd()

        if ($inComment) { if ($line -match '-->') { $inComment = $false }; continue }

        # fenced block: code, or a diagram
        if ($line -match '^\s*(`{3,}|~{3,})\s*([^\s`]*)') {
            $fenceCh = $Matches[1].Substring(0, 1); $lang = $Matches[2].ToLower()
            $body = New-List; $j = $i + 1; $closed = $false
            while ($j -lt $lines.Count) {
                if ($lines[$j] -match ('^\s*' + [regex]::Escape($fenceCh) + '{3,}\s*$')) { $closed = $true; break }
                [void]$body.Add($lines[$j].Replace("`t", '    ').TrimEnd())
                $j++
            }
            if (-not $closed) { Add-Warning $ln 'a code fence is never closed; everything after it was read as code. Add the closing ``` line.' }
            $i = $j
            if ($inNotes) { foreach ($b in $body) { [void]$cur['notes'].Add($b) }; continue }
            if ($null -eq $cur) { $cur = New-Slide 2 '' $ln; [void]$deck['slides'].Add($cur) }
            $isDiagram = ($lang -in @('diagram', 'flow', 'flowchart', 'state', 'statediagram'))
            $isSeq = ($lang -in @('sequence', 'seq', 'sequencediagram'))
            if ($lang -eq 'mermaid') {
                $first = ''
                foreach ($b in $body) { if ($b.Trim() -and $b.Trim() -notmatch '^%%') { $first = $b.Trim(); break } }
                if ($first -match '^(graph|flowchart|stateDiagram)') { $isDiagram = $true }
                elseif ($first -match '^sequenceDiagram') { $isSeq = $true }
                else { Add-Warning $ln 'only Mermaid flowchart, stateDiagram and sequenceDiagram become a drawing; this block was kept as code. Draw it as a diagram or sequence block, or describe it in a table.' }
            }
            if ($isSeq) {
                $sq = ConvertTo-Sequence ([string[]]@($body)) $ln
                if ($sq['rows'].Count -eq 0) { Add-Warning $ln 'the sequence block has no messages; it was left out. Write lines like "A -> B: request".' }
                else { [void]$cur['blocks'].Add($sq) }
            } elseif ($isDiagram) {
                $dg = ConvertTo-Diagram ([string[]]@($body)) $ln
                if ($dg['nodes'].Count -eq 0) { Add-Warning $ln 'the diagram block has no nodes; it was left out. Write lines like "A -> B".' }
                else { [void]$cur['blocks'].Add($dg) }
            } else {
                while ($body.Count -gt 0 -and -not ([string]$body[$body.Count - 1]).Trim()) { $body.RemoveAt($body.Count - 1) }
                if ($body.Count -gt 0) { [void]$cur['blocks'].Add(@{ t = 'code'; lines = $body; lang = $lang; line = $ln }) }
                else { Add-Warning $ln 'the code block is empty; it was left out. Put the code between the ``` lines, or remove them.' }
            }
            $lastPara = $null; $blank = $true; $indents.Clear()
            continue
        }

        if (-not $line.Trim()) {
            if ($inNotes -and $null -ne $cur) { [void]$cur['notes'].Add('') }
            $blank = $true; $lastPara = $null
            continue
        }

        if ($line -match '^\s*<!--(.*?)-->\s*$') {
            $c = $Matches[1].Trim()
            if ($c -match '^layout\s*[:=]\s*([\w-]+)') {
                # written just above a heading, the directive belongs to the slide that heading starts
                $want = $Matches[1].ToLower(); $j = $i + 1
                while ($j -lt $lines.Count -and -not $lines[$j].Trim()) { $j++ }
                if ($j -lt $lines.Count -and $lines[$j] -match '^#{1,2}\s') { $pendingLayout = $want } elseif ($null -ne $cur) { $cur['layout'] = $want }
            }
            elseif ($c -match '^notes?\s*:\s*(.+)$' -and $null -ne $cur) { [void]$cur['notes'].Add($Matches[1]) }
            elseif ($c -match '^(/\s*cards|end\s*cards?)$' -and $null -ne $cur) { [void]$cur['blocks'].Add(@{ t = 'endcards'; line = $ln }); $lastPara = $null; $blank = $true; $indents.Clear() }
            continue
        }
        if ($line -match '^\s*<!--' -and $line -notmatch '-->') { $inComment = $true; continue }

        # '#Title' with no space is not a heading in Markdown: say so instead of guessing (it may
        # also be a tag or an issue number written at the start of a line)
        if ($line -match '^(#{1,6})([^#\s].*)$' -and -not $inNotes) {
            Add-Warning $ln "the line starts with $($Matches[1]) but has no space after it, so it is not a heading and stays as text. For a heading write '$($Matches[1]) $($Matches[2].Trim())'."
        }
        # a heading with no text: ## still starts a slide (with no title); ### and below are dropped
        if ($line -match '^(#{1,6})\s*#*\s*$' -and -not $inNotes) {
            if ($Matches[1].Length -le 2) {
                Add-Warning $ln "a $($Matches[1]) heading has no title. It still starts a new slide; write the slide title after $($Matches[1])."
                $cur = New-Slide $Matches[1].Length '' $ln; [void]$deck['slides'].Add($cur)
                if ($pendingLayout) { $cur['layout'] = $pendingLayout; $pendingLayout = '' }
                $cur['notitle'] = 1
            } else { Add-Warning $ln "a $($Matches[1]) heading has no text; it was left out." }
            $lastPara = $null; $blank = $true; $indents.Clear()
            continue
        }
        if ($line -match '^(#{1,6})\s+(.+?)\s*#*\s*$') {
            $lvl = $Matches[1].Length; $txt = $Matches[2].Trim()
            if ($lvl -le 2) {
                $cur = New-Slide $lvl $txt $ln; [void]$deck['slides'].Add($cur)
                if ($pendingLayout) { $cur['layout'] = $pendingLayout; $pendingLayout = '' }
                $inNotes = $false; $lastPara = $null; $blank = $true; $indents.Clear()
                continue
            }
            if (-not $inNotes) {
                if ($null -eq $cur) { $cur = New-Slide 2 '' $ln; [void]$deck['slides'].Add($cur) }
                if ($lvl -eq 3) { [void]$cur['blocks'].Add(@{ t = 'h3'; text = $txt; line = $ln }) }
                else { [void]$cur['blocks'].Add(@{ t = 'para'; kind = 'h'; lvl = 0; text = $txt; line = $ln }) }
                $lastPara = $null; $blank = $true; $indents.Clear()
                continue
            }
        }

        if ($line -match '^\s*([-*_])(\s*\1){2,}\s*$') {
            $cur = $null; $inNotes = $false; $lastPara = $null; $blank = $true; $indents.Clear()
            continue
        }

        if ($line -match $NOTE_RX) {
            $rest = $Matches[1]
            if ($null -eq $cur) { $cur = New-Slide 2 '' $ln; [void]$deck['slides'].Add($cur) }
            $inNotes = $true
            if ($rest.Trim()) { [void]$cur['notes'].Add($rest.Trim()) }
            continue
        }
        if ($inNotes) { [void]$cur['notes'].Add($line.Trim()); continue }

        if ($null -eq $cur) { $cur = New-Slide 2 '' $ln; [void]$deck['slides'].Add($cur) }

        # table: a header row followed by |---|---|, or two or more rows that start and end with |
        $isTable = $false
        if ($line.Contains('|')) {
            $next = $(if (($i + 1) -lt $lines.Count) { $lines[$i + 1] } else { '' })
            # a bare --- under a sentence with a | in it is a slide break, not a table rule
            if ($next -match $SEP_RX -and $next.Contains('-') -and ($next.Contains('|') -or $line -match '^\s*\|')) { $isTable = $true }
            elseif ($line -match '^\s*\|.*\|\s*$' -and $next -match '^\s*\|.*\|\s*$') { $isTable = $true }
        }
        if ($isTable) {
            $head = Split-TableRow $line
            $align = New-List
            $j = $i + 1
            if ($lines[$j] -match $SEP_RX -and $lines[$j].Contains('-')) {
                foreach ($c in (Split-TableRow $lines[$j])) {
                    if ($c -match '^:-+:$') { [void]$align.Add('ctr') } elseif ($c -match '-+:$') { [void]$align.Add('r') } elseif ($c -match '^:-+') { [void]$align.Add('l') } else { [void]$align.Add('') }
                }
                $j++
            }
            $rows = New-List
            $badRow = 0
            while ($j -lt $lines.Count -and $lines[$j].Trim() -and $lines[$j].Contains('|')) {
                if ($lines[$j] -notmatch $SEP_RX) {
                    $cells = Split-TableRow $lines[$j]
                    # every bad row is reported; extra cells are joined back into the last cell
                    # with " | " (nearly always an unescaped pipe) so the table keeps its columns
                    if ($cells.Count -ne $head.Count -and $head.Count -gt 0) {
                        $badRow++
                        if ($badRow -le 6) {
                            $what = $(if ($cells.Count -gt $head.Count) { "its last $($cells.Count - $head.Count + 1) cells were joined into one with ' | '" } else { 'the missing cells were left empty' })
                            Add-Warning ($j + 1) "this table row has $($cells.Count) cells but the header has $($head.Count); $what. A '|' inside a cell must be written as '\|'; an empty cell still needs its '|'."
                        }
                        if ($cells.Count -gt $head.Count) {
                            $keep = New-List
                            for ($q = 0; $q -lt $head.Count - 1; $q++) { [void]$keep.Add($cells[$q]) }
                            $rest = New-List; for ($q = $head.Count - 1; $q -lt $cells.Count; $q++) { [void]$rest.Add($cells[$q]) }
                            [void]$keep.Add(($rest -join ' | ').Trim(' ', '|'))
                            $cells = $keep
                        } else { while ($cells.Count -lt $head.Count) { [void]$cells.Add('') } }
                    }
                    [void]$rows.Add($cells)
                }
                $j++
            }
            $i = $j - 1
            [void]$cur['blocks'].Add(@{ t = 'table'; head = $head; rows = $rows; align = $align; line = $ln })
            $lastPara = $null; $blank = $true; $indents.Clear()
            continue
        }

        # picture on its own line
        $img = $null
        if ($line -match '^\s*!\[(.*?)\]\(\s*<?([^)>]+?)>?(?:\s+"[^"]*")?\s*\)\s*(?:\{(.*?)\})?\s*$') {
            $img = @{ t = 'image'; alt = $Matches[1]; path = $Matches[2].Trim(); width = 0; side = ''; line = $ln }
            $attrs = $(if ($Matches.ContainsKey(3)) { $Matches[3] } else { '' })
            foreach ($am in [regex]::Matches($attrs, '(\w+)\s*=\s*"?([^\s"}]+)"?')) {
                $key = $am.Groups[1].Value.ToLower(); $val = $am.Groups[2].Value
                if ($key -eq 'width' -and $val -match '^(\d+(?:\.\d+)?)') { $img['width'] = [double]$Matches[1] }
                elseif ($key -eq 'side') { $img['side'] = $val.ToLower() }
            }
        } elseif ($line -match '^\s*<img\b[^>]*\bsrc\s*=\s*["'']([^"'']+)["''][^>]*>\s*$') {
            $img = @{ t = 'image'; alt = ''; path = $Matches[1]; width = 0; side = ''; line = $ln }
            if ($line -match '\balt\s*=\s*["'']([^"'']*)["'']') { $img['alt'] = $Matches[1] }
        }
        if ($null -ne $img) {
            [void]$cur['blocks'].Add($img)
            $lastPara = $null; $blank = $true; $indents.Clear()
            continue
        }

        if ($line -match '^\s*>\s?(.*)$') {
            $q = $Matches[1]
            $lastB = $(if ($cur['blocks'].Count -gt 0) { $cur['blocks'][$cur['blocks'].Count - 1] } else { $null })
            if ($null -ne $lastB -and $lastB['t'] -eq 'quote' -and -not $blank) { $lp = $lastB['paras'][$lastB['paras'].Count - 1]; $lp['text'] = ($lp['text'] + ' ' + $q.Trim()).Trim() }
            elseif ($null -ne $lastB -and $lastB['t'] -eq 'quote') { [void]$lastB['paras'].Add(@{ kind = 'p'; lvl = 0; text = $q.Trim(); line = $ln }) }
            else { $ps = New-List; [void]$ps.Add(@{ kind = 'p'; lvl = 0; text = $q.Trim(); line = $ln }); [void]$cur['blocks'].Add(@{ t = 'quote'; paras = $ps; line = $ln }) }
            $lastPara = $null; $blank = $false; $indents.Clear()
            continue
        }

        if ($line -match '^(\s*)([-*+]|\d{1,3}[.)])\s+(.*)$') {
            $ind = $Matches[1].Length; $marker = $Matches[2]; $txt = $Matches[3].Trim()
            while ($indents.Count -gt 0 -and [int]$indents[$indents.Count - 1] -gt $ind) { $indents.RemoveAt($indents.Count - 1) }
            if ($indents.Count -eq 0 -or [int]$indents[$indents.Count - 1] -lt $ind) { [void]$indents.Add($ind) }
            $lvl = $indents.Count - 1
            if ($lvl -gt 2) {
                $lvl = 2
                if (-not $deepWarned) { Add-Warning $ln 'lists deeper than 3 levels were flattened to level 3.'; $deepWarned = $true }
            }
            if ($txt -match '^\[( |x|X)\]\s+(.*)$') { $txt = $(if ($Matches[1] -eq ' ') { [string][char]0x2610 } else { [string][char]0x2611 }) + ' ' + $Matches[2] }
            $kind = $(if ($marker -match '^\d') { 'n' } else { 'b' })
            $lastPara = @{ t = 'para'; kind = $kind; lvl = $lvl; text = $txt; line = $ln; gap = $blank }
            [void]$cur['blocks'].Add($lastPara)
            $blank = $false
            continue
        }

        $txt = $line.Trim()
        if ($null -ne $lastPara -and -not $blank -and -not ([int]$cur['h'] -eq 1 -and $lastPara['kind'] -eq 'p')) { $lastPara['text'] = $lastPara['text'] + ' ' + $txt; continue }
        $indents.Clear()
        $lastPara = @{ t = 'para'; kind = 'p'; lvl = 0; text = $txt; line = $ln; gap = $blank }
        [void]$cur['blocks'].Add($lastPara)
        $blank = $false
    }
    return $deck
}

# ------------------------------------------------------------------------------------------
# 4. JSON deck -> the same deck model
# ------------------------------------------------------------------------------------------
function Get-Prop($Obj, [string[]]$Names) {
    if ($null -eq $Obj -or $Obj -is [string] -or $Obj -is [ValueType]) { return $null }
    foreach ($n in $Names) { $p = $Obj.PSObject.Properties[$n]; if ($null -ne $p -and $null -ne $p.Value) { return $p.Value } }
    return $null
}
function Add-JsonItems($Slide, $Items, [int]$Lvl, [string]$Kind, [int]$Line) {
    foreach ($it in @($Items)) {
        if ($null -eq $it) { continue }
        if ($it -is [string] -or $it -is [ValueType]) { [void]$Slide['blocks'].Add(@{ t = 'para'; kind = $Kind; lvl = [Math]::Min($Lvl, 2); text = [string]$it; line = $Line }); continue }
        $lv = Get-Prop $it @('level')
        $l2 = $(if ($null -ne $lv) { [int]$lv } else { $Lvl })
        $k2 = $(if (Get-Prop $it @('ordered')) { 'n' } else { $Kind })
        [void]$Slide['blocks'].Add(@{ t = 'para'; kind = $k2; lvl = [Math]::Min($l2, 2); text = [string](Get-Prop $it @('text', 'title')); line = $Line })
        $kids = Get-Prop $it @('items', 'children')
        if ($null -ne $kids) { Add-JsonItems $Slide $kids ($l2 + 1) $k2 $Line }
    }
}
function Add-JsonBlock($Slide, $B, [int]$Line) {
    if ($null -eq $B) { return }
    if ($B -is [string]) { [void]$Slide['blocks'].Add(@{ t = 'para'; kind = 'p'; lvl = 0; text = $B; line = $Line }); return }
    $type = ([string](Get-Prop $B @('type'))).ToLower()
    switch -Regex ($type) {
        '^(bullets|list|numbered|ordered)$' {
            $kind = $(if ($type -in @('numbered', 'ordered') -or (Get-Prop $B @('ordered'))) { 'n' } else { 'b' })
            Add-JsonItems $Slide (Get-Prop $B @('items')) 0 $kind $Line
        }
        '^(text|paragraph|p)$' {
            foreach ($t in @(Get-Prop $B @('text', 'lines'))) { [void]$Slide['blocks'].Add(@{ t = 'para'; kind = 'p'; lvl = 0; text = [string]$t; line = $Line }) }
        }
        '^(heading|subheading)$' { [void]$Slide['blocks'].Add(@{ t = 'para'; kind = 'h'; lvl = 0; text = [string](Get-Prop $B @('text')); line = $Line }) }
        '^table$' {
            $head = New-List; foreach ($c in @(Get-Prop $B @('header', 'head', 'columns'))) { [void]$head.Add([string]$c) }
            $rows = New-List
            foreach ($r in @(Get-Prop $B @('rows'))) { $row = New-List; foreach ($c in @($r)) { [void]$row.Add([string]$c) }; [void]$rows.Add($row) }
            $align = New-List
            foreach ($a in @(Get-Prop $B @('align'))) { $v = ([string]$a).ToLower(); [void]$align.Add($(if ($v -match '^c') { 'ctr' } elseif ($v -match '^r') { 'r' } elseif ($v -match '^l') { 'l' } else { '' })) }
            if ($head.Count -eq 0 -and $rows.Count -gt 0) { $head = $rows[0]; $rows.RemoveAt(0) }
            [void]$Slide['blocks'].Add(@{ t = 'table'; head = $head; rows = $rows; align = $align; line = $Line })
        }
        '^(image|picture)$' {
            $w = 0.0; $wv = [string](Get-Prop $B @('width'))
            if ($wv -match '^(\d+(?:\.\d+)?)') { $w = [double]$Matches[1] }
            [void]$Slide['blocks'].Add(@{ t = 'image'; alt = [string](Get-Prop $B @('alt', 'caption')); path = [string](Get-Prop $B @('path', 'src', 'file')); width = $w; side = ([string](Get-Prop $B @('side'))).ToLower(); line = $Line })
        }
        '^cards$' {
            foreach ($c in @(Get-Prop $B @('cards', 'items'))) {
                [void]$Slide['blocks'].Add(@{ t = 'h3'; text = [string](Get-Prop $c @('title')); line = $Line })
                foreach ($t in @(Get-Prop $c @('text', 'body'))) { if ($null -ne $t) { [void]$Slide['blocks'].Add(@{ t = 'para'; kind = 'p'; lvl = 0; text = [string]$t; line = $Line }) } }
                $its = Get-Prop $c @('bullets', 'items')
                if ($null -ne $its) { Add-JsonItems $Slide $its 0 'b' $Line }
            }
        }
        '^code$' {
            $body = New-List
            foreach ($t in @(Get-Prop $B @('text', 'code', 'lines'))) { foreach ($l in [regex]::Split([string]$t, "\r\n|\n|\r")) { [void]$body.Add($l) } }
            [void]$Slide['blocks'].Add(@{ t = 'code'; lines = $body; lang = [string](Get-Prop $B @('lang')); line = $Line })
        }
        '^(quote|callout)$' {
            $ps = New-List
            foreach ($t in @(Get-Prop $B @('text', 'lines'))) { [void]$ps.Add(@{ kind = 'p'; lvl = 0; text = [string]$t; line = $Line }) }
            [void]$Slide['blocks'].Add(@{ t = 'quote'; paras = $ps; line = $Line })
        }
        '^(diagram|flow|flowchart)$' {
            $src = New-List
            $d = [string](Get-Prop $B @('direction', 'dir'))
            if ($d) { [void]$src.Add("direction: $d") }
            foreach ($n in @(Get-Prop $B @('nodes'))) {
                if ($null -eq $n) { continue }
                if ($n -is [string]) { [void]$src.Add($n) } else { [void]$src.Add(([string](Get-Prop $n @('id'))) + '[' + ([string](Get-Prop $n @('label', 'text', 'id'))) + ']') }
            }
            foreach ($e in @(Get-Prop $B @('edges', 'links'))) {
                if ($null -eq $e) { continue }
                if ($e -is [string]) { [void]$src.Add($e); continue }
                $st = ([string](Get-Prop $e @('style'))).ToLower(); $arw = ([string](Get-Prop $e @('arrow'))).ToLower()
                $sym = $(if ($arw -eq 'both') { '<->' } elseif ($arw -eq 'none') { '---' } elseif ($st -match 'dash|dot' -or (Get-Prop $e @('dashed'))) { '-.->' } else { '-->' })
                $lb = [string](Get-Prop $e @('label', 'text'))
                [void]$src.Add(([string](Get-Prop $e @('from', 'source', 'a'))) + " $sym" + $(if ($lb) { "|$lb|" } else { '' }) + ' ' + ([string](Get-Prop $e @('to', 'target', 'b'))))
            }
            foreach ($l in @(Get-Prop $B @('text', 'lines'))) { foreach ($x in [regex]::Split([string]$l, "\r\n|\n|\r")) { [void]$src.Add($x) } }
            $dg = ConvertTo-Diagram ([string[]]@($src)) $Line
            if ($dg['nodes'].Count -gt 0) { [void]$Slide['blocks'].Add($dg) } else { Add-Warning $Line 'a diagram block has no nodes; it was left out.' }
        }
        '^(sequence|seq)$' {
            $src = New-List
            if (Get-Prop $B @('autonumber', 'numbered')) { [void]$src.Add('autonumber') }
            foreach ($p in @(Get-Prop $B @('participants', 'actors'))) {
                if ($null -eq $p) { continue }
                if ($p -is [string]) { [void]$src.Add("participant $p") } else { [void]$src.Add('participant ' + ([string](Get-Prop $p @('id'))) + ' as ' + ([string](Get-Prop $p @('label', 'name', 'id')))) }
            }
            foreach ($mm in @(Get-Prop $B @('messages', 'steps'))) {
                if ($null -eq $mm) { continue }
                if ($mm -is [string]) { [void]$src.Add($mm); continue }
                $nt = Get-Prop $mm @('note')
                if ($null -ne $nt) { [void]$src.Add('Note over ' + ([string](Get-Prop $mm @('over', 'from'))) + ': ' + [string]$nt); continue }
                $sym = $(if ((Get-Prop $mm @('reply', 'dashed')) -or ([string](Get-Prop $mm @('style'))) -match 'dash') { '-->' } else { '->' })
                [void]$src.Add(([string](Get-Prop $mm @('from', 'a'))) + " $sym " + ([string](Get-Prop $mm @('to', 'b'))) + ': ' + ([string](Get-Prop $mm @('text', 'label'))))
            }
            foreach ($l in @(Get-Prop $B @('text', 'lines'))) { foreach ($x in [regex]::Split([string]$l, "\r\n|\n|\r")) { [void]$src.Add($x) } }
            $sq = ConvertTo-Sequence ([string[]]@($src)) $Line
            if ($sq['rows'].Count -gt 0) { [void]$Slide['blocks'].Add($sq) } else { Add-Warning $Line 'a sequence block has no messages; it was left out.' }
        }
        default { Add-Warning $Line "unknown block type '$type' was skipped. Use bullets, text, table, image, cards, code, quote, diagram or sequence." }
    }
}
function ConvertFrom-DeckJson([string]$Text) {
    $o = $null
    try { $o = $Text | ConvertFrom-Json } catch { Stop-Run 3 ("The JSON deck could not be read: " + $_.Exception.Message) }
    $deck = @{ meta = @{}; slides = (New-List) }
    $meta = Get-Prop $o @('meta')
    if ($null -ne $meta) { foreach ($p in $meta.PSObject.Properties) { $deck['meta'][$p.Name.ToLower()] = [string]$p.Value } }
    foreach ($k in @('accent', 'font', 'title', 'subtitle', 'author', 'date')) { $v = Get-Prop $o @($k); if ($null -ne $v -and $v -is [string]) { $deck['meta'][$k] = $v } }
    $slides = Get-Prop $o @('slides')
    if ($null -eq $slides -and $o -is [array]) { $slides = $o }
    $n = 0
    foreach ($s in @($slides)) {
        $n++
        if ($null -eq $s) { continue }
        $type = ([string](Get-Prop $s @('type', 'kind'))).ToLower()
        $sl = New-Slide $(if ($type -in @('title', 'cover', 'section')) { 1 } else { 2 }) ([string](Get-Prop $s @('title'))) $n
        if ($type -in @('title', 'cover')) { $sl['kind'] = 'title' } elseif ($type -eq 'section') { $sl['kind'] = 'section' } elseif ($type) { $sl['kind'] = 'content' }
        foreach ($t in @(Get-Prop $s @('subtitle'))) { if ($null -ne $t) { [void]$sl['blocks'].Add(@{ t = 'para'; kind = 'p'; lvl = 0; text = [string]$t; line = $n }) } }
        $sl['layout'] = ([string](Get-Prop $s @('layout'))).ToLower()
        foreach ($t in @(Get-Prop $s @('notes'))) { if ($null -ne $t) { foreach ($l in [regex]::Split([string]$t, "\r\n|\n|\r")) { [void]$sl['notes'].Add($l) } } }
        foreach ($b in @(Get-Prop $s @('blocks', 'content'))) { Add-JsonBlock $sl $b $n }
        [void]$deck['slides'].Add($sl)
    }
    return $deck
}

$deckText = Read-DeckText $deckFile
$deck = $(if ($ext -eq '.json') { ConvertFrom-DeckJson $deckText } else { ConvertFrom-DeckMarkdown $deckText })

# a title given only in the front matter becomes the cover slide
if ($deck['meta'].ContainsKey('title') -and $deck['meta']['title'] -and ($deck['slides'].Count -eq 0 -or [int]$deck['slides'][0]['h'] -ne 1)) {
    $cover = New-Slide 1 ([string]$deck['meta']['title']) 1
    foreach ($k in @('subtitle', 'author', 'date')) {
        if ($deck['meta'].ContainsKey($k) -and $deck['meta'][$k]) { [void]$cover['blocks'].Add(@{ t = 'para'; kind = 'p'; lvl = 0; text = [string]$deck['meta'][$k]; line = 1 }) }
    }
    $deck['slides'].Insert(0, $cover)
}
if ($deck['slides'].Count -eq 0) { Stop-Run 3 "The deck file has no content. Start a slide with a '## Title' line." }

# self-check: an unpaired ** or ` shows up on the slide as a raw mark
function Test-Markup([string]$Text, [int]$Line) {
    if (-not $Text -or $script:MarkupWarns -ge 10) { return }
    $t = $Text -replace '\\[*`]', ''
    $what = ''
    if (([regex]::Matches($t, '\*\*')).Count % 2 -eq 1) { $what = '**' }
    elseif (([regex]::Matches($t, '`')).Count % 2 -eq 1) { $what = '`' }
    else {
        # a single * left after the inline marks were read, touching a word on one side only
        # ("2 * 3" with spaces on both sides is plain text)
        foreach ($r in (Get-Runs $Text)) {
            if ($r.ContainsKey('code') -or -not $r.ContainsKey('t')) { continue }
            if ([string]$r['t'] -match '(^|\s)\*\S|\S\*(\s|$)') { $what = '*'; break }
        }
    }
    if ($what) {
        $script:MarkupWarns++
        $short = $(if ($Text.Length -gt 40) { $Text.Substring(0, 40) + '...' } else { $Text })
        Add-Warning $Line "an unpaired $what will show as a raw mark: '$short'. Close it, or write \$what for a literal mark."
    }
}

$accentAsked = ([bool]$Accent -or $deck['meta'].ContainsKey('accent'))
if (-not $Accent -and $deck['meta'].ContainsKey('accent')) { $Accent = [string]$deck['meta']['accent'] }
if (-not $Accent) { $Accent = '2563EB' }
$Accent = $Accent.Trim().TrimStart('#').ToUpperInvariant()
if ($Accent -notmatch '^[0-9A-F]{6}$') { Add-Warning 0 "accent '$Accent' is not a RRGGBB color; the default blue was used."; $Accent = '2563EB' }
$script:Tpl = $null
if ($PSBoundParameters.ContainsKey('Template')) {
    $tplFile = Resolve-Template $Template
    if (-not $Check -and [IO.Path]::GetFullPath($tplFile) -eq [IO.Path]::GetFullPath($OutFile)) {
        Stop-Run 6 'The output would overwrite the template. Choose another -OutFile.'
    }
    try { $script:Tpl = Read-Template $tplFile $true } catch { Stop-Run 6 $_.Exception.Message }
    if ($null -eq (Select-TplLayout $script:Tpl 3)) { Stop-Run 6 "The template '$($script:Tpl['name'])' has no layout with both a title and a content placeholder, so it cannot hold content slides: $tplFile" }
}
if (-not $Font -and $deck['meta'].ContainsKey('font')) { $Font = [string]$deck['meta']['font'] }
if ($null -ne $script:Tpl) {
    # with a template the text takes the template's fonts, so it is measured with them too
    if ($Font) { Add-Warning 0 "font '$Font' is ignored with a template; the template's font is used."; $Font = '' }
    if ($accentAsked) { Add-Warning 0 "accent is ignored with a template; the template's colors are used." }
    # text is measured with the template's body font; a missing one is measured with the default
    $tf = $(if ($script:Tpl['fontEa'] -and $script:Tpl['fontEa'] -notmatch '^\+') { $script:Tpl['fontEa'] } else { $script:Tpl['fontLatin'] })
    if ($tf -and $tf -notmatch '^\+') {
        if (Test-FontInstalled $tf) { $Font = $tf }
        elseif ([string]$script:Tpl['fontLst'] -match ('typeface="' + [regex]::Escape($tf) + '"')) { Add-Warning 0 "the template font '$tf' is not installed on this PC, so the text was measured with Malgun Gothic. The template embeds the font and the deck keeps it, so PowerPoint shows it; text may fit a little differently there." }
        else { Add-Warning 0 "the template font '$tf' is not installed on this PC, so the text was measured with Malgun Gothic. It may fit differently where that font is installed." }
    }
}
if (-not $Font) { $Font = 'Malgun Gothic' }

# ------------------------------------------------------------------------------------------
# 5. text: inline markup, measuring
# ------------------------------------------------------------------------------------------
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName WindowsBase

$script:InlineRx = New-Object Text.RegularExpressions.Regex((
        '(?<br><br\s*/?>)' +
        '|(?<ct>`+)(?<code>.+?)\k<ct>' +
        '|!\[(?<alt>[^\]]*)\]\([^)]*\)' +
        '|\[(?<lt>[^\]]+)\]\(\s*<?(?<lu>[^)\s>]+)>?(?:\s+"[^"]*")?\s*\)' +
        '|<(?<au>https?://[^>\s]+)>' +
        '|(?<url>https?://[^\s<>)\]]+)' +
        '|\*\*(?=\S)(?<b>.+?)(?<=\S)\*\*' +
        '|(?<!\w)__(?=\S)(?<b2>.+?)(?<=\S)__(?!\w|\.\w)' +
        '|~~(?=\S)(?<s>.+?)(?<=\S)~~' +
        '|(?<![*\d])\*(?=[^\s*])(?<i>.+?)(?<=[^\s*])\*(?![*\d])' +
        '|(?<!\w)_(?=[^\s_])(?<i2>.+?)(?<=[^\s_])_(?!\w|\.\w)' +
        '|\\(?<esc>[\\`*_{}\[\]()#+\-.!|~>])'), [Text.RegularExpressions.RegexOptions]::IgnoreCase)
$TAG_RX = '</?(span|div|b|i|u|em|strong|font|sub|sup|p|center|small|mark|kbd|a|code|s|del|ins)\b[^<>]*>'

function Add-Run($Out, [string]$T, $St) {
    $T = [regex]::Replace($T, $TAG_RX, '', 'IgnoreCase')
    if ($T.Contains('&')) { $T = [System.Net.WebUtility]::HtmlDecode($T) }
    if ($T.Length -eq 0) { return }
    $r = $St.Clone(); $r['t'] = $T
    [void]$Out.Add($r)
}
function Add-Runs($Out, [string]$Text, $St) {
    $pos = 0
    foreach ($m in $script:InlineRx.Matches($Text)) {
        if ($m.Index -gt $pos) { Add-Run $Out $Text.Substring($pos, $m.Index - $pos) $St }
        $g = $m.Groups
        if ($g['br'].Success) { [void]$Out.Add(@{ br = 1 }) }
        elseif ($g['code'].Success) { $s2 = $St.Clone(); $s2['code'] = 1; $r = $s2.Clone(); $r['t'] = $g['code'].Value; [void]$Out.Add($r) }
        elseif ($g['alt'].Success) { Add-Run $Out $g['alt'].Value $St }
        elseif ($g['lt'].Success) { $s2 = $St.Clone(); $s2['href'] = $g['lu'].Value; Add-Runs $Out $g['lt'].Value $s2 }
        elseif ($g['au'].Success) { $s2 = $St.Clone(); $s2['href'] = $g['au'].Value; Add-Run $Out $g['au'].Value $s2 }
        elseif ($g['url'].Success) { $u = $g['url'].Value.TrimEnd('.', ','); $s2 = $St.Clone(); $s2['href'] = $u; Add-Run $Out $u $s2; if ($u.Length -lt $g['url'].Value.Length) { Add-Run $Out $g['url'].Value.Substring($u.Length) $St } }
        elseif ($g['b'].Success) { $s2 = $St.Clone(); $s2['b'] = 1; Add-Runs $Out $g['b'].Value $s2 }
        elseif ($g['b2'].Success) { $s2 = $St.Clone(); $s2['b'] = 1; Add-Runs $Out $g['b2'].Value $s2 }
        elseif ($g['s'].Success) { $s2 = $St.Clone(); $s2['s'] = 1; Add-Runs $Out $g['s'].Value $s2 }
        elseif ($g['i'].Success) { $s2 = $St.Clone(); $s2['i'] = 1; Add-Runs $Out $g['i'].Value $s2 }
        elseif ($g['i2'].Success) { $s2 = $St.Clone(); $s2['i'] = 1; Add-Runs $Out $g['i2'].Value $s2 }
        elseif ($g['esc'].Success) { Add-Run $Out $g['esc'].Value $St }
        $pos = $m.Index + $m.Length
    }
    if ($pos -lt $Text.Length) { Add-Run $Out $Text.Substring($pos) $St }
}
$script:RunCache = @{}
function Get-Runs([string]$Text) {
    if ($null -eq $Text) { $Text = '' }
    if ($script:RunCache.ContainsKey($Text)) { return , $script:RunCache[$Text] }
    $out = New-List
    Add-Runs $out $Text @{}
    $script:RunCache[$Text] = $out
    return , $out
}
function Get-Plain([string]$Text) {
    $sb = New-Object Text.StringBuilder
    foreach ($r in (Get-Runs $Text)) { if ($r.ContainsKey('br')) { [void]$sb.Append("`n") } else { [void]$sb.Append([string]$r['t']) } }
    return $sb.ToString()
}

$script:Bmp = New-Object System.Drawing.Bitmap(1, 1)
$script:Gfx = [System.Drawing.Graphics]::FromImage($script:Bmp)
$script:Gfx.PageUnit = [System.Drawing.GraphicsUnit]::Point
$script:Fmt = [System.Drawing.StringFormat]::GenericTypographic
$script:Fonts = @{}
function Get-GdiFont([double]$Sz, [bool]$Bold, [string]$Face) {
    $key = "$Face|$Sz|$Bold"
    if (-not $script:Fonts.ContainsKey($key)) {
        $style = $(if ($Bold) { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular })
        $script:Fonts[$key] = New-Object System.Drawing.Font($Face, [single]$Sz, $style, [System.Drawing.GraphicsUnit]::Point)
    }
    return $script:Fonts[$key]
}
function Get-LineHeight([double]$Sz, [string]$Face = $Font) { return [double](Get-GdiFont $Sz $false $Face).GetHeight($script:Gfx) }
function Measure-Width([string]$Text, [double]$Sz, [bool]$Bold = $false, [string]$Face = $Font) {
    if (-not $Text) { return 0.0 }
    $f = Get-GdiFont $Sz $Bold $Face
    $max = 0.0
    foreach ($seg in $Text.Split("`n")) {
        $w = [double]$script:Gfx.MeasureString($seg, $f, 100000, $script:Fmt).Width
        if ($w -gt $max) { $max = $w }
    }
    return $max * 1.04
}
# Lines a text needs in a box of the given width. The width is cut by 6 percent because
# PowerPoint breaks lines a little earlier than GDI+ does.
function Measure-Lines([string]$Text, [double]$Sz, [double]$Width, [bool]$Bold = $false, [string]$Face = $Font) {
    if ($Width -lt 12) { $Width = 12 }
    if (-not $Text) { return 1 }
    $f = Get-GdiFont $Sz $Bold $Face
    $lh = [double]$f.GetHeight($script:Gfx)
    $box = New-Object System.Drawing.SizeF([single]($Width * 0.94), [single]100000)
    $total = 0
    foreach ($seg in $Text.Split("`n")) {
        if ($seg.Length -eq 0) { $total++; continue }
        $h = [double]$script:Gfx.MeasureString($seg, $f, $box, $script:Fmt).Height
        $total += [int][Math]::Max(1, [Math]::Round($h / $lh))
    }
    return $total
}

# ------------------------------------------------------------------------------------------
# 6. XML helpers
# ------------------------------------------------------------------------------------------
$NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
$NSDECL = "xmlns:a=`"$NS_A`" xmlns:r=`"$NS_R`" xmlns:p=`"$NS_P`""
$REL = $NS_R
$CT = 'application/vnd.openxmlformats-officedocument.presentationml'
$XMLHEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n"
$GRP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'

# all layout numbers below are points on a 960 x 540 slide (13.333 x 7.5 inch)
$SW = 960.0; $SH = 540.0; $MX = 48.0; $CW = 864.0
$TOP = 108.0; $TOP_NOTITLE = 40.0; $BOTTOM = 512.0
$GAP = 14.0
$SCALES = @(1.0, 0.9, 0.8, 0.7)
$SPLIT = 0.8
$MINSCALE = 0.7
$script:LnMul = 1.0
$script:LnPts = 0.0
$script:MediaStem = 'image'
$script:TitleW = $CW
$script:TitleSizes = @(28, 24, 22)
if ($null -ne $script:Tpl) {
    # the slide size and the content area come from the template's content layout
    $script:MediaStem = 'pptxc-image'
    $ti = Get-TplLayoutInfo (Select-TplLayout $script:Tpl 3)
    $SW = [double]$script:Tpl['sw']; $SH = [double]$script:Tpl['sh']
    $tb = $(if ($null -ne $ti['title']) { $ti['title']['box'] } else { $null })
    $cb = $ti['contents'][0]['box']
    if ($null -eq $cb) {
        $cy = $(if ($null -ne $tb) { $tb['y'] + $tb['h'] + 10 } else { $SH * 0.2 })
        $cb = @{ x = $SW * 0.05; y = $cy; w = $SW * 0.9; h = $SH * 0.94 - $cy }
    }
    $MX = [double]$cb['x']; $CW = [double]$cb['w']; $TOP = [double]$cb['y']; $BOTTOM = [double]($cb['y'] + $cb['h'])
    $TOP_NOTITLE = $(if ($null -ne $tb) { [Math]::Min([double]$tb['y'], $TOP) } else { $TOP })
    $script:TitleW = $(if ($null -ne $tb) { [double]$tb['w'] } else { $CW })
    $ts = $(if ($script:Tpl['titleSz'] -gt 0) { [double]$script:Tpl['titleSz'] } else { 44.0 })
    $script:TitleSizes = @([int][Math]::Round($ts), [int][Math]::Round($ts * 0.86), [int][Math]::Round($ts * 0.76))
    $L3 = Select-TplLayout $script:Tpl 3
    $script:LnMul = $(if ([double]$L3['lnSpc'] -gt 0) { [double]$L3['lnSpc'] } else { [double]$script:Tpl['lnSpc'] })
    if ($script:LnMul -lt 0.8) { $script:LnMul = 0.8 }
    $script:LnPts = $(if ([double]$L3['lnPts'] -gt 0) { [double]$L3['lnPts'] } elseif ($L3['lnSpc'] -gt 0) { 0.0 } else { [double]$script:Tpl['lnPts'] })
    $share = ($CW * ($BOTTOM - $TOP)) / ($SW * $SH)
    if ($CW -lt 200 -or ($BOTTOM - $TOP) -lt 120 -or $share -lt 0.3) {
        Add-Warning 0 ("the template's content area is only {0} x {1} pt ({2}% of the slide, layout '{3}'), so slides will be split often. Tell the user; the template may need a body placeholder that fills the slide." -f [Math]::Round($CW), [Math]::Round($BOTTOM - $TOP), [Math]::Round($share * 100), $L3['name'])
    }
    $tb5 = $(if ($null -ne $tb) { [double]$tb['w'] } else { $SW - 2 * $MX })
    if ($CW -lt 0.7 * $tb5) { Add-Warning 0 ("the template's body placeholder (layout '{0}') covers only {1} of the {2} pt the title spans, so tables, cards and diagrams use only that part. Tell the user; another template layout may suit wide content." -f $L3['name'], [Math]::Round($CW), [Math]::Round($tb5)) }
}
function Get-TplPhAttr([int]$Kind, [string]$Role, [int]$N = 0) {
    # the placeholder attributes of the template layout for a slide kind, or '' when it has none
    $i = Get-TplLayoutInfo (Select-TplLayout $script:Tpl $Kind)
    if ($Role -eq 'title') { if ($null -ne $i['title']) { return [string]$i['title']['attr'] }; return '' }
    $list = @($(if ($Kind -eq 4) { $i['cols'] } else { $i['contents'] }))
    if ($list.Count -gt $N) { return [string]$list[$N]['attr'] }
    return ''
}

function E([double]$Pt) { return [long][Math]::Round($Pt * 12700) }
function X([string]$s) {
    if ($null -eq $s) { return '' }
    $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', '')
    return [Security.SecurityElement]::Escape($s)
}
function Get-Xfrm([double]$x, [double]$y, [double]$w, [double]$h, [string]$Tag = 'a:xfrm', [string]$Attr = '') {
    return "<$Tag$Attr><a:off x=`"$(E $x)`" y=`"$(E $y)`"/><a:ext cx=`"$([Math]::Max(0, (E $w)))`" cy=`"$([Math]::Max(0, (E $h)))`"/></$Tag>"
}
$fontX = X $Font
$FILL_ACCENT = '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'
$FILL_TINT = '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="12000"/><a:lumOff val="88000"/></a:schemeClr></a:solidFill>'
$FILL_ACCENT_DARK = '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>'
$FILL_WHITE = '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
function Get-Solid([string]$Hex) { return "<a:solidFill><a:srgbClr val=`"$Hex`"/></a:solidFill>" }

$script:Sid = 1
$script:Rels = New-List
$script:Stat = @{ slides = 0; tables = 0; pictures = 0; shapes = 0; connectors = 0; notes = 0; links = 0; placeholders = 0 }
function Next-Id { $script:Sid++; return $script:Sid }
function Add-Rel([string]$Kind, [string]$Target) {
    foreach ($r in $script:Rels) { if ($r['kind'] -eq $Kind -and $r['target'] -eq $Target) { return [string]$r['id'] } }
    $id = 'rId' + ($script:Rels.Count + 2)
    [void]$script:Rels.Add(@{ kind = $Kind; target = $Target; id = $id })
    return $id
}

function Get-RunXml($r, [int]$Sz, [string]$FillXml, [bool]$Bold = $false, [string]$Face = '') {
    if ($r.ContainsKey('br')) { return '<a:br/>' }
    $at = ' lang="ko-KR" altLang="en-US"'
    if ($Sz -gt 0) { $at += " sz=`"$($Sz * 100)`"" }
    if ($Bold -or $r.ContainsKey('b')) { $at += ' b="1"' }
    if ($r.ContainsKey('i')) { $at += ' i="1"' }
    if ($r.ContainsKey('s')) { $at += ' strike="sngStrike"' }
    $at += ' dirty="0"'
    $inner = $FillXml
    if ($r.ContainsKey('code')) { $inner += '<a:latin typeface="Consolas"/>' }
    elseif ($Face) { $inner += "<a:latin typeface=`"$Face`"/><a:ea typeface=`"$fontX`"/>" }
    if ($r.ContainsKey('href')) {
        $href = [string]$r['href']
        if ($href -match '^(https?|mailto|ftp):') {
            $ok = $true
            try { [void](New-Object Uri($href, [UriKind]::Absolute)) } catch { $ok = $false }
            if ($ok) { $rid = Add-Rel 'link' $href; $inner += "<a:hlinkClick r:id=`"$rid`"/>"; $script:Stat.links++ }
        }
    }
    return "<a:r><a:rPr$at>$inner</a:rPr><a:t>$(X ([string]$r['t']))</a:t></a:r>"
}
$script:MarkupWarns = 0
foreach ($sl in $deck['slides']) {
    Test-Markup ([string]$sl['title']) ([int]$sl['line'])
    foreach ($b in $sl['blocks']) {
        switch ([string]$b['t']) {
            'para' { Test-Markup ([string]$b['text']) ([int]$b['line']) }
            'h3' { Test-Markup ([string]$b['text']) ([int]$b['line']) }
            'table' { foreach ($c in @($b['head'])) { Test-Markup ([string]$c) ([int]$b['line']) }; foreach ($r in $b['rows']) { foreach ($c in @($r)) { Test-Markup ([string]$c) ([int]$b['line']) } } }
            'quote' { foreach ($p in $b['paras']) { Test-Markup ([string]$p['text']) ([int]$p['line']) } }
        }
    }
}

function Get-RunsXml([string]$Text, [int]$Sz, [string]$FillXml = '', [bool]$Bold = $false, [string]$Face = '') {
    $sb = New-Object Text.StringBuilder
    foreach ($r in (Get-Runs $Text)) { [void]$sb.Append((Get-RunXml $r $Sz $FillXml $Bold $Face)) }
    if ($sb.Length -eq 0) { $szAt = ''; if ($Sz -gt 0) { $szAt = ' sz="' + ($Sz * 100) + '"' }; return '<a:endParaRPr lang="ko-KR"' + $szAt + '/>' }
    return $sb.ToString()
}

# ------------------------------------------------------------------------------------------
# 7. regions: what one slide holds, and how tall each piece is
# ------------------------------------------------------------------------------------------
$script:CardWarned = @{}
function Get-Regions($Slide) {
    # <!-- /cards --> ends a run of ### cards, so that what follows is not swallowed by the last card
    $regs = New-List
    $seg = New-List
    foreach ($b in @($Slide['blocks'])) {
        if ($b['t'] -eq 'endcards') { foreach ($r in (Get-SegmentRegions $seg)) { [void]$regs.Add($r) }; $seg = New-List; continue }
        [void]$seg.Add($b)
    }
    foreach ($r in (Get-SegmentRegions $seg)) { [void]$regs.Add($r) }
    return , $regs
}
function Get-SegmentRegions($Blocks) {
    $blocks = @($Blocks)
    $h3 = @(); $first = -1
    for ($i = 0; $i -lt $blocks.Count; $i++) { if ($blocks[$i]['t'] -eq 'h3') { $h3 += $i; if ($first -lt 0) { $first = $i } } }
    $cards = ($h3.Count -ge 2)
    # Where the run of cards ends: at the first block a card cannot hold (a table, a picture,
    # a diagram), or at a plain sentence that follows a blank line after the last card's list
    # (a closing remark, not part of the card). What follows is laid out below the cards.
    $end = $blocks.Count; $why = ''
    if ($cards) {
        for ($i = $first; $i -lt $blocks.Count; $i++) {
            if ($blocks[$i]['t'] -notin @('h3', 'para')) { $end = $i; $why = 'block'; break }
        }
        # the cards in [first, end): where each starts, and its closing remark if it has one
        # (plain sentences after a blank line, at the very end of the card, after other content)
        $starts = @(); for ($i = $first; $i -lt $end; $i++) { if ($blocks[$i]['t'] -eq 'h3') { $starts += $i } }
        $tailOf = {
            param([int]$from, [int]$to)
            # the last sentence or list item that follows a blank line, after the card's own content;
            # it and whatever comes after it (a list under it, say) is the closing remark
            $c = -1
            for ($k = $to - 1; $k -gt $from + 1; $k--) {
                $bk = $blocks[$k]
                if ($bk['t'] -ne 'para') { break }
                if ($bk.ContainsKey('gap') -and $bk['gap']) { $c = $k; break }
            }
            return $c
        }
        if ($starts.Count -ge 2) {
            $lastStart = $starts[$starts.Count - 1]
            $c = & $tailOf $lastStart $end
            if ($c -ge 0) {
                # every other card ending the same way is a format ("Note: ..." in each card): keep it
                $same = $true
                for ($q = 0; $q -lt $starts.Count - 1; $q++) { if ((& $tailOf $starts[$q] $starts[$q + 1]) -lt 0) { $same = $false; break } }
                if (-not $same) { $end = $c; $why = 'para' }
            }
        }
        $n3 = 0; for ($i = $first; $i -lt $end; $i++) { if ($blocks[$i]['t'] -eq 'h3') { $n3++ } }
        if ($n3 -lt 2) { $cards = $false; $end = $blocks.Count; $why = '' }
        # a top-level numbered list right after the bullets of the last card (no blank line
        # between) is often the slide's own list run into the card: say so, keep it in the card
        if ($cards -and $starts.Count -ge 2) {
            $ls = $starts[$starts.Count - 1]
            for ($k = $ls + 2; $k -lt $end; $k++) {
                $p0 = $blocks[$k - 1]; $p1 = $blocks[$k]
                if ($p0['t'] -eq 'para' -and $p1['t'] -eq 'para' -and $p0['kind'] -eq 'b' -and $p1['kind'] -eq 'n' -and [int]$p1['lvl'] -eq 0 -and -not $p1['gap']) {
                    if (-not $script:CardWarned.ContainsKey("num$([int]$p1['line'])")) {
                        $script:CardWarned["num$([int]$p1['line'])"] = 1
                        # (this says it already: no second warning about the card's length)
                        $script:CardWarned[[int]$blocks[$ls]['line']] = 1
                        Add-Warning ([int]$p1['line']) "a numbered list starts right after the bullets of the last ### card, so it was kept inside that card. If it belongs to the slide, not the card, put <!-- /cards --> before it."
                    }
                    break
                }
            }
        }
    }
    if ($why -and -not $script:CardWarned.ContainsKey("end$([int]$blocks[$end]['line'])")) {
        $script:CardWarned["end$([int]$blocks[$end]['line'])"] = 1
        if ($why -eq 'block') { Add-Warning ([int]$blocks[$end]['line']) "the $($blocks[$end]['t']) after the ### cards was placed below the cards: a card holds only short text and lists. Put <!-- /cards --> before it to say so, and the warning goes away." }
        else { Add-Warning ([int]$blocks[$end]['line']) "the text after the last ### card (a sentence or a list after a blank line) was placed below the cards, because a blank line comes before it and the other cards do not end that way. If it belongs inside the card, remove the blank line; if not, put <!-- /cards --> before it." }
    }
    $regs = New-List
    $text = $null
    $limit = $(if ($cards) { $first } else { $blocks.Count })
    for ($i = 0; $i -lt $limit; $i++) {
        $b = $blocks[$i]
        if ($b['t'] -eq 'h3') { $b = @{ t = 'para'; kind = 'h'; lvl = 0; text = $b['text']; line = $b['line'] } }
        if ($b['t'] -eq 'para') {
            if ($null -eq $text) { $text = @{ t = 'text'; paras = (New-List); line = $b['line']; _m = @{} }; [void]$regs.Add($text) }
            [void]$text['paras'].Add($b)
            continue
        }
        $text = $null
        $b['_m'] = @{}
        [void]$regs.Add($b)
    }
    if ($cards) {
        $all = New-List; $c = $null
        for ($i = $first; $i -lt $end; $i++) {
            $b = $blocks[$i]
            if ($b['t'] -eq 'h3') { $c = @{ title = $b['text']; paras = (New-List); line = $b['line'] }; [void]$all.Add($c) }
            else { [void]$c['paras'].Add($b) }
        }
        # self-check: a last card far longer than the others usually swallowed the lines after it
        if ($all.Count -ge 2) {
            $lastN = $all[$all.Count - 1]['paras'].Count; $maxN = 0
            for ($q = 0; $q -lt $all.Count - 1; $q++) { if ($all[$q]['paras'].Count -gt $maxN) { $maxN = $all[$q]['paras'].Count } }
            if ($lastN -ge 4 -and $lastN -ge 2 * [Math]::Max(1, $maxN) -and -not $script:CardWarned.ContainsKey([int]$all[$all.Count - 1]['line'])) {
                $script:CardWarned[[int]$all[$all.Count - 1]['line']] = 1
                Add-Warning ([int]$all[$all.Count - 1]['line']) "the last ### card holds $lastN lines, the others at most $maxN. Everything after a ### belongs to that card: if the lines after it are not part of the card, put <!-- /cards --> before them."
            }
        }
        $chunks = [int][Math]::Ceiling($all.Count / 6.0)
        $per = [int][Math]::Ceiling($all.Count / [double]$chunks)
        for ($k = 0; $k -lt $all.Count; $k += $per) {
            $part = New-List
            for ($j = $k; $j -lt [Math]::Min($all.Count, $k + $per); $j++) { [void]$part.Add($all[$j]) }
            [void]$regs.Add(@{ t = 'cards'; cards = $part; line = $part[0]['line']; _m = @{} })
        }
        if ($end -lt $blocks.Count) {
            $rest = New-List; for ($i = $end; $i -lt $blocks.Count; $i++) { [void]$rest.Add($blocks[$i]) }
            foreach ($r in (Get-SegmentRegions $rest)) { [void]$regs.Add($r) }
        }
    }
    return , $regs
}

function Get-TextSizes([double]$s) { return @([int][Math]::Round(20 * $s), [int][Math]::Round(17 * $s), [int][Math]::Round(15 * $s)) }
function Get-ParaHeight($p, [double]$W, $sz, [bool]$First) {
    $kind = [string]$p['kind']; $lvl = [int]$p['lvl']
    $size = $(if ($kind -in @('p', 'h')) { $sz[0] } else { $sz[$lvl] })
    $ind = $(if ($kind -in @('b', 'n')) { 20 + 24 * $lvl } else { 0 })
    $lines = Measure-Lines (Get-Plain ([string]$p['text'])) $size ($W - 14.4 - $ind) ($kind -eq 'h')
    $gap = $(if ($First) { 0 } elseif ($kind -in @('b', 'n') -and $lvl -gt 0) { 3 } else { 7 })
    $lh = $(if ($script:LnPts -gt 0) { $script:LnPts } else { (Get-LineHeight $size) * $script:LnMul })
    return $lines * $lh + $gap
}
function Measure-Text($rg, [double]$W, [double]$s) {
    $sz = Get-TextSizes $s; $h = 8.0; $first = $true
    foreach ($p in $rg['paras']) { $h += Get-ParaHeight $p $W $sz $first; $first = $false }
    return $h
}

$NUM_RX = '^[\s+\-\u2212\u00B1]?[\d][\d,.]*\s*(%|[A-Za-z\uAC00-\uD7A3]{0,3})$'
function Measure-Table($rg, [double]$W, [double]$s) {
    $sz = [int][Math]::Max(10, [Math]::Round(14 * $s))
    $ncol = [Math]::Max(1, @($rg['head']).Count)
    foreach ($r in $rg['rows']) { if (@($r).Count -gt $ncol) { $ncol = @($r).Count } }
    $nat = New-Object double[] $ncol
    $numeric = New-Object bool[] $ncol
    for ($c = 0; $c -lt $ncol; $c++) {
        $numeric[$c] = ($rg['rows'].Count -gt 0)
        $hw = $(if ($c -lt @($rg['head']).Count) { Measure-Width (Get-Plain ([string]$rg['head'][$c])) $sz $true } else { 0 })
        $nat[$c] = $hw
        # a column of numbers: every cell is a number, all with the same unit; "1team, 2team"
        # (one digit and a word) is a name, not an amount
        $units = @{}; $big = $false
        foreach ($r in $rg['rows']) {
            $v = $(if ($c -lt @($r).Count) { Get-Plain ([string]$r[$c]) } else { '' })
            $cellW = Measure-Width $v $sz
            if ($cellW -gt $nat[$c]) { $nat[$c] = $cellW }
            $tv = $v.Trim()
            if (-not $tv) { continue }
            if ($tv -match $NUM_RX) { $units[$Matches[1]] = 1; if ($tv -match '\d\D*\d|[,.]') { $big = $true } } else { $numeric[$c] = $false }
        }
        if ($units.Count -gt 1) { $numeric[$c] = $false }
        elseif ($units.Count -eq 1) { $u = @($units.Keys)[0]; if ($u -and $u -ne '%' -and -not $big) { $numeric[$c] = $false } }
        $nat[$c] = [Math]::Min($W * 0.5, [Math]::Max(40, $nat[$c] + 22))
    }
    $sum = 0.0; foreach ($v in $nat) { $sum += $v }
    $cols = New-Object double[] $ncol
    for ($c = 0; $c -lt $ncol; $c++) { $cols[$c] = [Math]::Max(36, $nat[$c] / $sum * $W) }
    $sum = 0.0; foreach ($v in $cols) { $sum += $v }
    for ($c = 0; $c -lt $ncol; $c++) { $cols[$c] = $cols[$c] / $sum * $W }
    $lh = Get-LineHeight $sz
    $rowH = New-List
    $headH = 0.0
    $allRows = New-List; [void]$allRows.Add($rg['head']); foreach ($r in $rg['rows']) { [void]$allRows.Add($r) }
    $ri = 0
    foreach ($r in $allRows) {
        $max = 1
        for ($c = 0; $c -lt $ncol; $c++) {
            $v = $(if ($c -lt @($r).Count) { Get-Plain ([string]$r[$c]) } else { '' })
            $n = Measure-Lines $v $sz ($cols[$c] - 16) ($ri -eq 0)
            if ($n -gt $max) { $max = $n }
        }
        $h = $max * $lh + 11
        if ($ri -eq 0) { $headH = $h } else { [void]$rowH.Add($h) }
        $ri++
    }
    $total = $headH; foreach ($h in $rowH) { $total += $h }
    return @{ sz = $sz; ncol = $ncol; cols = $cols; headH = $headH; rowH = $rowH; h = $total + 4; numeric = $numeric }
}

function Measure-Cards($rg, [double]$W, [double]$s) {
    $n = $rg['cards'].Count
    $cols = $(if ($n -le 4) { $n } else { [int][Math]::Ceiling($n / 2.0) })
    $rows = [int][Math]::Ceiling($n / [double]$cols)
    $cw = ($W - $GAP * ($cols - 1)) / $cols
    $tsz = [int][Math]::Round(17 * $s); $bsz = [int][Math]::Round(14 * $s)
    $maxH = 0.0
    foreach ($c in $rg['cards']) {
        $h = 26 + (Measure-Lines (Get-Plain ([string]$c['title'])) $tsz ($cw - 26) $true) * (Get-LineHeight $tsz)
        foreach ($p in $c['paras']) {
            $ind = $(if ($p['kind'] -in @('b', 'n')) { 14 * ([int]$p['lvl'] + 1) } else { 0 })
            $h += 5 + (Measure-Lines (Get-Plain ([string]$p['text'])) $bsz ($cw - 26 - $ind) ($p['kind'] -eq 'h')) * (Get-LineHeight $bsz)
        }
        if ($h -gt $maxH) { $maxH = $h }
    }
    return @{ cols = $cols; rows = $rows; cw = $cw; ch = $maxH; h = $rows * $maxH + $GAP * ($rows - 1); tsz = $tsz; bsz = $bsz }
}

function Measure-Code($rg, [double]$W, [double]$s) {
    $sz = [int][Math]::Max(9, [Math]::Round(13 * $s)); $n = 0
    foreach ($l in $rg['lines']) { $n += Measure-Lines ([string]$l) $sz ($W - 24) $false 'Consolas' }
    return @{ sz = $sz; h = 20 + $n * (Get-LineHeight $sz 'Consolas') }
}
function Measure-Quote($rg, [double]$W, [double]$s) {
    $sz = [int][Math]::Round(17 * $s); $h = 24.0; $first = $true
    foreach ($p in $rg['paras']) { $h += (Measure-Lines (Get-Plain ([string]$p['text'])) $sz ($W - 40)) * (Get-LineHeight $sz) + $(if ($first) { 0 } else { 6 }); $first = $false }
    return @{ sz = $sz; h = $h }
}

# A sequence diagram: a header row of participant boxes, then one band per message or note.
# A band is as tall as its wrapped label needs, so a long label never runs over the next arrow.
function Get-SeqText($r) {
    if ($r['k'] -eq 'msg' -and [int]$r['n'] -gt 0) { return "$($r['n']). $($r['text'])" }
    return [string]$r['text']
}
function Get-SeqSpan($rg, $r, [double]$colW) {
    $ids = @($rg['parts'].Keys)
    if ($r['k'] -eq 'msg') {
        $ia = [array]::IndexOf($ids, [string]$r['a']); $ib = [array]::IndexOf($ids, [string]$r['b'])
        if ($ia -eq $ib) { return @(($colW * 0.9 - 8), 'self') }
        return @(([Math]::Abs($ib - $ia) * $colW - 14), 'line')
    }
    $n = @($r['ids']).Count
    if ($r['w'] -eq 'over' -and $n -gt 1) {
        $ix = @($r['ids'] | ForEach-Object { [array]::IndexOf($ids, [string]$_) })
        $span = (($ix | Measure-Object -Maximum).Maximum - ($ix | Measure-Object -Minimum).Minimum) * $colW + $colW * 0.8
        return @(($span - 16), 'note')
    }
    return @(($colW * 0.86 - 16), 'note')
}
function Measure-Sequence($rg, [double]$W, [double]$s) {
    $np = [Math]::Max(1, $rg['parts'].Count)
    $colW = $W / $np
    $bw = [Math]::Min(180.0, $colW * 0.84)
    $hsz = [int][Math]::Max(10, [Math]::Round(14 * $s)); $sz = [int][Math]::Max(9, [Math]::Round(12 * $s))
    $lines = 1
    foreach ($id in $rg['parts'].Keys) { $n = Measure-Lines (Get-Plain ([string]$rg['parts'][$id])) $hsz ($bw - 12) $true; if ($n -gt $lines) { $lines = $n } }
    $headH = [Math]::Max(34.0, $lines * (Get-LineHeight $hsz) + 14)
    $lh = Get-LineHeight $sz
    $rowH = New-List; $total = 0.0
    foreach ($r in $rg['rows']) {
        $sp = Get-SeqSpan $rg $r $colW
        $n = Measure-Lines (Get-Plain (Get-SeqText $r)) $sz ([double]$sp[0])
        if (-not (Get-SeqText $r)) { $n = 0 }
        switch ([string]$sp[1]) {
            'line' { $h = [Math]::Max(26.0 * $s, $n * $lh + 14) }
            'self' { $h = $n * $lh + 30 }
            default { $h = $n * $lh + 18 }
        }
        [void]$rowH.Add($h); $total += $h
    }
    return @{ colW = $colW; bw = $bw; hsz = $hsz; sz = $sz; headH = $headH; rowH = $rowH; h = $headH + 12 + $total + 10 }
}

$script:Media = @{}
$script:MediaOrder = New-List
function Get-ImageInfo($rg) {
    if ($rg.ContainsKey('info')) { return $rg['info'] }
    $rg['info'] = $null
    $p = ([string]$rg['path']).Trim()
    if ($p -match '^(https?|ftp):') { Add-Warning ([int]$rg['line']) "a web picture cannot be fetched ($p). Save the picture next to the deck file and use its file name."; return $null }
    $p = $p -replace '^file:/+', ''
    try { $p = [Uri]::UnescapeDataString($p) } catch { }
    $full = $p
    if (-not [IO.Path]::IsPathRooted($p)) { $full = Join-Path $deckDir $p }
    if (-not (Test-Path -LiteralPath $full -PathType Leaf)) { Add-Warning ([int]$rg['line']) "picture not found: $p. A placeholder box was put in its place."; return $null }
    $full = (Resolve-Path -LiteralPath $full).ProviderPath
    $key = $full.ToLowerInvariant()
    if (-not $script:Media.ContainsKey($key)) {
        $e = [IO.Path]::GetExtension($full).ToLowerInvariant()
        $ctype = @{ '.png' = 'image/png'; '.jpg' = 'image/jpeg'; '.jpeg' = 'image/jpeg'; '.gif' = 'image/gif'; '.bmp' = 'image/bmp' }[$e]
        if (-not $ctype) { Add-Warning ([int]$rg['line']) "picture type '$e' is not supported (use png, jpg, gif or bmp): $p. A placeholder box was put in its place."; return $null }
        $w = 0; $h = 0
        try { $im = [System.Drawing.Image]::FromFile($full); try { $w = $im.Width; $h = $im.Height } finally { $im.Dispose() } }
        catch { Add-Warning ([int]$rg['line']) "picture could not be read: $p. A placeholder box was put in its place."; return $null }
        $no = $script:MediaOrder.Count + 1
        $script:Media[$key] = @{ key = $key; file = $full; ct = $ctype; ext = $e.TrimStart('.'); w = $w; h = $h; uri = "/ppt/media/$($script:MediaStem)$no$e" }
        [void]$script:MediaOrder.Add($key)
    }
    $rg['info'] = $script:Media[$key]
    return $rg['info']
}

$script:DgState = $null; $script:DgAdj = $null; $script:DgEdges = $null; $script:DgBack = $null
function Visit-Node([string]$Id) {
    $script:DgState[$Id] = 1
    foreach ($ei in $script:DgAdj[$Id]) {
        $to = [string]$script:DgEdges[$ei]['b']
        if ($to -eq $Id) { $script:DgBack[$ei] = 2; continue }
        $st = $script:DgState[$to]
        if ($st -eq 1) { $script:DgBack[$ei] = 1 } elseif (-not $st) { Visit-Node $to }
    }
    $script:DgState[$Id] = 2
}
function Get-DiagramPlan($rg) {
    if ($rg.ContainsKey('plan')) { return $rg['plan'] }
    $ids = @($rg['nodes'].Keys)
    $edges = @($rg['edges'])
    $script:DgState = @{}; $script:DgAdj = @{}; $script:DgEdges = $edges; $script:DgBack = @{}
    foreach ($id in $ids) { $script:DgAdj[$id] = New-List }
    for ($i = 0; $i -lt $edges.Count; $i++) { [void]$script:DgAdj[[string]$edges[$i]['a']].Add($i) }
    foreach ($id in $ids) { if (-not $script:DgState[$id]) { Visit-Node $id } }
    $layer = @{}; foreach ($id in $ids) { $layer[$id] = 0 }
    for ($pass = 0; $pass -lt $ids.Count; $pass++) {
        $changed = $false
        for ($i = 0; $i -lt $edges.Count; $i++) {
            if ($script:DgBack.ContainsKey($i)) { continue }
            $a = [string]$edges[$i]['a']; $b = [string]$edges[$i]['b']
            if ($layer[$b] -lt $layer[$a] + 1) { $layer[$b] = $layer[$a] + 1; $changed = $true }
        }
        if (-not $changed) { break }
    }
    $nL = 0; foreach ($id in $ids) { if ($layer[$id] + 1 -gt $nL) { $nL = $layer[$id] + 1 } }
    $order = @{}; $layers = New-List
    for ($L = 0; $L -lt $nL; $L++) {
        $members = New-List
        $idx = 0
        foreach ($id in $ids) {
            if ($layer[$id] -eq $L) {
                $sum = 0.0; $cnt = 0
                for ($i = 0; $i -lt $edges.Count; $i++) {
                    if ($script:DgBack.ContainsKey($i)) { continue }
                    if ([string]$edges[$i]['b'] -eq $id -and $order.ContainsKey([string]$edges[$i]['a'])) { $sum += $order[[string]$edges[$i]['a']]; $cnt++ }
                }
                $key = $(if ($cnt -gt 0) { $sum / $cnt } else { 1000 + $idx })
                [void]$members.Add(@{ id = $id; key = [double]$key; idx = $idx })
            }
            $idx++
        }
        $sorted = @($members | Sort-Object @{ Expression = { $_['key'] } }, @{ Expression = { $_['idx'] } })
        $names = New-List; $pos = 0
        foreach ($m in $sorted) { $order[[string]$m['id']] = $pos; [void]$names.Add([string]$m['id']); $pos++ }
        [void]$layers.Add($names)
    }
    $maxR = 1; foreach ($l in $layers) { if ($l.Count -gt $maxR) { $maxR = $l.Count } }
    # a chain of states whose last state returns to the first is a state machine: lay it out as a ring
    # (the start and end dots of a state machine do not count: they sit outside the ring)
    $ring = $false
    $core = @($ids | Where-Object { -not $rg['kinds'].ContainsKey($_) })
    $chain = New-List
    if ($core.Count -ge 3 -and $core.Count -le 8) {
        $byLayer = @{}
        foreach ($id in $core) { $byLayer[[int]$layer[$id]] = $id }
        if ($byLayer.Count -eq $core.Count) {
            $lo = ($byLayer.Keys | Measure-Object -Minimum).Minimum; $hi = ($byLayer.Keys | Measure-Object -Maximum).Maximum
            for ($i = 0; $i -lt $edges.Count; $i++) {
                if ($script:DgBack.ContainsKey($i) -and $script:DgBack[$i] -eq 1 -and $edges[$i]['a'] -eq $byLayer[[int]$hi] -and $edges[$i]['b'] -eq $byLayer[[int]$lo]) { $ring = $true }
            }
            if ($ring) { foreach ($k in ($byLayer.Keys | Sort-Object)) { [void]$chain.Add([string]$byLayer[$k]) } }
        }
    }
    # a long left-to-right flow wraps onto more rows (a snake: the second row runs back right to
    # left), so that its boxes keep readable names and the arrow text has room between them
    $wrap = 1; $perRow = [Math]::Max(1, $nL)
    if (-not $ring -and $rg['dir'] -ne 'TB' -and $nL -ge 6) {
        $wordW = 0.0; foreach ($id in $core) { foreach ($wd in ((Get-Plain ([string]$rg['nodes'][$id])) -split '\s+')) { $ww = Measure-Width $wd 12; if ($ww -gt $wordW) { $wordW = $ww } } }
        $labW = 0.0; foreach ($e in $edges) { if ($e['label']) { $lw0 = [Math]::Min(180.0, (Measure-Width (Get-Plain ([string]$e['label'])) 11) + 16); if ($lw0 -gt $labW) { $labW = $lw0 } } }
        $needCol = [Math]::Max($wordW / 0.92 + 30, 70.0) + [Math]::Max(34.0, $labW + 14)
        $fitN = [int][Math]::Max(3, [Math]::Floor(880.0 / $needCol))
        if ($nL -gt $fitN) {
            $rows = [int][Math]::Ceiling($nL / [double]$fitN)
            # only a single line of boxes wraps; two side-by-side lines would get mixed up
            # (a few short branches, two boxes in a layer, still wrap)
            $wide = 0; foreach ($l in $layers) { if ($l.Count -gt 1) { $wide++ } }
            if ($maxR -le 2 -and $wide -le [Math]::Max(1, [Math]::Floor($nL / 3)) -and $rows * $maxR -le 6) {
                # the turn at a row's end goes between two single boxes: a branch at the turn
                # puts two boxes in the turn column and the rows get tangled
                $single = { param([int]$L) return ($L -ge $nL -or $layers[$L].Count -le 1) }
                $found = 0
                foreach ($rr in @($rows, ($rows + 1))) {
                    if ($rr * $maxR -gt 6) { continue }
                    for ($pr = [int][Math]::Ceiling($nL / [double]$rr); $pr -le $fitN; $pr++) {
                        if ([Math]::Ceiling($nL / [double]$pr) -ne $rr) { continue }
                        $ok = $true
                        for ($cut = $pr; $cut -lt $nL; $cut += $pr) { if (-not ((& $single ($cut - 1)) -and (& $single $cut))) { $ok = $false; break } }
                        # and the only arrow from one row to the next is the one at the turn: a
                        # branch that skips across the turn runs over the rows
                        if ($ok) {
                            foreach ($e in $edges) {
                                if (-not $layer.ContainsKey([string]$e['a']) -or -not $layer.ContainsKey([string]$e['b'])) { continue }
                                $la = [int]$layer[[string]$e['a']]; $lb = [int]$layer[[string]$e['b']]
                                # an arrow going back is drawn round the rows anyway
                                if ($lb -le $la) { continue }
                                if ([Math]::Floor($la / $pr) -eq [Math]::Floor($lb / $pr)) { continue }
                                $lo2 = [Math]::Min($la, $lb); $hi2 = [Math]::Max($la, $lb)
                                if (-not ($hi2 -eq $lo2 + 1 -and $hi2 % $pr -eq 0)) { $ok = $false; break }
                            }
                        }
                        if ($ok) { $found = $pr; break }
                    }
                    if ($found) { $wrap = $rr; $perRow = $found; break }
                }
                # no clean turn: still wrap (one long row of tiny boxes is worse); arrows that
                # end up crossing are reported by the drawing check
                if (-not $found) { $wrap = $rows; $perRow = [int][Math]::Ceiling($nL / [double]$rows) }
            }
        }
    }
    $rg['plan'] = @{ layer = $layer; order = $order; layers = $layers; nL = [Math]::Max(1, $nL); maxR = $maxR; back = $script:DgBack; ring = $ring; chain = $chain; wrap = $wrap; perRow = $perRow }
    if ($ids.Count -gt 24) { Add-Warning ([int]$rg['line']) "the diagram has $($ids.Count) nodes; boxes will be small. Split it into two diagrams." }
    return $rg['plan']
}

# min = the least height the region can live with, want = the height it would like
function Get-RegionSize($rg, [double]$W, [double]$s) {
    $key = "$([Math]::Round($W, 1))|$s"
    if ($rg['_m'].ContainsKey($key)) { return $rg['_m'][$key] }
    $r = $null
    switch ([string]$rg['t']) {
        'text' { $h = Measure-Text $rg $W $s; $r = @{ min = $h; want = $h } }
        'table' { $m = Measure-Table $rg $W $s; $r = @{ min = $m['h']; want = $m['h']; m = $m } }
        'cards' { $m = Measure-Cards $rg $W $s; $r = @{ min = $m['h']; want = $m['h']; m = $m } }
        'code' { $m = Measure-Code $rg $W $s; $r = @{ min = $m['h']; want = $m['h']; m = $m } }
        'quote' { $m = Measure-Quote $rg $W $s; $r = @{ min = $m['h']; want = $m['h']; m = $m } }
        'image' {
            $info = Get-ImageInfo $rg
            if ($null -eq $info) { $r = @{ min = 90.0; want = 150.0 } }
            else {
                $pct = $(if ([double]$rg['width'] -gt 0 -and -not $rg.ContainsKey('incol')) { [Math]::Min(100.0, [double]$rg['width']) } else { 100.0 })
                $tw = [Math]::Min($W * $pct / 100.0, $info['w'] * 0.75 * 2)
                $want = $tw * $info['h'] / [Math]::Max(1, $info['w'])
                $r = @{ min = [Math]::Min($want, 150.0 * $s); want = $want }
            }
        }
        'diagram' {
            $plan = Get-DiagramPlan $rg
            $n = $(if ($rg['dir'] -eq 'TB') { $plan['nL'] } else { $plan['maxR'] * [int]$plan['wrap'] })
            # an arrow from a box to itself needs room above or below the boxes
            $loopRoom = 0.0; foreach ($e in $rg['edges']) { if ($e['a'] -eq $e['b']) { $loopRoom = 50.0 } }
            $r = @{ min = [Math]::Max(90.0, $n * 46.0 * $s); want = [Math]::Max(160.0, $n * 104.0 + $loopRoom) }
            if ($plan['ring']) { $r = $(if ($plan['chain'].Count -gt 4) { @{ min = 300.0; want = 400.0 } } else { @{ min = 250.0; want = 340.0 } }) }
        }
        'sequence' { $m = Measure-Sequence $rg $W $s; $r = @{ min = $m['h']; want = $m['h'] + 6 * $rg['rows'].Count; m = $m } }
    }
    $rg['_m'][$key] = $r
    return $r
}

function Test-Fit($Regs, [double]$W, [double]$H, [double]$s) {
    $need = 0.0; $n = 0
    foreach ($rg in $Regs) { $need += (Get-RegionSize $rg $W $s)['min']; $n++ }
    return (($need + $GAP * $s * ($n - 1)) -le ($H + 0.5))
}
function Get-BestScale($Regs, [double]$W, [double]$H) {
    foreach ($s in $SCALES) { if (Test-Fit $Regs $W $H $s) { return $s } }
    return 0.0
}

function Copy-Region($rg) { $c = $rg.Clone(); $c['_m'] = @{}; return $c }
# Cuts a region so that its head fits in the given height. Returns $null when it cannot be cut.
function Split-Region($rg, [double]$W, [double]$H, [double]$s) {
    switch ([string]$rg['t']) {
        'text' {
            $sz = Get-TextSizes $s; $acc = 8.0; $k = 0
            foreach ($p in $rg['paras']) {
                $acc += Get-ParaHeight $p $W $sz ($k -eq 0)
                if ($acc -gt $H -and $k -gt 0) { break }
                $k++
            }
            if ($k -ge $rg['paras'].Count) { $k = $rg['paras'].Count - 1 }
            if ($k -gt 1 -and $rg['paras'][$k - 1]['kind'] -eq 'h') { $k-- }
            if ($k -lt 1) { return $null }
            $a = Copy-Region $rg; $b = Copy-Region $rg
            $a['paras'] = New-List; $b['paras'] = New-List
            for ($i = 0; $i -lt $rg['paras'].Count; $i++) { if ($i -lt $k) { [void]$a['paras'].Add($rg['paras'][$i]) } else { [void]$b['paras'].Add($rg['paras'][$i]) } }
            $b['line'] = $b['paras'][0]['line']
            return @{ head = $a; tail = $b }
        }
        'table' {
            $m = Measure-Table $rg $W $s
            $acc = $m['headH'] + 4; $k = 0
            foreach ($rh in $m['rowH']) { if ($acc + $rh -gt $H -and $k -gt 0) { break }; $acc += $rh; $k++ }
            if ($k -ge $rg['rows'].Count) { $k = $rg['rows'].Count - 1 }
            if ($k -lt 1) { return $null }
            # the same number of rows on every page (10, 10, 10 rather than 14, 14, 2)
            $N = $rg['rows'].Count; $k = [int][Math]::Ceiling($N / [Math]::Ceiling($N / [double]$k))
            $a = Copy-Region $rg; $b = Copy-Region $rg
            $a['rows'] = New-List; $b['rows'] = New-List
            for ($i = 0; $i -lt $rg['rows'].Count; $i++) { if ($i -lt $k) { [void]$a['rows'].Add($rg['rows'][$i]) } else { [void]$b['rows'].Add($rg['rows'][$i]) } }
            return @{ head = $a; tail = $b }
        }
        'code' {
            $sz = [int][Math]::Max(9, [Math]::Round(13 * $s)); $lh = Get-LineHeight $sz 'Consolas'
            $acc = 20.0; $k = 0
            foreach ($l in $rg['lines']) { $n = Measure-Lines ([string]$l) $sz ($W - 24) $false 'Consolas'; if ($acc + $n * $lh -gt $H -and $k -gt 0) { break }; $acc += $n * $lh; $k++ }
            if ($k -ge $rg['lines'].Count) { $k = $rg['lines'].Count - 1 }
            if ($k -lt 1) { return $null }
            $a = Copy-Region $rg; $b = Copy-Region $rg
            $a['lines'] = New-List; $b['lines'] = New-List
            for ($i = 0; $i -lt $rg['lines'].Count; $i++) { if ($i -lt $k) { [void]$a['lines'].Add($rg['lines'][$i]) } else { [void]$b['lines'].Add($rg['lines'][$i]) } }
            return @{ head = $a; tail = $b }
        }
        'sequence' {
            # the participant header is drawn again on the next slide; the numbers run on
            $m = Measure-Sequence $rg $W $s
            $acc = $m['headH'] + 22; $k = 0
            foreach ($rh in $m['rowH']) { if ($acc + $rh -gt $H -and $k -gt 0) { break }; $acc += $rh; $k++ }
            if ($k -ge $rg['rows'].Count) { $k = $rg['rows'].Count - 1 }
            if ($k -lt 1) { return $null }
            $N = $rg['rows'].Count; $k = [int][Math]::Ceiling($N / [Math]::Ceiling($N / [double]$k))
            # a page of notes alone reads as cut off: the last message goes with them
            $lastMsg = -1; for ($i = 0; $i -lt $N; $i++) { if ([string]$rg['rows'][$i]['k'] -ne 'note') { $lastMsg = $i } }
            if ($lastMsg -ge 1 -and $lastMsg -lt $k) { $k = $lastMsg }
            $a = Copy-Region $rg; $b = Copy-Region $rg
            $a['rows'] = New-List; $b['rows'] = New-List
            for ($i = 0; $i -lt $rg['rows'].Count; $i++) { if ($i -lt $k) { [void]$a['rows'].Add($rg['rows'][$i]) } else { [void]$b['rows'].Add($rg['rows'][$i]) } }
            $b['line'] = $b['rows'][0]['line']
            return @{ head = $a; tail = $b }
        }
        'cards' {
            $m = Measure-Cards $rg $W $s
            if ($m['rows'] -lt 2) { return $null }
            $a = Copy-Region $rg; $b = Copy-Region $rg
            $a['cards'] = New-List; $b['cards'] = New-List
            for ($i = 0; $i -lt $rg['cards'].Count; $i++) { if ($i -lt $m['cols']) { [void]$a['cards'].Add($rg['cards'][$i]) } else { [void]$b['cards'].Add($rg['cards'][$i]) } }
            return @{ head = $a; tail = $b }
        }
    }
    return $null
}

# Spreads the regions of a slide over as many pages as they need.
function Split-Pages($Regs, [double]$W, [double]$H) {
    $pages = New-List
    $queue = New-List; foreach ($r in $Regs) { [void]$queue.Add($r) }
    $guard = 0; $cut = $false
    while ($queue.Count -gt 0 -and $guard -lt 300) {
        $guard++
        $all = @($queue)
        if ($cut -and (Test-Fit $all $W $H $SPLIT)) { [void]$pages.Add(@{ regs = $all; s = $SPLIT }); break }
        if ($all.Count -eq 1 -and $all[0]['t'] -eq 'text' -and $pages.Count -eq 0 -and (Get-RegionSize $all[0] $W 1.15)['min'] -le $H * 0.62) {
            [void]$pages.Add(@{ regs = $all; s = 1.15 }); break
        }
        $s = Get-BestScale $all $W $H
        if ($s -gt 0 -and -not ($cut -and $s -lt $SPLIT)) { [void]$pages.Add(@{ regs = $all; s = $s }); break }
        $k = 0
        for ($n = $all.Count - 1; $n -ge 1; $n--) { if (Test-Fit @($all[0..($n - 1)]) $W $H $SPLIT) { $k = $n; break } }
        if ($k -ge 1) {
            $part = New-List; for ($i = 0; $i -lt $k; $i++) { [void]$part.Add($all[$i]) }
            $used = 0.0; foreach ($rg in $part) { $used += (Get-RegionSize $rg $W $SPLIT)['min'] + $GAP * $SPLIT }
            $left = $H - $used
            $tailFirst = $null
            if ($left -ge $H * 0.4) {
                $pair = Split-Region $all[$k] $W $left $SPLIT
                if ($null -ne $pair -and (Get-RegionSize $pair['head'] $W $SPLIT)['min'] -le $left + 0.5) { [void]$part.Add($pair['head']); $tailFirst = $pair['tail'] }
            }
            for ($i = 0; $i -lt $k; $i++) { $queue.RemoveAt(0) }
            if ($null -ne $tailFirst) { $queue[0] = $tailFirst }
            $ps = Get-BestScale @($part) $W $H
            if ($ps -le 0 -or $null -ne $tailFirst) { $ps = $SPLIT }
            if ($null -ne $tailFirst) { $cut = $true }
            [void]$pages.Add(@{ regs = @($part); s = $ps })
            continue
        }
        $pair = Split-Region $all[0] $W $H $SPLIT
        if ($null -eq $pair) {
            if (-not (Test-Fit @($all[0]) $W $H $MINSCALE)) {
                Add-Warning ([int]$all[0]['line']) "a $($all[0]['t']) block is taller than one slide even at the smallest text size; it runs past the bottom edge. Shorten it or split it by hand."
            }
            [void]$pages.Add(@{ regs = @($all[0]); s = $MINSCALE })
            $queue.RemoveAt(0)
        } else {
            [void]$pages.Add(@{ regs = @($pair['head']); s = $SPLIT })
            $queue[0] = $pair['tail']; $cut = $true
        }
    }
    return , $pages
}

# Gives every region its rectangle, top to bottom. Pictures and diagrams take what is left.
function Set-Stack($Regs, [double]$X0, [double]$Y0, [double]$W, [double]$H, [double]$s) {
    $placed = New-List
    $sizes = New-List; $fixed = 0.0; $flex = 0
    foreach ($rg in $Regs) {
        $m = Get-RegionSize $rg $W $s
        [void]$sizes.Add($m); $fixed += $m['min']
        if ($m['want'] -gt $m['min'] + 0.5) { $flex++ }
    }
    $gap = $GAP * $s
    $left = $H - $fixed - $gap * (@($Regs).Count - 1)
    $y = $Y0; $i = 0
    foreach ($rg in $Regs) {
        $m = $sizes[$i]; $rh = [double]$m['min']
        if ($m['want'] -gt $m['min'] + 0.5 -and $left -gt 0) {
            $add = [Math]::Min($m['want'] - $m['min'], $left / [Math]::Max(1, $flex))
            $rh += $add; $left -= $add; $flex--
        }
        if (@($Regs).Count -eq 1 -and $rg['t'] -eq 'cards') {
            $rows = [int]$m['m']['rows']
            $target = $(if ($rows -eq 1) { $H * 0.56 } else { $H })
            $rh = [Math]::Min($H, [Math]::Max($rh, $target))
        }
        if (@($Regs).Count -eq 1 -and $rg['t'] -in @('image', 'diagram') -and $rh -lt $H) { $y += ($H - $rh) * 0.35 }
        [void]$placed.Add(@{ rg = $rg; x = $X0; y = $y; w = $W; h = $rh })
        $y += $rh + $gap; $i++
    }
    return , $placed
}

# ------------------------------------------------------------------------------------------
# 8. drawing each kind of region
# ------------------------------------------------------------------------------------------
$script:PhNext = 0     # next free body placeholder index on this slide (1, 2), 0 = none left
$script:PhCount = 0; $script:PhMax = 2
function Get-TextParasXml($Paras, [double]$s, [bool]$Ph) {
    $sz = Get-TextSizes $s
    $sb = New-Object Text.StringBuilder
    foreach ($p in $Paras) {
        $kind = [string]$p['kind']; $lvl = [int]$p['lvl']
        $size = $(if ($kind -in @('p', 'h')) { $sz[0] } else { $sz[$lvl] })
        $ppr = ''
        if ($Ph -and $null -eq $script:Tpl) {
            if ($kind -eq 'b') { $ppr = "<a:pPr lvl=`"$lvl`"/>" }
            elseif ($kind -eq 'n') { $ppr = "<a:pPr lvl=`"$lvl`"><a:buFont typeface=`"+mj-lt`"/><a:buAutoNum type=`"arabicPeriod`"/></a:pPr>" }
            else { $ppr = '<a:pPr marL="0" indent="0"><a:buNone/></a:pPr>' }
        } else {
            $bef = $(if ($kind -in @('b', 'n') -and $lvl -gt 0) { 300 } else { 700 })
            $spc = "<a:spcBef><a:spcPts val=`"$bef`"/></a:spcBef>"
            if ($kind -eq 'b') { $ppr = "<a:pPr marL=`"$(E (20 + 24 * $lvl))`" indent=`"$(E (-20))`">$spc<a:buClr><a:schemeClr val=`"accent1`"/></a:buClr><a:buFont typeface=`"Arial`"/><a:buChar char=`"&#8226;`"/></a:pPr>" }
            elseif ($kind -eq 'n') { $ppr = "<a:pPr marL=`"$(E (20 + 24 * $lvl))`" indent=`"$(E (-20))`">$spc<a:buFont typeface=`"+mj-lt`"/><a:buAutoNum type=`"arabicPeriod`"/></a:pPr>" }
            else { $ppr = "<a:pPr marL=`"0`" indent=`"0`">$spc<a:buNone/></a:pPr>" }
        }
        [void]$sb.Append('<a:p>').Append($ppr).Append((Get-RunsXml ([string]$p['text']) $size '' ($kind -eq 'h'))).Append('</a:p>')
    }
    if ($sb.Length -eq 0) { [void]$sb.Append('<a:p><a:endParaRPr lang="ko-KR"/></a:p>') }
    return $sb.ToString()
}

function Get-TextXml($pl, [double]$s) {
    $rg = $pl['rg']
    if ($script:PhNext -ge 1 -and $script:PhNext -le 2) {
        $idx = $script:PhNext
        $script:PhNext = $(if ($idx -eq 1 -and $script:PhMax -ge 2) { 2 } else { 0 })
        $script:PhCount++
        $id = Next-Id; $script:Stat.placeholders++
        $rg['_ph'] = $idx
        return "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Content Placeholder $id`"/><p:cNvSpPr><a:spLocks noGrp=`"1`"/></p:cNvSpPr><p:nvPr><p:ph PHATTR$idx/></p:nvPr></p:nvSpPr>" +
            "<p:spPr>$(Get-Xfrm $pl['x'] $pl['y'] $pl['w'] $pl['h'])</p:spPr><p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/>$(Get-TextParasXml $rg['paras'] $s $true)</p:txBody></p:sp>"
    }
    $id = Next-Id; $script:Stat.shapes++
    return "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Text $id`"/><p:cNvSpPr txBox=`"1`"/><p:nvPr/></p:nvSpPr>" +
        "<p:spPr>$(Get-Xfrm $pl['x'] $pl['y'] $pl['w'] $pl['h'])<a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>" +
        "<p:txBody><a:bodyPr wrap=`"square`" rtlCol=`"0`"><a:normAutofit/></a:bodyPr><a:lstStyle/>$(Get-TextParasXml $rg['paras'] $s $false)</p:txBody></p:sp>"
}

function Get-CellLn([string]$Tag) { return "<a:$Tag w=`"6350`"><a:solidFill><a:srgbClr val=`"D5DAE1`"/></a:solidFill></a:$Tag>" }
function Get-TableXml($pl, [double]$s) {
    $rg = $pl['rg']
    $m = Measure-Table $rg $pl['w'] $s
    $id = Next-Id; $script:Stat.tables++
    $grid = New-Object Text.StringBuilder; $cx = [long]0
    foreach ($cw in $m['cols']) { $e = [long][Math]::Max(1, (E $cw)); $cx += $e; [void]$grid.Append("<a:gridCol w=`"$e`"/>") }
    $body = New-Object Text.StringBuilder; $cy = [long]0
    $lns = (Get-CellLn 'lnL') + (Get-CellLn 'lnR') + (Get-CellLn 'lnT') + (Get-CellLn 'lnB')
    $rowsAll = New-List; [void]$rowsAll.Add($rg['head']); foreach ($r in $rg['rows']) { [void]$rowsAll.Add($r) }
    for ($ri = 0; $ri -lt $rowsAll.Count; $ri++) {
        $r = $rowsAll[$ri]
        $rh = [long](E $(if ($ri -eq 0) { $m['headH'] } else { $m['rowH'][$ri - 1] })); $cy += $rh
        [void]$body.Append("<a:tr h=`"$rh`">")
        for ($c = 0; $c -lt $m['ncol']; $c++) {
            $v = $(if ($c -lt @($r).Count) { [string]$r[$c] } else { '' })
            $al = $(if ($c -lt @($rg['align']).Count -and $rg['align'][$c]) { [string]$rg['align'][$c] } elseif ($m['numeric'][$c]) { 'r' } else { 'l' })
            $fill = $(if ($ri -eq 0) { $FILL_ACCENT } elseif ($ri % 2 -eq 0) { Get-Solid 'F5F7FA' } else { $FILL_WHITE })
            $clr = $(if ($ri -eq 0) { $FILL_WHITE } else { Get-Solid '1F2937' })
            [void]$body.Append("<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn=`"$al`"/>").Append((Get-RunsXml $v $m['sz'] $clr ($ri -eq 0))).Append('</a:p></a:txBody>')
            [void]$body.Append("<a:tcPr marL=`"$(E 8)`" marR=`"$(E 8)`" marT=`"$(E 4)`" marB=`"$(E 4)`" anchor=`"ctr`">$lns$fill</a:tcPr></a:tc>")
        }
        [void]$body.Append('</a:tr>')
    }
    return "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=`"$id`" name=`"Table $id`"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp=`"1`"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>" +
        "<p:xfrm><a:off x=`"$(E $pl['x'])`" y=`"$(E $pl['y'])`"/><a:ext cx=`"$cx`" cy=`"$cy`"/></p:xfrm>" +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/>' +
        "<a:tblGrid>$($grid.ToString())</a:tblGrid>$($body.ToString())</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"
}

function Get-ShapeParas($Paras, [int]$Sz, [string]$FillXml) {
    $sb = New-Object Text.StringBuilder
    foreach ($p in $Paras) {
        $kind = [string]$p['kind']; $lvl = [int]$p['lvl']
        $spc = '<a:spcBef><a:spcPts val="500"/></a:spcBef>'
        if ($kind -eq 'b') { $ppr = "<a:pPr marL=`"$(E (14 * ($lvl + 1)))`" indent=`"$(E (-14))`">$spc<a:buClr><a:schemeClr val=`"accent1`"/></a:buClr><a:buFont typeface=`"Arial`"/><a:buChar char=`"&#8226;`"/></a:pPr>" }
        elseif ($kind -eq 'n') { $ppr = "<a:pPr marL=`"$(E (14 * ($lvl + 1)))`" indent=`"$(E (-14))`">$spc<a:buFont typeface=`"+mj-lt`"/><a:buAutoNum type=`"arabicPeriod`"/></a:pPr>" }
        else { $ppr = "<a:pPr>$spc</a:pPr>" }
        [void]$sb.Append('<a:p>').Append($ppr).Append((Get-RunsXml ([string]$p['text']) $Sz $FillXml ($kind -eq 'h'))).Append('</a:p>')
    }
    return $sb.ToString()
}
function Get-BoxXml([string]$Name, [double]$x, [double]$y, [double]$w, [double]$h, [string]$Geom, [string]$FillXml, [string]$LnXml, [string]$BodyPr, [string]$Paras) {
    $id = Next-Id; $script:Stat.shapes++
    $script:LastId = $id
    return "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"$Name $id`"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
        "<p:spPr>$(Get-Xfrm $x $y $w $h)$Geom$FillXml$LnXml</p:spPr><p:txBody>$BodyPr<a:lstStyle/>$Paras</p:txBody></p:sp>"
}
$GEOM_RECT = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
$GEOM_ROUND = '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 7000"/></a:avLst></a:prstGeom>'
$LN_NONE = '<a:ln><a:noFill/></a:ln>'
$script:LastId = 0

function Get-CardsXml($pl, [double]$s) {
    $rg = $pl['rg']; $m = Measure-Cards $rg $pl['w'] $s
    $rows = [int]$m['rows']; $cols = [int]$m['cols']
    $ch = ($pl['h'] - $GAP * ($rows - 1)) / $rows
    $sb = New-Object Text.StringBuilder
    $bp = "<a:bodyPr wrap=`"square`" lIns=`"$(E 13)`" tIns=`"$(E 12)`" rIns=`"$(E 13)`" bIns=`"$(E 12)`" rtlCol=`"0`" anchor=`"t`"><a:normAutofit/></a:bodyPr>"
    for ($i = 0; $i -lt $rg['cards'].Count; $i++) {
        $c = $rg['cards'][$i]
        $col = $i % $cols; $row = [int][Math]::Floor($i / $cols)
        $x = $pl['x'] + $col * ($m['cw'] + $GAP); $y = $pl['y'] + $row * ($ch + $GAP)
        $paras = '<a:p>' + (Get-RunsXml ([string]$c['title']) $m['tsz'] $FILL_ACCENT_DARK $true) + '</a:p>' + (Get-ShapeParas $c['paras'] $m['bsz'] (Get-Solid '1F2937'))
        [void]$sb.Append((Get-BoxXml 'Card' $x $y $m['cw'] $ch $GEOM_ROUND $FILL_TINT $LN_NONE $bp $paras))
    }
    return $sb.ToString()
}

function Get-CodeXml($pl, [double]$s) {
    $rg = $pl['rg']; $m = Measure-Code $rg $pl['w'] $s
    $sb = New-Object Text.StringBuilder
    foreach ($l in $rg['lines']) {
        if (([string]$l).Length -eq 0) { [void]$sb.Append("<a:p><a:endParaRPr lang=`"en-US`" sz=`"$($m['sz'] * 100)`"><a:latin typeface=`"Consolas`"/></a:endParaRPr></a:p>"); continue }
        [void]$sb.Append("<a:p><a:r><a:rPr lang=`"en-US`" altLang=`"ko-KR`" sz=`"$($m['sz'] * 100)`" dirty=`"0`">$(Get-Solid '1F2937')<a:latin typeface=`"Consolas`"/></a:rPr><a:t>$(X ([string]$l))</a:t></a:r></a:p>")
    }
    $bp = "<a:bodyPr wrap=`"square`" lIns=`"$(E 12)`" tIns=`"$(E 10)`" rIns=`"$(E 12)`" bIns=`"$(E 10)`" rtlCol=`"0`" anchor=`"t`"><a:normAutofit/></a:bodyPr>"
    return Get-BoxXml 'Code' $pl['x'] $pl['y'] $pl['w'] $pl['h'] $GEOM_RECT (Get-Solid 'F3F4F6') '<a:ln w="6350"><a:solidFill><a:srgbClr val="D1D5DB"/></a:solidFill></a:ln>' $bp $sb.ToString()
}

function Get-QuoteXml($pl, [double]$s) {
    $rg = $pl['rg']; $m = Measure-Quote $rg $pl['w'] $s
    $bp = "<a:bodyPr wrap=`"square`" lIns=`"$(E 20)`" tIns=`"$(E 12)`" rIns=`"$(E 20)`" bIns=`"$(E 12)`" rtlCol=`"0`" anchor=`"ctr`"><a:normAutofit/></a:bodyPr>"
    $paras = Get-ShapeParas $rg['paras'] $m['sz'] (Get-Solid '1F2937')
    return Get-BoxXml 'Callout' $pl['x'] $pl['y'] $pl['w'] $pl['h'] $GEOM_ROUND $FILL_TINT '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>' $bp $paras
}

function Get-ImageXml($pl) {
    $rg = $pl['rg']; $info = Get-ImageInfo $rg
    if ($null -eq $info) {
        $bp = '<a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/>'
        $label = $(if ($rg['alt']) { [string]$rg['alt'] } else { [string]$rg['path'] })
        $paras = "<a:p><a:pPr algn=`"ctr`"/><a:r><a:rPr lang=`"ko-KR`" sz=`"1200`" dirty=`"0`">$(Get-Solid '6B7280')</a:rPr><a:t>$(X ('[picture] ' + $label))</a:t></a:r></a:p>"
        return Get-BoxXml 'Picture placeholder' $pl['x'] $pl['y'] $pl['w'] $pl['h'] $GEOM_RECT (Get-Solid 'F3F4F6') '<a:ln w="12700"><a:solidFill><a:srgbClr val="9CA3AF"/></a:solidFill><a:prstDash val="dash"/></a:ln>' $bp $paras
    }
    $pct = $(if ([double]$rg['width'] -gt 0 -and -not $pl.ContainsKey('col')) { [Math]::Min(100.0, [double]$rg['width']) } else { 100.0 })
    $maxW = [Math]::Min($pl['w'] * $pct / 100.0, $info['w'] * 0.75 * 2)
    $k = [Math]::Min($maxW / $info['w'], $pl['h'] / $info['h'])
    $w = $info['w'] * $k; $h = $info['h'] * $k
    $x = $pl['x'] + ($pl['w'] - $w) / 2; $y = $pl['y'] + $(if ($pl.ContainsKey('col')) { 0 } else { ($pl['h'] - $h) / 2 })
    $rid = Add-Rel 'image' ([string]$info['key'])
    $id = Next-Id; $script:Stat.pictures++
    return "<p:pic><p:nvPicPr><p:cNvPr id=`"$id`" name=`"Picture $id`" descr=`"$(X ([string]$rg['alt']))`"/><p:cNvPicPr><a:picLocks noChangeAspect=`"1`"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>" +
        "<p:blipFill><a:blip r:embed=`"$rid`"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>" +
        "<p:spPr>$(Get-Xfrm $x $y $w $h)<a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom></p:spPr></p:pic>"
}

# The point where the ray from the centre of a box toward (tx, ty) leaves the box.
function Get-BoxPoint($bx, [double]$tx, [double]$ty) {
    $ddx = $tx - $bx['cx']; $ddy = $ty - $bx['cy']
    if ([Math]::Abs($ddx) -lt 0.01 -and [Math]::Abs($ddy) -lt 0.01) { return @($bx['cx'], ($bx['cy'] - $bx['h'] / 2)) }
    $kx = $(if ([Math]::Abs($ddx) -gt 0.01) { ($bx['w'] / 2) / [Math]::Abs($ddx) } else { 1e9 })
    $ky = $(if ([Math]::Abs($ddy) -gt 0.01) { ($bx['h'] / 2) / [Math]::Abs($ddy) } else { 1e9 })
    $kk = [Math]::Min($kx, $ky)
    return @(($bx['cx'] + $ddx * $kk), ($bx['cy'] + $ddy * $kk))
}

# A curved arrow as a freeform shape. Coords = x1,y1, cx,cy, x2,y2 (one control point)
# or x1,y1, c1x,c1y, c2x,c2y, x2,y2 (two control points).
function Get-CurveXml([double[]]$Coords, [string]$LnXml) {
    # The frame is the range of the curve itself, not of its control points, so the shape's
    # selection box does not reach over the title or the text (control points may lie outside it).
    $minX = 1e9; $minY = 1e9; $maxX = -1e9; $maxY = -1e9
    if ($Coords.Count -eq 6) { $cp = Get-QuadPoints $Coords[0] $Coords[1] $Coords[2] $Coords[3] $Coords[4] $Coords[5] } else { $cp = Get-CubicPoints $Coords }
    foreach ($p in $cp) {
        if ($p[0] -lt $minX) { $minX = $p[0] }
        if ($p[0] -gt $maxX) { $maxX = $p[0] }
        if ($p[1] -lt $minY) { $minY = $p[1] }
        if ($p[1] -gt $maxY) { $maxY = $p[1] }
    }
    $bw = [Math]::Max(1.0, $maxX - $minX); $bh = [Math]::Max(1.0, $maxY - $minY)
    # written as many short straight steps along the curve (a point every 4pt or closer), so
    # every point of the path lies inside its frame: no control point outside it for PowerPoint
    # to question
    $seg = ''
    for ($q = 1; $q -lt $cp.Count; $q++) { $seg += "<a:lnTo><a:pt x=`"$(E ($cp[$q][0] - $minX))`" y=`"$(E ($cp[$q][1] - $minY))`"/></a:lnTo>" }
    $pp = @("<a:pt x=`"$(E ($cp[0][0] - $minX))`" y=`"$(E ($cp[0][1] - $minY))`"/>")
    $id = Next-Id; $script:Stat.shapes++
    $script:LastId = $id
    return "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Curve $id`"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>$(Get-Xfrm $minX $minY $bw $bh)" +
        "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=`"0`" t=`"0`" r=`"r`" b=`"b`"/><a:pathLst><a:path w=`"$(E $bw)`" h=`"$(E $bh)`" fill=`"none`"><a:moveTo>$($pp[0])</a:moveTo>$seg</a:path></a:pathLst></a:custGeom><a:noFill/>$LnXml</p:spPr></p:sp>"
}

# A line through the given points (x1,y1,x2,y2,...), for an arrow that goes round boxes with
# square corners. One shape whose frame is the points' own range.
function Get-PolyXml([double[]]$Coords, [string]$LnXml) {
    $minX = 1e9; $minY = 1e9; $maxX = -1e9; $maxY = -1e9
    for ($q = 0; $q -lt $Coords.Count; $q += 2) {
        $minX = [Math]::Min($minX, $Coords[$q]); $maxX = [Math]::Max($maxX, $Coords[$q])
        $minY = [Math]::Min($minY, $Coords[$q + 1]); $maxY = [Math]::Max($maxY, $Coords[$q + 1])
    }
    $bw = [Math]::Max(1.0, $maxX - $minX); $bh = [Math]::Max(1.0, $maxY - $minY)
    $seg = "<a:moveTo><a:pt x=`"$(E ($Coords[0] - $minX))`" y=`"$(E ($Coords[1] - $minY))`"/></a:moveTo>"
    for ($q = 2; $q -lt $Coords.Count; $q += 2) { $seg += "<a:lnTo><a:pt x=`"$(E ($Coords[$q] - $minX))`" y=`"$(E ($Coords[$q + 1] - $minY))`"/></a:lnTo>" }
    $id = Next-Id; $script:Stat.shapes++
    $script:LastId = $id
    return "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Curve $id`"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>$(Get-Xfrm $minX $minY $bw $bh)" +
        "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=`"0`" t=`"0`" r=`"r`" b=`"b`"/><a:pathLst><a:path w=`"$(E $bw)`" h=`"$(E $bh)`" fill=`"none`">$seg</a:path></a:pathLst></a:custGeom><a:noFill/>$LnXml</p:spPr></p:sp>"
}
# Points along a line through x1,y1,x2,y2,...: a point every 4pt or closer, so that nothing a
# few points wide can slip between two of them.
function Get-PolyPoints([double[]]$Coords) {
    $pts = New-List
    for ($q = 0; $q -lt $Coords.Count - 2; $q += 2) {
        $len = [Math]::Sqrt([Math]::Pow($Coords[$q + 2] - $Coords[$q], 2) + [Math]::Pow($Coords[$q + 3] - $Coords[$q + 1], 2))
        $steps = [int][Math]::Max(8, [Math]::Ceiling($len / 4))
        for ($k = 0; $k -lt $steps; $k++) { $fr = $k / [double]$steps; [void]$pts.Add(@(($Coords[$q] + ($Coords[$q + 2] - $Coords[$q]) * $fr), ($Coords[$q + 1] + ($Coords[$q + 3] - $Coords[$q + 1]) * $fr))) }
    }
    [void]$pts.Add(@($Coords[$Coords.Count - 2], $Coords[$Coords.Count - 1]))
    return , $pts
}

function Get-QuadPoints([double]$x1, [double]$y1, [double]$qx, [double]$qy, [double]$x2, [double]$y2, [int]$N = 0) {
    if ($N -le 0) { $N = [int][Math]::Max(24, [Math]::Ceiling(([Math]::Abs($qx - $x1) + [Math]::Abs($qy - $y1) + [Math]::Abs($x2 - $qx) + [Math]::Abs($y2 - $qy)) / 4)) }
    $pts = New-List
    for ($k = 0; $k -le $N; $k++) {
        $t = $k / [double]$N; $u = 1 - $t
        [void]$pts.Add(@(($u * $u * $x1 + 2 * $u * $t * $qx + $t * $t * $x2), ($u * $u * $y1 + 2 * $u * $t * $qy + $t * $t * $y2)))
    }
    return , $pts
}
function Get-CubicPoints([double[]]$C, [int]$N = 0) {
    if ($N -le 0) { $s = 0.0; for ($q = 0; $q -lt 6; $q += 2) { $s += [Math]::Abs($C[$q + 2] - $C[$q]) + [Math]::Abs($C[$q + 3] - $C[$q + 1]) }; $N = [int][Math]::Max(24, [Math]::Ceiling($s / 4)) }
    $pts = New-List
    for ($k = 0; $k -le $N; $k++) {
        $t = $k / [double]$N; $u = 1 - $t
        # (PowerShell names ignore case: a weight called $c would overwrite $C)
        $k0 = $u * $u * $u; $k1 = 3 * $u * $u * $t; $k2 = 3 * $u * $t * $t; $k3 = $t * $t * $t
        [void]$pts.Add(@(($k0 * $C[0] + $k1 * $C[2] + $k2 * $C[4] + $k3 * $C[6]), ($k0 * $C[1] + $k1 * $C[3] + $k2 * $C[5] + $k3 * $C[7])))
    }
    return , $pts
}
function Get-LinePoints([double]$x1, [double]$y1, [double]$x2, [double]$y2, [int]$N = 0) {
    # dense enough (a point every 4pt) that a crossing arrow is always seen
    if ($N -le 0) { $N = [int][Math]::Max(24, [Math]::Ceiling([Math]::Sqrt(($x2 - $x1) * ($x2 - $x1) + ($y2 - $y1) * ($y2 - $y1)) / 4)) }
    $pts = New-List
    for ($k = 0; $k -le $N; $k++) { $t = $k / [double]$N; [void]$pts.Add(@(($x1 + ($x2 - $x1) * $t), ($y1 + ($y2 - $y1) * $t))) }
    return , $pts
}
# True when one of the points falls inside a box other than the ones named in $Skip.
function Test-PathHit($Pts, $Boxes, [string]$IdA, [string]$IdB) {
    foreach ($id in $Boxes.Keys) {
        if ($id -eq $IdA -or $id -eq $IdB) { continue }
        $bx = $Boxes[$id]
        foreach ($p in $Pts) {
            if ($p[0] -gt $bx['x'] - 3 -and $p[0] -lt $bx['x'] + $bx['w'] + 3 -and $p[1] -gt $bx['y'] - 3 -and $p[1] -lt $bx['y'] + $bx['h'] + 3) { return $true }
        }
    }
    return $false
}
# Share of the points of $Pts that lie within $Tol of some point of $Other (0..1).
function Get-PathShare($Pts, $Other, [double]$Tol = 7) {
    $near = 0; $n = 0
    foreach ($p in $Pts) {
        $n++
        foreach ($o in $Other) { if ([Math]::Abs($p[0] - $o[0]) -lt $Tol -and [Math]::Abs($p[1] - $o[1]) -lt $Tol) { $near++; break } }
    }
    if ($n -eq 0) { return 0.0 }
    return $near / [double]$n
}
# True when a new path would lie on top of an arrow already drawn (more than a third of it).
function Test-PathOnPaths($Pts, $Paths) {
    $mid = New-List
    $cut = [int][Math]::Max(3, [Math]::Round($Pts.Count / 8.0))
    for ($k = $cut; $k -le $Pts.Count - 1 - $cut; $k++) { [void]$mid.Add($Pts[$k]) }
    foreach ($q in $Paths) { if ((Get-PathShare $mid $q['pts']) -gt 0.34) { return $true } }
    return $false
}
# Everything a diagram draws stays inside the area the layout gave it (control points of curves
# included, so a curve's frame does not reach over the title or the slide text either).
$script:DgArea = @{ x0 = 2.0; y0 = 2.0; x1 = 958.0; y1 = 538.0 }
function Test-InArea([double]$x, [double]$y) {
    $A = $script:DgArea
    return ($x -ge $A['x0'] -and $x -le $A['x1'] -and $y -ge $A['y0'] -and $y -le $A['y1'])
}
function Test-RectFree([double]$x, [double]$y, [double]$w, [double]$h, $Boxes, $Taken) {
    if (-not (Test-InArea $x $y) -or -not (Test-InArea ($x + $w) ($y + $h))) { return $false }
    foreach ($bx in $Boxes.Values) {
        if ($x -lt $bx['x'] + $bx['w'] + 2 -and $x + $w -gt $bx['x'] - 2 -and $y -lt $bx['y'] + $bx['h'] + 2 -and $y + $h -gt $bx['y'] - 2) { return $false }
    }
    foreach ($r in $Taken) {
        if ($x -lt $r[0] + $r[2] + 2 -and $x + $w -gt $r[0] - 2 -and $y -lt $r[1] + $r[3] + 2 -and $y + $h -gt $r[1] - 2) { return $false }
    }
    return $true
}
# A curved arrow from box a to box b that bows to one side far enough to clear every other box
# and every arrow already drawn, and stays on the slide (control point included, so the shape's
# frame stays on the slide too). Returns x1,y1,qx,qy,x2,y2,ox,oy or $null.
function Find-Bow($a, $b, $Boxes, [string]$IdA, [string]$IdB, [double]$Sign, [double]$Rise0, $Paths) {
    $ddx = $b['cx'] - $a['cx']; $ddy = $b['cy'] - $a['cy']
    $len = [Math]::Sqrt($ddx * $ddx + $ddy * $ddy); if ($len -lt 1) { $len = 1 }
    $ux = -$ddy / $len; $uy = $ddx / $len
    $mcx = ($a['cx'] + $b['cx']) / 2; $mcy = ($a['cy'] + $b['cy']) / 2
    $half = [Math]::Abs($ux) * $a['w'] / 2 + [Math]::Abs($uy) * $a['h'] / 2
    foreach ($extra in @(0, 26, 56, 96, 146)) {
        foreach ($sg in @($Sign, -$Sign)) {
            $rise = $half + $Rise0 + $extra
            $qx = $mcx + $sg * $ux * (2 * $rise - $half); $qy = $mcy + $sg * $uy * (2 * $rise - $half)
            $p1 = Get-BoxPoint $a $qx $qy; $p2 = Get-BoxPoint $b $qx $qy
            $pts = Get-QuadPoints $p1[0] $p1[1] $qx $qy $p2[0] $p2[1]
            $out = $false; foreach ($q in $pts) { if (-not (Test-InArea $q[0] $q[1])) { $out = $true; break } }
            if ($out) { continue }
            if (Test-PathHit $pts $Boxes $IdA $IdB) { continue }
            if ($null -ne $Paths -and (Test-PathOnPaths $pts $Paths)) { continue }
            return @{ c = [double[]]@($p1[0], $p1[1], $qx, $qy, $p2[0], $p2[1]); pts = $pts; ox = [double]($sg * $ux); oy = [double]($sg * $uy) }
        }
    }
    # Boxes in between stop a simple bow (a long return arrow across a row): go over the top
    # or under the bottom of every box in the way (round the side for a column), as a line
    # with two square corners.
    $horiz = [Math]::Abs($ddx) -ge [Math]::Abs($ddy)
    # (each step out is a new lane, so two such arrows never share a line)
    foreach ($extra in @(18, 32, 46, 60, 74)) {
        foreach ($side in @(-1, 1)) {
            if ($horiz) {
                $lo = [Math]::Min($a['x'], $b['x']); $hi = [Math]::Max($a['x'] + $a['w'], $b['x'] + $b['w'])
                $edge = $(if ($side -lt 0) { [Math]::Min($a['y'], $b['y']) } else { [Math]::Max($a['y'] + $a['h'], $b['y'] + $b['h']) })
                foreach ($bx in $Boxes.Values) {
                    if ($bx['x'] + $bx['w'] -lt $lo -or $bx['x'] -gt $hi) { continue }
                    if ($side -lt 0) { $edge = [Math]::Min($edge, $bx['y']) } else { $edge = [Math]::Max($edge, $bx['y'] + $bx['h']) }
                }
                $lvl = $edge + $side * $extra
                $sy1 = $(if ($side -lt 0) { $a['y'] } else { $a['y'] + $a['h'] }); $sy2 = $(if ($side -lt 0) { $b['y'] } else { $b['y'] + $b['h'] })
                $c = [double[]]@($a['cx'], $sy1, $a['cx'], $lvl, $b['cx'], $lvl, $b['cx'], $sy2)
                $ox = 0.0; $oy = [double]$side
            } else {
                $lo = [Math]::Min($a['y'], $b['y']); $hi = [Math]::Max($a['y'] + $a['h'], $b['y'] + $b['h'])
                $edge = $(if ($side -lt 0) { [Math]::Min($a['x'], $b['x']) } else { [Math]::Max($a['x'] + $a['w'], $b['x'] + $b['w']) })
                foreach ($bx in $Boxes.Values) {
                    if ($bx['y'] + $bx['h'] -lt $lo -or $bx['y'] -gt $hi) { continue }
                    if ($side -lt 0) { $edge = [Math]::Min($edge, $bx['x']) } else { $edge = [Math]::Max($edge, $bx['x'] + $bx['w']) }
                }
                $lvl = $edge + $side * $extra
                $sx1 = $(if ($side -lt 0) { $a['x'] } else { $a['x'] + $a['w'] }); $sx2 = $(if ($side -lt 0) { $b['x'] } else { $b['x'] + $b['w'] })
                $c = [double[]]@($sx1, $a['cy'], $lvl, $a['cy'], $lvl, $b['cy'], $sx2, $b['cy'])
                $ox = [double]$side; $oy = 0.0
            }
            $off = $false
            for ($q = 0; $q -lt 8; $q += 2) { if (-not (Test-InArea $c[$q] $c[$q + 1])) { $off = $true } }
            if ($off) { continue }
            $pts = Get-PolyPoints $c
            if (Test-PathHit $pts $Boxes $IdA $IdB) { continue }
            $shared = $false
            if ($null -ne $Paths) { foreach ($q in $Paths) { if ((Get-PathShare $pts $q['pts'] 5) -gt 0.08) { $shared = $true; break } } }
            if ($shared) { continue }
            return @{ c = $c; pts = $pts; ox = $ox; oy = $oy; poly = $true }
        }
    }
    return $null
}

function Get-DiagramXml($pl) {
    $rg = $pl['rg']; $plan = Get-DiagramPlan $rg
    $tb = ($rg['dir'] -eq 'TB')
    $ring = [bool]$plan['ring']
    $nL = [int]$plan['nL']; $maxR = [int]$plan['maxR']
    $wrap = $(if ($plan.ContainsKey('wrap')) { [int]$plan['wrap'] } else { 1 }); $perRow = $(if ($wrap -gt 1) { [int]$plan['perRow'] } else { $nL })
    $snake = ($wrap -gt 1)
    $x0 = [double]$pl['x']; $y0 = [double]$pl['y']; $w = [double]$pl['w']; $h = [double]$pl['h']
    $kinds = $rg['kinds']
    if ($ring -and $plan['chain'].Count -gt 4) { $nw = [Math]::Min(150.0, $w * 0.19); $nh = [Math]::Min(54.0, $h * 0.16) }
    elseif ($ring) { $nw = [Math]::Min(170.0, $w * 0.22); $nh = [Math]::Min(62.0, $h * 0.2) }
    elseif ($tb) {
        $cellW = $w / $maxR; $cellH = $h / $nL; $nw = [Math]::Min(220.0, $cellW * 0.72); $nh = [Math]::Min(60.0, $cellH * 0.56)
        # arrow texts between the rows need a gap of one text line plus a little, or they sit on the boxes
        $hasLab = $false; foreach ($e in $rg['edges']) { if ([string]$e['label']) { $hasLab = $true; break } }
        if ($hasLab) {
            # a box that sends or takes three or more arrows needs lanes for them in the gap, and
            # a free band beside the lanes for the arrow text
            $fanN = @{}; foreach ($e in $rg['edges']) { if ($e['a'] -ne $e['b']) { $fanN["o$($e['a'])"] = 1 + [int]$fanN["o$($e['a'])"]; $fanN["i$($e['b'])"] = 1 + [int]$fanN["i$($e['b'])"] } }
            $fanMax = 0; foreach ($v in $fanN.Values) { if ([int]$v -gt $fanMax) { $fanMax = [int]$v } }
            $band = (Get-LineHeight 11) + 4 + 8 + $(if ($fanMax -ge 3) { 12.0 * [Math]::Ceiling(($fanMax - 1) / 2.0) + 6 } else { 0.0 })
            $nh = [Math]::Max(20.0, [Math]::Min($nh, $cellH - $band))
        }
    }
    else { $cellW = $w / $perRow; $cellH = $h / ($maxR * $wrap); $nw = [Math]::Min(200.0, $cellW * 0.66); $nh = [Math]::Min(68.0, $cellH * 0.64) }
    $script:DgArea = @{ x0 = [Math]::Max(2.0, $x0 - 4); y0 = [Math]::Max(2.0, $y0 - 4); x1 = [Math]::Min($SW - 2.0, $x0 + $w + 4); y1 = [Math]::Min($SH - 2.0, $y0 + $h + 4) }
    # the width of the widest arrow text (as a label box) and the start and end dots it touches
    $maxLab = 0.0; $dotLab = @{}
    foreach ($e in $rg['edges']) {
        if (-not $e['label']) { continue }
        $lw0 = [Math]::Min(180.0, (Measure-Width (Get-Plain ([string]$e['label'])) 11) + 16)
        if ($lw0 -gt $maxLab) { $maxLab = $lw0 }
        foreach ($end in @([string]$e['a'], [string]$e['b'])) { if ($kinds.ContainsKey($end) -and $lw0 -gt [double]$dotLab[$end]) { $dotLab[$end] = $lw0 } }
    }
    # left to right: leave room between the columns for the arrow text, so "yes" and "no" fit
    # beside their arrow instead of covering it
    if (-not $ring -and -not $tb -and $maxLab -gt 0) { $nw = [Math]::Min($nw, [Math]::Max($cellW * 0.42, $cellW - $maxLab - 14)) }
    # A box name never breaks inside a word: every box is at least as wide as the longest word
    # of any box name at 10pt (the room for arrow text gives way first), and all boxes of one
    # diagram use one text size, the largest at which every name fits.
    $shape = $(if ($rg.ContainsKey('shape')) { $rg['shape'] } else { @{} })
    $needW = 0.0
    foreach ($nid in @($rg['nodes'].Keys)) {
        if ($kinds.ContainsKey($nid) -or $shape.ContainsKey($nid)) { continue }
        foreach ($wd in ((Get-Plain ([string]$rg['nodes'][$nid])) -split '\s+')) { $ww = (Measure-Width $wd 10) / 0.92 + 14; if ($ww -gt $needW) { $needW = $ww } }
    }
    if ($nw -lt $needW) {
        $capW = $(if ($ring) { $w * 0.24 } else { $cellW * 0.94 })
        $nw = [Math]::Max($nw, [Math]::Min($needW, $capW))
    }
    $capH = $(if ($ring) { $h * 0.22 } elseif ($tb) { [Math]::Max($nh, [Math]::Min(60.0, $cellH - 30)) } else { $cellH * 0.8 })
    $fitAt = {
        param([string]$id, [int]$sz, [double]$bw, [double]$bh)
        $plain = Get-Plain ([string]$rg['nodes'][$id])
        $avail = $bh - 6
        if ($rg.ContainsKey('subs') -and $rg['subs'].ContainsKey($id)) { $avail -= (Get-LineHeight 10) * [Math]::Min(2, (Measure-Lines (Get-Plain ([string]$rg['subs'][$id])) 10 ($bw - 12))) }
        $longest = ''
        foreach ($wd in ($plain -split '\s+')) { if ($wd.Length -gt $longest.Length) { $longest = $wd } }
        return ((((Measure-Lines $plain $sz ($bw - 12)) * (Get-LineHeight $sz)) -le $avail) -and ((Measure-Width $longest $sz) -le ($bw - 14) * 0.92))
    }
    $nodeSz = 14; $tooLong = New-List
    foreach ($nid in @($rg['nodes'].Keys)) {
        if ($kinds.ContainsKey($nid) -or $shape.ContainsKey($nid)) { continue }
        $sz = 14
        while ($sz -gt 9 -and -not (& $fitAt $nid $sz $nw $nh)) { $sz-- }
        if (-not (& $fitAt $nid $sz $nw $nh)) {
            # taller boxes first (a box name may take a second or third line)
            while ($nh -lt $capH -and -not (& $fitAt $nid $sz $nw $nh)) { $nh = [Math]::Min($capH, $nh + 4) }
            if (-not (& $fitAt $nid $sz $nw $nh)) { [void]$tooLong.Add($nid) }
        }
        if ($sz -lt $nodeSz) { $nodeSz = $sz }
    }
    foreach ($nid in $tooLong) {
        $ln = $(if ($rg.ContainsKey('nline') -and $rg['nline'].ContainsKey($nid)) { [int]$rg['nline'][$nid] } else { [int]$rg['line'] })
        Add-Warning $ln "the name of diagram box '$(Get-Plain ([string]$rg['nodes'][$nid]))' does not fit its box even at the smallest text size, so it breaks inside a word or is cut off. Shorten the name (put the detail in a sub-line: Name[detail]), or split the diagram so fewer boxes share a row."
    }
    $sb = New-Object Text.StringBuilder
    $box = @{}
    $bp = "<a:bodyPr wrap=`"square`" lIns=`"$(E 5)`" tIns=`"$(E 3)`" rIns=`"$(E 5)`" bIns=`"$(E 3)`" rtlCol=`"0`" anchor=`"ctr`"/>"
    $spots = New-List      # each: id, centre x, centre y
    $midX = $x0 + $w / 2; $midY = $y0 + $h / 2
    $line0 = [int]$rg['line']
    if ($ring) {
        # one closed loop: the states go round a ring, in the order of the loop
        $chain = $plan['chain']
        $cnt = $chain.Count
        $rx = [Math]::Max($nw * 0.7, [Math]::Min(210.0, $w / 2 - $nw / 2 - 150))
        if ($cnt -gt 4) { $rx = [Math]::Max($nw * 0.9, [Math]::Min(260.0, $w / 2 - $nw / 2 - 110)) }
        $ry = [Math]::Max($nh * 0.75, $h / 2 - $nh / 2 - 58)
        # three states: the two lower boxes must stand clear of the top box's sides, or the arrows
        # between them run straight down the box edges
        if ($cnt -eq 3) { $rx = [Math]::Min($w / 2 - $nw / 2 - 8, [Math]::Max($rx, ($nw + 60) / 0.866)) }
        # a start or end dot beside a side box needs room for itself and its arrow text (the ring
        # gives up at most 15% of its width for it, and only up to six states, or its own boxes crowd)
        $dotRoom = 0.0; foreach ($v in $dotLab.Values) { $dotRoom = [Math]::Max($dotRoom, 64 + [double]$v) }
        if ($dotRoom -gt 0 -and $cnt -le 6) { $rx = [Math]::Max([Math]::Max($nw * 0.7, $rx * 0.85), [Math]::Min($rx, $w / 2 - $nw / 2 - $dotRoom)) }
        for ($q = 0; $q -lt $cnt; $q++) {
            if ($cnt -eq 4) {
                $rad = (-135 + 90 * $q) * [Math]::PI / 180
                [void]$spots.Add(@($chain[$q], ($midX + $rx * [Math]::Sign([Math]::Cos($rad))), ($midY + $ry * [Math]::Sign([Math]::Sin($rad)))))
            } else {
                $rad = (-90 + 360.0 * $q / $cnt) * [Math]::PI / 180
                [void]$spots.Add(@($chain[$q], ($midX + $rx * [Math]::Cos($rad)), ($midY + $ry * [Math]::Sin($rad))))
            }
        }
    } else {
        for ($L = 0; $L -lt $plan['layers'].Count; $L++) {
            $names = $plan['layers'][$L]
            for ($p = 0; $p -lt $names.Count; $p++) {
                if ($tb) { $cx = $x0 + ($w - $names.Count * $cellW) / 2 + $cellW * ($p + 0.5); $cy = $y0 + $cellH * ($L + 0.5) }
                elseif ($snake) {
                    $row = [int][Math]::Floor($L / $perRow); $col = $L % $perRow
                    if ($row % 2 -eq 1) { $col = $perRow - 1 - $col }
                    $bandH = $h / $wrap
                    $cx = $x0 + $cellW * ($col + 0.5); $cy = $y0 + $bandH * $row + ($bandH - $names.Count * $cellH) / 2 + $cellH * ($p + 0.5)
                }
                else { $cx = $x0 + $cellW * ($L + 0.5); $cy = $y0 + ($h - $names.Count * $cellH) / 2 + $cellH * ($p + 0.5) }
                [void]$spots.Add(@([string]$names[$p], $cx, $cy))
            }
        }
    }
    $DOT = 20.0
    foreach ($sp in $spots) {
        $id = [string]$sp[0]; $cx = [double]$sp[1]; $cy = [double]$sp[2]
        if ($kinds.ContainsKey($id)) { continue }
        if ($shape.ContainsKey($id)) {
            # <<choice>>: an empty diamond; <<fork>> / <<join>>: a solid bar across the flow
            if ($shape[$id] -eq 'choice') { $sw2 = [Math]::Min($nw, $nh * 1.3); $sh2 = [Math]::Min($nh, $sw2) ; $geo = '<a:prstGeom prst="diamond"><a:avLst/></a:prstGeom>'; $fill = $FILL_TINT; $lnx = '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>' }
            else {
                if ($tb -and -not $ring) { $sw2 = $nw; $sh2 = 8.0 } else { $sw2 = 8.0; $sh2 = $nh }
                $geo = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'; $fill = '<a:solidFill><a:srgbClr val="1F2937"/></a:solidFill>'; $lnx = $LN_NONE
            }
            [void]$sb.Append((Get-BoxXml 'Node' ($cx - $sw2 / 2) ($cy - $sh2 / 2) $sw2 $sh2 $geo $fill $lnx $bp '<a:p><a:pPr algn="ctr"/></a:p>'))
            $box[$id] = @{ sid = $script:LastId; x = $cx - $sw2 / 2; y = $cy - $sh2 / 2; w = $sw2; h = $sh2; cx = $cx; cy = $cy }
            continue
        }
        $label = [string]$rg['nodes'][$id]
        $sub = ''
        if ($rg.ContainsKey('subs') -and $rg['subs'].ContainsKey($id)) { $sub = [string]$rg['subs'][$id] }
        $sz = $nodeSz
        $paras = "<a:p><a:pPr algn=`"ctr`"/>$(Get-RunsXml $label $sz (Get-Solid '1F2937'))</a:p>"
        if ($sub) { $paras += "<a:p><a:pPr algn=`"ctr`"/>$(Get-RunsXml $sub 10 (Get-Solid '6B7280'))</a:p>" }
        [void]$sb.Append((Get-BoxXml 'Node' ($cx - $nw / 2) ($cy - $nh / 2) $nw $nh $GEOM_ROUND $FILL_TINT '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>' $bp $paras))
        $box[$id] = @{ sid = $script:LastId; x = $cx - $nw / 2; y = $cy - $nh / 2; w = $nw; h = $nh; cx = $cx; cy = $cy }
    }
    # start and end dots. In a ring they sit just outside the state they lead to or come from,
    # on the first side that is free (so a start dot and an end dot never share a spot).
    foreach ($sp in $spots) { if ($kinds.ContainsKey([string]$sp[0])) { $box[[string]$sp[0]] = @{ cx = [double]$sp[1]; cy = [double]$sp[2]; x = [double]$sp[1] - $DOT / 2; y = [double]$sp[2] - $DOT / 2; w = $DOT; h = $DOT } } }
    foreach ($id in @(@($kinds.Keys) | Sort-Object { if ($kinds[$_] -eq 'start') { 0 } else { 1 } })) {
        if ($ring) {
            $nb = $null
            foreach ($e in $rg['edges']) {
                if ($e['a'] -eq $id -and -not $kinds.ContainsKey([string]$e['b'])) { $nb = $box[[string]$e['b']] }
                if ($e['b'] -eq $id -and -not $kinds.ContainsKey([string]$e['a'])) { $nb = $box[[string]$e['a']] }
            }
            if ($null -eq $nb) { $nb = @{ cx = $midX; cy = $midY; w = 0; h = 0 } }
            $vx = $nb['cx'] - $midX; $vy = $nb['cy'] - $midY
            $dirs = New-List
            if ([Math]::Abs($vx) -ge [Math]::Abs($vy)) { [void]$dirs.Add(@([Math]::Sign($vx + 0.001), 0)); [void]$dirs.Add(@(0, [Math]::Sign($vy + 0.001))); [void]$dirs.Add(@(0, -[Math]::Sign($vy + 0.001))) }
            else { [void]$dirs.Add(@(0, [Math]::Sign($vy + 0.001))); [void]$dirs.Add(@([Math]::Sign($vx + 0.001), 0)); [void]$dirs.Add(@(-[Math]::Sign($vx + 0.001), 0)) }
            # last, toward the middle of the ring, which is empty: a crowded ring has no room outside
            if ([Math]::Abs($vx) -ge [Math]::Abs($vy)) { [void]$dirs.Add(@(-[Math]::Sign($vx + 0.001), 0)) } else { [void]$dirs.Add(@(0, -[Math]::Sign($vy + 0.001))) }
            $put = $null
            # an arrow with text to or from the dot needs the text's width between box and dot
            $gapX = 40 + [double]$dotLab[$id]; $gapY = 34 + $(if ($dotLab.ContainsKey($id)) { 22 } else { 0 })
            foreach ($d in $dirs) {
                $cx = $nb['cx'] + $d[0] * ($nb['w'] / 2 + $gapX); $cy = $nb['cy'] + $d[1] * ($nb['h'] / 2 + $gapY)
                if ($cx -lt $x0 + 12 -or $cx -gt $x0 + $w - 12 -or $cy -lt $y0 + 12 -or $cy -gt $y0 + $h - 12) { continue }
                $free = $true
                foreach ($k in $box.Keys) { if ($k -eq $id) { continue }; $o = $box[$k]; if ([Math]::Abs($o['cx'] - $cx) -lt ($o['w'] / 2 + $DOT / 2 + 10) -and [Math]::Abs($o['cy'] - $cy) -lt ($o['h'] / 2 + $DOT / 2 + 10)) { $free = $false; break } }
                if ($free) { $put = @($cx, $cy); break }
            }
            if ($null -eq $put) {
                # no side has room at that distance: closer in, then the first side kept on the slide area
                foreach ($d in $dirs) {
                    $cx = $nb['cx'] + $d[0] * ($nb['w'] / 2 + 30); $cy = $nb['cy'] + $d[1] * ($nb['h'] / 2 + 26)
                    if ($cx -ge $x0 + 12 -and $cx -le $x0 + $w - 12 -and $cy -ge $y0 + 12 -and $cy -le $y0 + $h - 12) { $put = @($cx, $cy); break }
                }
                if ($null -eq $put) { $put = @(($nb['cx'] + $dirs[0][0] * ($nb['w'] / 2 + 30)), ($nb['cy'] + $dirs[0][1] * ($nb['h'] / 2 + 26))) }
                $put = @([Math]::Max($x0 + $DOT / 2, [Math]::Min($x0 + $w - $DOT / 2, [double]$put[0])), [Math]::Max($y0 + $DOT / 2, [Math]::Min($y0 + $h - $DOT / 2, [double]$put[1])))
            }
            $box[$id] = @{ cx = [double]$put[0]; cy = [double]$put[1] }
        }
        $bx = $box[$id]
        $bx['w'] = $DOT; $bx['h'] = $DOT; $bx['x'] = $bx['cx'] - $DOT / 2; $bx['y'] = $bx['cy'] - $DOT / 2
        $geo = $(if ($kinds[$id] -eq 'end') { '<a:prstGeom prst="donut"><a:avLst><a:gd name="adj" fmla="val 18000"/></a:avLst></a:prstGeom>' } else { '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>' })
        $did = Next-Id; $script:Stat.shapes++
        [void]$sb.Append("<p:sp><p:nvSpPr><p:cNvPr id=`"$did`" name=`"$(if ($kinds[$id] -eq 'end') { 'End' } else { 'Start' }) $did`"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>$(Get-Xfrm $bx['x'] $bx['y'] $DOT $DOT)$geo$FILL_ACCENT$LN_NONE</p:spPr></p:sp>")
        $bx['sid'] = $did; $bx['dot'] = 1
    }
    $gx = 0.0; $gy = 0.0
    foreach ($bx in $box.Values) { $gx += $bx['cx']; $gy += $bx['cy'] }
    if ($box.Count -gt 0) { $gx /= $box.Count; $gy /= $box.Count }
    $pt = {
        param($bx, $site)
        switch ($site) {
            0 { return @(($bx['x'] + $bx['w'] / 2), $bx['y']) }
            1 { return @($bx['x'], ($bx['y'] + $bx['h'] / 2)) }
            2 { return @(($bx['x'] + $bx['w'] / 2), ($bx['y'] + $bx['h'])) }
            default { return @(($bx['x'] + $bx['w']), ($bx['y'] + $bx['h'] / 2)) }
        }
    }
    $labels = New-Object Text.StringBuilder
    $taken = New-List
    $lreq = New-List       # arrow texts, placed once every arrow is drawn
    $paths = New-List      # every arrow drawn: @{ pts (from its source to its target); a; b; head; tail; line }
    $edges = @($rg['edges'])
    # arrows from a box to itself are drawn last, round the side that is still free
    $order = @(@(0..([Math]::Max(0, $edges.Count - 1))) | Where-Object { $edges.Count -gt 0 } | Sort-Object { if ($edges[$_]['a'] -eq $edges[$_]['b']) { 1 } else { 0 } }, { $_ })
    $seen = @{}
    # every arrow end drawn so far: x, y, 'head' or 'plain', the arrow's index
    $ends = New-List
    $clash = {
        param($q, [string]$role)
        foreach ($e2 in $ends) { if ([Math]::Abs($e2[0] - $q[0]) -lt 4 -and [Math]::Abs($e2[1] - $q[1]) -lt 4 -and $e2[2] -ne $role) { return $true } }
        return $false
    }
    # a site faces the other end: the arrow leaves the box outward, clearly away from its edge
    $faces = {
        param([int]$site, $q, $o)
        $ddx2 = $o[0] - $q[0]; $ddy2 = $o[1] - $q[1]
        switch ($site) {
            0 { return (-$ddy2 -gt 10 -and -$ddy2 -ge 0.35 * [Math]::Abs($ddx2)) }
            1 { return (-$ddx2 -gt 10 -and -$ddx2 -ge 0.35 * [Math]::Abs($ddy2)) }
            2 { return ($ddy2 -gt 10 -and $ddy2 -ge 0.35 * [Math]::Abs($ddx2)) }
            default { return ($ddx2 -gt 10 -and $ddx2 -ge 0.35 * [Math]::Abs($ddy2)) }
        }
    }
    # an end moved along its side to a spot where no other arrow ends
    $slide = {
        param($q, [int]$site, [string]$role, $bx)
        # a quarter of the side or more, so the two ends are clearly apart
        foreach ($fr in @(0.25, -0.25, 0.38, -0.38)) {
            $dd = $fr * $(if ($site -in @(0, 2)) { [double]$bx['w'] } else { [double]$bx['h'] })
            $nq =$(if ($site -in @(0, 2)) { @(($q[0] + $dd), $q[1]) } else { @($q[0], ($q[1] + $dd)) })
            # the end stays on the box side, clear of its corners
            if ($site -in @(0, 2)) { if ($nq[0] -lt $bx['x'] + 8 -or $nq[0] -gt $bx['x'] + $bx['w'] - 8) { continue } }
            elseif ($nq[1] -lt $bx['y'] + 6 -or $nq[1] -gt $bx['y'] + $bx['h'] - 6) { continue }
            $free = $true
            foreach ($e2 in $ends) { if ([Math]::Abs($e2[0] - $nq[0]) -lt 4 -and [Math]::Abs($e2[1] - $nq[1]) -lt 4) { $free = $false; break } }
            if ($free) { return $nq }
        }
        return $q
    }
    # Arrows between two neighbouring layers where a box sends or takes two or more of them (a
    # decision with its branches, branches meeting again): each arrow gets its own point on the
    # box side (spread along it, in the order of the boxes at the other end) and its own lane in
    # the gap, so no two of them share a line and none crosses another's corner.
    # (worked out in a child scope so its working names do not touch the drawing below)
    $portElbow = & {
    $portElbow = @{}
    if (-not $ring -and -not $snake) {
        $gaps = @{}; $pairSeen = @{}
        for ($i = 0; $i -lt $edges.Count; $i++) {
            $ea = [string]$edges[$i]['a']; $eb = [string]$edges[$i]['b']
            if ($ea -eq $eb -or -not $box.ContainsKey($ea) -or -not $box.ContainsKey($eb)) { continue }
            if ($box[$ea].ContainsKey('dot') -or $box[$eb].ContainsKey('dot')) { continue }
            if ($pairSeen.ContainsKey("$ea|$eb") -or $pairSeen.ContainsKey("$eb|$ea")) { continue }
            $pairSeen["$ea|$eb"] = 1
            $la = [int]$plan['layer'][$ea]; $lb = [int]$plan['layer'][$eb]
            if ($lb -ne $la + 1) { continue }
            if (-not $gaps.ContainsKey($la)) { $gaps[$la] = New-List }
            [void]$gaps[$la].Add($i)
        }
        foreach ($g in @($gaps.Keys)) {
            $list = $gaps[$g]; $outs = @{}; $ins = @{}
            foreach ($i in $list) {
                $ea = [string]$edges[$i]['a']; $eb = [string]$edges[$i]['b']
                if (-not $outs.ContainsKey($ea)) { $outs[$ea] = New-List }; [void]$outs[$ea].Add($i)
                if (-not $ins.ContainsKey($eb)) { $ins[$eb] = New-List }; [void]$ins[$eb].Add($i)
            }
            $busy = $false
            # (two branches still fit as plain arrows that stay glued to their boxes)
            foreach ($k in $outs.Keys) { if ($outs[$k].Count -gt 2) { $busy = $true } }
            foreach ($k in $ins.Keys) { if ($ins[$k].Count -gt 2) { $busy = $true } }
            if (-not $busy) { continue }
            # along = the axis the layer runs along (x when top-down), across = the gap's axis
            $ctr = { param($bb) if ($tb) { [double]$bb['cx'] } else { [double]$bb['cy'] } }
            $pos = @{}
            foreach ($side in @('s', 'e')) {
                $grp = $(if ($side -eq 's') { $outs } else { $ins })
                foreach ($k in $grp.Keys) {
                    $other = $(if ($side -eq 's') { 'b' } else { 'a' })
                    $L = @($grp[$k] | Sort-Object { & $ctr $box[[string]$edges[$_][$other]] })
                    $bb = $box[$k]; $n = $L.Count
                    $lo = $(if ($tb) { [double]$bb['x'] } else { [double]$bb['y'] }); $len = $(if ($tb) { [double]$bb['w'] } else { [double]$bb['h'] })
                    for ($q = 0; $q -lt $n; $q++) { $pos["$($L[$q])$side"] = $lo + $len * ($q + 1) / ($n + 1) }
                }
            }
            # a straight arrow with text among the branches: the other branches leave the box
            # nearer its corners, so the text has room on the straight arrow between them
            $hasSL = $false
            foreach ($i in $list) { if ([Math]::Abs($pos["$($i)s"] - $pos["$($i)e"]) -lt 1 -and [string]$edges[$i]['label']) { $hasSL = $true } }
            if ($hasSL) {
                foreach ($side in @('s', 'e')) {
                    $grp = $(if ($side -eq 's') { $outs } else { $ins })
                    foreach ($k in $grp.Keys) {
                        $L = @($grp[$k]); $n = $L.Count
                        if ($n -lt 3) { continue }
                        $bb = $box[$k]; $c0 = & $ctr $bb
                        $lo = $(if ($tb) { [double]$bb['x'] } else { [double]$bb['y'] }); $len = $(if ($tb) { [double]$bb['w'] } else { [double]$bb['h'] })
                        foreach ($i in $L) {
                            $pv = $pos["$i$side"]
                            if ([Math]::Abs($pv - $c0) -lt 1) { continue }
                            # (8pt from the corner, the most a box side allows)
                            $pos["$i$side"] = $(if ($pv -lt $c0) { $lo + [Math]::Min(8.0, $len / 4) + ($pv - $lo) * 0.25 } else { $lo + $len - [Math]::Min(8.0, $len / 4) - ($lo + $len - $pv) * 0.25 })
                        }
                    }
                }
            }
            # the gap between the two layers
            $near = -1e9; $far = 1e9
            foreach ($k in $box.Keys) {
                if (-not $plan['layer'].ContainsKey($k) -or $box[$k].ContainsKey('dot')) { continue }
                $bb = $box[$k]; $lk = [int]$plan['layer'][$k]
                if ($lk -eq $g) { $near = [Math]::Max($near, $(if ($tb) { $bb['y'] + $bb['h'] } else { $bb['x'] + $bb['w'] })) }
                if ($lk -eq $g + 1) { $far = [Math]::Min($far, $(if ($tb) { $bb['y'] } else { $bb['x'] })) }
            }
            # lanes: branches out of one box take the lanes nearest that box, the longest first;
            # branches into one box take the lanes nearest it, the longest last
            $need = @($list | Where-Object { [Math]::Abs($pos["$($_)s"] - $pos["$($_)e"]) -ge 1 })
            $keyed = @($need | ForEach-Object {
                    $ea = [string]$edges[$_]['a']; $eb = [string]$edges[$_]['b']; $len2 = [Math]::Abs($pos["$($_)s"] - $pos["$($_)e"])
                    $cls = $(if ($outs[$ea].Count -gt 1 -and $ins[$eb].Count -le 1) { 0 } elseif ($ins[$eb].Count -gt 1 -and $outs[$ea].Count -le 1) { 2 } else { 1 })
                    @{ i = $_; k = $(if ($cls -eq 2) { 2e6 + $len2 } else { $cls * 1e6 - $len2 }) } } | Sort-Object { $_['k'] })
            $lanes = New-List; $laneOf = @{}
            foreach ($kk in $keyed) {
                $i = $kk['i']; $lo2 = [Math]::Min($pos["$($i)s"], $pos["$($i)e"]) - 6; $hi2 = [Math]::Max($pos["$($i)s"], $pos["$($i)e"]) + 6
                $put = -1
                for ($q = 0; $q -lt $lanes.Count; $q++) { $free = $true; foreach ($iv in $lanes[$q]) { if ($lo2 -lt $iv[1] -and $iv[0] -lt $hi2) { $free = $false; break } }; if ($free) { $put = $q; break } }
                if ($put -lt 0) { [void]$lanes.Add((New-List)); $put = $lanes.Count - 1 }
                [void]$lanes[$put].Add(@($lo2, $hi2)); $laneOf[$i] = $put
            }
            $m = $lanes.Count
            if ($m -gt 0 -and ($far - $near) / ($m + 1) -lt 7) { continue }
            # a straight arrow with text in the same gap needs a free band for it beside the lanes:
            # with no room for both, the gap keeps the plain routing
            $straightLab = $false
            foreach ($i in $list) { if ([Math]::Abs($pos["$($i)s"] - $pos["$($i)e"]) -lt 1 -and [string]$edges[$i]['label']) { $straightLab = $true } }
            if ($straightLab -and ($far - $near) -lt ($m + 1) * 10 + (Get-LineHeight 11) + 14) { continue }
            $onlyOut = $true; $onlyIn = $true
            foreach ($kk in $keyed) { $ea = [string]$edges[$kk['i']]['a']; $eb = [string]$edges[$kk['i']]['b']; if ($outs[$ea].Count -le 1) { $onlyOut = $false }; if ($ins[$eb].Count -le 1) { $onlyIn = $false } }
            foreach ($i in $list) {
                $s0 = $pos["$($i)s"]; $e0 = $pos["$($i)e"]
                $ea = [string]$edges[$i]['a']; $eb = [string]$edges[$i]['b']
                $from = $(if ($tb) { $box[$ea]['y'] + $box[$ea]['h'] } else { $box[$ea]['x'] + $box[$ea]['w'] })
                $to = $(if ($tb) { $box[$eb]['y'] } else { $box[$eb]['x'] })
                if ([Math]::Abs($s0 - $e0) -lt 1) {
                    $portElbow[$i] = $(if ($tb) { [double[]]@($s0, $from, $s0, $to) } else { [double[]]@($from, $s0, $to, $s0) })
                } else {
                    # branches out of one box stack next to it, branches into one box next to
                    # that one, so the rest of the gap stays free for the arrow text
                    $step = [Math]::Min(12.0, ($far - $near) / ($m + 1))
                    # (with a straight arrow's text in the gap, the lanes stay spread over it, so the
                    # text has the stretch beside the straight arrow to itself)
                    $lane = $(if ($onlyOut -and -not $straightLab) { $near + $step * ($laneOf[$i] + 1) } elseif ($onlyIn -and -not $straightLab) { $far - $step * ($m - $laneOf[$i]) } else { $near + ($far - $near) * ($laneOf[$i] + 1) / ($m + 1) })
                    $portElbow[$i] = $(if ($tb) { [double[]]@($s0, $from, $s0, $lane, $e0, $lane, $e0, $to) } else { [double[]]@($from, $s0, $lane, $s0, $lane, $e0, $to, $e0) })
                }
            }
        }
    }
    return $portElbow
    }
    foreach ($i in $order) {
        $e = $edges[$i]
        $ida = [string]$e['a']; $idb = [string]$e['b']
        $a = $box[$ida]; $b = $box[$idb]
        if ($null -eq $a -or $null -eq $b) { continue }
        $eLine = $(if ($e.ContainsKey('line')) { [int]$e['line'] } else { $line0 })
        # the path always runs from the source box to the target box: the arrowhead of a
        # one-way arrow is the end of the path (tailEnd), so it always points at the target
        $head = ''; $tail = ''
        $tipT = $(if ($e['tip'] -eq 'o') { 'oval' } else { 'triangle' })
        if ($e['arrow'] -eq 'end') { $tail = $tipT } elseif ($e['arrow'] -eq 'both') { $head = $tipT; $tail = $tipT }
        $lt = ''; $lw = 0.0; $lh = 0.0
        if ($e['label']) { $lt = Get-Plain ([string]$e['label']); $lw = (Measure-Width $lt 11) + 16 }
        $mode = 'line'; $dup = 0
        if ($ida -eq $idb) { $mode = 'loop' }
        else {
            $pk = $(if ([string]::CompareOrdinal($ida, $idb) -lt 0) { "$ida|$idb" } else { "$idb|$ida" })
            if ($seen.ContainsKey($pk)) { $dup = [int]$seen[$pk] }
            $seen[$pk] = $dup + 1
            if ($dup -gt 0) { $mode = 'curve' }
        }
        if ($lt) {
            $cap = $(if ($mode -eq 'line') { 180.0 } else { 124.0 })
            if ($lw -gt $cap) { $lw = $cap }
            $lh = (Measure-Lines $lt 11 ($lw - 8)) * (Get-LineHeight 11) + 4
        }
        $glue = -not ($a.ContainsKey('dot') -or $b.ContainsKey('dot'))
        $r1 = $(if ($head) { 'head' } else { 'plain' }); $r2 = $(if ($tail) { 'head' } else { 'plain' })
        $g1 = $glue; $g2 = $glue
        $cand = New-List     # label centre candidates
        $ppts = $null; $coords = $null
        if ($mode -eq 'line') {
            $la = [int]$plan['layer'][$ida]; $lb = [int]$plan['layer'][$idb]
            $ddx = $b['cx'] - $a['cx']; $ddy = $b['cy'] - $a['cy']
            # connection sites of a rectangle: 0 top, 1 left, 2 bottom, 3 right
            $horiz = $(if ($ring -or $snake) { [Math]::Abs($ddx) -ge [Math]::Abs($ddy) } elseif ($la -ne $lb) { -not $tb } else { $tb })
            if ($horiz) { if ($ddx -ge 0) { $s1 = 3; $s2 = 1 } else { $s1 = 1; $s2 = 3 } }
            else { if ($ddy -ge 0) { $s1 = 2; $s2 = 0 } else { $s1 = 0; $s2 = 2 } }
            $elbow = $null
            # arrows that leave the same box from the same point (a fan-out from a decision) or reach
            # the same box at the same point share a trunk on purpose: they do not count as lying on top
            $trunkFree = {
                param($q1, $q2)
                $keep = New-List
                foreach ($pp in $paths) {
                    $f0 = $pp['pts'][0]; $f1 = $pp['pts'][$pp['pts'].Count - 1]
                    if ($pp['a'] -eq $ida -and [Math]::Abs($f0[0] - $q1[0]) -lt 1 -and [Math]::Abs($f0[1] - $q1[1]) -lt 1) { continue }
                    if ($pp['b'] -eq $idb -and [Math]::Abs($f1[0] - $q2[0]) -lt 1 -and [Math]::Abs($f1[1] - $q2[1]) -lt 1) { continue }
                    [void]$keep.Add($pp)
                }
                return , $keep
            }
            if ($glue) {
                $p1 = & $pt $a $s1; $p2 = & $pt $b $s2
                # side-by-side sites that line up (a box straight above the edge of the other)
                # would draw the arrow along both box edges: use the top and bottom instead
                # (a layered flow gets square corners instead, below)
                if ($ring -or $snake -or $la -eq $lb) {
                    if ($horiz -and [Math]::Abs($p2[0] - $p1[0]) -lt 24 -and [Math]::Abs($ddy) -gt 1) { if ($ddy -ge 0) { $s1 = 2; $s2 = 0 } else { $s1 = 0; $s2 = 2 }; $p1 = & $pt $a $s1; $p2 = & $pt $b $s2 }
                    elseif (-not $horiz -and [Math]::Abs($p2[1] - $p1[1]) -lt 24 -and [Math]::Abs($ddx) -gt 1) { if ($ddx -ge 0) { $s1 = 3; $s2 = 1 } else { $s1 = 1; $s2 = 3 }; $p1 = & $pt $a $s1; $p2 = & $pt $b $s2 }
                }
                # an arrowhead where another arrow starts (or a start where another arrow's head
                # is) reads as one two-way arrow: take the nearest other pair of sites that face
                # each other, or else move the end a little along its side, unglued
                if ((& $clash $p1 $r1) -or (& $clash $p2 $r2)) {
                    $bestL = 1e9; $bs = $null
                    for ($t1 = 0; $t1 -lt 4; $t1++) {
                        for ($t2 = 0; $t2 -lt 4; $t2++) {
                            $q1 = & $pt $a $t1; $q2 = & $pt $b $t2
                            if (-not (& $faces $t1 $q1 $q2) -or -not (& $faces $t2 $q2 $q1)) { continue }
                            if ((& $clash $q1 $r1) -or (& $clash $q2 $r2)) { continue }
                            $qp = Get-LinePoints $q1[0] $q1[1] $q2[0] $q2[1]
                            if ((Test-PathHit $qp $box $ida $idb) -or (Test-PathOnPaths $qp (& $trunkFree $q1 $q2))) { continue }
                            $L = [Math]::Sqrt(($q2[0] - $q1[0]) * ($q2[0] - $q1[0]) + ($q2[1] - $q1[1]) * ($q2[1] - $q1[1]))
                            if ($L -lt $bestL) { $bestL = $L; $bs = @($t1, $t2) }
                        }
                    }
                    if ($null -ne $bs) { $s1 = $bs[0]; $s2 = $bs[1]; $p1 = & $pt $a $s1; $p2 = & $pt $b $s2 }
                    else {
                        if (& $clash $p1 $r1) { $p1 = & $slide $p1 $s1 $r1 $a; $g1 = $false }
                        if (& $clash $p2 $r2) { $p2 = & $slide $p2 $s2 $r2 $b; $g2 = $false }
                    }
                }
                # a layered flow where the gap between the layers is short beside the step sideways:
                # a straight arrow would lie almost flat along the box edges, so it gets two square corners
                if (-not $ring -and -not $snake -and $la -ne $lb) {
                    $adx = [Math]::Abs($p2[0] - $p1[0]); $ady = [Math]::Abs($p2[1] - $p1[1])
                    if ($tb -and $s1 -in @(0, 2) -and $s2 -in @(0, 2) -and $adx -gt 20 -and $ady -lt 0.75 * $adx) {
                        # each end a third of the box toward the other box, so the branch has its own start and
                        # end, apart from a straight arrow at the middle of the same side (no shared trunk)
                        $sg2 = [Math]::Sign($p2[0] - $p1[0]); $ex1 = $p1[0] + $sg2 * $a['w'] * 0.35; $ex2 = $p2[0] - $sg2 * $b['w'] * 0.35
                        # (each end stays on its own box side)
                        $ex1 = [Math]::Max($a['x'] + 8, [Math]::Min($a['x'] + $a['w'] - 8, $ex1)); $ex2 = [Math]::Max($b['x'] + 8, [Math]::Min($b['x'] + $b['w'] - 8, $ex2))
                        if (($ex2 - $ex1) * $sg2 -lt 16) { $ex1 = $p1[0]; $ex2 = $p2[0] }
                        $my = ($p1[1] + $p2[1]) / 2; $elbow = [double[]]@($ex1, $p1[1], $ex1, $my, $ex2, $my, $ex2, $p2[1])
                    }
                    elseif (-not $tb -and $s1 -in @(1, 3) -and $s2 -in @(1, 3) -and $ady -gt 20 -and $adx -lt 0.75 * $ady) {
                        $sg2 = [Math]::Sign($p2[1] - $p1[1]); $ey1 = $p1[1] + $sg2 * $a['h'] * 0.3; $ey2 = $p2[1] - $sg2 * $b['h'] * 0.3
                        $ey1 = [Math]::Max($a['y'] + 6, [Math]::Min($a['y'] + $a['h'] - 6, $ey1)); $ey2 = [Math]::Max($b['y'] + 6, [Math]::Min($b['y'] + $b['h'] - 6, $ey2))
                        if (($ey2 - $ey1) * $sg2 -lt 16) { $ey1 = $p1[1]; $ey2 = $p2[1] }
                        $mx2 = ($p1[0] + $p2[0]) / 2; $elbow = [double[]]@($p1[0], $ey1, $mx2, $ey1, $mx2, $ey2, $p2[0], $ey2)
                    }
                    if ($null -ne $elbow) {
                        $ep = Get-PolyPoints $elbow
                        if ((Test-PathHit $ep $box $ida $idb) -or (Test-PathOnPaths $ep (& $trunkFree @($elbow[0], $elbow[1]) @($elbow[6], $elbow[7])))) { $elbow = $null }
                    }
                }
            }
            else { $p1 = Get-BoxPoint $a $b['cx'] $b['cy']; $p2 = Get-BoxPoint $b $a['cx'] $a['cy'] }
            # an arrow of a busy gap uses the point and lane worked out for it above
            if ($portElbow.ContainsKey($i)) {
                $pe = [double[]]$portElbow[$i]
                if (-not (Test-PathHit (Get-PolyPoints $pe) $box $ida $idb)) {
                    $p1 = @($pe[0], $pe[1]); $p2 = @($pe[$pe.Count - 2], $pe[$pe.Count - 1])
                    $elbow = $(if ($pe.Count -gt 4) { $pe } else { $null })
                }
            }
            $ppts = Get-LinePoints $p1[0] $p1[1] $p2[0] $p2[1]
            if ($null -ne $elbow) {
                $mode = 'routed'
                $bow = @{ c = $elbow; pts = (Get-PolyPoints $elbow); ox = 0.0; oy = 0.0; poly = $true; elbow = 1 }
            }
            # a straight arrow over another box, or on top of an arrow already drawn, goes round
            elseif ((Test-PathHit $ppts $box $ida $idb) -or (Test-PathOnPaths $ppts (& $trunkFree $p1 $p2))) {
                $sgn = $(if ((((($a['cx'] + $b['cx']) / 2) - $gx) * (-$ddy) + ((($a['cy'] + $b['cy']) / 2) - $gy) * $ddx) -lt 0) { -1.0 } else { 1.0 })
                $bow = Find-Bow $a $b $box $ida $idb $sgn 30 $paths
                if ($null -ne $bow) { $mode = 'routed' }
                else { $script:DrawWarned["$eLine|$ida|$idb"] = 1; Add-Warning $eLine "the arrow from '$(Show-Id $ida)' to '$(Show-Id $idb)' runs over another box or arrow. Reorder the lines or split the diagram." }
            }
            if ($mode -eq 'line') {
                $nx = -($p2[1] - $p1[1]); $ny = ($p2[0] - $p1[0]); $nl = [Math]::Sqrt($nx * $nx + $ny * $ny); if ($nl -lt 1) { $nl = 1 }
                $nx /= $nl; $ny /= $nl
                $off = [Math]::Abs($nx) * ($lw / 2 + 4) + [Math]::Abs($ny) * ($lh / 2 + 4)
                # (first the middle of the stretch the arrowhead leaves free, which is 1.5pt short of the middle)
                $sl = [Math]::Sqrt(($p2[0] - $p1[0]) * ($p2[0] - $p1[0]) + ($p2[1] - $p1[1]) * ($p2[1] - $p1[1])); if ($sl -lt 4) { $sl = 4 }
                foreach ($t in @((0.5 - 1.5 / $sl), 0.5, 0.38, 0.62, 0.28, 0.72, 0.84, 0.16)) {
                    $mx = $p1[0] + ($p2[0] - $p1[0]) * $t; $my = $p1[1] + ($p2[1] - $p1[1]) * $t
                    [void]$cand.Add(@($mx, $my)); [void]$cand.Add(@(($mx + $nx * $off), ($my + $ny * $off))); [void]$cand.Add(@(($mx - $nx * $off), ($my - $ny * $off)))
                }
            }
        }
        if ($mode -eq 'curve') {
            # a second arrow between the same two boxes bows away from the middle of the diagram
            $ddx = $b['cx'] - $a['cx']; $ddy = $b['cy'] - $a['cy']
            $len = [Math]::Sqrt($ddx * $ddx + $ddy * $ddy); if ($len -lt 1) { $len = 1 }
            $ux = -$ddy / $len; $uy = $ddx / $len
            $mcx = ($a['cx'] + $b['cx']) / 2; $mcy = ($a['cy'] + $b['cy']) / 2
            $sgn = $(if ((($mcx - $gx) * $ux + ($mcy - $gy) * $uy) -lt -0.01) { -1.0 } else { 1.0 })
            $bow = Find-Bow $a $b $box $ida $idb $sgn (30 + 24 * [Math]::Floor(($dup - 1) / 2)) $paths
            if ($null -eq $bow) {
                $bow = Find-Bow $a $b @{} $ida $idb $sgn (30 + 24 * [Math]::Floor(($dup - 1) / 2)) $null
                $script:DrawWarned["$eLine|$ida|$idb"] = 1
                Add-Warning $eLine "the curved arrow from '$(Show-Id $ida)' to '$(Show-Id $idb)' runs over another box or arrow. Reorder the lines or split the diagram."
            }
            if ($null -ne $bow) { $mode = 'routed' }
            else {
                $mode = 'line'; $glue = $false
                $p1 = Get-BoxPoint $a $b['cx'] $b['cy']; $p2 = Get-BoxPoint $b $a['cx'] $a['cy']
                $ppts = Get-LinePoints $p1[0] $p1[1] $p2[0] $p2[1]
                [void]$cand.Add(@((($p1[0] + $p2[0]) / 2), (($p1[1] + $p2[1]) / 2)))
            }
        }
        $ln = '<a:ln w="15875"><a:solidFill><a:srgbClr val="4B5563"/></a:solidFill>'
        if ($e['dashed']) { $ln += '<a:prstDash val="dash"/>' }
        if ($head) { $ln += "<a:headEnd type=`"$head`"/>" }
        if ($tail) { $ln += "<a:tailEnd type=`"$tail`"/>" }
        $ln += '</a:ln>'
        if ($mode -eq 'line') {
            $flip = ''
            if ($p2[0] -lt $p1[0] - 0.01) { $flip += ' flipH="1"' }
            if ($p2[1] -lt $p1[1] - 0.01) { $flip += ' flipV="1"' }
            $id = Next-Id; $script:Stat.connectors++; $script:LastId = $id
            $cxn = ''
            if ($glue -and $g1) { $cxn += "<a:stCxn id=`"$($a['sid'])`" idx=`"$s1`"/>" }
            if ($glue -and $g2) { $cxn += "<a:endCxn id=`"$($b['sid'])`" idx=`"$s2`"/>" }
            [void]$sb.Append("<p:cxnSp><p:nvCxnSpPr><p:cNvPr id=`"$id`" name=`"Connector $id`"/><p:cNvCxnSpPr>$cxn</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>")
            [void]$sb.Append("<p:spPr>$(Get-Xfrm ([Math]::Min($p1[0], $p2[0])) ([Math]::Min($p1[1], $p2[1])) ([Math]::Abs($p2[0] - $p1[0])) ([Math]::Abs($p2[1] - $p1[1])) 'a:xfrm' $flip)<a:prstGeom prst=`"straightConnector1`"><a:avLst/></a:prstGeom>$ln</p:spPr></p:cxnSp>")
        } elseif ($mode -eq 'routed') {
            if ($bow.ContainsKey('poly')) {
                # an end of a square-cornered arrow where another arrow ends the other way round
                # moves a little along the box side, together with its first (or last) corner
                $c = [double[]]$bow['c']; $moved = $false
                foreach ($endAt in @(0, ($c.Count - 2))) {
                    $nbr = $(if ($endAt -eq 0) { 2 } else { $c.Count - 4 })
                    $role = $(if ($endAt -eq 0) { $r1 } else { $r2 })
                    if (-not (& $clash @($c[$endAt], $c[$endAt + 1]) $role)) { continue }
                    $vertLeg = ([Math]::Abs($c[$endAt] - $c[$nbr]) -lt 0.01)
                    foreach ($dd in @(18, -18, 30, -30)) {
                        $nq = $(if ($vertLeg) { @(($c[$endAt] + $dd), $c[$endAt + 1]) } else { @($c[$endAt], ($c[$endAt + 1] + $dd)) })
                        if (& $clash $nq $role) { continue }
                        # the end stays on its box side
                        $bx2 = $(if ($endAt -eq 0) { $a } else { $b })
                        if ($vertLeg -and ($nq[0] -lt $bx2['x'] + 8 -or $nq[0] -gt $bx2['x'] + $bx2['w'] - 8)) { continue }
                        if (-not $vertLeg -and ($nq[1] -lt $bx2['y'] + 6 -or $nq[1] -gt $bx2['y'] + $bx2['h'] - 6)) { continue }
                        if ($vertLeg) { $c[$endAt] += $dd; $c[$nbr] += $dd } else { $c[$endAt + 1] += $dd; $c[$nbr + 1] += $dd }
                        $moved = $true; break
                    }
                }
                # a move that would take the arrow over a box is worse than the shared end: keep the old path then
                if ($moved -and -not (Test-PathHit (Get-PolyPoints $c) $box $ida $idb)) { $bow['c'] = $c; $bow['pts'] = Get-PolyPoints $c }
                [void]$sb.Append((Get-PolyXml ([double[]]$bow['c']) $ln))
            } else {
                # the same for a curved arrow: its end moves along the side of its box
                $c = [double[]]$bow['c']; $moved = $false
                foreach ($endAt in @(0, 4)) {
                    $role = $(if ($endAt -eq 0) { $r1 } else { $r2 }); $bx = $(if ($endAt -eq 0) { $a } else { $b })
                    # (a curve also moves off a spot where any other arrow ends: two curves into
                    # one point run on top of each other for their last stretch)
                    $near0 = $false; foreach ($e2 in $ends) { if ([Math]::Abs($e2[0] - $c[$endAt]) -lt 6 -and [Math]::Abs($e2[1] - $c[$endAt + 1]) -lt 6) { $near0 = $true; break } }
                    if (-not $near0) { continue }
                    $onTopBottom = ([Math]::Abs($c[$endAt + 1] - $bx['y']) -lt 0.5 -or [Math]::Abs($c[$endAt + 1] - ($bx['y'] + $bx['h'])) -lt 0.5)
                    $nq = & $slide @($c[$endAt], $c[$endAt + 1]) $(if ($onTopBottom) { 0 } else { 1 }) $role $bx
                    $c[$endAt] = [double]$nq[0]; $c[$endAt + 1] = [double]$nq[1]; $moved = $true
                }
                if ($moved -and -not (Test-PathHit (Get-QuadPoints $c[0] $c[1] $c[2] $c[3] $c[4] $c[5]) $box $ida $idb)) { $bow['c'] = $c; $bow['pts'] = Get-QuadPoints $c[0] $c[1] $c[2] $c[3] $c[4] $c[5] }
                [void]$sb.Append((Get-CurveXml ([double[]]$bow['c']) $ln))
            }
            $ppts = $bow['pts']
            if ($bow.ContainsKey('elbow')) {
                # on the line or beside it, near the target first (a shared trunk near the source
                # is no place for one branch's text). An arrow of a busy gap: first on the last leg
                # into its target, the one part that is this arrow's alone.
                if ($portElbow.ContainsKey($i)) {
                    $c0 = [double[]]$bow['c']; $n0 = $c0.Count
                    $mx = ($c0[$n0 - 4] + $c0[$n0 - 2]) / 2; $my = ($c0[$n0 - 3] + $c0[$n0 - 1]) / 2
                    $legL = [Math]::Abs($c0[$n0 - 1] - $c0[$n0 - 3]) + [Math]::Abs($c0[$n0 - 2] - $c0[$n0 - 4])
                    # beside the leg (it keeps the arrowhead in sight), on it only when the leg is long
                    if ($tb) { [void]$cand.Add(@(($mx + $lw / 2 + 4), $my)); [void]$cand.Add(@(($mx - $lw / 2 - 4), $my)) }
                    else { [void]$cand.Add(@($mx, ($my - $lh / 2 - 4))); [void]$cand.Add(@($mx, ($my + $lh / 2 + 4))) }
                    if ($legL -ge $(if ($tb) { $lh } else { $lw }) + 14) { [void]$cand.Add(@($mx, $my)) }
                }
                foreach ($fr in @(0.5, 0.6, 0.4, 0.72, 0.28, 0.85, 0.15)) {
                    $k = [int][Math]::Round(($ppts.Count - 1) * $fr); $k2 = [Math]::Min($ppts.Count - 1, $k + 1); $k1 = [Math]::Max(0, $k2 - 1)
                    $mx = [double]$ppts[$k][0]; $my = [double]$ppts[$k][1]
                    [void]$cand.Add(@($mx, $my))
                    $vx2 = [double]$ppts[$k2][0] - [double]$ppts[$k1][0]; $vy2 = [double]$ppts[$k2][1] - [double]$ppts[$k1][1]
                    if ([Math]::Abs($vx2) -ge [Math]::Abs($vy2)) { [void]$cand.Add(@($mx, ($my - $lh / 2 - 4))); [void]$cand.Add(@($mx, ($my + $lh / 2 + 4))) }
                    else { [void]$cand.Add(@(($mx + $lw / 2 + 4), $my)); [void]$cand.Add(@(($mx - $lw / 2 - 4), $my)) }
                }
            } else {
                $ox = [double]$bow['ox']; $oy = [double]$bow['oy']
                $push = [Math]::Abs($ox) * ($lw / 2 + 4) + [Math]::Abs($oy) * ($lh / 2 + 4)
                foreach ($fr in @(0.5, 0.375, 0.625)) {
                    $k = [int][Math]::Round(($ppts.Count - 1) * $fr)
                    $mx = [double]$ppts[$k][0]; $my = [double]$ppts[$k][1]
                    [void]$cand.Add(@(($mx + $ox * $push), ($my + $oy * $push))); [void]$cand.Add(@($mx, $my)); [void]$cand.Add(@(($mx - $ox * $push), ($my - $oy * $push)))
                }
            }
        } else {
            # an arrow from a box back to itself, round the first side that is still free
            # first the sides across the flow (left and right of a top-down column), where no
            # flow arrow comes in
            $vert = New-List; $hor = New-List
            if ($a['cy'] -le $gy + 0.01) { [void]$vert.Add('top'); [void]$vert.Add('bottom') } else { [void]$vert.Add('bottom'); [void]$vert.Add('top') }
            if ($a['cx'] -ge $gx) { [void]$hor.Add('right'); [void]$hor.Add('left') } else { [void]$hor.Add('left'); [void]$hor.Add('right') }
            $sides = New-List
            if ($tb -and -not $ring) { foreach ($q in $hor) { [void]$sides.Add($q) }; foreach ($q in $vert) { [void]$sides.Add($q) } }
            else { foreach ($q in $vert) { [void]$sides.Add($q) }; foreach ($q in $hor) { [void]$sides.Add($q) } }
            $pick = $null
            foreach ($sd in $sides) {
                # the middle of the side first, then towards either end of it
                foreach ($off in @(0.0, 0.28, -0.28)) {
                    if ($off -ne 0 -and $sd -in @('left', 'right')) { continue }
                    $lcs = New-List
                    switch ($sd) {
                        'top' { $ey = $a['y']; $mx0 = $a['cx'] + $off * $a['w']; $x1 = $mx0 - $a['w'] * 0.14; $x2 = $mx0 + $a['w'] * 0.14; $cc = @($x1, $ey, ($x1 - 16), ($ey - 40), ($x2 + 16), ($ey - 40), $x2, $ey); [void]$lcs.Add(@($mx0, ($ey - 30 - $lh / 2 - 2))); [void]$lcs.Add(@(($x2 + 12 + $lw / 2), ($ey - 24))); [void]$lcs.Add(@(($x1 - 12 - $lw / 2), ($ey - 24))) }
                        'bottom' { $ey = $a['y'] + $a['h']; $mx0 = $a['cx'] + $off * $a['w']; $x1 = $mx0 - $a['w'] * 0.14; $x2 = $mx0 + $a['w'] * 0.14; $cc = @($x1, $ey, ($x1 - 16), ($ey + 40), ($x2 + 16), ($ey + 40), $x2, $ey); [void]$lcs.Add(@($mx0, ($ey + 30 + $lh / 2 + 2))); [void]$lcs.Add(@(($x2 + 12 + $lw / 2), ($ey + 24))); [void]$lcs.Add(@(($x1 - 12 - $lw / 2), ($ey + 24))) }
                        'right' { $ex = $a['x'] + $a['w']; $y1 = $a['cy'] - $a['h'] * 0.25; $y2 = $a['cy'] + $a['h'] * 0.25; $cc = @($ex, $y1, ($ex + 40), ($y1 - 12), ($ex + 40), ($y2 + 12), $ex, $y2); [void]$lcs.Add(@(($ex + 34 + $lw / 2), $a['cy'])); [void]$lcs.Add(@(($ex + 24), ($y1 - 12 - $lh / 2))); [void]$lcs.Add(@(($ex + 24), ($y2 + 12 + $lh / 2))) }
                        default { $ex = $a['x']; $y1 = $a['cy'] - $a['h'] * 0.25; $y2 = $a['cy'] + $a['h'] * 0.25; $cc = @($ex, $y1, ($ex - 40), ($y1 - 12), ($ex - 40), ($y2 + 12), $ex, $y2); [void]$lcs.Add(@(($ex - 34 - $lw / 2), $a['cy'])); [void]$lcs.Add(@(($ex - 24), ($y1 - 12 - $lh / 2))); [void]$lcs.Add(@(($ex - 24), ($y2 + 12 + $lh / 2))) }
                    }
                    $lp = Get-CubicPoints ([double[]]$cc)
                    $out = $false
                    foreach ($q in $lp) { if (-not (Test-InArea $q[0] $q[1])) { $out = $true } }
                    $cross = $false
                    $inner = New-List; for ($k = 2; $k -le $lp.Count - 3; $k++) { [void]$inner.Add($lp[$k]) }
                    foreach ($q in $paths) { if ((Get-PathShare $inner $q['pts'] 5) -gt 0) { $cross = $true; break } }
                    if ($out -or $cross -or (Test-PathHit $lp $box $ida $ida)) { continue }
                    $lc = $null
                    if ($lt) { foreach ($l2 in $lcs) { if (Test-RectFree ($l2[0] - $lw / 2) ($l2[1] - $lh / 2) $lw $lh $box $taken) { $lc = $l2; break } }; if ($null -eq $lc) { continue } }
                    else { $lc = $lcs[0] }
                    $pick = @{ cc = $cc; lc = $lc; pts = $lp }; break
                }
                if ($null -ne $pick) { break }
            }
            if ($null -eq $pick) {
                $script:DrawWarned["$eLine|$ida|$idb"] = 1
                Add-Warning $eLine "the arrow from '$(Show-Id $ida)' back to itself has no free side and covers another box or arrow. Split the diagram, or describe the repeat in the slide text."
                $ey = $a['y']; $x1 = $a['cx'] - $a['w'] * 0.2; $x2 = $a['cx'] + $a['w'] * 0.2
                $cc = @($x1, $ey, ($x1 - 16), ($ey - 40), ($x2 + 16), ($ey - 40), $x2, $ey)
                $pick = @{ cc = $cc; lc = @($a['cx'], ($ey - 30 - $lh / 2 - 2)); pts = (Get-CubicPoints ([double[]]$cc)) }
            }
            [void]$sb.Append((Get-CurveXml ([double[]]$pick['cc']) $ln))
            $ppts = $pick['pts']
            [void]$cand.Add($pick['lc'])
        }
        [void]$paths.Add(@{ pts = $ppts; a = $ida; b = $idb; head = $head; tail = $tail; line = $eLine; sid = $script:LastId })
        [void]$ends.Add(@([double]$ppts[0][0], [double]$ppts[0][1], $r1, ($paths.Count - 1)))
        [void]$ends.Add(@([double]$ppts[$ppts.Count - 1][0], [double]$ppts[$ppts.Count - 1][1], $r2, ($paths.Count - 1)))
        if ($lt) { [void]$lreq.Add(@{ lt = $lt; lw = $lw; lh = $lh; cand = $cand; line = $eLine; label = [string]$e['label']; pi = $paths.Count - 1 }) }
    }
    $labInfo = New-List
    # every arrowhead stays in sight: no arrow text goes over one (it would hide which way the
    # arrow points)
    & { foreach ($p in $paths) {
        $pp = $p['pts']; $nP = $pp.Count
        foreach ($endAt in @($(if ($p['tail']) { $nP - 1 }), $(if ($p['head']) { 0 }))) {
            if ($null -eq $endAt) { continue }
            # the tip of the head, with the 2pt every taken spot keeps around it (a text may end a few
            # points before an arrowhead, never on it)
            $back = $(if ($endAt -eq 0) { $pp[[Math]::Min($nP - 1, 2)] } else { $pp[[Math]::Max(0, $nP - 3)] })
            $tx = [double]$pp[$endAt][0]; $ty = [double]$pp[$endAt][1]
            $dx = [double]$back[0] - $tx; $dy = [double]$back[1] - $ty; $dl = [Math]::Sqrt($dx * $dx + $dy * $dy); if ($dl -lt 0.01) { $dl = 1 }
            $hx = $tx + $dx / $dl * 1.5; $hy = $ty + $dy / $dl * 1.5
            [void]$taken.Add(@(($hx - 1.5), ($hy - 1.5), 3.0, 3.0))
        }
    } }
    # Arrow texts go on after every arrow is drawn, so a text can keep clear of all arrows, not
    # only the ones drawn before it: a text lying on another arrow reads as that arrow's text.
    foreach ($rq in $lreq) {
        $lw = [double]$rq['lw']; $lh = [double]$rq['lh']
        $others = New-List; for ($q = 0; $q -lt $paths.Count; $q++) { if ($q -ne [int]$rq['pi']) { [void]$others.Add($paths[$q]) } }
        $own = $paths[[int]$rq['pi']]['pts']
        $pick = $null
        # a spot is good when it is free, lies on no other arrow, and is clearly nearer its own arrow
        foreach ($cc in $rq['cand']) { if ((Test-RectFree ($cc[0] - $lw / 2) ($cc[1] - $lh / 2) $lw $lh $box $taken) -and -not (Test-RectOnPaths ($cc[0] - $lw / 2) ($cc[1] - $lh / 2) $lw $lh $others) -and (Test-LabelOwn ($cc[0] - $lw / 2) ($cc[1] - $lh / 2) $lw $lh $own $others)) { $pick = $cc; break } }
        if ($null -eq $pick) {
            # a few more spots further out along the same arrow
            foreach ($fr in @(0.42, 0.58, 0.33, 0.67, 0.25, 0.75, 0.15, 0.85)) {
                $k = [int][Math]::Round(($own.Count - 1) * $fr)
                foreach ($dd in @(@(0, -1), @(0, 1), @(-1, 0), @(1, 0))) {
                    $cx = $own[$k][0] + $dd[0] * ($lw / 2 + 6); $cy = $own[$k][1] + $dd[1] * ($lh / 2 + 6)
                    if ((Test-RectFree ($cx - $lw / 2) ($cy - $lh / 2) $lw $lh $box $taken) -and -not (Test-RectOnPaths ($cx - $lw / 2) ($cy - $lh / 2) $lw $lh $others) -and (Test-LabelOwn ($cx - $lw / 2) ($cy - $lh / 2) $lw $lh $own $others)) { $pick = @($cx, $cy); break }
                }
                if ($null -ne $pick) { break }
            }
        }
        if ($null -eq $pick) {
            $pick = $rq['cand'][0]
            foreach ($cc in $rq['cand']) { if (Test-RectFree ($cc[0] - $lw / 2) ($cc[1] - $lh / 2) $lw $lh $box $taken) { $pick = $cc; break } }
            $rq_lt = [string]$rq['lt']
            Add-Warning ([int]$rq['line']) "the arrow text '$($rq['lt'])' covers a box, another arrow or another arrow text, or sits as near another arrow as its own, so it may be read as the wrong arrow's text. $(Get-LabelFix $rq_lt)"
            $rq['warned'] = 1
        }
        $lcx = [double]$pick[0]; $lcy = [double]$pick[1]
        $A = $script:DgArea
        $lcx = [Math]::Max($A['x0'] + $lw / 2, [Math]::Min($A['x1'] - $lw / 2, $lcx)); $lcy = [Math]::Max($A['y0'] + $lh / 2, [Math]::Min($A['y1'] - $lh / 2, $lcy))
        [void]$taken.Add(@(($lcx - $lw / 2), ($lcy - $lh / 2), $lw, $lh))
        [void]$labInfo.Add(@{ r = @(($lcx - $lw / 2), ($lcy - $lh / 2), $lw, $lh); pi = [int]$rq['pi']; lt = [string]$rq['lt']; line = [int]$rq['line']; warned = $rq.ContainsKey('warned') })
        $lid = Next-Id; $script:Stat.shapes++
        [void]$labels.Append("<p:sp><p:nvSpPr><p:cNvPr id=`"$lid`" name=`"Label $lid of $($paths[[int]$rq['pi']]['sid'])`"/><p:cNvSpPr txBox=`"1`"/><p:nvPr/></p:nvSpPr><p:spPr>$(Get-Xfrm ($lcx - $lw / 2) ($lcy - $lh / 2) $lw $lh)<a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom>$FILL_WHITE</p:spPr>")
        [void]$labels.Append("<p:txBody><a:bodyPr wrap=`"square`" lIns=`"$(E 4)`" tIns=`"$(E 1)`" rIns=`"$(E 4)`" bIns=`"$(E 1)`" rtlCol=`"0`" anchor=`"ctr`"/><a:lstStyle/><a:p><a:pPr algn=`"ctr`"/>$(Get-RunsXml $rq['label'] 11 (Get-Solid '4B5563'))</a:p></p:txBody></p:sp>")
    }
    Test-DrawnDiagram $rg $box $paths $taken $labInfo $ends
    return $sb.ToString() + $labels.ToString()
}

# '[*]start' and '[*]end' are names inside the tool; the deck file says [*]
function Show-Id([string]$Id) { if ($Id.StartsWith('[*]')) { return '[*]' }; return $Id }
# The shortest distance from a rectangle (an arrow text) to the points of one arrow; stops early
# once it is below $Stop.
function Get-RectPathDist([double]$x, [double]$y, [double]$w, [double]$h, $Pts, [double]$Stop = -1) {
    $best = 1e9
    foreach ($q in $Pts) {
        $dx = [Math]::Max(0.0, [Math]::Max($x - $q[0], $q[0] - ($x + $w))); $dy = [Math]::Max(0.0, [Math]::Max($y - $q[1], $q[1] - ($y + $h)))
        $d = [Math]::Sqrt($dx * $dx + $dy * $dy)
        if ($d -lt $best) { $best = $d; if ($best -le $Stop) { return $best } }
    }
    return $best
}
# True when an arrow text at this rectangle is clearly nearer its own arrow than any other arrow,
# so that nobody reads it as the text of the arrow beside it (two crossing arrows, say).
function Test-LabelOwn([double]$x, [double]$y, [double]$w, [double]$h, $Own, $Others) {
    $dOwn = Get-RectPathDist $x $y $w $h $Own
    # text that sits on its own line needs only a small gap to the others; text beside its line needs more
    $need = $(if ($dOwn -lt 1) { 4.0 } else { $dOwn + 10 })
    foreach ($p in $Others) { if ((Get-RectPathDist $x $y $w $h $p['pts'] $need) -lt $need) { return $false } }
    return $true
}
# True when a rectangle (an arrow text) lies on a point of one of the arrows.
function Test-RectOnPaths([double]$x, [double]$y, [double]$w, [double]$h, $Paths) {
    foreach ($p in $Paths) {
        foreach ($q in $p['pts']) { if ($q[0] -gt $x + 1 -and $q[0] -lt $x + $w - 1 -and $q[1] -gt $y + 1 -and $q[1] -lt $y + $h - 1) { return $true } }
    }
    return $false
}

# The check of the finished drawing, independent of how it was laid out: whatever the layout
# code did, a result that reads wrong is reported. It looks at what will be on the slide.
# Two lines given as point lists cross (properly, not just touch).
# What to tell the writer about an arrow text that has no room: a short one cannot be made
# shorter, so the diagram itself is too crowded there.
function Get-LabelFix([string]$Text) {
    if ($Text.Length -le 4) { return 'The diagram is too crowded there for its arrow text: split it into two diagrams, or give it fewer rows.' }
    return 'Shorten it, or move the detail to the slide text.'
}
function Test-PolyCross($P, $Q) {
    for ($i = 0; $i -lt $P.Count - 1; $i++) {
        $p1 = $P[$i]; $p2 = $P[$i + 1]
        $x0 = [Math]::Min($p1[0], $p2[0]); $x1 = [Math]::Max($p1[0], $p2[0]); $y0 = [Math]::Min($p1[1], $p2[1]); $y1 = [Math]::Max($p1[1], $p2[1])
        for ($j = 0; $j -lt $Q.Count - 1; $j++) {
            $q1 = $Q[$j]; $q2 = $Q[$j + 1]
            if ([Math]::Max($q1[0], $q2[0]) -lt $x0 -or [Math]::Min($q1[0], $q2[0]) -gt $x1 -or [Math]::Max($q1[1], $q2[1]) -lt $y0 -or [Math]::Min($q1[1], $q2[1]) -gt $y1) { continue }
            $d1 = ($q2[0] - $q1[0]) * ($p1[1] - $q1[1]) - ($q2[1] - $q1[1]) * ($p1[0] - $q1[0])
            $d2 = ($q2[0] - $q1[0]) * ($p2[1] - $q1[1]) - ($q2[1] - $q1[1]) * ($p2[0] - $q1[0])
            $d3 = ($p2[0] - $p1[0]) * ($q1[1] - $p1[1]) - ($p2[1] - $p1[1]) * ($q1[0] - $p1[0])
            $d4 = ($p2[0] - $p1[0]) * ($q2[1] - $p1[1]) - ($p2[1] - $p1[1]) * ($q2[0] - $p1[0])
            if ($d1 * $d2 -lt 0 -and $d3 * $d4 -lt 0) { return $true }
        }
    }
    return $false
}
function Test-DrawnDiagram($rg, $Boxes, $Paths, $Labels, $LabInfo, $Ends) {
    $line0 = [int]$rg['line']
    $ids = @($Boxes.Keys)
    # 0. everything stays inside the diagram's area, so nothing runs over the title or the text
    $outside = $false
    foreach ($bx in $Boxes.Values) { if (-not (Test-InArea $bx['x'] $bx['y']) -or -not (Test-InArea ($bx['x'] + $bx['w']) ($bx['y'] + $bx['h']))) { $outside = $true } }
    foreach ($p in $Paths) { foreach ($q in $p['pts']) { if (-not (Test-InArea $q[0] $q[1])) { $outside = $true; break } } }
    foreach ($r in $Labels) { if (-not (Test-InArea $r[0] $r[1]) -or -not (Test-InArea ($r[0] + $r[2]) ($r[1] + $r[3]))) { $outside = $true } }
    if ($outside) { Add-Warning $line0 'part of the diagram reaches outside its place on the slide and may cover the title or the slide text. Give the diagram its own slide, or split it.' }
    # 1. every box and dot drawn, every arrow drawn
    if ($ids.Count -ne $rg['nodes'].Count -or $Paths.Count -ne $rg['edges'].Count) {
        Add-Warning $line0 "the diagram drew $($ids.Count) boxes and $($Paths.Count) arrows, but the block has $($rg['nodes'].Count) and $($rg['edges'].Count). Check the block."
    }
    # 2. no two boxes or dots overlap
    for ($i = 0; $i -lt $ids.Count; $i++) {
        for ($j = $i + 1; $j -lt $ids.Count; $j++) {
            $a = $Boxes[$ids[$i]]; $b = $Boxes[$ids[$j]]
            if ($a['x'] -lt $b['x'] + $b['w'] -and $b['x'] -lt $a['x'] + $a['w'] -and $a['y'] -lt $b['y'] + $b['h'] -and $b['y'] -lt $a['y'] + $a['h']) {
                Add-Warning $line0 "diagram boxes '$($ids[$i])' and '$($ids[$j])' are drawn on top of each other. Split the diagram."
            }
        }
    }
    foreach ($p in $Paths) {
        $pts = $p['pts']; $a = $Boxes[[string]$p['a']]; $b = $Boxes[[string]$p['b']]
        # 3. each arrowhead sits on the box it points at
        $near = {
            param($q, $bx)
            return ($q[0] -gt $bx['x'] - 4 -and $q[0] -lt $bx['x'] + $bx['w'] + 4 -and $q[1] -gt $bx['y'] - 4 -and $q[1] -lt $bx['y'] + $bx['h'] + 4)
        }
        if (-not (& $near $pts[0] $a) -or -not (& $near $pts[$pts.Count - 1] $b)) {
            Add-Warning ([int]$p['line']) "the arrow from '$(Show-Id $p['a'])' to '$(Show-Id $p['b'])' does not start and end on its boxes. Report this deck file: it is a tool fault."
        }
        $n = $pts.Count
        $mid = New-List; for ($k = [int]($n * 0.2); $k -le [int]($n * 0.8); $k++) { [void]$mid.Add($pts[$k]) }
        # 4. no arrow runs over a box it does not join (unless that was reported while drawing)
        if ($p['a'] -ne $p['b'] -and -not $script:DrawWarned.ContainsKey("$($p['line'])|$($p['a'])|$($p['b'])") -and (Test-PathHit $mid $Boxes ([string]$p['a']) ([string]$p['b']))) {
            Add-Warning ([int]$p['line']) "the arrow from '$(Show-Id $p['a'])' to '$(Show-Id $p['b'])' runs over another box. Reorder the lines or split the diagram."
        }
        # 4b. no arrow runs along the edge of its own boxes (it would read as a box border)
        if ($p['a'] -ne $p['b']) {
            $along = 0
            foreach ($q in $mid) {
                foreach ($bx in @($a, $b)) { if ($q[0] -ge $bx['x'] - 1 -and $q[0] -le $bx['x'] + $bx['w'] + 1 -and $q[1] -ge $bx['y'] - 1 -and $q[1] -le $bx['y'] + $bx['h'] + 1) { $along++; break } }
            }
            if ($mid.Count -gt 0 -and $along / [double]$mid.Count -gt 0.25) {
                Add-Warning ([int]$p['line']) "the arrow from '$(Show-Id $p['a'])' to '$(Show-Id $p['b'])' runs along the edge of its boxes. Split the diagram, or report this deck file."
            }
        }
    }
    # 6. each arrow text is nearer its own arrow than any other (else it reads as the other's)
    if ($null -ne $LabInfo) {
        foreach ($li in $LabInfo) {
            if ($li['warned']) { continue }
            $r = $li['r']; $own = $Paths[[int]$li['pi']]
            $dOwn = Get-RectPathDist $r[0] $r[1] $r[2] $r[3] $own['pts']
            for ($q = 0; $q -lt $Paths.Count; $q++) {
                if ($q -eq [int]$li['pi']) { continue }
                if ((Get-RectPathDist $r[0] $r[1] $r[2] $r[3] $Paths[$q]['pts'] ($dOwn + 2)) -lt $dOwn + 2) {
                    $rq_lt = [string]$li['lt']
                    Add-Warning ([int]$li['line']) "the arrow text '$($li['lt'])' sits as near the arrow '$(Show-Id $Paths[$q]['a'])' -> '$(Show-Id $Paths[$q]['b'])' as its own arrow, so it may be read as that arrow's text. $(Get-LabelFix $rq_lt)"
                    break
                }
            }
        }
    }
    # 5b. in a flow wrapped onto rows, no two forward arrows cross (a crossing there comes from
    # the wrap and reads as a tangle; in other layouts some flows cannot avoid one)
    $plan = $rg['plan']
    if ($null -ne $plan -and -not $plan['ring'] -and [int]$plan['wrap'] -gt 1) {
        $fw = New-List
        foreach ($p in $Paths) {
            $ka = [string]$p['a']; $kb = [string]$p['b']
            if ($ka -eq $kb -or -not $plan['layer'].ContainsKey($ka) -or -not $plan['layer'].ContainsKey($kb)) { continue }
            if ([int]$plan['layer'][$kb] -le [int]$plan['layer'][$ka]) { continue }
            $sp2 = New-List; $pp = $p['pts']; for ($k = 0; $k -lt $pp.Count; $k += 3) { [void]$sp2.Add($pp[$k]) }; [void]$sp2.Add($pp[$pp.Count - 1])
            [void]$fw.Add(@{ p = $p; s = $sp2 })
        }
        $crossed = $false
        for ($i = 0; $i -lt $fw.Count -and -not $crossed; $i++) {
            for ($j = $i + 1; $j -lt $fw.Count -and -not $crossed; $j++) {
                $A = $fw[$i]['p']; $B = $fw[$j]['p']
                if ($A['a'] -in @($B['a'], $B['b']) -or $A['b'] -in @($B['a'], $B['b'])) { continue }
                if (Test-PolyCross $fw[$i]['s'] $fw[$j]['s']) {
                    $crossed = $true
                    Add-Warning ([int]$A['line']) "the arrows '$(Show-Id $A['a'])' -> '$(Show-Id $A['b'])' and '$(Show-Id $B['a'])' -> '$(Show-Id $B['b'])' cross, so the flow is hard to follow. Split the diagram, or use direction: TB."
                }
            }
        }
    }
    # 6b. each arrow text sits on or right beside its own arrow
    if ($null -ne $LabInfo) {
        foreach ($li in $LabInfo) {
            if ($li['warned']) { continue }
            $r = $li['r']; $own = $Paths[[int]$li['pi']]
            if ((Get-RectPathDist $r[0] $r[1] $r[2] $r[3] $own['pts']) -gt 12) {
                $rq_lt = [string]$li['lt']
                Add-Warning ([int]$li['line']) "the arrow text '$($li['lt'])' could not be put next to its arrow ('$(Show-Id $own['a'])' -> '$(Show-Id $own['b'])'). $(Get-LabelFix $rq_lt)"
            }
        }
    }
    # 7. no arrowhead sits where another arrow starts (two arrows read as one two-way arrow)
    if ($null -ne $Ends) {
        $meet = New-List
        foreach ($h1 in $Ends) {
            if ($h1[2] -ne 'head') { continue }
            foreach ($p2 in $Ends) { if ($p2[3] -ne $h1[3] -and $p2[2] -eq 'plain' -and [Math]::Abs($p2[0] - $h1[0]) -lt 4 -and [Math]::Abs($p2[1] - $h1[1]) -lt 4) { [void]$meet.Add(@($h1, $p2)) } }
        }
        if ($meet.Count -gt 0) {
            $pa = $Paths[[int]$meet[0][0][3]]; $pb = $Paths[[int]$meet[0][1][3]]
            $more = $(if ($meet.Count -gt 1) { " ($($meet.Count) places in this diagram)" } else { '' })
            Add-Warning ([int]$pa['line']) "the arrowhead of '$(Show-Id $pa['a'])' -> '$(Show-Id $pa['b'])' touches the start of '$(Show-Id $pb['a'])' -> '$(Show-Id $pb['b'])'$more, so the two may read as one two-way arrow. Split the diagram, or report this deck file."
        }
    }
    # 5. no two arrows drawn on top of each other: reported once per diagram, with the count
    $same = New-List
    for ($i = 0; $i -lt $Paths.Count; $i++) {
        for ($j = $i + 1; $j -lt $Paths.Count; $j++) {
            $pi = $Paths[$i]; $pj = $Paths[$j]
            # a shared trunk (same box, same start point; or same box, same end point) is on purpose
            $si = $pi['pts'][0]; $sj = $pj['pts'][0]; $ei = $pi['pts'][$pi['pts'].Count - 1]; $ej = $pj['pts'][$pj['pts'].Count - 1]
            if ($pi['a'] -eq $pj['a'] -and [Math]::Abs($si[0] - $sj[0]) -lt 1 -and [Math]::Abs($si[1] - $sj[1]) -lt 1) { continue }
            if ($pi['b'] -eq $pj['b'] -and [Math]::Abs($ei[0] - $ej[0]) -lt 1 -and [Math]::Abs($ei[1] - $ej[1]) -lt 1) { continue }
            $mi = New-List; $cut = [int][Math]::Max(3, [Math]::Round($pi['pts'].Count / 8.0)); for ($k = $cut; $k -le $pi['pts'].Count - 1 - $cut; $k++) { [void]$mi.Add($pi['pts'][$k]) }
            if ($mi.Count -gt 0 -and (Get-PathShare $mi $pj['pts'] 5) -gt 0.6) { [void]$same.Add(@($pi, $pj)) }
        }
    }
    # 5c. two arrows that run together for a stretch (not end to end) read as one line there
    if ($same.Count -eq 0) {
        $runWarned = $false
        for ($i = 0; $i -lt $Paths.Count -and -not $runWarned; $i++) {
            for ($j = $i + 1; $j -lt $Paths.Count -and -not $runWarned; $j++) {
                $pi = $Paths[$i]; $pj = $Paths[$j]
                $si = $pi['pts'][0]; $sj = $pj['pts'][0]; $ei = $pi['pts'][$pi['pts'].Count - 1]; $ej = $pj['pts'][$pj['pts'].Count - 1]
                # (arrows that leave from one point or arrive at one point share a trunk on purpose)
                if (([Math]::Abs($si[0] - $sj[0]) -lt 1.5 -and [Math]::Abs($si[1] - $sj[1]) -lt 1.5) -or ([Math]::Abs($ei[0] - $ej[0]) -lt 1.5 -and [Math]::Abs($ei[1] - $ej[1]) -lt 1.5)) { continue }
                $run = 0.0; $best = 0.0; $prev = $null
                foreach ($q in $pi['pts']) {
                    $near = $false
                    foreach ($r in $pj['pts']) { if ([Math]::Abs($q[0] - $r[0]) -lt 3 -and [Math]::Abs($q[1] - $r[1]) -lt 3) { $near = $true; break } }
                    if ($near) { if ($null -ne $prev) { $run += [Math]::Sqrt(($q[0] - $prev[0]) * ($q[0] - $prev[0]) + ($q[1] - $prev[1]) * ($q[1] - $prev[1])) }; $prev = $q; if ($run -gt $best) { $best = $run } }
                    else { $run = 0.0; $prev = $null }
                }
                if ($best -gt 24) {
                    $runWarned = $true
                    Add-Warning ([int]$pj['line']) "the arrows '$(Show-Id $pi['a'])' -> '$(Show-Id $pi['b'])' and '$(Show-Id $pj['a'])' -> '$(Show-Id $pj['b'])' run on top of each other for about $([int]$best)pt, so they are hard to tell apart there. Reorder the lines or split the diagram."
                }
            }
        }
    }
    if ($same.Count -gt 0) {
        $pi = $same[0][0]; $pj = $same[0][1]
        $more = $(if ($same.Count -gt 1) { " ($($same.Count) pairs in this diagram)" } else { '' })
        Add-Warning ([int]$pj['line']) "the arrows '$(Show-Id $pi['a'])' -> '$(Show-Id $pi['b'])' and '$(Show-Id $pj['a'])' -> '$(Show-Id $pj['b'])' are drawn on top of each other$more. Split the diagram or join them into one two-way arrow (<->)."
    }
}
$script:DrawWarned = @{}

# A sequence diagram drawn from shapes: participant boxes, dashed lifelines glued under them,
# one arrow per message with its text above it, notes as boxes, a loop for a message to itself.
function Get-SequenceXml($pl, [double]$s) {
    $rg = $pl['rg']; $m = Measure-Sequence $rg $pl['w'] $s
    $ids = @($rg['parts'].Keys)
    $x0 = [double]$pl['x']; $y0 = [double]$pl['y']; $colW = [double]$m['colW']; $bw = [double]$m['bw']
    $n = [Math]::Max(1, $rg['rows'].Count)
    $extra = [Math]::Max(0.0, [Math]::Min(14.0, ([double]$pl['h'] - $m['h']) / $n))
    $sb = New-Object Text.StringBuilder
    $cxOf = @{}; $sid = @{}
    $bp = "<a:bodyPr wrap=`"square`" lIns=`"$(E 5)`" tIns=`"$(E 3)`" rIns=`"$(E 5)`" bIns=`"$(E 3)`" rtlCol=`"0`" anchor=`"ctr`"/>"
    for ($i = 0; $i -lt $ids.Count; $i++) {
        $cx = $x0 + $colW * ($i + 0.5); $cxOf[$ids[$i]] = $cx
        $paras = "<a:p><a:pPr algn=`"ctr`"/>$(Get-RunsXml ([string]$rg['parts'][$ids[$i]]) $m['hsz'] (Get-Solid '1F2937') $true)</a:p>"
        [void]$sb.Append((Get-BoxXml 'Participant' ($cx - $bw / 2) $y0 $bw $m['headH'] $GEOM_ROUND $FILL_TINT '<a:ln w="12700"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>' $bp $paras))
        $sid[$ids[$i]] = $script:LastId
    }
    $bottom = $y0 + $m['headH'] + 12 + 10
    foreach ($rh in $m['rowH']) { $bottom += $rh + $extra }
    $bottom = [Math]::Min($bottom, [double]$pl['y'] + [double]$pl['h'])
    foreach ($id in $ids) {
        $lid = Next-Id; $script:Stat.connectors++
        $ly = $y0 + $m['headH']
        [void]$sb.Append("<p:cxnSp><p:nvCxnSpPr><p:cNvPr id=`"$lid`" name=`"Lifeline $lid`"/><p:cNvCxnSpPr><a:stCxn id=`"$($sid[$id])`" idx=`"2`"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>")
        [void]$sb.Append("<p:spPr>$(Get-Xfrm $cxOf[$id] $ly 0 ($bottom - $ly))<a:prstGeom prst=`"straightConnector1`"><a:avLst/></a:prstGeom><a:ln w=`"9525`"><a:solidFill><a:srgbClr val=`"9CA3AF`"/></a:solidFill><a:prstDash val=`"dash`"/></a:ln></p:spPr></p:cxnSp>")
    }
    $lh = Get-LineHeight $m['sz']
    $y = $y0 + $m['headH'] + 12
    for ($r = 0; $r -lt $rg['rows'].Count; $r++) {
        $row = $rg['rows'][$r]; $rh = [double]$m['rowH'][$r] + $extra
        $txt = Get-SeqText $row
        $sp = Get-SeqSpan $rg $row $colW
        if ($row['k'] -eq 'msg') {
            $xa = [double]$cxOf[[string]$row['a']]; $xb = [double]$cxOf[[string]$row['b']]
            $ln = '<a:ln w="12700"><a:solidFill><a:srgbClr val="374151"/></a:solidFill>'
            if ($row['dashed']) { $ln += '<a:prstDash val="dash"/>' }
            $ln += "<a:tailEnd type=`"$(if ($row['open']) { 'arrow' } else { 'triangle' })`"/></a:ln>"
            if ($sp[1] -eq 'self') {
                $ay = $y + $rh - 22
                [void]$sb.Append((Get-CurveXml @($xa, $ay, ($xa + 44), ($ay - 4), ($xa + 44), ($ay + 18), ($xa + 2), ($ay + 14)) $ln))
                $tw = [double]$sp[0] + 8; $th = $rh - 26
                $tx = [Math]::Max($x0, [Math]::Min($x0 + $pl['w'] - $tw, $xa - $tw / 2 + 22))
                if ($txt) { [void]$sb.Append((Get-SeqLabelXml $tx ($y + 2) $tw $th $txt $m['sz'] 'l')) }
            } else {
                $ay = $y + $rh - 7
                $id = Next-Id; $script:Stat.connectors++
                $flip = $(if ($xb -lt $xa) { ' flipH="1"' } else { '' })
                [void]$sb.Append("<p:cxnSp><p:nvCxnSpPr><p:cNvPr id=`"$id`" name=`"Message $id`"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>$(Get-Xfrm ([Math]::Min($xa, $xb)) $ay ([Math]::Abs($xb - $xa)) 0 'a:xfrm' $flip)<a:prstGeom prst=`"straightConnector1`"><a:avLst/></a:prstGeom>$ln</p:spPr></p:cxnSp>")
                $tw = [Math]::Abs($xb - $xa) - 10
                if ($txt) { [void]$sb.Append((Get-SeqLabelXml ([Math]::Min($xa, $xb) + 5) ($y + 1) $tw ($ay - $y - 3) $txt $m['sz'] 'ctr')) }
            }
        } else {
            $ix = @($row['ids'] | ForEach-Object { [double]$cxOf[[string]$_] })
            $lo = ($ix | Measure-Object -Minimum).Minimum; $hi = ($ix | Measure-Object -Maximum).Maximum
            $nw = [double]$sp[0] + 16
            if ($row['w'] -eq 'left of') { $nx = $lo - 8 - $nw }
            elseif ($row['w'] -eq 'right of') { $nx = $hi + 8 }
            else { $nx = ($lo + $hi) / 2 - $nw / 2 }
            $nx = [Math]::Max($x0, [Math]::Min($x0 + $pl['w'] - $nw, $nx))
            $paras = "<a:p><a:pPr algn=`"ctr`"/>$(Get-RunsXml $txt $m['sz'] (Get-Solid '1F2937'))</a:p>"
            [void]$sb.Append((Get-BoxXml 'Note' $nx ($y + 4) $nw ($rh - 8) $GEOM_RECT (Get-Solid 'FEF9C3') '<a:ln w="9525"><a:solidFill><a:srgbClr val="CA8A04"/></a:solidFill></a:ln>' $bp $paras))
        }
        $y += $rh
    }
    return $sb.ToString()
}
function Get-SeqLabelXml([double]$x, [double]$y, [double]$w, [double]$h, [string]$Text, [int]$Sz, [string]$Algn) {
    $id = Next-Id; $script:Stat.shapes++
    return "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Label $id`"/><p:cNvSpPr txBox=`"1`"/><p:nvPr/></p:nvSpPr><p:spPr>$(Get-Xfrm $x $y $w ([Math]::Max(8, $h)))<a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>" +
        "<p:txBody><a:bodyPr wrap=`"square`" lIns=`"0`" tIns=`"0`" rIns=`"0`" bIns=`"$(E 1)`" rtlCol=`"0`" anchor=`"b`"/><a:lstStyle/><a:p><a:pPr algn=`"$Algn`"/>$(Get-RunsXml $Text $Sz (Get-Solid '1F2937'))</a:p></p:txBody></p:sp>"
}

function Get-RegionXml($pl, [double]$s) {
    switch ([string]$pl['rg']['t']) {
        'text' { return Get-TextXml $pl $s }
        'table' { return Get-TableXml $pl $s }
        'cards' { return Get-CardsXml $pl $s }
        'code' { return Get-CodeXml $pl $s }
        'quote' { return Get-QuoteXml $pl $s }
        'image' { return Get-ImageXml $pl }
        'diagram' { return Get-DiagramXml $pl }
        'sequence' { return Get-SequenceXml $pl $s }
    }
    return ''
}
function Get-RegionLabel($rg) {
    switch ([string]$rg['t']) {
        'text' { return "text($($rg['paras'].Count))" }
        'table' { $nc = [Math]::Max(1, @($rg['head']).Count); foreach ($r in $rg['rows']) { if (@($r).Count -gt $nc) { $nc = @($r).Count } }; return "table($($rg['rows'].Count + 1)x$nc)" }
        'cards' { return "cards($($rg['cards'].Count))" }
        'code' { return "code($($rg['lines'].Count))" }
        'quote' { return 'callout' }
        'image' { return 'picture' }
        'diagram' { return "diagram($($rg['nodes'].Count) nodes, $($rg['edges'].Count) links)" }
        'sequence' { return "sequence($($rg['parts'].Count) participants, $($rg['rows'].Count) rows)" }
    }
    return [string]$rg['t']
}

# ------------------------------------------------------------------------------------------
# 9. pages
# ------------------------------------------------------------------------------------------
$LAYOUT_NAMES = @('', 'Title Slide', 'Section Header', 'Title and Content', 'Two Content', 'Title Only', 'Blank')
$pages = New-List

function Get-TitleSpXml([string]$Title, [string]$PhAttr, [double]$Width, $Sizes, [int]$Line) {
    $plain = Get-Plain $Title
    $pick = 0
    foreach ($sz in $Sizes) { if ((Measure-Lines $plain $sz ($Width - 14.4) $true) -le 1) { $pick = $sz; break } }
    if ($pick -eq 0) {
        $pick = $Sizes[$Sizes.Count - 1]
        if ((Measure-Lines $plain $pick ($Width - 14.4) $true) -gt 2) { Add-Warning $Line 'the slide title needs more than two lines; shorten it.' }
    }
    $szAttr = $(if ($pick -eq $Sizes[0]) { 0 } else { $pick })
    $id = Next-Id; $script:Stat.placeholders++
    return "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Title $id`"/><p:cNvSpPr><a:spLocks noGrp=`"1`"/></p:cNvSpPr><p:nvPr><p:ph $PhAttr/></p:nvPr></p:nvSpPr><p:spPr/>" +
        "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>$(Get-RunsXml $Title $szAttr)</a:p></p:txBody></p:sp>"
}
function Get-NoteParas($Lines) {
    $out = New-List; $buf = ''
    foreach ($l in @($Lines)) {
        if (-not ([string]$l).Trim()) { if ($buf) { [void]$out.Add($buf); $buf = '' }; continue }
        $buf = $(if ($buf) { $buf + ' ' + ([string]$l).Trim() } else { ([string]$l).Trim() })
    }
    if ($buf) { [void]$out.Add($buf) }
    return , $out
}
function Add-Page([int]$Layout, [string]$Body, $Slide, [string]$Title, [string]$Desc, [bool]$WithNotes) {
    if ($null -ne $script:Tpl) {
        # the title placeholder carries the layout title's own idx (templates number it 10, 100, ...)
        $ta = Get-TplPhAttr $Layout 'title'
        if ($ta -and $ta -ne 'type="title"') { $Body = $Body.Replace('<p:ph type="title"/>', "<p:ph $ta/>") }
        $Body += Get-TplFooterXml $Layout
    }
    $xml = $XMLHEAD + "<p:sld $NSDECL><p:cSld><p:spTree>$GRP$Body</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"
    $notes = $(if ($WithNotes) { Get-NoteParas $Slide['notes'] } else { New-List })
    if ($notes.Count -gt 0) { $script:Stat.notes++ }
    [void]$pages.Add(@{ layout = $Layout; xml = $xml; rels = $script:Rels; notes = $notes; title = $Title })
    $script:Stat.slides++
    $lname = $LAYOUT_NAMES[$Layout]
    if ($null -ne $script:Tpl) { $lname += ' = ' + [string](Select-TplLayout $script:Tpl $Layout)['name'] }
    Write-Host ("slide {0,-3}: [{1}] {2}{3}" -f $pages.Count, $lname, $(if ($Title) { '"' + (Get-Plain $Title) + '" ' } else { '' }), $Desc)
}
function Start-Page { $script:Sid = 1; $script:Rels = New-List; $script:PageNo = $pages.Count + 1 }

function Add-CoverPage($Slide, [string]$Kind) {
    Start-Page
    $sub = New-List
    foreach ($b in $Slide['blocks']) { if ($b['t'] -eq 'para') { [void]$sub.Add([string]$b['text']) } }
    $subBox = $null; $phBul = $false
    if ($null -ne $script:Tpl) {
        # the template's own title or section layout: its placeholders, sizes and look
        $layout = $(if ($Kind -eq 'title') { 1 } else { 2 })
        $L = Select-TplLayout $script:Tpl $layout; $li = Get-TplLayoutInfo $L
        $tAttr = $(if ($null -ne $li['title']) { [string]$li['title']['attr'] } else { 'type="title"' })
        $tw = $(if ($null -ne $li['title'] -and $null -ne $li['title']['box']) { [double]$li['title']['box']['w'] } else { $SW - 2 * $MX })
        $base = $(if ([double]$L['ctrSz'] -gt 0) { [double]$L['ctrSz'] } elseif ($script:Tpl['titleSz'] -gt 0) { [double]$script:Tpl['titleSz'] } else { 44.0 })
        $body = Get-TitleSpXml ([string]$Slide['title']) $tAttr $tw @([int][Math]::Round($base), [int][Math]::Round($base * 0.86), [int][Math]::Round($base * 0.76)) ([int]$Slide['line'])
        # the subtitle goes in a subtitle or body box wide enough for a sentence; a small box (a
        # section number box) would fold it into a few words a line under a bullet
        $phAttr = ''; $phBul = $false
        foreach ($cand in @(@($li['subs']) + @($li['contents']))) {
            if ($null -eq $cand) { continue }
            if ($null -ne $cand['box'] -and [double]$cand['box']['w'] -lt 0.4 * $tw) { continue }
            $phAttr = [string]$cand['attr']; $phBul = ((Get-TplRole $cand['type']) -eq 'content'); break
        }
        if (-not $phAttr) {
            $ty = $(if ($null -ne $li['title'] -and $null -ne $li['title']['box']) { $li['title']['box']['y'] + $li['title']['box']['h'] + 8 } else { $SH * 0.6 })
            $subBox = @{ x = $MX; y = $ty; w = $SW - 2 * $MX; h = [Math]::Max(30.0, [Math]::Min(110.0, $SH - $ty - 20)) }
        }
    } elseif ($Kind -eq 'title') {
        $body = Get-TitleSpXml ([string]$Slide['title']) 'type="ctrTitle"' 816 @(40, 34, 30) ([int]$Slide['line'])
        $layout = 1; $phAttr = 'type="subTitle" idx="1"'
    } else {
        $body = Get-TitleSpXml ([string]$Slide['title']) 'type="title"' 816 @(34, 30, 26) ([int]$Slide['line'])
        $layout = 2; $phAttr = 'type="body" idx="1"'
    }
    if ($sub.Count -gt 0 -and $null -ne $subBox) {
        $id = Next-Id; $script:Stat.shapes++
        $ps = ''
        foreach ($t in $sub) { $ps += '<a:p>' + (Get-RunsXml $t 0) + '</a:p>' }
        $body += "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Subtitle $id`"/><p:cNvSpPr txBox=`"1`"/><p:nvPr/></p:nvSpPr><p:spPr>$(Get-Xfrm $subBox['x'] $subBox['y'] $subBox['w'] $subBox['h'])<a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap=`"square`"><a:normAutofit/></a:bodyPr><a:lstStyle/>$ps</p:txBody></p:sp>"
    } elseif ($sub.Count -gt 0) {
        $id = Next-Id; $script:Stat.placeholders++
        $ps = ''
        $ppr = $(if ($null -ne $script:Tpl -and $phBul) { '<a:pPr marL="0" indent="0"><a:buNone/></a:pPr>' } else { '' })
        foreach ($t in $sub) { $ps += '<a:p>' + $ppr + (Get-RunsXml $t 0) + '</a:p>' }
        $body += "<p:sp><p:nvSpPr><p:cNvPr id=`"$id`" name=`"Subtitle $id`"/><p:cNvSpPr><a:spLocks noGrp=`"1`"/></p:cNvSpPr><p:nvPr><p:ph $phAttr/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:lstStyle/>$ps</p:txBody></p:sp>"
    }
    Add-Page $layout $body $Slide ([string]$Slide['title']) '' $true
}

function Add-ContentPages($Slide) {
    $script:PageNo = $pages.Count + 1
    $regs = Get-Regions $Slide
    $titled = [bool]([string]$Slide['title']).Trim()
    # a slide with a title and nothing under it is nearly always content the model left out
    if ($regs.Count -eq 0 -and $titled -and -not $Slide['layout']) {
        Add-Warning ([int]$Slide['line']) "the slide '$(Get-Plain ([string]$Slide['title']))' has a title and nothing under it. Add its content; if a title alone is meant (a closing slide), write it as '# $(Get-Plain ([string]$Slide['title']))' to make it a section slide."
    }
    $top = $(if ($titled) { $TOP } else { $TOP_NOTITLE })
    $H = $BOTTOM - $top
    $plans = New-List     # each: @{ placed; s }

    # cards that hold too much text to sit side by side become headed paragraphs
    $kept = New-List; $unrolled = $false
    foreach ($rg in $regs) {
        if ($rg['t'] -eq 'cards' -and -not (Test-Fit @($rg) $CW $H $MINSCALE)) {
            $unrolled = $true
            $tx = $(if ($kept.Count -gt 0 -and $kept[$kept.Count - 1]['t'] -eq 'text') { $kept[$kept.Count - 1] } else { $null })
            if ($null -eq $tx) { $tx = @{ t = 'text'; paras = (New-List); line = $rg['line']; _m = @{} }; [void]$kept.Add($tx) }
            foreach ($c in $rg['cards']) {
                [void]$tx['paras'].Add(@{ t = 'para'; kind = 'h'; lvl = 0; text = $c['title']; line = $c['line'] })
                foreach ($p in $c['paras']) { [void]$tx['paras'].Add($p) }
            }
            $tx['_m'] = @{}
        } else { [void]$kept.Add($rg) }
    }
    if ($unrolled) {
        $regs = $kept
        Add-Warning ([int]$Slide['line']) 'the ### blocks hold too much text to sit side by side as cards; they were written as headed paragraphs. Keep each card to a few short lines.'
    }

    $layoutAsk = [string]$Slide['layout']
    $two = $false
    if ($layoutAsk -match '^(two|2)[-_ ]?col' -and $regs.Count -ge 2) { $two = $true }
    elseif (-not $layoutAsk -and $regs.Count -eq 2) {
        $kinds = @([string]$regs[0]['t'], [string]$regs[1]['t'])
        if (($kinds -contains 'text') -and ($kinds -contains 'image')) {
            $im = $(if ($kinds[0] -eq 'image') { $regs[0] } else { $regs[1] })
            if ($im['side'] -notin @('full', 'top', 'bottom', 'below', 'above')) { $two = $true }
        }
    }
    if ($two) {
        $left = New-List; $right = New-List
        if ($regs.Count -eq 2) {
            $a = $regs[0]; $b = $regs[1]
            $swap = $false
            if ($a['t'] -eq 'image' -and $b['t'] -ne 'image' -and $a['side'] -ne 'left') { $swap = $true }
            if ($b['t'] -eq 'image' -and $a['t'] -ne 'image' -and $b['side'] -eq 'left') { $swap = $true }
            if ($swap) { [void]$left.Add($b); [void]$right.Add($a) } else { [void]$left.Add($a); [void]$right.Add($b) }
        } else {
            $half = [int][Math]::Ceiling($regs.Count / 2.0)
            for ($i = 0; $i -lt $regs.Count; $i++) { if ($i -lt $half) { [void]$left.Add($regs[$i]) } else { [void]$right.Add($regs[$i]) } }
        }
        foreach ($rg in $regs) { if ($rg['t'] -eq 'image') { $rg['incol'] = 1 } }
        $colGap = 24.0
        $lw = ($CW - $colGap) / 2
        if ($left.Count -eq 1 -and $right.Count -eq 1) {
            $im = $null; $imLeft = $false
            if ($left[0]['t'] -eq 'image') { $im = $left[0]; $imLeft = $true } elseif ($right[0]['t'] -eq 'image') { $im = $right[0] }
            if ($null -ne $im -and [double]$im['width'] -gt 0) {
                $iw = ($CW - $colGap) * [Math]::Max(25.0, [Math]::Min(65.0, [double]$im['width'])) / 100.0
                $lw = $(if ($imLeft) { $iw } else { $CW - $colGap - $iw })
            }
        }
        $rw = $CW - $colGap - $lw
        $pick = 0.0
        foreach ($s in $SCALES) { if ((Test-Fit @($left) $lw $H $s) -and (Test-Fit @($right) $rw $H $s)) { $pick = $s; break } }
        if ($pick -gt 0) {
            $placed = New-List
            foreach ($pl in (Set-Stack @($left) $MX $top $lw $H $pick)) { $pl['col'] = 1; [void]$placed.Add($pl) }
            foreach ($pl in (Set-Stack @($right) ($MX + $lw + $colGap) $top $rw $H $pick)) { $pl['col'] = 2; [void]$placed.Add($pl) }
            [void]$plans.Add(@{ placed = $placed; s = $pick })
        } else {
            foreach ($rg in $regs) { if ($rg.ContainsKey('incol')) { $rg.Remove('incol'); $rg['_m'] = @{} } }
            Add-Warning ([int]$Slide['line']) 'the two columns do not fit side by side; the content was stacked instead. Shorten the text or use a smaller picture.'
        }
    }
    if ($plans.Count -eq 0) {
        if ($regs.Count -eq 0) { [void]$plans.Add(@{ placed = (New-List); s = 1.0 }) }
        else {
            foreach ($pg in (Split-Pages $regs $CW $H)) { [void]$plans.Add(@{ placed = (Set-Stack $pg['regs'] $MX $top $CW $H $pg['s']); s = $pg['s'] }) }
        }
    }
    if ($plans.Count -gt 1) {
        Add-Warning ([int]$Slide['line']) "the content of this slide does not fit on one slide; it was split into $($plans.Count) slides. Shorten it or regroup it to keep one slide."
    }
    $n = 0
    foreach ($plan in $plans) {
        $n++
        Start-Page
        $title = [string]$Slide['title']
        if ($n -gt 1 -and $titled) { $title = "$title ($n)" }
        $body = ''
        if ($titled) { $body = Get-TitleSpXml $title 'type="title"' $script:TitleW $script:TitleSizes ([int]$Slide['line']) }
        $script:PhNext = $(if ($titled) { 1 } else { 0 })
        $script:PhCount = 0
        $script:PhMax = 2
        if ($null -ne $script:Tpl) {
            # a template without a two-content layout gets one placeholder; the rest are text boxes
            $script:PhMax = $(if ($script:Tpl['hasTwo']) { 2 } else { 1 })
            if ((Get-TplLayoutInfo (Select-TplLayout $script:Tpl 3))['contents'].Count -eq 0) { $script:PhNext = 0 }
        }
        $parts = New-List; $labels = New-List
        foreach ($pl in $plan['placed']) { [void]$parts.Add((Get-RegionXml $pl $plan['s'])); [void]$labels.Add((Get-RegionLabel $pl['rg'])) }
        $phUsed = $(if (-not $titled) { 0 } else { $script:PhCount })
        $layout = $(if (-not $titled) { 6 } elseif ($phUsed -eq 0) { 5 } elseif ($phUsed -eq 1) { 3 } else { 4 })
        if ($null -ne $script:Tpl -and -not $script:Tpl['contrastWarned'] -and (Select-TplLayout $script:Tpl $layout)['dark']) {
            foreach ($pl in $plan['placed']) {
                if ($pl['rg']['t'] -in @('diagram', 'sequence', 'code')) {
                    Add-Warning 0 "the template has a dark background, and diagrams, sequence charts and code boxes are drawn in dark colors, so they may be hard to read. Tell the user, or use a light template for this deck."
                    $script:Tpl['contrastWarned'] = $true
                    break
                }
            }
        }
        $joined = ($parts -join '')
        if ($null -ne $script:Tpl) { $joined = $joined.Replace('PHATTR1', (Get-TplPhAttr $layout 'content' 0)).Replace('PHATTR2', (Get-TplPhAttr $layout 'content' 1)) }
        else { $joined = $joined.Replace('PHATTR1', $(if ($layout -eq 4) { 'sz="half" idx="1"' } else { 'idx="1"' })).Replace('PHATTR2', 'sz="half" idx="2"') }
        $desc = ($labels -join ' + ')
        if ($plan['s'] -ne 1.0) { $desc += " scale=$($plan['s'])" }
        Add-Page $layout ($body + $joined) $Slide $title $desc ($n -eq 1)
    }
}

for ($si = 0; $si -lt $deck['slides'].Count; $si++) {
    $sl = $deck['slides'][$si]
    $kind = [string]$sl['kind']
    if (-not $kind) {
        $kind = 'content'
        if ([int]$sl['h'] -eq 1) {
            $plainOnly = $true
            foreach ($b in $sl['blocks']) { if ($b['t'] -ne 'para' -or $b['kind'] -ne 'p') { $plainOnly = $false; break } }
            if ($plainOnly) { $kind = $(if ($pages.Count -eq 0) { 'title' } else { 'section' }) }
        }
    }
    if ($kind -in @('title', 'section') -and ([string]$sl['title']).Trim()) { Add-CoverPage $sl $kind } else { Add-ContentPages $sl }
}
$script:PageNo = 0
if ($pages.Count -eq 0) { Stop-Run 3 'The deck file produced no slides.' }

if ($Check) {
    if ($null -ne $script:Tpl) { Write-Host "template: $($script:Tpl['name']) ($($script:Tpl['file']))" }
    Write-Host ("RESULT: OK check-only slides={0} placeholders={1} tables={2} pictures={3} shapes={4} connectors={5} notes={6} warnings={7}" -f $pages.Count, $script:Stat.placeholders, $script:Stat.tables, $script:Stat.pictures, $script:Stat.shapes, $script:Stat.connectors, $script:Stat.notes, $script:Warnings.Count)
    exit 0
}

# ------------------------------------------------------------------------------------------
# 10. theme, master, layouts, notes master
# ------------------------------------------------------------------------------------------
function Get-ThemeXml([string]$Name) {
    return $XMLHEAD + "<a:theme xmlns:a=`"$NS_A`" name=`"$Name`"><a:themeElements>" +
    "<a:clrScheme name=`"$Name`"><a:dk1><a:sysClr val=`"windowText`" lastClr=`"000000`"/></a:dk1><a:lt1><a:sysClr val=`"window`" lastClr=`"FFFFFF`"/></a:lt1>" +
    "<a:dk2><a:srgbClr val=`"44546A`"/></a:dk2><a:lt2><a:srgbClr val=`"E7E6E6`"/></a:lt2><a:accent1><a:srgbClr val=`"$Accent`"/></a:accent1><a:accent2><a:srgbClr val=`"ED7D31`"/></a:accent2>" +
    '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
    "<a:fontScheme name=`"$Name`"><a:majorFont><a:latin typeface=`"$fontX`"/><a:ea typeface=`"$fontX`"/><a:cs typeface=`"`"/></a:majorFont>" +
    "<a:minorFont><a:latin typeface=`"$fontX`"/><a:ea typeface=`"$fontX`"/><a:cs typeface=`"`"/></a:minorFont></a:fontScheme>" +
    "<a:fmtScheme name=`"$Name`"><a:fillStyleLst><a:solidFill><a:schemeClr val=`"phClr`"/></a:solidFill><a:solidFill><a:schemeClr val=`"phClr`"/></a:solidFill><a:solidFill><a:schemeClr val=`"phClr`"/></a:solidFill></a:fillStyleLst>" +
    '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
    '</a:fmtScheme></a:themeElements></a:theme>'
}
function Get-PhXml([int]$Id, [string]$Name, [string]$PhAttr, [string]$SpPr, [string]$Prompt, [string]$BodyPr = '<a:bodyPr/>', [string]$LstStyle = '<a:lstStyle/>') {
    return "<p:sp><p:nvSpPr><p:cNvPr id=`"$Id`" name=`"$Name`"/><p:cNvSpPr><a:spLocks noGrp=`"1`"/></p:cNvSpPr><p:nvPr><p:ph $PhAttr/></p:nvPr></p:nvSpPr><p:spPr>$SpPr</p:spPr>" +
        "<p:txBody>$BodyPr$LstStyle<a:p><a:r><a:rPr lang=`"en-US`"/><a:t>$Prompt</a:t></a:r></a:p></p:txBody></p:sp>"
}
function Get-DecoXml([int]$Id, [string]$Name, [double]$x, [double]$y, [double]$w, [double]$h, [string]$FillXml) {
    return "<p:sp><p:nvSpPr><p:cNvPr id=`"$Id`" name=`"$Name`"/><p:cNvSpPr/><p:nvPr userDrawn=`"1`"/></p:nvSpPr><p:spPr>$(Get-Xfrm $x $y $w $h)<a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom>$FillXml<a:ln><a:noFill/></a:ln></p:spPr>" +
        '<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
}
$CLRMAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
$FACE = "<a:latin typeface=`"$fontX`"/><a:ea typeface=`"$fontX`"/><a:cs typeface=`"+mn-cs`"/>"
$PPR_BASE = 'defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"'

$bodyLv = ''
$bulChars = @('&#8226;', '&#8211;', '&#8226;')
$lvlSizes = @(2000, 1700, 1500)
for ($i = 0; $i -lt 9; $i++) {
    $j = [Math]::Min($i, 2)
    $bef = $(if ($i -eq 0) { 700 } else { 300 })
    $bodyLv += "<a:lvl$($i + 1)pPr marL=`"$(E (20 + 24 * $i))`" indent=`"$(E (-20))`" algn=`"l`" $PPR_BASE><a:lnSpc><a:spcPct val=`"100000`"/></a:lnSpc><a:spcBef><a:spcPts val=`"$bef`"/></a:spcBef>" +
        "<a:buClr><a:schemeClr val=`"accent1`"/></a:buClr><a:buFont typeface=`"Arial`"/><a:buChar char=`"$($bulChars[$j])`"/>" +
        "<a:defRPr sz=`"$($lvlSizes[$j])`" kern=`"1200`"><a:solidFill><a:schemeClr val=`"tx1`"/></a:solidFill>$FACE</a:defRPr></a:lvl$($i + 1)pPr>"
}
$otherLv = ''
for ($i = 0; $i -lt 9; $i++) {
    $otherLv += "<a:lvl$($i + 1)pPr marL=`"$(E (36 * $i))`" algn=`"l`" $PPR_BASE><a:defRPr sz=`"1800`" kern=`"1200`"><a:solidFill><a:schemeClr val=`"tx1`"/></a:solidFill>$FACE</a:defRPr></a:lvl$($i + 1)pPr>"
}
$titleBodyPr = "<a:bodyPr vert=`"horz`" lIns=`"91440`" tIns=`"45720`" rIns=`"91440`" bIns=`"45720`" rtlCol=`"0`" anchor=`"ctr`"><a:normAutofit/></a:bodyPr>"
$textBodyPr = "<a:bodyPr vert=`"horz`" lIns=`"91440`" tIns=`"45720`" rIns=`"91440`" bIns=`"45720`" rtlCol=`"0`"><a:normAutofit/></a:bodyPr>"
$layoutIds = ''
for ($i = 1; $i -le 6; $i++) { $layoutIds += "<p:sldLayoutId id=`"$(2147483648 + $i)`" r:id=`"rId$i`"/>" }
$masterXml = $XMLHEAD + "<p:sldMaster $NSDECL><p:cSld><p:bg><p:bgRef idx=`"1001`"><a:schemeClr val=`"bg1`"/></p:bgRef></p:bg><p:spTree>$GRP" +
    (Get-PhXml 2 'Title Placeholder 1' 'type="title"' (Get-Xfrm $MX 26 $CW 62) 'Click to edit Master title style' $titleBodyPr) +
    (Get-PhXml 3 'Text Placeholder 2' 'type="body" idx="1"' (Get-Xfrm $MX $TOP $CW ($BOTTOM - $TOP)) 'Click to edit Master text styles' $textBodyPr) +
    "</p:spTree></p:cSld>$CLRMAP<p:sldLayoutIdLst>$layoutIds</p:sldLayoutIdLst>" +
    "<p:txStyles><p:titleStyle><a:lvl1pPr algn=`"l`" $PPR_BASE><a:lnSpc><a:spcPct val=`"95000`"/></a:lnSpc><a:spcBef><a:spcPct val=`"0`"/></a:spcBef><a:buNone/>" +
    "<a:defRPr sz=`"2800`" b=`"1`" kern=`"1200`"><a:solidFill><a:schemeClr val=`"tx1`"/></a:solidFill><a:latin typeface=`"$fontX`"/><a:ea typeface=`"$fontX`"/><a:cs typeface=`"+mj-cs`"/></a:defRPr></a:lvl1pPr></p:titleStyle>" +
    "<p:bodyStyle>$bodyLv</p:bodyStyle><p:otherStyle><a:defPPr><a:defRPr lang=`"ko-KR`"/></a:defPPr>$otherLv</p:otherStyle></p:txStyles></p:sldMaster>"

function Get-LayoutXml([string]$Type, [string]$Name, [string]$Bg, [string]$Shapes) {
    return $XMLHEAD + "<p:sldLayout $NSDECL type=`"$Type`" preserve=`"1`"><p:cSld name=`"$Name`">$Bg<p:spTree>$GRP$Shapes</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"
}
$ruleDeco = (Get-DecoXml 10 'Rule' $MX 93 $CW 1.5 (Get-Solid 'E5E7EB')) + (Get-DecoXml 11 'Accent' $MX 92 56 3.5 $FILL_ACCENT)
$titlePh = Get-PhXml 2 'Title 1' 'type="title"' '' 'Click to edit Master title style'
$whiteLst = { param([int]$Sz, [string]$Extra) return "<a:lstStyle><a:lvl1pPr marL=`"0`" indent=`"0`"$Extra><a:buNone/><a:defRPr sz=`"$Sz`"><a:solidFill><a:schemeClr val=`"bg1`"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>" }
$layoutXml = @(
    (Get-LayoutXml 'title' 'Title Slide' '' (
        (Get-DecoXml 10 'Accent' 72 306 64 5 $FILL_ACCENT) +
        (Get-PhXml 2 'Title 1' 'type="ctrTitle"' (Get-Xfrm 72 150 816 146) 'Click to edit Master title style' '<a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr>' '<a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="4000"/></a:lvl1pPr></a:lstStyle>') +
        (Get-PhXml 3 'Subtitle 2' 'type="subTitle" idx="1"' (Get-Xfrm 72 324 816 110) 'Click to edit Master subtitle style' '<a:bodyPr><a:normAutofit/></a:bodyPr>' '<a:lstStyle><a:lvl1pPr marL="0" indent="0" algn="l"><a:buNone/><a:defRPr sz="2000"><a:solidFill><a:srgbClr val="6B7280"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>'))),
    (Get-LayoutXml 'secHead' 'Section Header' "<p:bg><p:bgPr>$FILL_ACCENT<a:effectLst/></p:bgPr></p:bg>" (
        (Get-PhXml 2 'Title 1' 'type="title"' (Get-Xfrm 72 170 816 120) 'Click to edit Master title style' '<a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr>' ('<a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="3400"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>')) +
        (Get-PhXml 3 'Text Placeholder 2' 'type="body" idx="1"' (Get-Xfrm 72 300 816 110) 'Click to edit Master text styles' '<a:bodyPr><a:normAutofit/></a:bodyPr>' (& $whiteLst 1800 ' algn="l"')))),
    (Get-LayoutXml 'obj' 'Title and Content' '' ($ruleDeco + $titlePh + (Get-PhXml 3 'Content Placeholder 2' 'idx="1"' '' 'Click to edit Master text styles'))),
    (Get-LayoutXml 'twoObj' 'Two Content' '' ($ruleDeco + $titlePh +
        (Get-PhXml 3 'Content Placeholder 2' 'sz="half" idx="1"' (Get-Xfrm $MX $TOP 420 ($BOTTOM - $TOP)) 'Click to edit Master text styles') +
        (Get-PhXml 4 'Content Placeholder 3' 'sz="half" idx="2"' (Get-Xfrm 492 $TOP 420 ($BOTTOM - $TOP)) 'Click to edit Master text styles'))),
    (Get-LayoutXml 'titleOnly' 'Title Only' '' ($ruleDeco + $titlePh)),
    (Get-LayoutXml 'blank' 'Blank' '' '')
)

$notesMasterXml = $XMLHEAD + "<p:notesMaster $NSDECL><p:cSld><p:bg><p:bgRef idx=`"1001`"><a:schemeClr val=`"bg1`"/></p:bgRef></p:bg><p:spTree>$GRP" +
    "<p:sp><p:nvSpPr><p:cNvPr id=`"2`" name=`"Slide Image Placeholder 1`"/><p:cNvSpPr><a:spLocks noGrp=`"1`" noRot=`"1`" noChangeAspect=`"1`"/></p:cNvSpPr><p:nvPr><p:ph type=`"sldImg`" idx=`"2`"/></p:nvPr></p:nvSpPr>" +
    "<p:spPr>$(Get-Xfrm 54 90 432 243)<a:prstGeom prst=`"rect`"><a:avLst/></a:prstGeom><a:noFill/><a:ln w=`"12700`"><a:solidFill><a:prstClr val=`"black`"/></a:solidFill></a:ln></p:spPr></p:sp>" +
    (Get-PhXml 3 'Notes Placeholder 2' 'type="body" sz="quarter" idx="3"' ((Get-Xfrm 54 346.5 432 283.5) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>') 'Click to edit Master text styles') +
    "</p:spTree></p:cSld>$CLRMAP<p:notesStyle><a:lvl1pPr marL=`"0`" algn=`"l`" $PPR_BASE><a:defRPr sz=`"1200`" kern=`"1200`"><a:solidFill><a:schemeClr val=`"tx1`"/></a:solidFill>$FACE</a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>"
function Get-NotesXml($Paras) {
    $ps = ''
    foreach ($t in $Paras) { $ps += '<a:p>' + (Get-RunsXml ([string]$t) 0) + '</a:p>' }
    return $XMLHEAD + "<p:notes $NSDECL><p:cSld><p:spTree>$GRP" +
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
        "<p:sp><p:nvSpPr><p:cNvPr id=`"3`" name=`"Notes Placeholder 2`"/><p:cNvSpPr><a:spLocks noGrp=`"1`"/></p:cNvSpPr><p:nvPr><p:ph type=`"body`" idx=`"1`"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>$ps</p:txBody></p:sp>" +
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
}

$withNotes = ($script:Stat.notes -gt 0)
$RID0 = 3                                  # first slide relationship id of the presentation
$mIds = "<p:sldMasterId id=`"2147483648`" r:id=`"rId1`"/>"
$sldSzXml = "<p:sldSz cx=`"12192000`" cy=`"6858000`"/>"
$dtsXml = ''
if ($null -ne $script:Tpl) {
    # the template's masters come first (rId1..), then its theme, then the slides
    $RID0 = $script:Tpl['masters'].Count + 2
    $mIds = ''
    for ($i = 0; $i -lt $script:Tpl['masters'].Count; $i++) { $mIds += "<p:sldMasterId id=`"$($script:Tpl['masters'][$i]['id'])`" r:id=`"rId$($i + 1)`"/>" }
    $sldSzXml = "<p:sldSz cx=`"$(E $script:Tpl['sw'])`" cy=`"$(E $script:Tpl['sh'])`"/>"
    $dtsXml = [string]$script:Tpl['dts']
}
$sldIds = New-Object Text.StringBuilder
for ($i = 0; $i -lt $pages.Count; $i++) { [void]$sldIds.Append("<p:sldId id=`"$(256 + $i)`" r:id=`"rId$($RID0 + $i)`"/>") }
$notesRid = 'rId' + ($RID0 + $pages.Count)
$presXml = $XMLHEAD + "<p:presentation $NSDECL saveSubsetFonts=`"1`"$(if ($null -ne $script:Tpl -and $script:Tpl['fonts'].Count) { ' embedTrueTypeFonts="1"' })><p:sldMasterIdLst>$mIds</p:sldMasterIdLst>" +
    $(if ($withNotes) { "<p:notesMasterIdLst><p:notesMasterId r:id=`"$notesRid`"/></p:notesMasterIdLst>" } else { '' }) +
    "<p:sldIdLst>$($sldIds.ToString())</p:sldIdLst>$sldSzXml<p:notesSz cx=`"6858000`" cy=`"9144000`"/>$(if ($null -ne $script:Tpl) { [string]$script:Tpl['fontLst'] })$dtsXml</p:presentation>"

# ------------------------------------------------------------------------------------------
# 11. package
# ------------------------------------------------------------------------------------------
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
$EXTERNAL = [System.IO.Packaging.TargetMode]::External
$THEME_CT = 'application/vnd.openxmlformats-officedocument.theme+xml'

$tmpOut = Join-Path ([IO.Path]::GetTempPath()) ('pptx-create-' + [Guid]::NewGuid().ToString('N') + '.pptx')
try {
    $pkg = [System.IO.Packaging.Package]::Open($tmpOut, [IO.FileMode]::Create, [IO.FileAccess]::ReadWrite)
    try {
        # marks the deck as made by this tool (not shown in PowerPoint), so a deck saved in the
        # template folder is not taken for a template
        $pkg.PackageProperties.Identifier = 'pptx-create'
        $pres = Add-XmlPart $pkg '/ppt/presentation.xml' "$CT.presentation.main+xml" $presXml
        [void]$pkg.CreateRelationship((New-Uri 'ppt/presentation.xml'), $INTERNAL, "$REL/officeDocument", 'rId1')
        $notesTheme = '/ppt/theme/theme2.xml'
        if ($null -eq $script:Tpl) {
            $master = Add-XmlPart $pkg '/ppt/slideMasters/slideMaster1.xml' "$CT.slideMaster+xml" $masterXml
            [void](Add-XmlPart $pkg '/ppt/theme/theme1.xml' $THEME_CT (Get-ThemeXml 'pptx-create'))
            [void]$pres.CreateRelationship((New-Uri 'slideMasters/slideMaster1.xml'), $INTERNAL, "$REL/slideMaster", 'rId1')
            [void]$pres.CreateRelationship((New-Uri 'theme/theme1.xml'), $INTERNAL, "$REL/theme", 'rId2')
            for ($i = 1; $i -le 6; $i++) {
                $lp = Add-XmlPart $pkg "/ppt/slideLayouts/slideLayout$i.xml" "$CT.slideLayout+xml" $layoutXml[$i - 1]
                [void]$lp.CreateRelationship((New-Uri '../slideMasters/slideMaster1.xml'), $INTERNAL, "$REL/slideMaster", 'rId1')
                [void]$master.CreateRelationship((New-Uri "../slideLayouts/slideLayout$i.xml"), $INTERNAL, "$REL/slideLayout", "rId$i")
            }
            [void]$master.CreateRelationship((New-Uri '../theme/theme1.xml'), $INTERNAL, "$REL/theme", 'rId7')
        } else {
            # the template's masters, layouts, themes and pictures, byte for byte, with their relationships
            $notesTheme = '/ppt/theme/pptxc-notes-theme.xml'
            $made = @{}
            foreach ($k in $script:Tpl['parts'].Keys) {
                $tp = $script:Tpl['parts'][$k]
                $np = $pkg.CreatePart((New-Uri $k), [string]$tp['ct'], [System.IO.Packaging.CompressionOption]::Normal)
                $st = $np.GetStream([IO.FileMode]::Create, [IO.FileAccess]::Write)
                try { $st.Write($tp['bytes'], 0, $tp['bytes'].Length) } finally { $st.Dispose() }
                $made[$k] = $np
            }
            foreach ($k in $script:Tpl['parts'].Keys) {
                foreach ($r in $script:Tpl['parts'][$k]['rels']) { [void]$made[$k].CreateRelationship($r['target'], $r['mode'], [string]$r['type'], [string]$r['id']) }
            }
            $presUri = New-Uri '/ppt/presentation.xml'
            for ($i = 0; $i -lt $script:Tpl['masters'].Count; $i++) {
                $mu = New-Uri ([string]$script:Tpl['masters'][$i]['uri'])
                [void]$pres.CreateRelationship([System.IO.Packaging.PackUriHelper]::GetRelativeUri($presUri, $mu), $INTERNAL, "$REL/slideMaster", "rId$($i + 1)")
            }
            $m0 = [string]$script:Tpl['masters'][0]['uri']
            foreach ($r in $script:Tpl['parts'][$m0]['rels']) {
                if ($r['type'] -like '*/theme') {
                    $thu = [System.IO.Packaging.PackUriHelper]::ResolvePartUri((New-Uri $m0), $r['target'])
                    [void]$pres.CreateRelationship([System.IO.Packaging.PackUriHelper]::GetRelativeUri($presUri, $thu), $INTERNAL, "$REL/theme", "rId$($script:Tpl['masters'].Count + 1)")
                    break
                }
            }
            foreach ($fo in $script:Tpl['fonts']) {
                $fu = New-Uri ([string]$fo['uri'])
                $fp = $pkg.CreatePart($fu, [string]$fo['ct'], [System.IO.Packaging.CompressionOption]::NotCompressed)
                $fs = $fp.GetStream(); try { $fs.Write([byte[]]$fo['bytes'], 0, $fo['bytes'].Length) } finally { $fs.Dispose() }
                [void]$pres.CreateRelationship([System.IO.Packaging.PackUriHelper]::GetRelativeUri($presUri, $fu), $INTERNAL, [string]$fo['type'], [string]$fo['id'])
            }
        }
        $notesMaster = $null
        if ($withNotes) {
            $notesMaster = Add-XmlPart $pkg '/ppt/notesMasters/notesMaster1.xml' "$CT.notesMaster+xml" $notesMasterXml
            [void](Add-XmlPart $pkg $notesTheme $THEME_CT (Get-ThemeXml 'pptx-create-notes'))
            [void]$notesMaster.CreateRelationship((New-Uri ('../theme/' + [IO.Path]::GetFileName($notesTheme))), $INTERNAL, "$REL/theme", 'rId1')
        }
        foreach ($key in $script:MediaOrder) {
            $m = $script:Media[$key]
            $img = $pkg.CreatePart((New-Uri ([string]$m['uri'])), [string]$m['ct'], [System.IO.Packaging.CompressionOption]::NotCompressed)
            $bytes = [IO.File]::ReadAllBytes([string]$m['file'])
            $st = $img.GetStream([IO.FileMode]::Create, [IO.FileAccess]::Write)
            try { $st.Write($bytes, 0, $bytes.Length) } finally { $st.Dispose() }
        }
        $noteNo = 0
        for ($i = 0; $i -lt $pages.Count; $i++) {
            $pg = $pages[$i]; $n = $i + 1
            $sp = Add-XmlPart $pkg "/ppt/slides/slide$n.xml" "$CT.slide+xml" ([string]$pg['xml'])
            if ($null -eq $script:Tpl) { [void]$sp.CreateRelationship((New-Uri "../slideLayouts/slideLayout$($pg['layout']).xml"), $INTERNAL, "$REL/slideLayout", 'rId1') }
            else {
                $lu = New-Uri ([string](Select-TplLayout $script:Tpl ([int]$pg['layout']))['uri'])
                [void]$sp.CreateRelationship([System.IO.Packaging.PackUriHelper]::GetRelativeUri((New-Uri "/ppt/slides/slide$n.xml"), $lu), $INTERNAL, "$REL/slideLayout", 'rId1')
            }
            foreach ($r in $pg['rels']) {
                if ($r['kind'] -eq 'image') { [void]$sp.CreateRelationship((New-Uri ('..' + ([string]$script:Media[[string]$r['target']]['uri']).Substring(4))), $INTERNAL, "$REL/image", [string]$r['id']) }
                else { [void]$sp.CreateRelationship((New-Object Uri([string]$r['target'], [UriKind]::Absolute)), $EXTERNAL, "$REL/hyperlink", [string]$r['id']) }
            }
            if ($pg['notes'].Count -gt 0) {
                $noteNo++
                $np = Add-XmlPart $pkg "/ppt/notesSlides/notesSlide$noteNo.xml" "$CT.notesSlide+xml" (Get-NotesXml $pg['notes'])
                [void]$np.CreateRelationship((New-Uri '../notesMasters/notesMaster1.xml'), $INTERNAL, "$REL/notesMaster", 'rId1')
                [void]$np.CreateRelationship((New-Uri "../slides/slide$n.xml"), $INTERNAL, "$REL/slide", 'rId2')
                [void]$sp.CreateRelationship((New-Uri "../notesSlides/notesSlide$noteNo.xml"), $INTERNAL, "$REL/notesSlide", ('rId' + ($pg['rels'].Count + 2)))
            }
            [void]$pres.CreateRelationship((New-Uri "slides/slide$n.xml"), $INTERNAL, "$REL/slide", "rId$($RID0 + $i)")
        }
        if ($withNotes) { [void]$pres.CreateRelationship((New-Uri 'notesMasters/notesMaster1.xml'), $INTERNAL, "$REL/notesMaster", $notesRid) }
    } finally { $pkg.Close() }

    # self-check: reopen, every XML part must parse, slide count must match
    $chk = [System.IO.Packaging.Package]::Open($tmpOut, [IO.FileMode]::Open, [IO.FileAccess]::Read)
    try {
        $slideParts = 0
        foreach ($part in $chk.GetParts()) {
            if ($part.ContentType -like '*xml') {
                $xd = New-Object Xml.XmlDocument
                $ps = $part.GetStream([IO.FileMode]::Open, [IO.FileAccess]::Read)
                try { $xd.Load($ps) } catch { throw "self-check: $($part.Uri.OriginalString) is not valid XML: $($_.Exception.Message)" } finally { $ps.Dispose() }
            }
            if ($part.Uri.OriginalString -like '/ppt/slides/slide*.xml') { $slideParts++ }
            if ($part.ContentType -like '*relationships+xml') { continue }
            if ($part.ContentType -like '*xml') {
                $ids = @{}; foreach ($r in $part.GetRelationships()) { $ids[$r.Id] = 1 }
                foreach ($at in @($xd.SelectNodes('//@*'))) {
                    if ($at.NamespaceURI -eq $TPL_NS_R -and $at.Value -and -not $ids.ContainsKey($at.Value)) { throw "self-check: $($part.Uri.OriginalString) uses $($at.Name)=`"$($at.Value)`", which names no relationship" }
                }
            }
            foreach ($r in $part.GetRelationships()) {
                if ($r.TargetMode -ne $INTERNAL) { continue }
                $tu = [System.IO.Packaging.PackUriHelper]::ResolvePartUri($part.Uri, $r.TargetUri)
                if (-not $chk.PartExists($tu)) { throw "self-check: $($part.Uri.OriginalString) points at a missing part $($tu.OriginalString)" }
            }
        }
        if ($slideParts -ne $pages.Count) { throw "self-check: expected $($pages.Count) slide parts, found $slideParts" }
    } finally { $chk.Close() }

    # A second path to the same file (junction, short name or hard link) must not bypass the check.
    $guard = $null
    try {
        if ($null -ne $script:Tpl) { $guard = [IO.File]::OpenRead($tplFile) }
        [IO.File]::Copy($tmpOut, $OutFile, $true)
    } finally { if ($null -ne $guard) { $guard.Dispose() } }
} catch {
    Remove-Item -LiteralPath $tmpOut -Force -ErrorAction SilentlyContinue
    Stop-Run 5 ("Could not write the .pptx: " + $_.Exception.Message + " (is the file open in PowerPoint, or the folder read-only?)")
}
Remove-Item -LiteralPath $tmpOut -Force -ErrorAction SilentlyContinue

$size = (Get-Item -LiteralPath $OutFile).Length
Write-Host "output  : $OutFile ($([Math]::Round($size / 1KB)) KB)"
if ($null -ne $script:Tpl) { Write-Host "template: $($script:Tpl['name']) ($($script:Tpl['file']))" }
Write-Host ("RESULT: OK slides={0} placeholders={1} tables={2} pictures={3} shapes={4} connectors={5} notes={6} warnings={7}" -f $pages.Count, $script:Stat.placeholders, $script:Stat.tables, $script:Stat.pictures, $script:Stat.shapes, $script:Stat.connectors, $script:Stat.notes, $script:Warnings.Count)
exit 0
