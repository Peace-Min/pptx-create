#requires -Version 5.1
# Exercise registration through the CLI, then follow actual slide relationships.
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName WindowsBase
$tool = Join-Path $PSScriptRoot '..\skills\pptx-create\scripts\New-Pptx.ps1'
$source = Join-Path $PSScriptRoot 'corpus\pptx-create\templates\N06-cover-master-body-master.pptx'
$work = Join-Path ([IO.Path]::GetTempPath()) ("pptx-reg-" + [guid]::NewGuid().ToString('N'))
$prior = $env:PPTX_LAYOUTS
$tpl = Join-Path $work 'split masters.pptx'
$deck = Join-Path $work 'input.md'
$dest = Join-Path $work 'output.pptx'
$script:passed = 0

function Assert-Case([bool]$Ok, [string]$Message) {
    if (-not $Ok) { throw $Message }
    Write-Host "PASS $Message"
    $script:passed++
}

function Invoke-Case([int]$Expected, [string]$Label, [string[]]$Options) {
    $log = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $tool -Template $tpl @Options 2>&1
    $rc = $LASTEXITCODE
    $text = $log -join "`n"
    if ($rc -ne $Expected) { throw "$Label expected $Expected, got $rc`n$text" }
    Assert-Case ($rc -eq 0 -or ($text -match 'RESULT: FAIL code=6' -and -not [IO.File]::Exists($dest))) $Label
    return $text
}

function Edit-Part($Zip, [string]$Part, [scriptblock]$Edit) {
    $entry = $Zip.GetEntry($Part)
    $st = $entry.Open()
    try {
        $xml = New-Object Xml.XmlDocument
        $xml.Load($st)
        & $Edit $xml
        $st.SetLength(0)
        $st.Position = 0
        $xml.Save($st)
    } finally { $st.Dispose() }
}

function New-Variant([int]$Examples, [switch]$Reverse, [string]$SharedName, [switch]$Tiny) {
    [IO.File]::Copy($source, $tpl, $true)
    $zip = [IO.Compression.ZipFile]::Open($tpl, 'Update')
    try {
        Edit-Part $zip 'ppt/presentation.xml' {
            param($x)
            # First two examples are on M1, the next two are on M2.
            $slides = $x.DocumentElement.sldIdLst
            while ($slides.ChildNodes.Count -gt $Examples) { [void]$slides.RemoveChild($slides.LastChild) }
            if ($Reverse) {
                $m = $x.DocumentElement.sldMasterIdLst
                [void]$m.AppendChild($m.FirstChild)
            }
        }
        if ($SharedName -or $Tiny) {
            foreach ($n in 1..5) {
                Edit-Part $zip "ppt/slideLayouts/slideLayout$n.xml" {
                    param($x)
                    if ($SharedName) { $x.DocumentElement.cSld.SetAttribute('name', $SharedName) }
                    if ($Tiny) {
                        foreach ($ext in $x.SelectNodes("//*[local-name()='sp'][.//*[local-name()='ph' and @type='body']]//*[local-name()='xfrm']/*[local-name()='ext']")) {
                            $ext.SetAttribute('cy', '508000')
                        }
                    }
                }
            }
        }
    } finally { $zip.Dispose() }
}

function Get-LinkedPart($Pkg, $Part, [string]$Role) {
    $rel = @($Part.GetRelationshipsByType("http://schemas.openxmlformats.org/officeDocument/2006/relationships/$Role"))
    if ($rel.Count -ne 1) { throw "Expected exactly one $Role relationship" }
    return $Pkg.GetPart([IO.Packaging.PackUriHelper]::ResolvePartUri($Part.Uri, $rel[0].TargetUri))
}

function Assert-Deck {
    $pkg = [IO.Packaging.Package]::Open($dest, 'Open', 'Read')
    try {
        $slides = @($pkg.GetParts() | Where-Object { $_.Uri.OriginalString -match '^/ppt/slides/slide\d+\.xml$' } | Sort-Object { $_.Uri.OriginalString })
        Assert-Case ($slides.Count -eq 3) 'Cover and two body slides, no extra splits'
        foreach ($i in 0..2) {
            $layout = Get-LinkedPart $pkg $slides[$i] 'slideLayout'
            $master = Get-LinkedPart $pkg $layout 'slideMaster'
            $l = @(1,3,3)[$i]
            $m = @(1,2,2)[$i]
            Assert-Case ($layout.Uri.OriginalString -eq "/ppt/slideLayouts/slideLayout$l.xml" -and $master.Uri.OriginalString -eq "/ppt/slideMasters/slideMaster$m.xml") "Slide $($i+1) uses layout $l on master $m"
            if ($i) {
                $stream = $slides[$i].GetStream()
                $xml = New-Object Xml.XmlDocument
                try { $xml.Load($stream) } finally { $stream.Dispose() }
                $node = $xml.SelectSingleNode("//*[local-name()='sp'][.//*[local-name()='ph' and @idx='11']]//*[local-name()='t' and text()='Line-$i']")
                Assert-Case ($null -ne $node) "Body $i is editable in placeholder 11"
            }
        }
    } finally { $pkg.Close() }
    [IO.File]::Delete($dest)
}

[void][IO.Directory]::CreateDirectory($work)
try {
    $env:PPTX_LAYOUTS = Join-Path $work 'layout store'
    [IO.File]::WriteAllText($deck, "# Example`n`n## First`n- Line-1`n`n## Second`n- Line-2`n")
    $generate = @('-Path', $deck, '-OutFile', $dest)
    New-Variant 4
    $null = Invoke-Case 6 'Unregistered template stops before writing' $generate
    $hash = (Get-FileHash -LiteralPath $tpl).Hash
    $inspect = Invoke-Case 0 'Inspect equal example counts' @('-InspectTemplate')
    Assert-Case ($inspect.Contains("SHA256=$hash") -and -not [IO.Directory]::Exists($env:PPTX_LAYOUTS)) 'Inspection reports the template fingerprint without registering'
    $null = Invoke-Case 0 'Register suggested layouts on 2:2 split' @('-RegisterTemplate','suggested','-TemplateHash',$hash)
    $null = Invoke-Case 0 'Use approved 2:2 mapping' $generate
    Assert-Deck
    $null = Invoke-Case 0 'Reuse without registering again' $generate
    Assert-Deck
    $sameStem = [IO.Path]::ChangeExtension($tpl, '.md')
    [IO.File]::Copy($deck, $sameStem)
    $null = Invoke-Case 6 'Default output cannot replace the template' @('-Path',$sameStem)
    Assert-Case ((Get-FileHash -LiteralPath $tpl).Hash -eq $hash) 'Default output preserves original bytes'
    $null = Invoke-Case 6 'Explicit output cannot replace the template' @('-Path',$deck,'-OutFile',$tpl)
    Assert-Case ((Get-FileHash -LiteralPath $tpl).Hash -eq $hash) 'Explicit output preserves original bytes'

    New-Variant 0
    $null = Invoke-Case 6 'Changed bytes at same path require approval' $generate
    $null = Invoke-Case 6 'Stale approval cannot register changed template' @('-RegisterTemplate','suggested','-TemplateHash',$hash)
    $null = Invoke-Case 0 'Register suggested layouts without example slides' @('-RegisterTemplate','suggested')
    $null = Invoke-Case 0 'Use approved mapping without examples' $generate
    Assert-Deck

    New-Variant 0 -Reverse -SharedName 'Same'
    $inspect = Invoke-Case 0 'Inspect reversed masters and duplicate names' @('-InspectTemplate')
    $ids = @{}
    foreach ($row in ($inspect -split "`n")) {
        if ($row -match '^LAYOUT (\d+) .* layout=/ppt/slideLayouts/slideLayout(\d+)\.xml') { $ids[[int]$Matches[2]] = [int]$Matches[1] }
    }
    Assert-Case ($ids.Count -eq 5) 'All same-name layouts are distinguishable by URI'
    $map = "cover=$($ids[1]),content=$($ids[3]),section=$($ids[2]),titleOnly=$($ids[4]),two=$($ids[5]),blank=0"
    $null = Invoke-Case 6 'Reject duplicate roles' @('-RegisterTemplate',"$map,cover=0")
    $null = Invoke-Case 6 'Reject duplicate layout IDs' @('-RegisterTemplate',($map.Replace('blank=0',"blank=$($ids[1])")))
    $null = Invoke-Case 6 'Reject the 600 x 40 subtitle as content' @('-RegisterTemplate',"cover=0,content=$($ids[1]),section=0,titleOnly=0,two=0")
    $null = Invoke-Case 6 'Reject a missing role' @('-RegisterTemplate',"content=$($ids[3])")
    $null = Invoke-Case 6 'Failed registration never authorizes generation' $generate
    $hash = (Get-FileHash -LiteralPath $tpl).Hash
    $null = Invoke-Case 0 'Approve by ID despite duplicate names' @('-RegisterTemplate',$map,'-TemplateHash',$hash)
    $null = Invoke-Case 0 'Render explicitly approved layout IDs' $generate
    Assert-Deck
    $config = Join-Path $env:PPTX_LAYOUTS "$hash.json"
    $json = [IO.File]::ReadAllText($config)
    $damaged = $json.Replace('slideLayout3.xml','slideLayout1.xml')
    Assert-Case ($json -ne $damaged) 'Saved registration records actual layout URI'
    [IO.File]::WriteAllText($config, $damaged)
    $null = Invoke-Case 6 'Reject tampered registration' $generate
    $null = Invoke-Case 0 'Replace damaged registration after confirmation' @('-RegisterTemplate',$map,'-TemplateHash',$hash)
    $null = Invoke-Case 0 'Use repaired mapping' $generate
    Assert-Deck

    # Keep the same part order and IDs. Only the names change.
    New-Variant 0 -Reverse -SharedName 'Contents'
    $null = Invoke-Case 6 'No automatic body suggestion for all-Contents names' @('-RegisterTemplate','suggested')
    $hash = (Get-FileHash -LiteralPath $tpl).Hash
    $null = Invoke-Case 0 'Manual registration works without a recommendation' @('-RegisterTemplate',$map,'-TemplateHash',$hash)
    $null = Invoke-Case 0 'Approved choices override the name heuristic at generation' $generate
    Assert-Deck

    New-Variant 0 -Reverse -SharedName 'Same'
    $zip = [IO.Compression.ZipFile]::Open($tpl, 'Update')
    try {
        Edit-Part $zip 'ppt/slideLayouts/slideLayout5.xml' {
            param($x)
            $off = $x.SelectSingleNode("//*[local-name()='sp'][.//*[local-name()='ph' and @idx='12']]//*[local-name()='xfrm']/*[local-name()='off']")
            $off.SetAttribute('x','12192000')
        }
    } finally { $zip.Dispose() }
    $hash = (Get-FileHash -LiteralPath $tpl).Hash
    $null = Invoke-Case 6 'Right column past slide edge blocks registration' @('-RegisterTemplate',$map,'-TemplateHash',$hash)
    $null = Invoke-Case 0 'Explicit two-column fallback remains usable' @('-RegisterTemplate',($map.Replace("two=$($ids[5])",'two=0')),'-TemplateHash',$hash)

    New-Variant 4 -Tiny
    $null = Invoke-Case 6 'Reject suggestion when all body boxes are only 40pt high' @('-RegisterTemplate','suggested')
    $null = Invoke-Case 6 'No fallback output for impossible template' $generate
    Write-Host "Registration checks passed: $script:passed"
} finally {
    $env:PPTX_LAYOUTS = $prior
    if ([IO.Path]::GetDirectoryName($work) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and [IO.Path]::GetFileName($work) -match '^pptx-reg-[a-f0-9]{32}$') {
        Remove-Item -LiteralPath $work -Recurse -Force
    }
}
