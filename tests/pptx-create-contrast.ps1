#requires -Version 5.1
# Reproduce K6 and K8 from a public fixture without copying a corporate slide.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$tool = Join-Path $PSScriptRoot '../skills/pptx-create/scripts/New-Pptx.ps1'
$fixtures = Join-Path $PSScriptRoot 'corpus/pptx-create/templates'
$work = Join-Path $PSScriptRoot ("../out/contrast-" + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
$previous = $env:PPTX_LAYOUTS
$env:PPTX_LAYOUTS = Join-Path $work 'layouts'

function Test-ContrastCase($Name, $Part, $Pattern, $Replacement, $Expected) {
    $file = Join-Path $work "$Name.pptx"
    Copy-Item -LiteralPath (Join-Path $fixtures 'T01-pyd-default.pptx') -Destination $file
    $zip = [IO.Compression.ZipFile]::Open($file, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $entry = $zip.GetEntry($Part)
        $reader = New-Object IO.StreamReader($entry.Open())
        try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $newXml = $xml -creplace $Pattern, $Replacement
        if ($newXml -eq $xml) { throw "Fixture mismatch: $Name" }
        $entry.Delete()
        $writer = New-Object IO.StreamWriter($zip.CreateEntry($Part).Open())
        try { $writer.Write($newXml) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
    $reg = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $tool -Template $file -RegisterTemplate suggested
    if ($LASTEXITCODE) { throw "$Name registration failed: $reg" }
    $result = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $tool -Template $file -Check -Path (Join-Path $fixtures 'r-min.md')
    if ($LASTEXITCODE -or @($result -match 'the template has a dark background').Count -ne $Expected) {
        throw "$Name expected $Expected contrast warnings: $result"
    }
    Write-Host "PASS $Name"
}

$master = 'ppt/slideMasters/slideMaster1.xml'
try {
    Test-ContrastCase darkTheme 'ppt/theme/theme1.xml' 'lastClr="FFFFFF"' 'lastClr="1E1E2E"' 1
    Test-ContrastCase darkAccent $master '<p:bg>.*?</p:bg>' '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:solidFill></p:bgPr></p:bg>' 1
    Test-ContrastCase darkStyle $master '(<p:bgRef idx="1001"><a:schemeClr val=")bg1' '${1}tx2' 1
    Test-ContrastCase lightTitle $master '(<p:titleStyle>.*?<a:solidFill>)<a:schemeClr val="tx1"/>' '${1}<a:srgbClr val="FFFFFF"/>' 0
    Test-ContrastCase lightenedAccent $master '<p:bg>.*?</p:bg>' '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="20000"/><a:lumOff val="80000"/></a:schemeClr></a:solidFill></p:bgPr></p:bg>' 0
} finally {
    $env:PPTX_LAYOUTS = $previous
}
