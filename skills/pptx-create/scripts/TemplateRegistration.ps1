# Dot-sourced by New-Pptx.ps1. A template's layout numbers belong to one file only.
function Get-LayoutStorePath([string]$Hash) {
    $dir = $env:PPTX_LAYOUTS
    if (-not $dir) {
        $dir = [Environment]::GetFolderPath('LocalApplicationData')
        if (-not $dir) { throw 'Set PPTX_LAYOUTS to a writable local folder.' }
        $dir = [IO.Path]::Combine($dir, 'pptx-create', 'layouts')
    }
    return [IO.Path]::Combine([IO.Path]::GetFullPath($dir), "$Hash.json")
}

function Get-LayoutSuggestion($T, $Kinds) {
    $taken = @{}
    $result = @{}
    foreach ($role in @('content','cover','section','titleOnly','two','blank')) {
        $layout = $T['pick'][$Kinds[$role]]
        $id = 0
        if ($null -ne $layout) { $id = $T['layouts'].IndexOf($layout) + 1 }
        if ($taken.ContainsKey($id)) { $id = 0 }
        $taken[$id] = $true
        $result[$role] = $id
    }
    return (@(foreach ($role in $Kinds.Keys) { "$role=$($result[$role])" }) -join ',')
}

function Read-LayoutChoices([string]$Text, $Kinds) {
    $ids = @{}
    foreach ($pair in ($Text -split ',')) {
        if ($pair -notmatch '^\s*([a-z]+)\s*=\s*([0-9]{1,8})\s*$' -or -not $Kinds.Contains($Matches[1])) {
            throw "Unknown layout choice '$pair'. Use the numbers from -InspectTemplate."
        }
        $role = $Matches[1]
        if ($ids.ContainsKey($role)) { throw "Repeated role: $role." }
        $ids[$role] = [int]$Matches[2]
    }
    if (-not $ids.ContainsKey('blank')) { $ids['blank'] = 0 }
    foreach ($role in $Kinds.Keys) {
        if (-not $ids.ContainsKey($role)) { throw "Missing role: $role." }
    }
    return $ids
}

function Set-RegisteredLayouts($T, $Kinds, $Ids) {
    $pick = @{}
    $taken = @{}
    foreach ($role in $Kinds.Keys) {
        $id = $Ids[$role]
        if ($id -eq 0 -and $role -ne 'content') { continue }
        if ($id -lt 1 -or $id -gt $T['layouts'].Count) { throw "Invalid layout for $role ($id). See -InspectTemplate." }
        if ($taken.ContainsKey($id)) { throw "Repeated layout $id. Use 0 for a fallback." }
        $taken[$id] = $true
        $layout = $T['layouts'][$id - 1]
        $info = Get-TplLayoutInfo $layout
        if ($role -eq 'blank') {
            if ($null -ne $info['title'] -or $info['contents'].Count -or $info['subs'].Count) { throw "Layout $id is not blank." }
        } else {
            if ($null -eq $info['title'] -or $layout['type'] -like 'vert*' -or @($layout['phs'] | Where-Object { $_['attr'] -match 'orient="vert"' }).Count) {
                throw "Layout $id needs a horizontal title for $role."
            }
            if ($role -eq 'titleOnly' -and ($info['contents'].Count -or $info['subs'].Count)) { throw "Layout $id is not title-only. Use titleOnly=0 to reuse content." }
            if ($role -eq 'content') { Assert-TplBody $T $layout }
        }
        $pick[$Kinds[$role]] = $layout
    }
    $T['hasTwo'] = $pick.ContainsKey(4)
    if ($T['hasTwo']) {
        $cols = (Get-TplLayoutInfo $pick[4])['cols']
        if ($cols.Count -ne 2 -or -not (Test-TplSideBySide $cols[0] $cols[1])) { throw 'Invalid two-column layout. Use two=0 to draw columns on content.' }
        $main = (Get-TplLayoutInfo $pick[3])['main']
        foreach ($col in $cols) {
            $b = $col['box']
            if ($b['x'] -lt -0.5 -or $b['y'] -lt -0.5 -or $b['w'] -le 0 -or $b['h'] -le 0 -or
                ($b['x'] + $b['w']) -gt ($T['sw'] + 0.5) -or ($b['y'] + $b['h']) -gt ($T['sh'] + 0.5)) {
                throw 'Both columns must fit on the slide. Use two=0.'
            }
            if ((Get-TplArea $col) -lt 0.25 * (Get-TplArea $main) -or [Math]::Abs($col['box']['y'] - $main['box']['y']) -gt 15) {
                throw 'Column size or position is incompatible with content. Use two=0.'
            }
        }
    }
    foreach ($k in @(1,4,5)) { if (-not $pick.ContainsKey($k)) { $pick[$k] = $pick[3] } }
    if (-not $pick.ContainsKey(2)) { $pick[2] = $pick[1] }
    if (-not $pick.ContainsKey(6)) { $pick[6] = $pick[5] }
    $T['pick'] = $pick
}

function Get-RegistrationJson($T, $Kinds, $Ids) {
    # Canonical serialization catches edits, extra keys, and stale URI mappings.
    $record = [ordered]@{ version = 1; sha256 = $T['hash']; roles = [ordered]@{} }
    foreach ($role in $Kinds.Keys) {
        $layout = $T['pick'][$Kinds[$role]]
        $record.roles[$role] = [ordered]@{ id = $Ids[$role]; master = $layout['master']; layout = $layout['uri'] }
    }
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json $record -Depth 5 -Compress))
        $record['checksum'] = [BitConverter]::ToString($sha.ComputeHash($bytes)).Replace('-', '')
    } finally { $sha.Dispose() }
    return (ConvertTo-Json $record -Depth 5 -Compress)
}

function Invoke-TemplateRegistration($T, [bool]$Inspect, [string]$Register) {
    if ($T['hash'] -notmatch '\A[0-9a-f]{64}\z') { throw 'Missing template SHA256.' }
    $kinds = [ordered]@{ cover=1; content=3; section=2; titleOnly=5; two=4; blank=6 }
    $file = Get-LayoutStorePath $T['hash']
    $masters = @{}
    foreach ($m in $T['masters']) {
        if ($masters.ContainsKey($m['uri'])) { throw 'Duplicate master URI.' }
        $masters[$m['uri']] = $true
    }
    $seen = @{}
    foreach ($layout in $T['layouts']) {
        if (-not $masters.ContainsKey($layout['master']) -or $seen.ContainsKey($layout['uri'])) { throw 'Missing master or duplicate layout URI.' }
        $seen[$layout['uri']] = $true
    }
    if ($Inspect -and $Register) { throw 'Inspect and register separately.' }
    if ($Inspect -or $Register -eq 'suggested') { $suggestion = Get-LayoutSuggestion $T $kinds }
    if ($Inspect) {
        Write-Host "SHA256=$($T['hash'])"
        $n = 0
        foreach ($layout in $T['layouts']) {
            $n++
            $i = Get-TplLayoutInfo $layout
            $body = 'none'
            if ($null -ne $i['main'] -and $null -ne $i['main']['box']) {
                $b = $i['main']['box']
                $body = '{0:0}x{1:0}pt' -f $b['w'], $b['h']
            }
            $name = $layout['name'] -replace '[\x00-\x1f]', ' '
            Write-Host "LAYOUT $n name='$name' type=$($layout['type']) title=$($null -ne $i['title']) body=$body master=$($layout['master']) layout=$($layout['uri'])"
        }
        Write-Host "SUGGESTED: $suggestion"
        try {
            $ids = Read-LayoutChoices $suggestion $kinds
            Set-RegisteredLayouts $T $kinds $ids
        } catch { Write-Host "UNUSABLE SUGGESTION: $($_.Exception.Message)" }
        if ([IO.File]::Exists($file)) {
            try {
                Invoke-TemplateRegistration $T $false ''
                Write-Host "REGISTERED: $(Get-LayoutSuggestion $T $kinds)"
            } catch { Write-Host "INVALID REGISTRATION: $($_.Exception.Message)" }
        }
        return
    }
    if ($Register) {
        if ($Register -eq 'suggested') { $Register = $suggestion }
        $ids = Read-LayoutChoices $Register $kinds
        Set-RegisteredLayouts $T $kinds $ids
        $json = Get-RegistrationJson $T $kinds $ids
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($file))
        $tmp = "$file.$([Guid]::NewGuid()).tmp"
        try {
            [IO.File]::WriteAllText($tmp, $json, [Text.Encoding]::UTF8)
            if ([IO.File]::Exists($file)) { [IO.File]::Replace($tmp, $file, [NullString]::Value) }
            else { [IO.File]::Move($tmp, $file) }
        } finally { if ([IO.File]::Exists($tmp)) { [IO.File]::Delete($tmp) } }
        Write-Host "REGISTERED: $Register SHA256=$($T['hash'])"
        return
    }
    if (-not [IO.File]::Exists($file)) { throw 'New or changed template. Run -InspectTemplate, confirm the layout numbers with the user, then use -RegisterTemplate.' }
    try {
        $raw = [IO.File]::ReadAllText($file)
        $record = ConvertFrom-Json -InputObject $raw
        $ids = @{}
        foreach ($role in $kinds.Keys) { $ids[$role] = [int]$record.roles.$role.id }
        Set-RegisteredLayouts $T $kinds $ids
        if (-not [string]::Equals($raw, (Get-RegistrationJson $T $kinds $ids), [StringComparison]::Ordinal)) { throw 'Registration mismatch.' }
    } catch { throw "Invalid registration. Run -InspectTemplate and register again after confirmation. $($_.Exception.Message)" }
}
