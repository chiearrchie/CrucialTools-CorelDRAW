[CmdletBinding()]
param(
    [string]$CorelSuite = "CorelDRAW Graphics Suite 2026",
    [switch]$FullWorkspace,
    [switch]$Restore2024Shortcuts
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root = $PSScriptRoot
$drawDir = Join-Path $env:APPDATA "Corel\$CorelSuite\Draw"
$gmsDir  = Join-Path $drawDir "GMS"
$wsDir   = Join-Path $drawDir "Workspace"
$wsPath  = Join-Path $wsDir "_default.cdws"

if (-not (Test-Path -LiteralPath $drawDir)) {
    throw "Folder tidak ditemukan: $drawDir (cek -CorelSuite)"
}

$suiteVersion = if ($CorelSuite -like '*2026*') { '27' } elseif ($CorelSuite -like '*2024*') { '25' } else { $null }
$allCorel = Get-Process -Name CorelDRW -ErrorAction SilentlyContinue
$running = if ($suiteVersion) { @($allCorel | Where-Object { $_.Path -match "\\$suiteVersion\\" }) } else { @($allCorel) }
if ($running) {
    throw "$CorelSuite masih berjalan (PID $($running.Id -join ', ')). Tutup CorelDRAW dulu sebelum install; Corel akan menimpa workspace saat keluar."
}

$stamp = Get-Date -Format "yyyyMMdd-HHmmss"
$backupDir = Join-Path $root "backups\$stamp"
New-Item -ItemType Directory -Path $backupDir -Force | Out-Null
Write-Host "Backup ke: $backupDir"

foreach ($f in @("CrucialToolsMacros.gms", "GRAFISin_Collections2018.gms")) {
    $dst = Join-Path $gmsDir $f
    if (Test-Path -LiteralPath $dst) { Copy-Item -LiteralPath $dst -Destination (Join-Path $backupDir $f) -Force }
    Copy-Item -LiteralPath (Join-Path $root "bin\$f") -Destination $dst -Force
    Write-Host "GMS terpasang: $dst"
}

if (Test-Path -LiteralPath $wsPath) { Copy-Item -LiteralPath $wsPath -Destination (Join-Path $backupDir "_default.cdws") -Force }

if ($FullWorkspace) {
    Copy-Item -LiteralPath (Join-Path $root "workspace\_default.cdws") -Destination $wsPath -Force
    Write-Host "Workspace diganti penuh dari paket: $wsPath"
} else {
    $patch = [xml](Get-Content -LiteralPath (Join-Path $root "patch\crucial-tools.xml") -Raw)
    function Get-PatchNode([string]$path) {
        $n = $patch.SelectSingleNode($path)
        if ($null -eq $n) { throw "Patch node tidak ditemukan: $path" }
        if ($n.ChildNodes.Count -gt 0 -and $n.ChildNodes.Item(0) -is [System.Xml.XmlCDataSection]) {
            return $n.ChildNodes.Item(0).Value
        }
        return $n.get_InnerText()
    }
    $toolbarGuid = Get-PatchNode '/CrucialToolsPatch/ToolbarGuid'
    $anchorGuid  = Get-PatchNode '/CrucialToolsPatch/LayoutAnchorGuid'
    $commandBarData = Get-PatchNode '/CrucialToolsPatch/CommandBarData'
    $itemData = Get-PatchNode '/CrucialToolsPatch/ItemData'
    $layoutToolbar = Get-PatchNode '/CrucialToolsPatch/LayoutToolbar'
    $itemGuids = @()
    foreach ($m in [regex]::Matches($itemData, '<itemData guid="([^"]+)"')) {
        $itemGuids += $m.Groups[1].Value
    }
    $iconGuids = @($patch.SelectNodes('/CrucialToolsPatch/Icons/icon') | ForEach-Object { $_.get_InnerText() })

    if (-not (Test-Path -LiteralPath $wsPath)) {
        throw "Workspace tidak ada: $wsPath. Jalankan CorelDRAW sekali lalu tutup, atau pakai -FullWorkspace."
    }

    $tmpOut = "$wsPath.ctpatch.tmp"
    $srcZip = [System.IO.Compression.ZipFile]::OpenRead($wsPath)
    try {
        $entries = New-Object System.Collections.Generic.List[object]
        foreach ($e in $srcZip.Entries) {
            $ms = New-Object System.IO.MemoryStream
            $s = $e.Open()
            $s.CopyTo($ms)
            $s.Dispose()
            $entries.Add([pscustomobject]@{
                FullName = $e.FullName
                Bytes    = $ms.ToArray()
            })
            $ms.Dispose()
        }
    } finally {
        $srcZip.Dispose()
    }

    $xmlEntry = $entries | Where-Object { $_.FullName -eq 'content/workspace.xml' } | Select-Object -First 1
    if ($null -eq $xmlEntry) { throw 'content/workspace.xml tidak ada di dalam _default.cdws' }

    $xml = [System.Text.Encoding]::UTF8.GetString($xmlEntry.Bytes)

    if ($Restore2024Shortcuts) {
        $shortcutFile = if ($CorelSuite -like '*2026*') { 'patch\shortcutKeyTables-2026-merged.xml' } else { 'patch\shortcutKeyTables.xml' }
        $shortcutPath = Join-Path $root $shortcutFile
        if (-not (Test-Path -LiteralPath $shortcutPath)) { throw "File shortcut tidak ada: $shortcutPath" }
        $shortcutBlock = [System.IO.File]::ReadAllText($shortcutPath)
        $null = [xml]$shortcutBlock
        if ($xml.Contains('<shortcutKeyTables')) {
            $xml = [regex]::Replace($xml, '(?s)<shortcutKeyTables[\s\S]*?</shortcutKeyTables>', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $shortcutBlock }, 1)
            Write-Host "Shortcut 2024 + '[' Auto Power Clip diperbarui dari $shortcutFile."
        } else {
            $rootClose = $xml.LastIndexOf('</uiConfig>')
            if ($rootClose -lt 0) { throw 'Tag </uiConfig> tidak ditemukan' }
            $xml = $xml.Insert($rootClose, $shortcutBlock + "`r`n")
            Write-Host "Shortcut 2024 + '[' Auto Power Clip ditambahkan dari $shortcutFile."
        }
    }

    $toolbarPattern = '<commandBarData guid="' + [regex]::Escape($toolbarGuid) + '"[\s\S]*?</commandBarData>'
    if (-not $xml.Contains("commandBarData guid=`"$toolbarGuid`"")) {
        $idx = $xml.LastIndexOf('</commandBars>')
        if ($idx -lt 0) { throw 'Tag </commandBars> tidak ditemukan' }
        $xml = $xml.Insert($idx, $commandBarData)
        Write-Host "Toolbar 'Crucial Tools' ditambahkan."
    } else {
        $replaced = [regex]::Replace($xml, $toolbarPattern, [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $commandBarData }, 1)
        if ($replaced -eq $xml) { throw "Gagal memperbarui commandBarData untuk toolbar $toolbarGuid" }
        $xml = $replaced
        Write-Host "Toolbar 'Crucial Tools' sudah ada, definisi toolbar diperbarui."
    }

    foreach ($g in $itemGuids) {
        $xml = [regex]::Replace($xml, '<itemData guid="' + [regex]::Escape($g) + '"[^>]*/>', '')
    }
    $idxItems = $xml.LastIndexOf('</items>')
    if ($idxItems -lt 0) {
        $idxCB = $xml.LastIndexOf('</commandBars>')
        if ($idxCB -lt 0) { throw 'Tag </commandBars> tidak ditemukan' }
        $itemsBlock = "`r`n<items>`r`n" + $itemData + "`r`n</items>`r`n"
        $xml = $xml.Insert($idxCB + '</commandBars>'.Length, $itemsBlock)
        Write-Host "Bagian <items> dibuat."
    } else {
        $xml = $xml.Insert($idxItems, $itemData + "`r`n")
    }

    if (-not $xml.Contains("toolbar guidRef=`"$toolbarGuid`"")) {
        $anchor = $anchorGuid
        $m = [regex]::Match($xml, '<toolbar guidRef="' + [regex]::Escape($anchor) + '"[^>]*/>')
        if (-not $m.Success) {
            $m = [regex]::Match($xml, '<toolbar guidRef="c2b44f69-6dec-444e-a37e-5dbf7ff43dae"[^>]*/>')
        }
        if (-not $m.Success) { throw 'Anchor layout toolbar atas tidak ditemukan' }
        $xml = $xml.Insert($m.Index + $m.Length, $layoutToolbar)
        Write-Host "Posisi toolbar di layout ditambahkan."
    }

    $null = [xml]$xml
    $xmlEntry.Bytes = [System.Text.Encoding]::UTF8.GetBytes($xml)

    $existing = @($entries | ForEach-Object { $_.FullName })
    foreach ($g in $iconGuids) {
        $name = "content/icons/$g.ico"
        if ($existing -notcontains $name) {
            $iconPath = Join-Path $root "icons\$g.ico"
            if (-not (Test-Path -LiteralPath $iconPath)) { throw "Ikon tidak ada: $iconPath" }
            $entries.Add([pscustomobject]@{
                FullName = $name
                Bytes    = [System.IO.File]::ReadAllBytes($iconPath)
            })
            Write-Host "Ikon ditambahkan: $g.ico"
        }
    }

    if (Test-Path -LiteralPath $tmpOut) { Remove-Item -LiteralPath $tmpOut -Force }
    $dstZip = [System.IO.Compression.ZipFile]::Open($tmpOut, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($e in $entries) {
            $level = if ($e.FullName -eq 'mimetype') { [System.IO.Compression.CompressionLevel]::NoCompression } else { [System.IO.Compression.CompressionLevel]::Optimal }
            $ze = $dstZip.CreateEntry($e.FullName, $level)
            $s = $ze.Open()
            $s.Write($e.Bytes, 0, $e.Bytes.Length)
            $s.Dispose()
        }
    } finally {
        $dstZip.Dispose()
    }
    Move-Item -LiteralPath $tmpOut -Destination $wsPath -Force
    Write-Host "Workspace diperbarui (surgical patch): $wsPath"
}

Write-Host ""
Write-Host "SELESAI. Buka $CorelSuite, lalu cek toolbar 'Crucial Tools' -> 'Auto Power Clip'."
Write-Host "Backup file lama ada di: $backupDir"
