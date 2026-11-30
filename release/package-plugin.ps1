param(
    [string]$OutputDirectory = (Join-Path $PSScriptRoot '..\..\deliverables'),
    [switch]$SkipInstall
)

# Builds an installable .plugin archive: a ZIP whose root holds config.json,
# index.html and every runtime file, including the generated dictionary.js.
$ErrorActionPreference = 'Stop'
$source = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$config = Get-Content -LiteralPath (Join-Path $source 'plugin\config.json') -Raw | ConvertFrom-Json
if ($config.version -notmatch '^\d+\.\d+\.\d+$') {
    throw 'Expected a numeric version in plugin/config.json.'
}
$guid = $config.guid -replace '^asc\.', ''
$installed = Join-Path $env:LOCALAPPDATA "R7-Office\Editors\data\sdkjs-plugins\$guid"

if (-not $SkipInstall) {
    node (Join-Path $source 'install.mjs')
    if ($LASTEXITCODE -ne 0) { throw 'install.mjs failed.' }
}
if (-not (Test-Path -LiteralPath $installed)) {
    throw "Plugin is not installed: $installed. Run install.mjs first."
}

$files = @('config.json', 'index.html', 'engine.js', 'switcher.js', 'plugins.js', 'dictionary.js')
$destination = New-Item -Path $OutputDirectory -ItemType Directory -Force
$name = "R7-Layout-Switcher-$($config.version)"
$archive = Join-Path $destination.FullName "$name.plugin"
$stage = Join-Path ([IO.Path]::GetTempPath()) ("r7-layout-plugin-" + [Guid]::NewGuid())
New-Item -Path $stage -ItemType Directory -Force | Out-Null

try {
    foreach ($file in $files) {
        $path = Join-Path $installed $file
        if (-not (Test-Path -LiteralPath $path)) { throw "Missing runtime file: $path" }
        Copy-Item -LiteralPath $path -Destination $stage
    }
    # config.json must sit in the archive root, so archive the staged files, not the folder.
    # Compress-Archive accepts only .zip names, so the archive is renamed afterwards.
    $staged = $files | ForEach-Object { Join-Path $stage $_ }
    $archiveZip = Join-Path $stage 'package.zip'
    Compress-Archive -LiteralPath $staged -DestinationPath $archiveZip -CompressionLevel Optimal -Force
    Move-Item -LiteralPath $archiveZip -Destination $archive -Force

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($archive)
    try {
        $entries = $zip.Entries | Sort-Object FullName
        $names = $entries | ForEach-Object { $_.FullName }
        foreach ($file in $files) {
            if ($names -notcontains $file) { throw "Archive is missing $file" }
        }
        $configEntry = $entries | Where-Object { $_.FullName -eq 'config.json' }
        $reader = New-Object System.IO.StreamReader($configEntry.Open())
        try { $archived = $reader.ReadToEnd() | ConvertFrom-Json } finally { $reader.Dispose() }
        if ($archived.version -ne $config.version) {
            throw "Version mismatch: archive $($archived.version), source $($config.version)"
        }
        if ($archived.guid -ne $config.guid) { throw 'GUID mismatch between archive and source.' }
        $entries | Select-Object FullName, Length, CompressedLength | Format-Table -AutoSize
    } finally {
        $zip.Dispose()
    }

    $hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
    Set-Content -LiteralPath "$archive.sha256" -Value "$hash  $name.plugin" -Encoding ascii
    $info = Get-Item -LiteralPath $archive
    "{0}  {1:N1} MB  sha256={2}" -f $info.FullName, ($info.Length / 1MB), $hash
} finally {
    $resolvedStage = (Resolve-Path -LiteralPath $stage).Path
    $resolvedParent = (Resolve-Path -LiteralPath ([IO.Path]::GetTempPath())).Path
    if ((Split-Path -Parent $resolvedStage) -eq $resolvedParent.TrimEnd('\') -and
        (Split-Path -Leaf $resolvedStage) -like 'r7-layout-plugin-*') {
        Remove-Item -LiteralPath $resolvedStage -Recurse -Force
    }
}
