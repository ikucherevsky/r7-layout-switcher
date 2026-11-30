param(
    [string]$OutputDirectory = (Join-Path $PSScriptRoot '..\..\deliverables')
)

$ErrorActionPreference = 'Stop'
$source = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$config = Get-Content -LiteralPath (Join-Path $source 'plugin\config.json') -Raw | ConvertFrom-Json
if ($config.version -notmatch '^\d+\.\d+\.\d+$') {
    throw 'Expected a numeric version in plugin/config.json.'
}
$name = "R7-Layout-Switcher-$($config.version)-Windows"
$destination = New-Item -Path $OutputDirectory -ItemType Directory -Force
$stage = Join-Path ([IO.Path]::GetTempPath()) ("r7-layout-release-" + [Guid]::NewGuid())
$package = New-Item -Path (Join-Path $stage $name) -ItemType Directory -Force
try {
    Copy-Item -LiteralPath (Join-Path $source 'plugin') -Destination $package.FullName -Recurse
    Copy-Item -LiteralPath (Join-Path $source 'install.mjs') -Destination $package.FullName
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Install.cmd') -Destination $package.FullName
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'README.md') -Destination $package.FullName
    $archive = Join-Path $destination.FullName "$name.zip"
    Compress-Archive -LiteralPath $package.FullName -DestinationPath $archive -CompressionLevel Optimal -Force
    $hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
    Set-Content -LiteralPath "$archive.sha256" -Value "$hash  $name.zip" -Encoding ascii
    Get-Item -LiteralPath $archive, "$archive.sha256"
} finally {
    $resolvedStage = (Resolve-Path -LiteralPath $stage).Path
    $resolvedParent = (Resolve-Path -LiteralPath ([IO.Path]::GetTempPath())).Path
    if ((Split-Path -Parent $resolvedStage) -eq $resolvedParent.TrimEnd('\') -and
        (Split-Path -Leaf $resolvedStage) -like 'r7-layout-release-*') {
        Remove-Item -LiteralPath $resolvedStage -Recurse -Force
    }
}
