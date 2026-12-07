# Builds a share-ready ZIP: installer, install guide, SOPs and checksum.
# Usage: .\build\Pack-Share.ps1 [-Version 0.9.24.0]
param([string]$Version)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (-not $Version) {
    $props = [xml](Get-Content (Join-Path $root 'Directory.Build.props'))
    $Version = ($props.Project.PropertyGroup | ForEach-Object { $_.Version } | Where-Object { $_ } | Select-Object -First 1)
    if ($Version -notmatch '^\d+\.\d+\.\d+\.\d+$') { $Version = "$Version.0" }
}
$msi = Join-Path $root "artifacts\ExcelAI-Assistant-$Version.msi"
if (-not (Test-Path $msi)) { throw "Installer not found: $msi. Run build\Build-Installer.ps1 first." }

$name = "ExcelAI-Assistant-$Version"
$dir = Join-Path $root "artifacts\share\$name"
$zip = Join-Path $root "artifacts\share\$name.zip"
if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
if (Test-Path $zip) { Remove-Item $zip -Force }
New-Item -ItemType Directory -Path $dir -Force | Out-Null

Copy-Item $msi $dir
Copy-Item (Join-Path $root 'installer\share\How to install.html') $dir
Copy-Item (Join-Path $root 'docs\SOP.html') (Join-Path $dir 'SOP - how to use each tool.html')
$hash = (Get-FileHash $msi -Algorithm SHA256).Hash
"$hash  ExcelAI-Assistant-$Version.msi`r`n`r`nCheck in PowerShell:  Get-FileHash .\ExcelAI-Assistant-$Version.msi -Algorithm SHA256" |
    Set-Content (Join-Path $dir 'SHA256.txt') -Encoding ASCII

Compress-Archive -Path $dir -DestinationPath $zip -CompressionLevel Optimal
Add-Type -AssemblyName System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::OpenRead($zip)
try { $z.Entries | ForEach-Object { '{0,-60} {1,10:N0} bytes' -f $_.FullName, $_.Length } } finally { $z.Dispose() }
"MSI SHA-256: $hash"
"ZIP: $zip ({0:N1} MB)" -f ((Get-Item $zip).Length / 1MB)
'PACK-DONE'
