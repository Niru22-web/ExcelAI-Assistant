<#
.SYNOPSIS
  Builds the release, signs it and produces the Windows Installer package (artifacts\ExcelAI-Assistant-<version>.msi).

.DESCRIPTION
  1. Release build of the solution (VSTO manifests signed with the given certificate).
  2. Stages the add-in, the setup helper (ExcelAI.Setup.exe) and the documentation.
  3. Authenticode-signs the ExcelAI assemblies and the setup helper (signtool).
  4. Re-signs the VSTO application and deployment manifests with mage, because signing the DLLs changes their hashes.
  5. Generates installer\Build.wxi (version, staging folder, the certificate's public key for the VSTO trust entry).
  6. Builds the MSI with WiX 5 and signs it.
  7. Prints what the MSI will write (registry values, file count) as a check.

  Production: pass the thumbprint of a code-signing certificate from a trusted CA (installed in CurrentUser\My)
  and a timestamp URL (-TimestampUrl http://timestamp.digicert.com, or your CA's) so signatures stay valid after
  the certificate expires. Without -CertificateThumbprint the development certificate "CN=ExcelAI Development" is
  used (created if missing); Windows and Excel will not trust that publisher on other computers.

.EXAMPLE
  .\build\Build-Installer.ps1
  .\build\Build-Installer.ps1 -CertificateThumbprint 0123ABCD... -TimestampUrl http://timestamp.digicert.com
#>
param(
    [string]$CertificateThumbprint,
    [string]$TimestampUrl,
    [switch]$SkipTests
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$artifacts = Join-Path $root 'artifacts'
$stage = Join-Path $artifacts 'stage'
$buildRoot = if ($env:EXCELAI_BUILD_ROOT) { $env:EXCELAI_BUILD_ROOT } else { Join-Path $artifacts 'build' }
$env:EXCELAI_BUILD_ROOT = $buildRoot

[xml]$props = Get-Content (Join-Path $root 'Directory.Build.props')
$version = ($props.Project.PropertyGroup | Where-Object { $_.FileVersion } | Select-Object -First 1).FileVersion
Write-Host "Excel AI Assistant $version"

# ---- tools ----------------------------------------------------------------------------------------
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$vs = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Workload.Office -property installationPath
if (-not $vs) { $vs = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Workload.OfficeBuildTools -property installationPath }
if (-not $vs) { throw 'Visual Studio 2022 or Build Tools with the Office/SharePoint workload is required.' }
$msbuild = Join-Path $vs 'MSBuild\Current\Bin\MSBuild.exe'
$signtool = @("${env:ProgramFiles(x86)}\Microsoft SDKs\ClickOnce\SignTool\signtool.exe") + (Get-ChildItem "${env:ProgramFiles(x86)}\Windows Kits\10\bin" -Recurse -Filter signtool.exe -ErrorAction SilentlyContinue | Where-Object FullName -match 'x64' | Select-Object -ExpandProperty FullName) |
    Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
$mage = Get-ChildItem "${env:ProgramFiles(x86)}\Microsoft SDKs\Windows" -Recurse -Filter mage.exe -ErrorAction SilentlyContinue | Sort-Object FullName -Descending | Select-Object -First 1 -ExpandProperty FullName
$dotnet = (Get-Command dotnet -ErrorAction SilentlyContinue).Source
if (-not $dotnet -and (Test-Path "$env:LOCALAPPDATA\Microsoft\dotnet\dotnet.exe")) { $dotnet = "$env:LOCALAPPDATA\Microsoft\dotnet\dotnet.exe" }
foreach ($t in @{ signtool = $signtool; mage = $mage; dotnet = $dotnet }.GetEnumerator()) { if (-not $t.Value) { throw "$($t.Key) was not found." } }

# ---- certificate --------------------------------------------------------------------------------------
if (-not $CertificateThumbprint) {
    $cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Subject -eq 'CN=ExcelAI Development' -and $_.NotAfter -gt (Get-Date) } | Select-Object -First 1
    if (-not $cert) {
        $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject 'CN=ExcelAI Development' -CertStoreLocation Cert:\CurrentUser\My `
            -KeyExportPolicy Exportable -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 -NotAfter (Get-Date).AddYears(2)
    }
    Write-Warning 'Using the self-signed development certificate. Use a CA-issued code-signing certificate for distribution.'
} else {
    $cert = Get-Item "Cert:\CurrentUser\My\$CertificateThumbprint" -ErrorAction Stop
}
$thumb = $cert.Thumbprint

function Invoke-Checked([string]$exe, [string[]]$arguments) {
    & $exe @arguments
    if ($LASTEXITCODE -ne 0) { throw "$([IO.Path]::GetFileName($exe)) failed with exit code $LASTEXITCODE." }
}

# ---- 1. build -----------------------------------------------------------------------------------------------
Invoke-Checked $msbuild @((Join-Path $root 'ExcelAI.sln'), '-restore', '-m', '-nologo', '-v:m', '-p:Configuration=Release', "-p:ManifestCertificateThumbprint=$thumb")
if (-not $SkipTests) { Invoke-Checked $dotnet @('test', (Join-Path $root 'tests\ExcelAI.Tests\ExcelAI.Tests.csproj'), '-c', 'Release', '--no-build', '--nologo') }

# ---- 2. stage -----------------------------------------------------------------------------------------------
$addinOut = Join-Path $buildRoot 'bin\ExcelAI.AddIn\Release'
$setupOut = Join-Path $buildRoot 'bin\ExcelAI.Setup\Release\net48'
if (-not (Test-Path "$addinOut\ExcelAI.AddIn.vsto")) { throw "Add-in output not found in $addinOut" }
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory $stage, "$stage\docs" | Out-Null
Copy-Item "$addinOut\*" $stage -Recurse -Exclude *.pdb
Copy-Item "$setupOut\ExcelAI.Setup.exe", "$setupOut\ExcelAI.Setup.exe.config" $stage
foreach ($d in Get-ChildItem $setupOut -Filter *.dll) { if (-not (Test-Path (Join-Path $stage $d.Name))) { Copy-Item $d.FullName $stage } }
Copy-Item (Join-Path $root 'docs\USER_GUIDE.md'), (Join-Path $root 'README.md') "$stage\docs"

# ---- 3. sign assemblies ------------------------------------------------------------------------------------
$ts = if ($TimestampUrl) { @('/tr', $TimestampUrl, '/td', 'SHA256') } else { @() }
$ours = Get-ChildItem $stage -File | Where-Object { $_.Name -like 'ExcelAI*.dll' -or $_.Name -eq 'ExcelAI.Setup.exe' } | Select-Object -ExpandProperty FullName
Invoke-Checked $signtool (@('sign', '/sha1', $thumb, '/fd', 'SHA256') + $ts + $ours)

# ---- 4. re-sign the VSTO manifests (file hashes changed) ----------------------------------------------------
Push-Location $stage
try {
    Invoke-Checked $mage @('-Update', 'ExcelAI.AddIn.dll.manifest', '-CertHash', $thumb)
    Invoke-Checked $mage @('-Update', 'ExcelAI.AddIn.vsto', '-AppManifest', 'ExcelAI.AddIn.dll.manifest', '-CertHash', $thumb)
} finally { Pop-Location }

# ---- 5. installer variables -------------------------------------------------------------------------------
$publicKey = $cert.PublicKey.Key.ToXmlString($false)
$wxi = @"
<?xml version="1.0" encoding="utf-8"?>
<!-- Generated by build\Build-Installer.ps1. Do not edit. -->
<Include>
  <?define ProductVersion = "$version" ?>
  <?define StageDir = "$stage\" ?>
  <?define PublicKey = "$publicKey" ?>
</Include>
"@
[IO.File]::WriteAllText((Join-Path $root 'installer\Build.wxi'), $wxi, (New-Object Text.UTF8Encoding $false))

# ---- 6. MSI ------------------------------------------------------------------------------------------------------
Invoke-Checked $dotnet @('build', (Join-Path $root 'installer\ExcelAI.Installer.wixproj'), '-c', 'Release', '-nologo', '-v', 'q')
$msiBuilt = Get-ChildItem (Join-Path $buildRoot 'bin\ExcelAI.Installer') -Recurse -Filter 'ExcelAI-Assistant.msi' | Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $msiBuilt) { $msiBuilt = Get-ChildItem (Join-Path $root 'installer\bin') -Recurse -Filter 'ExcelAI-Assistant.msi' | Sort-Object LastWriteTime -Descending | Select-Object -First 1 }
$msi = Join-Path $artifacts "ExcelAI-Assistant-$version.msi"
Copy-Item $msiBuilt.FullName $msi -Force
Invoke-Checked $signtool (@('sign', '/sha1', $thumb, '/fd', 'SHA256', '/d', 'Excel AI Assistant') + $ts + @($msi))

# ---- 7. report -------------------------------------------------------------------------------------------------
$installer = New-Object -ComObject WindowsInstaller.Installer
$db = $installer.GetType().InvokeMember('OpenDatabase', 'InvokeMethod', $null, $installer, @([string](Resolve-Path $msi).Path, [int]0))
function Query([string]$sql) {
    $view = $db.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $db, @([string]$sql))
    $view.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $view, $null)
    $rows = @()
    while ($rec = $view.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $view, $null)) {
        $n = $rec.GetType().InvokeMember('FieldCount', 'GetProperty', $null, $rec, $null)
        $rows += ,(1..$n | ForEach-Object { $rec.GetType().InvokeMember('StringData', 'GetProperty', $null, $rec, @([int]$_)) })
    }
    $view.GetType().InvokeMember('Close', 'InvokeMethod', $null, $view, $null)
    return $rows
}
$files = (Query 'SELECT `File` FROM `File`').Count
$msiProps = Query "SELECT ``Property``, ``Value`` FROM ``Property`` WHERE ``Property``='ProductVersion' OR ``Property``='ALLUSERS' OR ``Property``='MSIINSTALLPERUSER'"
Write-Host "`nMSI: $msi ($([Math]::Round((Get-Item $msi).Length / 1MB, 1)) MB, $files files)"
@($msiProps) | Where-Object { $_ } | ForEach-Object { Write-Host ("  {0} = {1}" -f $_[0], $_[1]) }
@(Query 'SELECT `Key`, `Name`, `Value` FROM `Registry`') | Where-Object { $_ } | ForEach-Object { Write-Host ("  HKCU\{0} : {1} = {2}" -f $_[0], $_[1], ($_[2] -replace '(.{90}).+', '$1...')) }
[Runtime.InteropServices.Marshal]::ReleaseComObject($db) | Out-Null
$hash = (Get-FileHash $msi -Algorithm SHA256).Hash
Set-Content "$msi.sha256" "$hash  $(Split-Path $msi -Leaf)" -Encoding ascii
Write-Host "  SHA-256 $hash"
Write-Host "`nInstall: double-click the MSI (per user, no administrator rights). Silent: msiexec /i `"$msi`" /qn"
