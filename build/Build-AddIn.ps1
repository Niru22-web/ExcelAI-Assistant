<#
.SYNOPSIS
  Builds the Excel AI Assistant, runs the unit tests and registers the add-in with Excel for the current user.

.DESCRIPTION
  Run this from a normal PowerShell window (not from inside another app's sandbox), because building the
  VSTO project writes the per-user Excel add-in registration (HKCU) and the VSTO trust entry.

  Steps:
    1. Locates MSBuild from Visual Studio 2022 or VS Build Tools (Office/SharePoint workload required).
    2. Creates a self-signed development certificate in CurrentUser\My (once) for VSTO manifest signing.
    3. Restores and builds the solution, runs the unit tests (skip with -SkipTests).
    4. Registers the add-in (HKCU\Software\Microsoft\Office\Excel\Addins\ExcelAI.AddIn) and adds a VSTO trust
       entry for the development certificate, so Excel loads it without a prompt.

.EXAMPLE
  .\build\Build-AddIn.ps1                       # Debug build, tests, register
  .\build\Build-AddIn.ps1 -Configuration Release
  .\build\Build-AddIn.ps1 -Unregister           # remove the Excel registration
#>
param(
    [ValidateSet('Debug', 'Release')] [string]$Configuration = 'Debug',
    [string]$CertificateThumbprint,
    [switch]$SkipTests,
    [switch]$Unregister
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

# Trust (inclusion list) entry for development builds; the MSI uses its own id.
$devInclusionId = '{7B2D4E91-3C8A-4F56-B1E7-9D0C2A5F8E34}'

if ($Unregister) {
    Remove-Item 'HKCU:\Software\Microsoft\Office\Excel\Addins\ExcelAI.AddIn' -Recurse -ErrorAction SilentlyContinue
    Remove-Item "HKCU:\Software\Microsoft\VSTO\Security\Inclusion\$devInclusionId" -Recurse -ErrorAction SilentlyContinue
    Write-Host 'Excel AI Assistant unregistered for the current user. Restart Excel.'
    return
}

# 1. MSBuild
$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
if (-not (Test-Path $vswhere)) { throw 'Visual Studio 2022 or VS Build Tools is not installed (vswhere.exe not found).' }
$vsPath = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Workload.Office -property installationPath
if (-not $vsPath) { $vsPath = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Workload.OfficeBuildTools -property installationPath }
if (-not $vsPath) { throw 'Install the "Office/SharePoint development" workload (Visual Studio) or "Office/SharePoint build tools" (Build Tools).' }
$msbuild = Join-Path $vsPath 'MSBuild\Current\Bin\MSBuild.exe'
Write-Host "MSBuild: $msbuild"

# 2. Manifest signing certificate
if (-not $CertificateThumbprint) {
    $cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Subject -eq 'CN=ExcelAI Development' -and $_.NotAfter -gt (Get-Date) } | Select-Object -First 1
    if (-not $cert) {
        Write-Host 'Creating development code-signing certificate (CN=ExcelAI Development) in CurrentUser\My...'
        $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject 'CN=ExcelAI Development' -CertStoreLocation Cert:\CurrentUser\My `
            -KeyExportPolicy Exportable -KeyAlgorithm RSA -KeyLength 2048 -HashAlgorithm SHA256 -NotAfter (Get-Date).AddYears(2)
    }
    $CertificateThumbprint = $cert.Thumbprint
}

# 3. Build (restores NuGet packages for all projects)
& $msbuild (Join-Path $root 'ExcelAI.sln') -restore -m -nologo -v:m "-p:Configuration=$Configuration" "-p:ManifestCertificateThumbprint=$CertificateThumbprint"
if ($LASTEXITCODE -ne 0) { throw "Build failed ($LASTEXITCODE)." }

if (-not $SkipTests) {
    $dotnet = Get-Command dotnet -ErrorAction SilentlyContinue
    if ($dotnet) {
        & dotnet test (Join-Path $root 'tests\ExcelAI.Tests\ExcelAI.Tests.csproj') -c $Configuration --no-build --nologo
        if ($LASTEXITCODE -ne 0) { throw 'Unit tests failed.' }
    } else { Write-Warning '.NET SDK not found; unit tests skipped (install the .NET 8 SDK to run them).' }
}

# 4. Register with Excel (per user) and trust the manifest signing key.
#    Done here explicitly: the VSTO targets only register during a Visual Studio F5 run, not a command-line build.
$outDir = Join-Path $root "src\ExcelAI.AddIn\bin\$Configuration"
if ($env:EXCELAI_BUILD_ROOT) { $outDir = Join-Path $env:EXCELAI_BUILD_ROOT "bin\ExcelAI.AddIn\$Configuration" }
$vstoFile = Join-Path $outDir 'ExcelAI.AddIn.vsto'
if (-not (Test-Path $vstoFile)) { throw "Build output not found: $vstoFile" }
$vstoUrl = 'file:///' + ((Resolve-Path $vstoFile).Path -replace '\\', '/')

$addinKey = 'HKCU:\Software\Microsoft\Office\Excel\Addins\ExcelAI.AddIn'
New-Item $addinKey -Force | Out-Null
Set-ItemProperty $addinKey -Name FriendlyName -Value 'Excel AI Assistant'
Set-ItemProperty $addinKey -Name Description -Value 'Offline data-analysis assistant (development build).'
New-ItemProperty $addinKey -Name LoadBehavior -Value 3 -PropertyType DWord -Force | Out-Null
Set-ItemProperty $addinKey -Name Manifest -Value "$vstoUrl|vstolocal"

if (-not $cert) { $cert = Get-Item "Cert:\CurrentUser\My\$CertificateThumbprint" }
$inclusionKey = "HKCU:\Software\Microsoft\VSTO\Security\Inclusion\$devInclusionId"
New-Item $inclusionKey -Force | Out-Null
Set-ItemProperty $inclusionKey -Name Url -Value $vstoUrl
Set-ItemProperty $inclusionKey -Name PublicKey -Value $cert.PublicKey.Key.ToXmlString($false)

$reg = Get-ItemProperty $addinKey
Write-Host "Registered with Excel: $($reg.Manifest)" -ForegroundColor Green
Write-Host 'Start (or restart) Excel and open the "Excel AI" ribbon tab.'

