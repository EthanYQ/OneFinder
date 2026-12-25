<#
.SYNOPSIS
    OneFinder one-click build and MSI packaging

.DESCRIPTION
    Steps:
      1. msbuild        - Build OneFinder.AddIn (.NET 4.8 COM DLL loaded by OneNote) and the setup helper
      2. dotnet publish - Publish the .NET 8 main app
      3. wix build      - Package EXE + DLL + registry into a single per-user MSI

    The version comes from Directory.Build.props (<Version>); the add-in's assembly
    version written to the COM registration is read from the built DLL.

.PREREQUISITES
    - Visual Studio 2022+ (with .NET Framework 4.8 targeting pack)
    - .NET 8 SDK   : winget install Microsoft.DotNet.SDK.8
    - WiX 7        : dotnet tool install --global wix
    - WiX extensions (same major version as wix):
        wix extension add -g WixToolset.UI.wixext/7.0.0
        wix extension add -g WixToolset.Netfx.wixext/7.0.0
        wix extension add -g WixToolset.Util.wixext/7.0.0

.EXAMPLE
    .\build.ps1
    .\build.ps1 -Configuration Debug
#>

param(
    [string] $Configuration = "Release"
)

$ErrorActionPreference = "Stop"

$Root         = $PSScriptRoot
$AppProject   = Join-Path $Root "OneFinder\OneFinder.csproj"
$AddinProject = Join-Path $Root "OneFinder.AddIn\OneFinder.AddIn.csproj"
$HelperProject = Join-Path $Root "OneFinder.SetupHelper\OneFinder.SetupHelper.csproj"
$WxsFile      = Join-Path $Root "installer\Package.wxs"
$PublishDir   = Join-Path $Root "OneFinder\bin\$Configuration\net8.0-windows\win-x64\publish\"
$AddinDir     = Join-Path $Root "OneFinder.AddIn\bin\$Configuration\net48\"

# Version: single source in Directory.Build.props
[xml]$props = Get-Content (Join-Path $Root "Directory.Build.props")
$Version = ($props.Project.PropertyGroup | ForEach-Object { $_.Version } | Where-Object { $_ } | Select-Object -First 1)
if (-not $Version) { throw "No <Version> in Directory.Build.props" }
$OutputMsi = Join-Path $Root "installer\OneFinder-$Version.msi"

# File version: unique and increasing for every build (the .NET "x.y.*" convention:
# build = days since 2000-01-01, revision = seconds since midnight / 2).
# Windows Installer replaces an installed file only when the new one has a higher version,
# so builds with the same file version would leave the old program in place.
$now = Get-Date
$verParts = $Version.Split('.')
$FileVersion = "{0}.{1}.{2}.{3}" -f $verParts[0], $verParts[1], `
    [int]($now.Date - [datetime]'2000-01-01').TotalDays, [int]($now.TimeOfDay.TotalSeconds / 2)

function Find-MSBuild {
    $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (-not (Test-Path $vswhere)) {
        $vswhere = "D:\Program Files\Microsoft Visual Studio\Installer\vswhere.exe"
    }
    if (Test-Path $vswhere) {
        $vsPath = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -property installationPath 2>$null
        if ($vsPath) {
            $msb = Join-Path $vsPath "MSBuild\Current\Bin\amd64\MSBuild.exe"
            if (Test-Path $msb) { return $msb }
            $msb = Join-Path $vsPath "MSBuild\Current\Bin\MSBuild.exe"
            if (Test-Path $msb) { return $msb }
        }
    }
    $msb = Get-Command MSBuild.exe -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Source
    if ($msb) { return $msb }
    throw "MSBuild.exe not found. Install Visual Studio 2022 or add MSBuild to PATH."
}

function Require-Command([string]$name) {
    if (-not (Get-Command $name -ErrorAction SilentlyContinue)) {
        Write-Error "Command not found: '$name'. Please install required tools (see script comments)."
        exit 1
    }
}

Require-Command "dotnet"
Require-Command "wix"
$MSBuild = Find-MSBuild
Write-Host "    MSBuild: $MSBuild" -ForegroundColor Gray
Write-Host "    Version: $Version (files $FileVersion)" -ForegroundColor Gray

# Step 1: Build OneNote addin DLL (.NET Framework 4.8)
Write-Host ""
Write-Host ">>> [1/3] Building OneFinder.AddIn (.NET Framework 4.8)..." -ForegroundColor Cyan

& $MSBuild $AddinProject /p:Configuration=$Configuration /p:Platform=AnyCPU /p:FileVersion=$FileVersion /v:minimal /nologo

if ($LASTEXITCODE -ne 0) { Write-Error "AddIn build failed"; exit 1 }

$AddinDll = Join-Path $AddinDir "OneFinder.AddIn.dll"
if (-not (Test-Path $AddinDll)) {
    Write-Error "AddIn DLL not found: $AddinDll"
    exit 1
}
$AddinAssemblyVersion = [System.Reflection.AssemblyName]::GetAssemblyName($AddinDll).Version.ToString()
Write-Host "    DLL: $AddinDll (assembly $AddinAssemblyVersion)" -ForegroundColor Gray

# Setup helper (.NET Framework 4.8, runs only inside the MSI)
& $MSBuild $HelperProject /restore /p:Configuration=$Configuration /p:Platform=AnyCPU /p:FileVersion=$FileVersion /v:minimal /nologo
if ($LASTEXITCODE -ne 0) { Write-Error "Setup helper build failed"; exit 1 }
$HelperExe = Join-Path $Root "OneFinder.SetupHelper\bin\$Configuration\net48\OneFinder.SetupHelper.exe"
if (-not (Test-Path $HelperExe)) { Write-Error "Setup helper not found: $HelperExe"; exit 1 }

# Step 2: Publish .NET 8 main app
Write-Host ""
Write-Host ">>> [2/3] Publishing OneFinder (.NET 8, win-x64)..." -ForegroundColor Cyan

dotnet publish $AppProject `
    --configuration $Configuration `
    --runtime win-x64 `
    --self-contained false `
    -p:PublishSingleFile=false `
    -p:FileVersion=$FileVersion `
    -p:DebugType=none `
    -p:DebugSymbols=false

if ($LASTEXITCODE -ne 0) { Write-Error "dotnet publish failed"; exit 1 }

$ExePath = Join-Path $PublishDir "OneFinder.exe"
if (-not (Test-Path $ExePath)) {
    Write-Error "Published EXE not found: $ExePath"
    exit 1
}
Write-Host "    EXE: $ExePath" -ForegroundColor Gray

# Step 3: WiX MSI build (Chinese wizard; per-user; language chosen in the wizard)
Write-Host ""
Write-Host ">>> [3/3] Building MSI..." -ForegroundColor Cyan

if (-not $PublishDir.EndsWith("\")) { $PublishDir += "\" }
if (-not $AddinDir.EndsWith("\"))   { $AddinDir   += "\" }

wix build $WxsFile `
    -d "Version=$Version" `
    -d "AddinAssemblyVersion=$AddinAssemblyVersion" `
    -d "PublishDir=$PublishDir" `
    -d "AddinDir=$AddinDir" `
    -d "HelperExe=$HelperExe" `
    -ext WixToolset.UI.wixext `
    -ext WixToolset.Netfx.wixext `
    -ext WixToolset.Util.wixext `
    -culture zh-CN `
    -arch x64 `
    -out $OutputMsi

if ($LASTEXITCODE -ne 0) { Write-Error "wix build failed"; exit 1 }

# Require elevation. WiX marks every Scope="perUser" package as "no elevation needed"
# (bit 8 of the Word Count summary property, PID 15) and has no option to change it.
# Without elevation, upgrading an install outside the user profile (default: D:\) fails with
# error 1926 on the backups in D:\Config.Msi. The install stays per-user (HKCU registration).
$comInvoke = { param($obj, $name, $kind, $arguments) $obj.GetType().InvokeMember($name, $kind, $null, $obj, [object[]]$arguments) }
$installer = New-Object -ComObject WindowsInstaller.Installer
$database  = & $comInvoke $installer 'OpenDatabase' 'InvokeMethod' @([string]$OutputMsi, [int]1)
$summary   = & $comInvoke $database 'SummaryInformation' 'GetProperty' @([int]1)
$wordCount = [int](& $comInvoke $summary 'Property' 'GetProperty' @([int]15))
[void](& $comInvoke $summary 'Property' 'SetProperty' @([int]15, [int]($wordCount -band (-bnot 8))))
[void](& $comInvoke $summary 'Persist' 'InvokeMethod' @())
[void](& $comInvoke $database 'Commit' 'InvokeMethod' @())
foreach ($com in $summary, $database, $installer) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($com) }
Write-Host "    Requires elevation: word count $wordCount -> $($wordCount -band (-bnot 8))" -ForegroundColor Gray

$MsiSizeMB = [math]::Round((Get-Item $OutputMsi).Length / 1MB, 1)

Write-Host ""
Write-Host ">>> Done!" -ForegroundColor Green
Write-Host "    MSI : $OutputMsi ($MsiSizeMB MB)" -ForegroundColor Yellow
