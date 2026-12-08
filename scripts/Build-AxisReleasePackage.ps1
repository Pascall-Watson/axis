param(
    [string]$Tag = "0.0.0.0-ci",
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Release",
    [string[]]$RevitVersions = @("2024", "2025", "2026", "2027"),
    [string]$OutputDirectory = "",
    [string]$StagingRoot = "",
    [string]$BuildId = "",
    [switch]$Prerelease,
    [switch]$Draft
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$manifestHelpersPath = Join-Path $PSScriptRoot "AxisManifest.ps1"
$releaseHelpersPath = Join-Path $PSScriptRoot "AxisRelease.ps1"
$buildScriptPath = Join-Path $PSScriptRoot "Build-PyRevitHybrid.ps1"
$interopSourcePath = Join-Path $repoRoot "ExcelExporterImporter\Interop\ExcelExporterImporterInterop.cs"

foreach ($requiredScript in @($manifestHelpersPath, $releaseHelpersPath, $buildScriptPath)) {
    if (-not (Test-Path -LiteralPath $requiredScript -PathType Leaf)) {
        throw "Required build script not found: '$requiredScript'."
    }
}

. $manifestHelpersPath
. $releaseHelpersPath

if ([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    $OutputDirectory = Join-Path $repoRoot "dist"
}
elseif (-not [System.IO.Path]::IsPathRooted($OutputDirectory)) {
    $OutputDirectory = [System.IO.Path]::GetFullPath((Join-Path (Get-Location).Path $OutputDirectory))
}
else {
    $OutputDirectory = [System.IO.Path]::GetFullPath($OutputDirectory)
}

if ([string]::IsNullOrWhiteSpace($StagingRoot)) {
    $StagingRoot = Join-Path $repoRoot "staging\axis"
}
elseif (-not [System.IO.Path]::IsPathRooted($StagingRoot)) {
    $StagingRoot = [System.IO.Path]::GetFullPath((Join-Path (Get-Location).Path $StagingRoot))
}
else {
    $StagingRoot = [System.IO.Path]::GetFullPath($StagingRoot)
}

$metadata = Resolve-AxisReleaseMetadata `
    -Tag $Tag `
    -Prerelease ([bool]$Prerelease) `
    -Draft ([bool]$Draft) `
    -BuildId $BuildId

Write-Host "Packaging Axis release candidate (Tag=$($metadata.Tag), MsiVersion=$($metadata.MsiVersion), BuildId=$($metadata.BuildId), Prerelease=$($metadata.IsPrerelease), Draft=$($metadata.IsDraft))..." -ForegroundColor Cyan

& $buildScriptPath `
    -Configuration $Configuration `
    -RevitVersions $RevitVersions `
    -DecoupledOutputRoot $StagingRoot `
    -Version $metadata.MsiVersion `
    -BuildId $metadata.BuildId `
    -BuildMsi

$interopContractVersion = Get-InteropContractVersion -InteropSourcePath $interopSourcePath
Test-AxisStagedPayload `
    -StagingRoot $StagingRoot `
    -ExpectedVersion $metadata.MsiVersion `
    -ExpectedBuildId $metadata.BuildId `
    -ExpectedInteropContractVersion $interopContractVersion `
    -ExpectedRevitVersions $RevitVersions
Write-Host "Staged payload verified under: $StagingRoot" -ForegroundColor Green

$builtMsiPath = Join-Path $repoRoot "installer\AxisMsi\bin\x64\$Configuration\Axis.msi"
if (-not (Test-Path -LiteralPath $builtMsiPath -PathType Leaf)) {
    throw "Expected WiX MSI output was not found at '$builtMsiPath'."
}

if (Test-Path -LiteralPath $OutputDirectory -PathType Leaf) {
    throw "OutputDirectory '$OutputDirectory' points to an existing file, not a directory."
}
if (-not (Test-Path -LiteralPath $OutputDirectory -PathType Container)) {
    New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
}

$packagedMsiPath = Join-Path $OutputDirectory "Axis.msi"
$resolvedBuiltMsiPath = [System.IO.Path]::GetFullPath($builtMsiPath)
$resolvedPackagedMsiPath = [System.IO.Path]::GetFullPath($packagedMsiPath)
if (-not [string]::Equals($resolvedBuiltMsiPath, $resolvedPackagedMsiPath, [System.StringComparison]::OrdinalIgnoreCase)) {
    Copy-Item -LiteralPath $builtMsiPath -Destination $packagedMsiPath -Force
}

$sumsPath = Write-Sha256Sums -OutputDirectory $OutputDirectory -AssetPaths @($packagedMsiPath)

Test-AxisReleasePackage `
    -MsiPath $packagedMsiPath `
    -ChecksumsPath $sumsPath `
    -ExpectedVersion $metadata.MsiVersion `
    -ExpectedBuildId $metadata.BuildId `
    -ExpectedRevitVersions $RevitVersions

$msiSha256 = Get-FileSha256Hex -FilePath $packagedMsiPath
$msiSizeKb = [math]::Round(((Get-Item -LiteralPath $packagedMsiPath).Length / 1KB), 1)
Write-Host "Release package verified: $packagedMsiPath ($msiSizeKb KB, sha256=$msiSha256) and $sumsPath" -ForegroundColor Green
