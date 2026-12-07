param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Release",
    [string[]]$RevitVersions = @("2024", "2025", "2026", "2027"),
    [string]$DependenciesRootBase = "",
    [ValidateSet("Extension", "Decoupled", "Both")]
    [string]$StageTarget = "Extension",
    [string]$DecoupledOutputRoot = "",
    [string]$Version = "1.0.0.0",
    [string]$BuildId = "",
    [string]$InstallPath = "C:\Program Files\Pascall-Watson\Axis",
    [switch]$BuildMsi
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$projectDir = Join-Path $repoRoot "ExcelExporterImporter"
$defaultsSourceFile = Join-Path $repoRoot "Defaults\ParametersSettings.xml"
$extensionRoot = Join-Path $repoRoot "axis\axis.extension"
$extensionBin = Join-Path $extensionRoot "bin"

if ([string]::IsNullOrWhiteSpace($DependenciesRootBase)) {
    $DependenciesRootBase = Join-Path $repoRoot "dependencies"
}

if ([string]::IsNullOrWhiteSpace($DecoupledOutputRoot)) {
    $DecoupledOutputRoot = Join-Path $repoRoot "staging\axis"
}

if ([string]::IsNullOrWhiteSpace($BuildId)) {
    if (-not [string]::IsNullOrWhiteSpace($env:GITHUB_RUN_ID)) {
        $BuildId = "gha-$($env:GITHUB_RUN_ID)"
    }
    else {
        $BuildId = "local-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
    }
}

if (!(Test-Path $defaultsSourceFile)) {
    throw "Hoisted default ParametersSettings.xml not found at: $defaultsSourceFile"
}

if ($BuildMsi -and $StageTarget -eq "Extension") {
    throw "-BuildMsi requires -StageTarget Decoupled or Both."
}

$stageExtension = ($StageTarget -eq "Extension" -or $StageTarget -eq "Both")
$stageDecoupled = ($StageTarget -eq "Decoupled" -or $StageTarget -eq "Both")

# Map versions to their target frameworks (aligned with pyRevit 7)
$versionInfo = @{
    "2024" = @{ Framework = "net48" }
    "2025" = @{ Framework = "net8.0-windows" }
    "2026" = @{ Framework = "net8.0-windows" }
    "2027" = @{ Framework = "net10.0-windows" }
}

function Copy-VersionBinaries {
    param(
        [string]$SourceDir,
        [string]$TargetDir
    )

    if (Test-Path $TargetDir) {
        Remove-Item -Path $TargetDir -Recurse -Force
    }
    New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
    Copy-Item -Path (Join-Path $SourceDir "*") -Destination $TargetDir -Recurse -Force

    # ParametersSettings.xml is hoisted once under Defaults\ rather than duplicated per Revit year.
    $perYearXml = Join-Path $TargetDir "ParametersSettings.xml"
    if (Test-Path $perYearXml) {
        Remove-Item -Path $perYearXml -Force
    }
}

function Stage-HoistedDefaults {
    param(
        [string]$RootDir,
        [string]$DefaultsXmlPath
    )

    $defaultsDir = Join-Path $RootDir "Defaults"
    New-Item -ItemType Directory -Path $defaultsDir -Force | Out-Null
    Copy-Item -Path $DefaultsXmlPath -Destination (Join-Path $defaultsDir "ParametersSettings.xml") -Force
}

function Get-InteropContractVersion {
    param(
        [string]$InteropSourcePath
    )

    if (!(Test-Path $InteropSourcePath)) {
        throw "Interop source file not found at: $InteropSourcePath"
    }

    $source = Get-Content -Path $InteropSourcePath -Raw
    $match = [regex]::Match($source, 'public\s+const\s+string\s+InteropContractVersion\s*=\s*"(\d+\.\d+)"\s*;')
    if (-not $match.Success) {
        throw "Could not find public const string InteropContractVersion = `"X.Y`"; in $InteropSourcePath"
    }

    return $match.Groups[1].Value
}

function Write-ManifestJson {
    param(
        [string]$RootDir,
        [string]$ManifestVersion,
        [string]$ManifestBuildId,
        [string]$ManifestInteropContractVersion,
        [string]$ManifestInstallPath,
        [string[]]$SupportedVersions
    )

    $manifest = [ordered]@{
        schemaVersion          = "1.0"
        tool                   = "axis"
        version                = $ManifestVersion
        buildId                = $ManifestBuildId
        interopContractVersion = $ManifestInteropContractVersion
        installPath            = $ManifestInstallPath
        supportedRevitVersions = @($SupportedVersions)
        generatedUtc           = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
    }

    $json = ($manifest | ConvertTo-Json -Depth 4) + "`n"
    $manifestPath = Join-Path $RootDir "manifest.json"
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($manifestPath, $json, $utf8NoBom)
    return $manifestPath
}

if ($stageDecoupled) {
    if (Test-Path $DecoupledOutputRoot) {
        Remove-Item -Path $DecoupledOutputRoot -Recurse -Force
    }
    New-Item -ItemType Directory -Path (Join-Path $DecoupledOutputRoot "Bin") -Force | Out-Null
}

$failedVersions = @()
$skippedVersions = @()
$stagedVersions = @()

foreach ($revitVersion in $RevitVersions) {
    Write-Host "Building Revit $revitVersion ($Configuration)..." -ForegroundColor Cyan

    # Use version-specific .csproj file
    $versionProjectPath = Join-Path $projectDir "ExcelExporterImporter.$revitVersion.csproj"
    if (!(Test-Path $versionProjectPath)) {
        Write-Warning "Skipping Revit $revitVersion. Project file not found: $versionProjectPath"
        $skippedVersions += $revitVersion
        continue
    }

    $revitDependenciesRoot = Join-Path $DependenciesRootBase $revitVersion
    $requiredDlls = @("RevitAPI.dll")
    $missingDlls = @($requiredDlls | Where-Object { !(Test-Path (Join-Path $revitDependenciesRoot $_)) })
    if ($missingDlls.Count -gt 0) {
        Write-Warning "Skipping Revit $revitVersion. Missing dependencies in ${revitDependenciesRoot}: $($missingDlls -join ', ')"
        $skippedVersions += $revitVersion
        continue
    }

    # Build version-specific project
    dotnet build $versionProjectPath -c $Configuration -p:RevitDependenciesRoot="$revitDependenciesRoot"
    if ($LASTEXITCODE -ne 0) {
        Write-Warning "Build failed for Revit $revitVersion"
        $failedVersions += $revitVersion
        continue
    }

    # DLLs are placed in framework subdirectories by the SDK
    $framework = $versionInfo[$revitVersion].Framework
    $sourceDir = Join-Path $projectDir "bin\$Configuration\Revit$revitVersion\$framework"

    if (!(Test-Path $sourceDir)) {
        Write-Warning "Build output not found for Revit $revitVersion at $sourceDir"
        $failedVersions += $revitVersion
        continue
    }

    if ($stageExtension) {
        $targetDir = Join-Path $extensionBin "Revit$revitVersion"
        Copy-VersionBinaries -SourceDir $sourceDir -TargetDir $targetDir
        Write-Host "Staged Revit $revitVersion binaries to $targetDir" -ForegroundColor Green
    }

    if ($stageDecoupled) {
        $decoupledBinDir = Join-Path $DecoupledOutputRoot "Bin\Revit$revitVersion"
        Copy-VersionBinaries -SourceDir $sourceDir -TargetDir $decoupledBinDir
        Write-Host "Staged Revit $revitVersion decoupled binaries to $decoupledBinDir" -ForegroundColor Green
    }

    $stagedVersions += $revitVersion
}

if ($skippedVersions.Count -gt 0) {
    Write-Warning "Skipped versions: $($skippedVersions -join ', ')"
}

if ($failedVersions.Count -gt 0) {
    throw "Build failed for versions: $($failedVersions -join ', ')"
}

if ($stagedVersions.Count -eq 0) {
    throw "No Revit versions were staged."
}

if ($stageExtension) {
    Stage-HoistedDefaults -RootDir $extensionRoot -DefaultsXmlPath $defaultsSourceFile
    Write-Host "Hybrid axis extension payload staged under: $extensionBin" -ForegroundColor Green
}

if ($stageDecoupled) {
    $interopSourcePath = Join-Path $projectDir "Interop\ExcelExporterImporterInterop.cs"
    $interopContractVersion = Get-InteropContractVersion -InteropSourcePath $interopSourcePath
    Stage-HoistedDefaults -RootDir $DecoupledOutputRoot -DefaultsXmlPath $defaultsSourceFile
    $manifestPath = Write-ManifestJson `
        -RootDir $DecoupledOutputRoot `
        -ManifestVersion $Version `
        -ManifestBuildId $BuildId `
        -ManifestInteropContractVersion $interopContractVersion `
        -ManifestInstallPath $InstallPath `
        -SupportedVersions $stagedVersions
    Write-Host "Decoupled Axis payload staged under: $DecoupledOutputRoot (manifest: $manifestPath, interopContractVersion: $interopContractVersion)" -ForegroundColor Green
}

if ($BuildMsi) {
    $wixProjectPath = Join-Path $repoRoot "installer\AxisMsi\Axis.wixproj"
    if (!(Test-Path $wixProjectPath)) {
        throw "WiX installer project not found: $wixProjectPath"
    }

    Write-Host "Building Axis per-machine MSI ($Configuration, Version=$Version, BuildId=$BuildId)..." -ForegroundColor Cyan
    dotnet build $wixProjectPath `
        -c $Configuration `
        -p:InstallerVersion="$Version" `
        -p:BuildId="$BuildId" `
        -p:AxisStagingRoot="$DecoupledOutputRoot"
    if ($LASTEXITCODE -ne 0) {
        throw "Axis MSI build failed."
    }
    Write-Host "Axis MSI build succeeded." -ForegroundColor Green
}
