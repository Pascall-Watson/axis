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

    if (!(Test-Path $RootDir)) {
        New-Item -ItemType Directory -Path $RootDir -Force | Out-Null
    }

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
