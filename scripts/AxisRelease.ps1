function Resolve-AxisReleaseMetadata {
    param(
        [Parameter(Mandatory)]
        [AllowEmptyString()]
        [string]$Tag,
        [bool]$Prerelease = $false,
        [bool]$Draft = $false,
        [string]$BuildId = ""
    )

    $trimmedTag = if ($null -eq $Tag) { "" } else { $Tag.Trim() }
    if ([string]::IsNullOrWhiteSpace($trimmedTag)) {
        throw "Release tag must not be empty. Expected MAJOR.MINOR.PATCH[.BUILD][-prerelease] (e.g. 1.0.0.0 or v1.0.0.0)."
    }

    $pattern = '^v?(?<major>0|[1-9]\d*)\.(?<minor>0|[1-9]\d*)\.(?<patch>0|[1-9]\d*)(?:\.(?<build>0|[1-9]\d*))?(?:-(?<prerelease>[0-9A-Za-z]+(?:[.-][0-9A-Za-z]+)*))?$'
    $match = [regex]::Match($trimmedTag, $pattern)
    if (-not $match.Success) {
        throw "Invalid release tag '$trimmedTag'. Expected MAJOR.MINOR.PATCH[.BUILD][-prerelease] (e.g. 1.0.0.0, v1.0.0.0, or 1.0.0.0-rc.1)."
    }

    $major = 0
    $minor = 0
    $patch = 0
    $build = 0
    if (-not [int]::TryParse($match.Groups['major'].Value, [ref]$major) -or $major -lt 0 -or $major -gt 255) {
        throw "Invalid major version '$($match.Groups['major'].Value)' in tag '$trimmedTag'. Windows Installer requires 0..255."
    }
    if (-not [int]::TryParse($match.Groups['minor'].Value, [ref]$minor) -or $minor -lt 0 -or $minor -gt 255) {
        throw "Invalid minor version '$($match.Groups['minor'].Value)' in tag '$trimmedTag'. Windows Installer requires 0..255."
    }
    if (-not [int]::TryParse($match.Groups['patch'].Value, [ref]$patch) -or $patch -lt 0 -or $patch -gt 65535) {
        throw "Invalid patch version '$($match.Groups['patch'].Value)' in tag '$trimmedTag'. Windows Installer requires 0..65535."
    }
    if ($match.Groups['build'].Success) {
        if (-not [int]::TryParse($match.Groups['build'].Value, [ref]$build) -or $build -lt 0 -or $build -gt 65535) {
            throw "Invalid build version '$($match.Groups['build'].Value)' in tag '$trimmedTag'. Windows Installer requires 0..65535."
        }
    }

    $prereleaseLabel = if ($match.Groups['prerelease'].Success) { $match.Groups['prerelease'].Value } else { "" }
    $isPrerelease = [bool]$Prerelease -or (-not [string]::IsNullOrEmpty($prereleaseLabel))

    $resolvedBuildId = $BuildId
    if ([string]::IsNullOrWhiteSpace($resolvedBuildId)) {
        if (-not [string]::IsNullOrWhiteSpace($env:GITHUB_RUN_ID)) {
            $resolvedBuildId = "gha-$($env:GITHUB_RUN_ID)"
        }
        else {
            $resolvedBuildId = "local-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
        }
    }

    $releaseVersion = $trimmedTag -replace '^v', ''
    $msiVersion = "$major.$minor.$patch.$build"

    return [pscustomobject]@{
        Tag              = $trimmedTag
        ReleaseVersion   = $releaseVersion
        MsiVersion       = $msiVersion
        PrereleaseLabel  = $prereleaseLabel
        IsPrerelease     = $isPrerelease
        IsDraft          = [bool]$Draft
        BuildId          = $resolvedBuildId
    }
}

function Invoke-AxisNativeCommand {
    param(
        [Parameter(Mandatory)]
        [string]$Executable,
        [string[]]$Arguments = @()
    )

    $prevEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $rawOutput = & $Executable @Arguments 2>&1
        $exitCode = $LASTEXITCODE
    }
    finally {
        $ErrorActionPreference = $prevEap
    }

    $global:LASTEXITCODE = 0

    $stdoutLines = @(
        $rawOutput |
            Where-Object { $null -ne $_ -and $_ -isnot [System.Management.Automation.ErrorRecord] } |
            ForEach-Object { [string]$_ }
    )
    $stderrLines = @(
        $rawOutput |
            Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } |
            ForEach-Object {
                if ($null -ne $_.Exception -and -not [string]::IsNullOrEmpty($_.Exception.Message)) {
                    $_.Exception.Message
                }
                else {
                    [string]$_
                }
            }
    )

    return [pscustomobject]@{
        ExitCode = [int]$exitCode
        Stdout   = ($stdoutLines -join "`n").Trim()
        Stderr   = ($stderrLines -join "`n").Trim()
    }
}

function Assert-AxisReleaseTagTarget {
    param(
        [Parameter(Mandatory)]
        [string]$Tag,
        [Parameter(Mandatory)]
        [string]$TargetSha,
        [string]$RepositoryDirectory = ""
    )

    $trimmedTag = if ($null -eq $Tag) { "" } else { $Tag.Trim() }
    $trimmedSha = if ($null -eq $TargetSha) { "" } else { $TargetSha.Trim() }
    if ([string]::IsNullOrWhiteSpace($trimmedTag)) {
        throw "Tag must not be empty."
    }
    if ([string]::IsNullOrWhiteSpace($trimmedSha)) {
        throw "TargetSha must not be empty."
    }

    $gitPrefix = @()
    if (-not [string]::IsNullOrWhiteSpace($RepositoryDirectory)) {
        $gitPrefix = @('-C', $RepositoryDirectory)
    }

    $checkRefResult = Invoke-AxisNativeCommand -Executable 'git' -Arguments ($gitPrefix + @('check-ref-format', "refs/tags/$trimmedTag"))
    if ($checkRefResult.ExitCode -ne 0) {
        $details = if ([string]::IsNullOrEmpty($checkRefResult.Stderr)) { $checkRefResult.Stdout } else { $checkRefResult.Stderr }
        $suffix = if ([string]::IsNullOrEmpty($details)) { "" } else { ": $details" }
        throw "Invalid git tag reference 'refs/tags/$trimmedTag' (exit code $($checkRefResult.ExitCode))$suffix."
    }

    $showRefResult = Invoke-AxisNativeCommand -Executable 'git' -Arguments ($gitPrefix + @('show-ref', '--verify', '--quiet', "refs/tags/$trimmedTag"))
    if ($showRefResult.ExitCode -eq 1 -and [string]::IsNullOrEmpty($showRefResult.Stderr)) {
        $global:LASTEXITCODE = 0
        return
    }

    if ($showRefResult.ExitCode -ne 0) {
        $details = if ([string]::IsNullOrEmpty($showRefResult.Stderr)) { $showRefResult.Stdout } else { $showRefResult.Stderr }
        $suffix = if ([string]::IsNullOrEmpty($details)) { "" } else { ": $details" }
        throw "Failed to inspect git tag 'refs/tags/$trimmedTag' (exit code $($showRefResult.ExitCode))$suffix."
    }

    $revListResult = Invoke-AxisNativeCommand -Executable 'git' -Arguments ($gitPrefix + @('rev-list', '-n', '1', "refs/tags/$trimmedTag"))
    if ($revListResult.ExitCode -ne 0 -or [string]::IsNullOrWhiteSpace($revListResult.Stdout)) {
        $details = if ([string]::IsNullOrEmpty($revListResult.Stderr)) { $revListResult.Stdout } else { $revListResult.Stderr }
        $suffix = if ([string]::IsNullOrEmpty($details)) { "" } else { ": $details" }
        throw "Failed to resolve commit for git tag 'refs/tags/$trimmedTag' (exit code $($revListResult.ExitCode))$suffix."
    }

    $tagCommit = $revListResult.Stdout.Trim()
    if (-not [string]::Equals($tagCommit, $trimmedSha, [System.StringComparison]::OrdinalIgnoreCase)) {
        throw "Tag '$trimmedTag' already points to commit $tagCommit, which differs from target commit $trimmedSha. Refusing to overwrite release assets with a different commit."
    }

    $global:LASTEXITCODE = 0
}

function Publish-AxisGitHubRelease {
    param(
        [Parameter(Mandatory)]
        [string]$Tag,
        [Parameter(Mandatory)]
        [string]$ReleaseVersion,
        [Parameter(Mandatory)]
        [string]$MsiPath,
        [Parameter(Mandatory)]
        [string]$ChecksumsPath,
        [Parameter(Mandatory)]
        [bool]$IsPrerelease,
        [Parameter(Mandatory)]
        [bool]$IsDraft,
        [Parameter(Mandatory)]
        [string]$EventName,
        [string]$TargetSha = "",
        [string]$GhExecutable = "gh"
    )

    foreach ($asset in @($MsiPath, $ChecksumsPath)) {
        if (-not (Test-Path -LiteralPath $asset -PathType Leaf)) {
            throw "Release asset not found at '$asset'."
        }
    }

    $draftValue = $IsDraft.ToString().ToLowerInvariant()
    $prereleaseValue = $IsPrerelease.ToString().ToLowerInvariant()
    $defaultTitle = "Axis $ReleaseVersion"

    $viewResult = Invoke-AxisNativeCommand -Executable $GhExecutable -Arguments @(
        'release', 'view', $Tag,
        '--json', 'isDraft,isPrerelease,name,targetCommitish,url'
    )

    if ($viewResult.ExitCode -eq 0) {
        try {
            $existing = $viewResult.Stdout | ConvertFrom-Json
        }
        catch {
            throw "Failed to parse existing GitHub Release metadata for '$Tag': $($_.Exception.Message)"
        }

        $existingIsDraft = [bool]$existing.isDraft
        $existingIsPrerelease = [bool]$existing.isPrerelease
        $existingName = [string]$existing.name

        if ((-not $existingIsDraft) -and $IsDraft) {
            throw "Release '$Tag' is already published; refusing to overwrite its public assets when draft=true was requested. Use a new tag to stage a draft release, or dispatch with draft=false to update the published release."
        }

        if ($existingIsDraft) {
            Write-Host "Draft release '$Tag' already exists; uploading refreshed assets and applying state (draft=$draftValue, prerelease=$prereleaseValue)."
            $uploadResult = Invoke-AxisNativeCommand -Executable $GhExecutable -Arguments @(
                'release', 'upload', $Tag, $MsiPath, $ChecksumsPath, '--clobber'
            )
            if ($uploadResult.ExitCode -ne 0) {
                $details = if ([string]::IsNullOrEmpty($uploadResult.Stderr)) { $uploadResult.Stdout } else { $uploadResult.Stderr }
                throw "Failed to upload assets to draft release '$Tag' (exit code $($uploadResult.ExitCode)): $details"
            }

            $editArgs = @(
                'release', 'edit', $Tag,
                "--draft=$draftValue",
                "--prerelease=$prereleaseValue"
            )
            if ([string]::IsNullOrWhiteSpace($existingName)) {
                $editArgs += "--title=$defaultTitle"
            }
            if ($EventName -eq 'workflow_dispatch' -and -not [string]::IsNullOrWhiteSpace($TargetSha)) {
                $editArgs += "--target=$($TargetSha.Trim())"
            }

            $editResult = Invoke-AxisNativeCommand -Executable $GhExecutable -Arguments $editArgs
            if ($editResult.ExitCode -ne 0) {
                $details = if ([string]::IsNullOrEmpty($editResult.Stderr)) { $editResult.Stdout } else { $editResult.Stderr }
                throw "Failed to update draft release '$Tag' state (exit code $($editResult.ExitCode)): $details"
            }
        }
        else {
            $needsTitleFill = [string]::IsNullOrWhiteSpace($existingName)

            if ($IsPrerelease -and (-not $existingIsPrerelease)) {
                Write-Host "Marking existing published release '$Tag' as pre-release before refreshing assets."
                $preEditArgs = @('release', 'edit', $Tag, '--prerelease=true')
                if ($needsTitleFill) {
                    $preEditArgs += "--title=$defaultTitle"
                }
                $preEditResult = Invoke-AxisNativeCommand -Executable $GhExecutable -Arguments $preEditArgs
                if ($preEditResult.ExitCode -ne 0) {
                    $details = if ([string]::IsNullOrEmpty($preEditResult.Stderr)) { $preEditResult.Stdout } else { $preEditResult.Stderr }
                    throw "Failed to mark release '$Tag' as pre-release (exit code $($preEditResult.ExitCode)): $details"
                }
            }

            Write-Host "Published release '$Tag' already exists; uploading refreshed assets."
            $uploadResult = Invoke-AxisNativeCommand -Executable $GhExecutable -Arguments @(
                'release', 'upload', $Tag, $MsiPath, $ChecksumsPath, '--clobber'
            )
            if ($uploadResult.ExitCode -ne 0) {
                $details = if ([string]::IsNullOrEmpty($uploadResult.Stderr)) { $uploadResult.Stdout } else { $uploadResult.Stderr }
                throw "Failed to upload assets to release '$Tag' (exit code $($uploadResult.ExitCode)): $details"
            }

            if (((-not $IsPrerelease) -and $existingIsPrerelease) -or ($needsTitleFill -and -not ($IsPrerelease -and (-not $existingIsPrerelease)))) {
                $postEditArgs = @('release', 'edit', $Tag, "--prerelease=$prereleaseValue")
                if ($needsTitleFill) {
                    $postEditArgs += "--title=$defaultTitle"
                }
                $postEditResult = Invoke-AxisNativeCommand -Executable $GhExecutable -Arguments $postEditArgs
                if ($postEditResult.ExitCode -ne 0) {
                    $details = if ([string]::IsNullOrEmpty($postEditResult.Stderr)) { $postEditResult.Stdout } else { $postEditResult.Stderr }
                    throw "Failed to update release '$Tag' metadata (exit code $($postEditResult.ExitCode)): $details"
                }
            }
        }
    }
    else {
        $combinedViewError = ("$($viewResult.Stderr)`n$($viewResult.Stdout)").Trim()
        if ($combinedViewError -notmatch '(?i)release not found') {
            throw "Failed to query GitHub Release '$Tag' (exit code $($viewResult.ExitCode)): $combinedViewError"
        }

        $createArgs = @(
            'release', 'create', $Tag,
            $MsiPath, $ChecksumsPath,
            '--title', $defaultTitle,
            '--generate-notes'
        )
        if ($IsPrerelease) {
            $createArgs += '--prerelease'
        }
        if ($IsDraft) {
            $createArgs += '--draft'
        }
        if ($EventName -eq 'workflow_dispatch' -and -not [string]::IsNullOrWhiteSpace($TargetSha)) {
            $createArgs += @('--target', $TargetSha.Trim())
        }

        $createResult = Invoke-AxisNativeCommand -Executable $GhExecutable -Arguments $createArgs
        if ($createResult.ExitCode -ne 0) {
            $details = if ([string]::IsNullOrEmpty($createResult.Stderr)) { $createResult.Stdout } else { $createResult.Stderr }
            throw "Failed to create GitHub Release '$Tag' (exit code $($createResult.ExitCode)): $details"
        }
    }

    $finalResult = Invoke-AxisNativeCommand -Executable $GhExecutable -Arguments @(
        'release', 'view', $Tag,
        '--json', 'isDraft,isPrerelease,url'
    )
    if ($finalResult.ExitCode -ne 0) {
        $details = if ([string]::IsNullOrEmpty($finalResult.Stderr)) { $finalResult.Stdout } else { $finalResult.Stderr }
        throw "Failed to verify published GitHub Release '$Tag' (exit code $($finalResult.ExitCode)): $details"
    }

    $finalRelease = $finalResult.Stdout | ConvertFrom-Json
    if ([bool]$finalRelease.isDraft -ne $IsDraft -or [bool]$finalRelease.isPrerelease -ne $IsPrerelease) {
        throw "GitHub Release '$Tag' state mismatch after publish: expected (draft=$IsDraft, prerelease=$IsPrerelease), got (draft=$($finalRelease.isDraft), prerelease=$($finalRelease.isPrerelease))."
    }

    $global:LASTEXITCODE = 0
    return [pscustomobject]@{
        Tag          = $Tag
        Url          = ([string]$finalRelease.url).Trim()
        IsDraft      = [bool]$finalRelease.isDraft
        IsPrerelease = [bool]$finalRelease.isPrerelease
    }
}

function Get-FileSha256Hex {
    param(
        [Parameter(Mandatory)]
        [string]$FilePath
    )

    if (-not (Test-Path -LiteralPath $FilePath -PathType Leaf)) {
        throw "Cannot compute SHA-256: file not found at '$FilePath'."
    }

    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        $stream = [System.IO.File]::OpenRead((Resolve-Path -LiteralPath $FilePath).Path)
        try {
            $hashBytes = $sha256.ComputeHash($stream)
        }
        finally {
            $stream.Dispose()
        }
    }
    finally {
        $sha256.Dispose()
    }

    return ([System.BitConverter]::ToString($hashBytes) -replace '-', '').ToLowerInvariant()
}

function Write-Sha256Sums {
    param(
        [Parameter(Mandatory)]
        [string]$OutputDirectory,
        [Parameter(Mandatory)]
        [string[]]$AssetPaths
    )

    if ($null -eq $AssetPaths -or $AssetPaths.Count -eq 0) {
        throw "At least one asset path is required to generate SHA256SUMS.txt."
    }

    if (-not (Test-Path -LiteralPath $OutputDirectory -PathType Container)) {
        New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    }

    $entries = @()
    foreach ($assetPath in $AssetPaths) {
        if (-not (Test-Path -LiteralPath $assetPath -PathType Leaf)) {
            throw "Release asset not found at '$assetPath'."
        }
        $leafName = Split-Path -Path $assetPath -Leaf
        $digest = Get-FileSha256Hex -FilePath $assetPath
        $entries += [pscustomobject]@{
            Name   = $leafName
            Digest = $digest
        }
    }

    $lines = $entries |
        Sort-Object -Property Name |
        ForEach-Object { "$($_.Digest)  $($_.Name)" }

    $content = ($lines -join "`n") + "`n"
    $sumsPath = Join-Path $OutputDirectory "SHA256SUMS.txt"
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($sumsPath, $content, $utf8NoBom)
    return $sumsPath
}

function Test-AxisStagedPayload {
    param(
        [Parameter(Mandatory)]
        [string]$StagingRoot,
        [Parameter(Mandatory)]
        [string]$ExpectedVersion,
        [Parameter(Mandatory)]
        [string]$ExpectedBuildId,
        [Parameter(Mandatory)]
        [string]$ExpectedInteropContractVersion,
        [string]$ExpectedInstallPath = 'C:\Program Files\Pascall-Watson\Axis',
        [string[]]$ExpectedRevitVersions = @('2024', '2025', '2026', '2027')
    )

    $errors = New-Object 'System.Collections.Generic.List[string]'

    if (-not (Test-Path -LiteralPath $StagingRoot -PathType Container)) {
        throw "Axis staging directory not found: '$StagingRoot'."
    }

    $manifestPath = Join-Path $StagingRoot "manifest.json"
    if (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf)) {
        $errors.Add("Missing staged manifest.json at '$manifestPath'.")
    }
    else {
        $rawBytes = [System.IO.File]::ReadAllBytes($manifestPath)
        if ($rawBytes.Length -ge 3 -and $rawBytes[0] -eq 0xEF -and $rawBytes[1] -eq 0xBB -and $rawBytes[2] -eq 0xBF) {
            $errors.Add("manifest.json must be encoded as UTF-8 without BOM.")
        }

        try {
            $manifestText = [System.Text.Encoding]::UTF8.GetString($rawBytes)
            $manifest = $manifestText | ConvertFrom-Json
            if ($manifest.schemaVersion -ne "1.0") {
                $errors.Add("manifest.json schemaVersion expected '1.0', got '$($manifest.schemaVersion)'.")
            }
            if ($manifest.tool -ne "axis") {
                $errors.Add("manifest.json tool expected 'axis', got '$($manifest.tool)'.")
            }
            if ($manifest.version -ne $ExpectedVersion) {
                $errors.Add("manifest.json version expected '$ExpectedVersion', got '$($manifest.version)'.")
            }
            if ($manifest.buildId -ne $ExpectedBuildId) {
                $errors.Add("manifest.json buildId expected '$ExpectedBuildId', got '$($manifest.buildId)'.")
            }
            if ($manifest.interopContractVersion -ne $ExpectedInteropContractVersion) {
                $errors.Add("manifest.json interopContractVersion expected '$ExpectedInteropContractVersion', got '$($manifest.interopContractVersion)'.")
            }
            if ($manifest.installPath -ne $ExpectedInstallPath) {
                $errors.Add("manifest.json installPath expected '$ExpectedInstallPath', got '$($manifest.installPath)'.")
            }

            $actualYears = @($manifest.supportedRevitVersions | ForEach-Object { [string]$_ })
            if (($actualYears -join ',') -ne ($ExpectedRevitVersions -join ',')) {
                $errors.Add("manifest.json supportedRevitVersions expected [$($ExpectedRevitVersions -join ', ')], got [$($actualYears -join ', ')].")
            }
        }
        catch {
            $errors.Add("Failed to parse manifest.json at '$manifestPath': $($_.Exception.Message)")
        }
    }

    $defaultsXmlPath = Join-Path $StagingRoot "Defaults\ParametersSettings.xml"
    if (-not (Test-Path -LiteralPath $defaultsXmlPath -PathType Leaf)) {
        $errors.Add("Missing hoisted default ParametersSettings.xml at '$defaultsXmlPath'.")
    }
    else {
        $xmlFile = Get-Item -LiteralPath $defaultsXmlPath
        if ($xmlFile.Length -le 0) {
            $errors.Add("Hoisted ParametersSettings.xml is empty: '$defaultsXmlPath'.")
        }
        else {
            try {
                $xmlDoc = New-Object System.Xml.XmlDocument
                $xmlDoc.Load($xmlFile.FullName)
            }
            catch {
                $errors.Add("Hoisted ParametersSettings.xml is not valid XML: $($_.Exception.Message)")
            }
        }
    }

    foreach ($year in $ExpectedRevitVersions) {
        $yearDir = Join-Path $StagingRoot "Bin\Revit$year"
        if (-not (Test-Path -LiteralPath $yearDir -PathType Container)) {
            $errors.Add("Missing staged Revit $year directory: '$yearDir'.")
            continue
        }

        $dllPath = Join-Path $yearDir "ExcelExporterImporter.$year.dll"
        if (-not (Test-Path -LiteralPath $dllPath -PathType Leaf)) {
            $errors.Add("Missing staged assembly for Revit ${year}: '$dllPath'.")
        }
        elseif ((Get-Item -LiteralPath $dllPath).Length -le 0) {
            $errors.Add("Staged assembly for Revit $year is empty: '$dllPath'.")
        }

        $duplicateXml = Join-Path $yearDir "ParametersSettings.xml"
        if (Test-Path -LiteralPath $duplicateXml) {
            $errors.Add("Duplicate per-year ParametersSettings.xml must not exist in '$yearDir'.")
        }

        foreach ($forbiddenDll in @("RevitAPI.dll", "RevitAPIUI.dll")) {
            $leakedPath = Join-Path $yearDir $forbiddenDll
            if (Test-Path -LiteralPath $leakedPath) {
                $errors.Add("Forbidden Autodesk reference binary '$forbiddenDll' leaked into '$yearDir'.")
            }
        }
    }

    if ($errors.Count -gt 0) {
        throw ("Axis staged payload validation failed with $($errors.Count) error(s):`n - " + ($errors -join "`n - "))
    }
}

function Invoke-AxisMsiTableQuery {
    param(
        [Parameter(Mandatory)]
        [object]$Database,
        [Parameter(Mandatory)]
        [string]$Sql
    )

    $view = $null
    try {
        $view = $Database.GetType().InvokeMember('OpenView', 'InvokeMethod', $null, $Database, @($Sql))
        $null = $view.GetType().InvokeMember('Execute', 'InvokeMethod', $null, $view, $null)
        $rows = New-Object 'System.Collections.Generic.List[object]'
        while ($true) {
            $record = $view.GetType().InvokeMember('Fetch', 'InvokeMethod', $null, $view, $null)
            if ($null -eq $record) {
                break
            }
            try {
                $fieldCount = [int]$record.GetType().InvokeMember('FieldCount', 'GetProperty', $null, $record, $null)
                $values = New-Object string[] $fieldCount
                for ($i = 1; $i -le $fieldCount; $i++) {
                    $values[$i - 1] = [string]$record.GetType().InvokeMember('StringData', 'GetProperty', $null, $record, @($i))
                }
                $rows.Add($values)
            }
            finally {
                [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($record)
            }
        }
        $null = $view.GetType().InvokeMember('Close', 'InvokeMethod', $null, $view, $null)
        return ,$rows
    }
    finally {
        if ($null -ne $view) {
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($view)
        }
    }
}

function Test-AxisReleasePackage {
    param(
        [Parameter(Mandatory)]
        [string]$MsiPath,
        [Parameter(Mandatory)]
        [string]$ChecksumsPath,
        [Parameter(Mandatory)]
        [string]$ExpectedVersion,
        [Parameter(Mandatory)]
        [string]$ExpectedBuildId,
        [string[]]$ExpectedRevitVersions = @('2024', '2025', '2026', '2027'),
        [switch]$SkipMsiDatabaseInspection
    )

    $errors = New-Object 'System.Collections.Generic.List[string]'

    if (-not (Test-Path -LiteralPath $MsiPath -PathType Leaf)) {
        throw "Release MSI not found at '$MsiPath'."
    }

    $msiItem = Get-Item -LiteralPath $MsiPath
    if ($msiItem.Name -cne "Axis.msi") {
        $errors.Add("Expected release MSI filename 'Axis.msi', got '$($msiItem.Name)'.")
    }
    if ($msiItem.Length -le 0) {
        $errors.Add("Release MSI is empty: '$($msiItem.FullName)'.")
    }

    $actualHash = $null
    if ($msiItem.Length -gt 0) {
        $actualHash = Get-FileSha256Hex -FilePath $msiItem.FullName
    }

    if (-not (Test-Path -LiteralPath $ChecksumsPath -PathType Leaf)) {
        $errors.Add("Checksums file not found at '$ChecksumsPath'.")
    }
    else {
        $rawSumsBytes = [System.IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $ChecksumsPath).Path)
        if ($rawSumsBytes.Length -ge 3 -and $rawSumsBytes[0] -eq 0xEF -and $rawSumsBytes[1] -eq 0xBB -and $rawSumsBytes[2] -eq 0xBF) {
            $errors.Add("SHA256SUMS.txt must be encoded as UTF-8 without BOM.")
        }

        $sumsText = [System.Text.Encoding]::UTF8.GetString($rawSumsBytes)
        $lines = @($sumsText -split "\r?\n" | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        $matchedLine = $false
        foreach ($line in $lines) {
            $lineMatch = [regex]::Match($line, '^(?<hash>[0-9a-f]{64})  (?<file>\S+)$')
            if (-not $lineMatch.Success) {
                $errors.Add("Invalid SHA256SUMS.txt line format: '$line'. Expected '<64-char-lowercase-sha256>  <filename>'.")
                continue
            }
            if ($lineMatch.Groups['file'].Value -ceq $msiItem.Name) {
                $matchedLine = $true
                if ($null -ne $actualHash -and $lineMatch.Groups['hash'].Value -ne $actualHash) {
                    $errors.Add("SHA-256 mismatch for $($msiItem.Name): SHA256SUMS.txt has $($lineMatch.Groups['hash'].Value), actual is $actualHash.")
                }
            }
        }
        if (-not $matchedLine) {
            $errors.Add("SHA256SUMS.txt does not contain an entry for '$($msiItem.Name)'.")
        }
    }

    $isWindowsPlatform = ($env:OS -eq 'Windows_NT') -or ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT)
    if ($isWindowsPlatform -and -not $SkipMsiDatabaseInspection -and $msiItem.Length -gt 0) {
        $installer = $null
        $database = $null
        try {
            $installer = New-Object -ComObject WindowsInstaller.Installer
            $database = $installer.GetType().InvokeMember('OpenDatabase', 'InvokeMethod', $null, $installer, @($msiItem.FullName, 0))

            $properties = @{}
            foreach ($row in (Invoke-AxisMsiTableQuery -Database $database -Sql 'SELECT `Property`, `Value` FROM `Property`')) {
                $properties[$row[0]] = $row[1]
            }

            if ($properties['ProductName'] -ne 'Pascall-Watson Axis') {
                $errors.Add("MSI ProductName expected 'Pascall-Watson Axis', got '$($properties['ProductName'])'.")
            }
            if ($properties['Manufacturer'] -ne 'Pascall-Watson') {
                $errors.Add("MSI Manufacturer expected 'Pascall-Watson', got '$($properties['Manufacturer'])'.")
            }
            if ($properties['ProductVersion'] -ne $ExpectedVersion) {
                $errors.Add("MSI ProductVersion expected '$ExpectedVersion', got '$($properties['ProductVersion'])'.")
            }
            if ($properties['UpgradeCode'] -ne '{284B4361-8575-4B9A-BCE4-F29B0B89A8CA}') {
                $errors.Add("MSI UpgradeCode expected '{284B4361-8575-4B9A-BCE4-F29B0B89A8CA}', got '$($properties['UpgradeCode'])'.")
            }
            if ($properties['ALLUSERS'] -ne '1') {
                $errors.Add("MSI ALLUSERS expected '1' (perMachine), got '$($properties['ALLUSERS'])'.")
            }

            $registryValues = @{}
            foreach ($row in (Invoke-AxisMsiTableQuery -Database $database -Sql 'SELECT `Root`, `Key`, `Name`, `Value` FROM `Registry`')) {
                if ($row[0] -eq '2' -and $row[1] -eq 'SOFTWARE\Pascall-Watson\Axis') {
                    $registryValues[$row[2]] = $row[3]
                }
            }

            if ($registryValues['InstallPath'] -ne '[AxisInstallDir]') {
                $errors.Add("MSI HKLM\SOFTWARE\Pascall-Watson\Axis\InstallPath expected '[AxisInstallDir]', got '$($registryValues['InstallPath'])'.")
            }
            if ($registryValues['Version'] -ne $ExpectedVersion) {
                $errors.Add("MSI HKLM\SOFTWARE\Pascall-Watson\Axis\Version expected '$ExpectedVersion', got '$($registryValues['Version'])'.")
            }
            if ($registryValues['BuildId'] -ne $ExpectedBuildId) {
                $errors.Add("MSI HKLM\SOFTWARE\Pascall-Watson\Axis\BuildId expected '$ExpectedBuildId', got '$($registryValues['BuildId'])'.")
            }

            $packagedFileNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($row in (Invoke-AxisMsiTableQuery -Database $database -Sql 'SELECT `FileName` FROM `File`')) {
                $parts = $row[0] -split '\|'
                $longName = $parts[$parts.Length - 1]
                [void]$packagedFileNames.Add($longName)
            }

            foreach ($requiredFile in @('manifest.json', 'ParametersSettings.xml')) {
                if (-not $packagedFileNames.Contains($requiredFile)) {
                    $errors.Add("MSI File table is missing required file '$requiredFile'.")
                }
            }
            foreach ($year in $ExpectedRevitVersions) {
                $expectedDll = "ExcelExporterImporter.$year.dll"
                if (-not $packagedFileNames.Contains($expectedDll)) {
                    $errors.Add("MSI File table is missing '$expectedDll'.")
                }
            }
            foreach ($forbiddenDll in @('RevitAPI.dll', 'RevitAPIUI.dll')) {
                if ($packagedFileNames.Contains($forbiddenDll)) {
                    $errors.Add("MSI File table must not contain Autodesk binary '$forbiddenDll'.")
                }
            }
        }
        catch {
            $errors.Add("Failed to inspect MSI database '$($msiItem.FullName)': $($_.Exception.Message)")
        }
        finally {
            if ($null -ne $database) {
                [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($database)
            }
            if ($null -ne $installer) {
                [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($installer)
            }
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
        }
    }

    if ($errors.Count -gt 0) {
        throw ("Axis release package validation failed with $($errors.Count) error(s):`n - " + ($errors -join "`n - "))
    }
}
