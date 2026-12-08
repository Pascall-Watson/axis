# Axis GitHub Release Process Guide

This guide defines the standard Continuous Integration (CI) and GitHub Release process for **Pascall-Watson Axis** (`Pascall-Watson/axis`), aligned with the Pascall-Watson Toolset Deployment & Path Baseline Specification (v1.0) and the release conventions used across `Pascall-Watson/spectrum`, `Pascall-Watson/forge`, and `Pascall-Watson/batch`.

For pilot rollout, support log collection, and runtime troubleshooting after an installer is published, see [docs/OPERATIONS.md](./OPERATIONS.md).

---

## 1. Ecosystem Context & Deliverables

| Repository | Role | Release Deliverable |
| --- | --- | --- |
| **`Pascall-Watson/axis`** *(this repo)* | Versioned C# backend (`ExcelExporterImporter` for Revit 2024–2027) and per-machine WiX v4 MSI | `Axis.msi` + `SHA256SUMS.txt` |
| **`Pascall-Watson/spectrum`** | pyRevit extension (`data.panel`) hosting the Axis Python UI | `spectrum-<version>.zip` + `SHA256SUMS.txt` |
| **`Pascall-Watson/forge`** | Centralised enterprise WiX Burn bootstrapper and SHA-256 artifact pin manifest (`versions.json`) | `Pascall-Watson-pyRevit-<version>-Setup.exe` |
| **`Pascall-Watson/batch`** | Companion per-machine WiX v4 MSI following the same `Program Files` / `ProgramData` / `HKLM` baseline | `Pascall-Watson-Batch-<version>.msi` |

Every published GitHub Release in `Pascall-Watson/axis` attaches two verified assets:

1. **`Axis.msi`** — Per-machine x64 Windows Installer built from [`installer/AxisMsi/Axis.wixproj`](../installer/AxisMsi/Axis.wixproj) and [`installer/AxisMsi/Axis.wxs`](../installer/AxisMsi/Axis.wxs):
   - Installs `manifest.json`, hoisted `Defaults\ParametersSettings.xml`, and `Bin\Revit2024\`–`Bin\Revit2027\` under `C:\Program Files\Pascall-Watson\Axis\`.
   - Writes 64-bit discovery values (`InstallPath`, `Version`, `BuildId`) under `HKLM\SOFTWARE\Pascall-Watson\Axis`.
   - Ensures `C:\ProgramData\Pascall-Watson\Axis\Resources\` and `Logs\` exist (`Permanent="yes"`) without touching IT-managed `config.json`.
2. **`SHA256SUMS.txt`** — UTF-8 (no-BOM) checksum file in GNU `sha256sum` format (`<64-char-lowercase-sha256>  Axis.msi`), ready for IT/Intune verification or artifact pinning in downstream installers such as `Pascall-Watson/forge`.

---

## 2. Versioning & Tagging Policy

### 2.1 Four-Part Version Format (`MAJOR.MINOR.PATCH.BUILD`)

Axis uses the same four-part numeric tag convention as Spectrum, Forge, and Batch:

- **Preferred tag format:** `MAJOR.MINOR.PATCH.BUILD` (for example, `1.0.0.0`, `1.1.0.0`, `1.1.1.0`).
- **Optional `v` prefix / three-part shorthand:** Tags such as `v1.0.0.0` or `1.0.0` are also accepted by [`scripts/AxisRelease.ps1`](../scripts/AxisRelease.ps1); three-part tags normalize the MSI `ProductVersion` to four parts (`1.0.0.0`).
- **Pre-release tags:** Append a hyphenated pre-release identifier such as `1.1.0.0-rc.1`, `1.1.0.0-beta.1`, or `1.1.0.0-alpha.1`.
  - Any hyphenated suffix automatically marks the GitHub Release as a **Pre-release** so it is not promoted as **Latest**.
  - Because Windows Installer `ProductVersion` accepts numbers only, [`Resolve-AxisReleaseMetadata`](../scripts/AxisRelease.ps1) stamps the numeric four-part version (`1.1.0.0`) into `Axis.msi` and `manifest.json`, while `BuildId` (`gha-<run_id>`) uniquely identifies the build.

### 2.2 Windows Installer (`Axis.msi`) Constraints

Keep these MSI rules in mind whenever choosing a version number:

1. **Numeric bounds:** Windows Installer requires `MAJOR` in `0..255`, `MINOR` in `0..255`, `PATCH` in `0..65535`, and `BUILD` in `0..65535`. Tags outside these bounds are rejected by `Resolve-AxisReleaseMetadata` before compilation.
2. **Upgrade comparison uses the first three fields:** Windows Installer `MajorUpgrade` compares only `MAJOR.MINOR.PATCH` and ignores the 4th (`BUILD`) field when ordering versions:
   - `Axis.wxs` configures `AllowSameVersionUpgrades="yes"` and `AllowDowngrades="no"`.
   - Upgrading from `1.1.0.0-rc.1` (`ProductVersion=1.1.0.0`) to final `1.1.0.0` (`ProductVersion=1.1.0.0`), or from `1.0.0.0` to `1.0.0.1`, succeeds in place as a same-version major upgrade.
   - However, **always increment at least `PATCH` (`MAJOR.MINOR.PATCH.0`)** for distinct production releases so Windows Installer and Intune/SCCM version detection distinguish them unambiguously.
   - Downgrading to a lower `MAJOR.MINOR.PATCH` is blocked by `AllowDowngrades="no"` and requires uninstalling the newer MSI first (see [Section 6.3](#63-rollback)).
3. **Immutable WiX identities:** Never modify `UpgradeCode` (`{284B4361-8575-4B9A-BCE4-F29B0B89A8CA}` in [`Axis.wxs`](../installer/AxisMsi/Axis.wxs)) or `ComponentGuidGenerationSeed` (`{7E2E54DD-223C-464B-91C5-556AA71CE5E3}` in [`Axis.wixproj`](../installer/AxisMsi/Axis.wixproj)). Changing `UpgradeCode` breaks major upgrades across machines and leaves side-by-side installs in Add/Remove Programs.

### 2.3 CLR Interop Contract Version (`InteropContractVersion`)

`ExcelExporterImporterInterop.InteropContractVersion` (currently `"1.0"` in `ExcelExporterImporter/Interop/ExcelExporterImporterInterop.cs`) versions the public CLR surface consumed by `Pascall-Watson/spectrum` (`spectrum.axis.loader`) and is automatically mirrored into `manifest.json` during staging:

- **Internal bug fixes, spreadsheet fixes, or logging improvements:** Keep `InteropContractVersion` unchanged (`"1.0"`) and bump the MSI release tag (e.g., `1.0.1.0`).
- **Backwards-compatible additions to `ExcelExporterImporter.Interop`:** Bump minor (`"1.1"`), update `InteropContractTests.cs`, and coordinate minimum contract expectations in Spectrum if the UI depends on the new member.
- **Breaking DTO or method-signature changes:** Bump major (`"2.0"`), update `InteropContractTests.cs`, and release coordinated Axis + Spectrum versions together.

---

## 3. Pre-Release Checklist (Before Tagging)

Complete these gates before pushing a production release tag:

- [ ] **1. CI is green on `main`:** Confirm the latest [`.github/workflows/ci.yml`](../.github/workflows/ci.yml) run succeeded on the target commit.
- [ ] **2. Run automated unit & contract tests locally:**
  ```powershell
  dotnet test ExcelExporterImporter.Tests\ExcelExporterImporter.Tests.csproj -c Release
  ```
- [ ] **3. Run a local MSI build with full WiX ICE validation:**
  GitHub Actions sets `CI=true`, which activates `<SuppressValidation Condition="'$(CI)' == 'true'">true</SuppressValidation>` in [`Axis.wixproj`](../installer/AxisMsi/Axis.wixproj) because interactive Windows Installer ICE `.cub` validation cannot run reliably on headless hosted runners (the same pattern used in `Pascall-Watson/forge` and `Pascall-Watson/batch`). Always run a local Release package build in a normal Windows PowerShell session (where `$env:CI` is unset) before tagging:
  ```powershell
  Remove-Item Env:\CI -ErrorAction SilentlyContinue
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\Build-AxisReleasePackage.ps1 `
    -Tag 1.0.0.0 `
    -Configuration Release `
    -OutputDirectory dist
  ```
  Confirm `dist\Axis.msi` and `dist\SHA256SUMS.txt` are produced with `0 Error(s)` and pass staged-payload, MSI table, and SHA-256 verification.
- [ ] **4. Complete manual Revit smoke / regression checks:**
  Run the release regression checks in [docs/OPERATIONS.md](./OPERATIONS.md#regression-checks) (schedule export, bidirectional import, failure-path log reporting, and matching `operationId` across `axis-ui.log` and `axis-backend.log` with Spectrum loaded).

---

## 4. Publishing a GitHub Release

The [`.github/workflows/release.yml`](../.github/workflows/release.yml) workflow supports two release paths.

### Option A — Push an Annotated Git Tag *(Recommended for Standard Releases)*

Pushing a version tag matching `v[0-9]*` or `[0-9]*.[0-9]*.[0-9]*` (including four-part `1.0.0.0` and pre-release `1.1.0.0-rc.1`) triggers the **Release** workflow automatically:

```powershell
git checkout main
git pull --ff-only origin main

git tag -a 1.0.0.0 -m "Axis 1.0.0.0"
git push origin 1.0.0.0
```

- Standard tags (e.g., `1.0.0.0`) publish immediately as the latest GitHub Release with auto-generated release notes (`--generate-notes`).
- Pre-release tags (e.g., `1.1.0.0-rc.1`) publish automatically with the GitHub **Pre-release** flag enabled.

### Option B — Manual `workflow_dispatch` *(Recommended for Drafts or Re-Uploads)*

Use manual dispatch when you want to stage a **Draft** release for review before making it visible, or publish directly from the Actions UI:

1. Open **Actions → Release → Run workflow** on GitHub (or use the GitHub CLI below).
2. Choose branch `main` and fill in the inputs:
   - **`tag`**: e.g., `1.0.0.0` (or `1.1.0.0-rc.1`)
   - **`prerelease`**: `true` or `false` (automatically forced `true` if `tag` has a `-prerelease` suffix)
   - **`draft`**: `true` to create a draft release for review before publishing, or `false` to publish immediately

Equivalent GitHub CLI command:

```powershell
gh workflow run release.yml --ref main -f tag=1.0.0.0 -f draft=true -f prerelease=false
```

> **Commit-mismatch & existing-release guards:**
> - When triggered via `workflow_dispatch`, if `refs/tags/<tag>` already exists in Git and points to a different commit than the checked-out workflow SHA, `Assert-AxisReleaseTagTarget` fails fast and refuses to overwrite release assets with a different commit.
> - Before uploading assets to an existing release, `Publish-AxisGitHubRelease` inspects its current `draft` and `prerelease` state:
>   - Dispatching `draft=true` against an already-published release is **rejected** before any assets are uploaded so live public assets are never silently overwritten.
>   - Dispatching `draft=false` (or pushing `<tag>`) against an existing draft uploads refreshed assets first and then publishes the draft (`--draft=false`) with the requested `prerelease` state.
>   - Re-running with `draft=false` against an existing published release refreshes its assets and reconciles its `prerelease` flag.

---

## 5. CI & Release Workflow Architecture

### 5.1 Continuous Integration ([`.github/workflows/ci.yml`](../.github/workflows/ci.yml))

Runs on every push and pull request targeting `main` or `develop` (plus manual `workflow_dispatch`) on `windows-latest` with read-only repository permissions:

1. Sets up `.NET 8.0.x` (required by `ExcelExporterImporter.Tests` on `net8.0` and Revit 2025–2026 on `net8.0-windows`) and `.NET 10.0.x` (required by Revit 2027 on `net10.0-windows`, Revit 2024 on `net48`, and `WixToolset.Sdk/4.0.6`).
2. Runs `dotnet test ExcelExporterImporter.Tests\ExcelExporterImporter.Tests.csproj -c Release` and uploads the `.trx` report (`unit-test-results-<sha>`) even if tests fail.
3. Executes [`scripts/Build-AxisReleasePackage.ps1`](../scripts/Build-AxisReleasePackage.ps1) with `-Tag "0.0.0.0-ci"` as a full packaging dry-run, verifying that all four Revit backend assemblies (`2024`–`2027`), `manifest.json`, hoisted `Defaults\ParametersSettings.xml`, `Axis.msi` database tables, and `SHA256SUMS.txt` build and validate cleanly before code merges to `main`.

### 5.2 Release Pipeline ([`.github/workflows/release.yml`](../.github/workflows/release.yml))

Uses two sequential jobs on `windows-latest` with tag-scoped concurrency (`cancel-in-progress: false`):

1. **`verify` (`Verify Release Candidate`, `contents: read`):**
   - Validates the tag format, Windows Installer version bounds, and commit-mismatch guard.
   - Runs the full `ExcelExporterImporter.Tests` xUnit suite in `Release` mode.
   - Builds and verifies the decoupled Revit 2024–2027 staged payload (`Test-AxisStagedPayload`), confirming UTF-8 no-BOM `manifest.json`, valid hoisted `ParametersSettings.xml`, no duplicate per-year XMLs, and no leaked `RevitAPI.dll` / `RevitAPIUI.dll` files.
2. **`publish` (`Package & Publish GitHub Release`, `needs: verify`, `contents: write`):**
   - Resolves `tag`, `release_version`, four-part `msi_version`, `build_id` (`gha-<run_id>`), `prerelease`, and `draft`.
   - Runs [`scripts/Build-AxisReleasePackage.ps1`](../scripts/Build-AxisReleasePackage.ps1) to build `dist\Axis.msi` and `dist\SHA256SUMS.txt`, then inspects the compiled MSI via Windows Installer COM (`Test-AxisReleasePackage`) to confirm `ProductName`, `Manufacturer`, `ProductVersion`, `UpgradeCode`, `ALLUSERS=1`, `HKLM\SOFTWARE\Pascall-Watson\Axis` (`InstallPath`, `Version`, `BuildId`), and embedded file entries.
   - Uploads `dist\Axis.msi` and `dist\SHA256SUMS.txt` as a workflow run artifact (`axis-release-<version>`).
   - Creates (or updates with `--clobber`) the GitHub Release via `gh release` and writes the `Axis.msi` SHA-256 digest, `ProductVersion`, `BuildId`, and `InteropContractVersion` to the Actions job summary.

---

## 6. Post-Release Verification, Downstream Pinning, & Rollback

### 6.1 Verify Downloaded Release Assets

After downloading `Axis.msi` and `SHA256SUMS.txt` from the GitHub Release page:

```powershell
$expected = (Get-Content .\SHA256SUMS.txt).Trim() -split '\s+' | Select-Object -First 1
$actual = (Get-FileHash .\Axis.msi -Algorithm SHA256).Hash.ToLowerInvariant()
if ($actual -ne $expected) { throw "SHA-256 mismatch! Expected $expected, got $actual" }
Write-Host "Verified Axis.msi SHA-256: $actual" -ForegroundColor Green
```

### 6.2 Silent Enterprise / Pilot Installation & Check

Install silently from an elevated prompt (with Revit closed) and capture a verbose MSI log:

```powershell
$logDir = "C:\ProgramData\Pascall-Watson\Axis\Logs"
New-Item -ItemType Directory -Path $logDir -Force | Out-Null
msiexec.exe /i .\Axis.msi /qn /norestart /l*v "$logDir\axis-install-$(Get-Date -Format 'yyyyMMdd-HHmmss').log"
```

Verify the 64-bit discovery registry key and installed `manifest.json`:

```powershell
Get-ItemProperty "HKLM:\SOFTWARE\Pascall-Watson\Axis" | Select-Object InstallPath, Version, BuildId
Get-Content "C:\Program Files\Pascall-Watson\Axis\manifest.json"
```

### 6.3 Rollback

Because `Axis.wxs` enforces `AllowDowngrades="no"`:

1. Close all running Revit sessions.
2. Uninstall the current **Pascall-Watson Axis** version (`Settings → Apps → Installed apps` or `msiexec /x <ProductCode> /qn /norestart`).
3. Download `Axis.msi` and `SHA256SUMS.txt` from the previous known-good GitHub Release, verify its SHA-256 hash, and install that `Axis.msi`.
4. Reopen Revit and confirm Spectrum's `data.panel` loads the rolled-back backend version.
5. Keep the problematic release marked as Pre-release (or clearly noted in its GitHub Release description) rather than deleting tags that have already been deployed to pilot or production machines.
