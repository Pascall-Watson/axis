# Axis

Axis manages Revit schedule data outside of Revit across **Revit 2024–2027**: export schedules to an Excel workbook, edit writable values in Excel, and import updates back into Revit.

This repository (`Pascall-Watson/axis`) is the canonical home for the **C# backend (`ExcelExporterImporter`)**, its versioned CLR interop contract (`InteropContractVersion = "1.0"`), and the per-machine **`Axis.msi`** installer. The Axis pyRevit UI (`data.panel`) lives in `Pascall-Watson/spectrum`.

## Repository Layout

| Path | Purpose |
| --- | --- |
| `.github/workflows/` | GitHub Actions CI (`ci.yml`) and Release (`release.yml`) workflows targeting `windows-latest` |
| `ExcelExporterImporter/` | Versioned C# backend projects (`ExcelExporterImporter.2024`–`2027.csproj`) and WPF-free CLR interop facade |
| `ExcelExporterImporter.Tests/` | xUnit tests covering configuration/path resolution, structured logging, CLR interop contract reflection, and staging/manifest/release scripts |
| `Defaults/ParametersSettings.xml` | Single hoisted default parameter-settings file staged once per installation |
| `scripts/Build-PyRevitHybrid.ps1` | Builds Revit 2024–2027 backend assemblies, stages the decoupled payload under `staging\axis\`, and optionally builds `Axis.msi` |
| `scripts/Build-AxisReleasePackage.ps1` | Builds, validates, and packages `dist\Axis.msi` + `dist\SHA256SUMS.txt` for CI dry-runs and GitHub Releases |
| `scripts/AxisManifest.ps1` | Reads `InteropContractVersion` and emits UTF-8 (no-BOM) `manifest.json` |
| `scripts/AxisRelease.ps1` | Tag/MSI version normalization, `SHA256SUMS.txt` generation, and staged-payload / MSI database validation helpers |
| `installer/AxisMsi/` | WiX v4 per-machine x64 installer project (`Axis.wixproj`, `Axis.wxs`) |
| `dependencies/<year>/` | Per-version `RevitAPI.dll` reference assemblies (`2024`–`2027`) |
| `docs/RELEASE.md` | GitHub CI/CD, versioning, WiX ICE validation, and GitHub Release process guide |
| `docs/OPERATIONS.md` | Pilot rollout, rollback, log collection, troubleshooting, and regression guide |

## Supported Revit Versions

Target frameworks are aligned with pyRevit 7:

| Revit Version | Project | Target Framework | Output Assembly |
| --- | --- | --- | --- |
| Revit 2024 | `ExcelExporterImporter.2024.csproj` | `net48` | `ExcelExporterImporter.2024.dll` |
| Revit 2025 | `ExcelExporterImporter.2025.csproj` | `net8.0-windows` | `ExcelExporterImporter.2025.dll` |
| Revit 2026 | `ExcelExporterImporter.2026.csproj` | `net8.0-windows` | `ExcelExporterImporter.2026.dll` |
| Revit 2027 | `ExcelExporterImporter.2027.csproj` | `net10.0-windows` | `ExcelExporterImporter.2027.dll` |

## Build, Stage, and Package (`Axis.msi`)

```powershell
# Decoupled staging (default; outputs staging\axis\ with Bin\Revit2024-2027\, Defaults\ParametersSettings.xml, manifest.json):
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release

# Decoupled staging + per-machine WiX v4 MSI (installer\AxisMsi\bin\x64\Release\Axis.msi):
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -Version 1.0.0.0 -BuildMsi

# Full verified release package (outputs dist\Axis.msi + dist\SHA256SUMS.txt and inspects MSI tables):
./scripts/Build-AxisReleasePackage.ps1 -Tag 1.0.0.0 -Configuration Release -OutputDirectory dist
```

See [docs/RELEASE.md](./docs/RELEASE.md) for the end-to-end GitHub Release workflow (tag push and `workflow_dispatch`), version numbering rules, and local WiX ICE validation gates.

Build a single Revit version or point to a custom `RevitAPI.dll` directory:

```powershell
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -RevitVersions 2025
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -DependenciesRootBase "D:\RevitDependencies"
```

What `scripts/Build-PyRevitHybrid.ps1` does:

1. Builds `ExcelExporterImporter.<version>.csproj` for each requested Revit version using `dependencies/<version>/RevitAPI.dll`.
2. Does not generate or deploy `.addin` manifests.
3. Hoists `Defaults\ParametersSettings.xml` once under `staging\axis\Defaults\` instead of duplicating it per Revit year.
4. Writes `staging\axis\manifest.json` (with `schemaVersion: "1.0"` and `interopContractVersion` read from `ExcelExporterImporterInterop.cs`).
5. When `-BuildMsi` is passed, builds `installer\AxisMsi\Axis.wixproj` into `installer\AxisMsi\bin\x64\<Configuration>\Axis.msi`.

## Automated Tests

Run the test suite from the repository root:

```powershell
dotnet test ExcelExporterImporter.Tests\ExcelExporterImporter.Tests.csproj -c Release
```

Automated coverage verifies:

- Structured log formatting, `PW_AXIS_LOG_DIR` override, and rolling file configuration (`SupportLog`).
- 4-tier `ParametersSettings.xml` resolution and machine/user JSON configuration persistence (`AxisPaths`, `AxisConfigStore`, `ParametersSettingsResolver`).
- Public CLR interop surface, DTO signatures, and `InteropContractVersion = "1.0"` via `MetadataLoadContext` reflection (`InteropContractTests`).
- Zero-dependency OOXML spreadsheet round-trip, formatting, `ColorLegend`, legacy workbook reading, and `EPPlus` coexistence regressions (`SpreadsheetRegressionTests`).
- `scripts/AxisManifest.ps1` UTF-8 no-BOM `manifest.json` generation and decoupled-only `Build-PyRevitHybrid.ps1` staging defaults.

## Deployment & Path Standardisation

Axis follows the Pascall-Watson Toolset Deployment & Path Baseline Specification (v1.0):

- **Per-machine binaries & defaults (read-only for users):** `C:\Program Files\Pascall-Watson\Axis\`
  - `manifest.json` (`"schemaVersion": "1.0"`, `"interopContractVersion": "1.0"`)
  - `Defaults\ParametersSettings.xml` (single hoisted default, not duplicated per Revit version)
  - `Bin\Revit2024\` .. `Bin\Revit2027\`
- **Discovery registry (64-bit):** `HKLM\SOFTWARE\Pascall-Watson\Axis` (`InstallPath`, `Version`, `BuildId`)
- **Spectrum Python loader discovery order (`Pascall-Watson/spectrum`):**
  1. `PW_AXIS_HOME` environment variable (local development override; not modified by `Axis.msi`)
  2. `HKLM\SOFTWARE\Pascall-Watson\Axis\InstallPath`
  3. `C:\Program Files\Pascall-Watson\Axis\Bin\Revit{version}\`
- **`ParametersSettings.xml` 4-tier lookup (`BackendWorkflowService` / `ParametersSettingsResolver`):**
  1. `PW_AXIS_CONFIG` / `parametersSettingsPath` in `C:\ProgramData\Pascall-Watson\Axis\config.json`
  2. `C:\ProgramData\Pascall-Watson\Axis\ParametersSettings.xml` (IT machine override)
  3. `<AxisInstallRoot>\Defaults\ParametersSettings.xml`
  4. Co-located `<assemblyFolder>\ParametersSettings.xml` (dev/test fallback)
- **Configuration & user settings (`"schemaVersion": "1.0"`, atomic UTF-8 no-BOM writes):**
  - Machine IT config: `C:\ProgramData\Pascall-Watson\Axis\config.json` (overridable via `PW_AXIS_CONFIG`)
  - Roaming user settings: `%APPDATA%\Pascall-Watson\Axis\settings.json`
- **Runtime support logs (`%LOCALAPPDATA%\Pascall-Watson\Axis\Logs\`, overridable via `PW_AXIS_LOG_DIR`):**
  - `axis-ui.log` (Python UI in Spectrum, `5 MB × 5` rolling, `yyyy-MM-dd HH:mm:ss.fff [LEVEL] [Axis.UI] ...`)
  - `axis-backend.log` (C# backend, `5 MB × 10` rolling, `yyyy-MM-dd HH:mm:ss.fff [LEVEL] [Axis.Backend] ...`)

Both logs retain searchable `key="value"` fields (`operationId`, `event`, `document`, file paths) for support triage.

See [docs/OPERATIONS.md](./docs/OPERATIONS.md) for pilot rollout, rollback, troubleshooting, log collection, and regression checks.

## C# Backend Interop Contract

`ExcelExporterImporter/Interop/ExcelExporterImporterInterop.cs` exposes a WPF-free backend API consumed by external UI hosts (such as `Pascall-Watson/spectrum`) via `pythonnet` / `clr.AddReference` without window handles, dialog types, or WPF assemblies.

### Public Types (`ExcelExporterImporter.Interop`)

| Type | Purpose |
| --- | --- |
| `ScheduleInfo` | Describes a schedule returned by `GetExportableSchedules` |
| `ImportWorkbookItem` | One worksheet in an import workbook (importable or read-only) |
| `ImportWorkbookInspection` | Result of `InspectImportWorkbook` |
| `ExportSchedulesRequest` | Input for `ExecuteExportSchedules` |
| `ImportRequest` | Input for `ExecuteImport` |
| `OperationResult` | Result returned by `ExecuteExportSchedules` and `ExecuteImport` |
| `OperationSummary` | Requested, succeeded, failed, and skipped counts attached to `OperationResult` |
| `ProgressInfo` | Progress notification passed to the `onProgress` callback |

### Service Methods & Contract Version (`ExcelExporterImporterInterop`)

```csharp
// Semantic version (major.minor) of the public CLR interop contract,
// mirrored into manifest.json ("interopContractVersion") during decoupled staging.
public const string InteropContractVersion = "1.0";

// Returns the active backend log path under %LOCALAPPDATA%\Pascall-Watson\Axis\Logs.
string GetBackendLogFilePath()

// Returns all non-titleblock schedules in the document.
IReadOnlyList<ScheduleInfo> GetExportableSchedules(Document document)

// Opens a workbook read-only and reports which items can be imported.
ImportWorkbookInspection InspectImportWorkbook(Document document, string filePath)

// Exports schedules to an Excel file without showing dialogs.
OperationResult ExecuteExportSchedules(
    Document document,
    ExportSchedulesRequest request,
    Action<ProgressInfo> onProgress,       // pass null to ignore progress
    CancellationToken cancellationToken)

// Imports selected schedule sheets from a workbook without showing dialogs.
OperationResult ExecuteImport(
    Document document,
    ImportRequest request,
    Action<ProgressInfo> onProgress,
    CancellationToken cancellationToken)
```

### Calling the Backend from Python (Example)

```python
import clr
# Load the Revit-year assembly via full path or Spectrum's axis loader:
clr.AddReference(r"C:\Program Files\Pascall-Watson\Axis\Bin\Revit2025\ExcelExporterImporter.2025.dll")

from ExcelExporterImporter.Interop import (
    ExcelExporterImporterInterop,
    ExportSchedulesRequest,
)
from System.Threading import CancellationToken

# List schedules
schedules = ExcelExporterImporterInterop.GetExportableSchedules(doc)
for s in schedules:
    print(s.Name, s.UniqueId)

# Export two schedules
request = ExportSchedulesRequest()
request.OutputFilePath = r"C:\temp\my_export.xlsx"
request.ScheduleUniqueIds.Add(schedules[0].UniqueId)
request.ScheduleUniqueIds.Add(schedules[1].UniqueId)

result = ExcelExporterImporterInterop.ExecuteExportSchedules(
    doc, request, None, getattr(CancellationToken, "None")
)
if not result.Success:
    for err in result.Errors:
        print("ERROR:", err)
```

## Validation & Rollback

### Production-Safe Baseline Workflow

Use this sequence when validating a decoupled Axis backend build against Spectrum's `data.panel`:

1. Run `./scripts/Build-PyRevitHybrid.ps1 -Configuration Release` (add `-Version <x.y.z.w> -BuildMsi` when packaging `Axis.msi`).
2. Confirm the staged payload exists for each target version:
   - `staging/axis/manifest.json`
   - `staging/axis/Defaults/ParametersSettings.xml`
   - `staging/axis/Bin/Revit2024/ExcelExporterImporter.2024.dll`
   - `staging/axis/Bin/Revit2025/ExcelExporterImporter.2025.dll`
   - `staging/axis/Bin/Revit2026/ExcelExporterImporter.2026.dll`
   - `staging/axis/Bin/Revit2027/ExcelExporterImporter.2027.dll`
3. For production validation, install `Axis.msi` (per-machine under `C:\Program Files\Pascall-Watson\Axis\`); for local developer testing, point `PW_AXIS_HOME` to `staging\axis` and start a fresh Revit session.
4. Open Revit 2024, 2025, 2026, or 2027 with Spectrum loaded and launch Axis from Spectrum's `data.panel`.
5. Confirm the workflow opens and supports both Export Schedules and Import Workbook.

### Rollback

If a backend release needs to be rolled back:

1. Close Revit.
2. Uninstall the current **Pascall-Watson Axis** release (required because `Axis.msi` sets `AllowDowngrades="no"` and blocks installing an older version over a newer one), then install the previous known-good `Axis.msi` (or in local development, repoint `PW_AXIS_HOME` to a known-good `staging\axis` payload or unset `PW_AXIS_HOME` to fall back to the installed MSI).
3. Reopen Revit and verify Spectrum's `data.panel` loads the expected backend version.

### Manual Smoke Tests

Run these checks in each supported version (Revit 2024–2027):

1. **Workflow launch:** Build and stage with `./scripts/Build-PyRevitHybrid.ps1 -Configuration Release` (install `Axis.msi` or set `PW_AXIS_HOME` to `staging\axis`), open a model in Revit with Spectrum loaded, and launch Axis from Spectrum's `data.panel`.
2. **Export schedules:** Choose `Export Schedules`, select at least one known-good schedule, export, and confirm the `.xlsx` file opens cleanly in Excel.
3. **Import workbook:** Starting from a bidirectional export workbook, modify a single writable cell, run `Import Workbook`, and confirm the updated value appears in Revit.
4. **Failure path:** Confirm assembly-load failures report the searched paths (`PW_AXIS_HOME`, `HKLM\SOFTWARE\Pascall-Watson\Axis\InstallPath`, `C:\Program Files\Pascall-Watson\Axis\Bin\Revit{version}\`) and support log locations.

### Release Regression Checks

Before widening rollout beyond a pilot group:

1. Confirm Spectrum's `data.panel` Axis command opens the workflow chooser.
2. Run one successful schedule export and one successful import; confirm the result dialog shows status, requested/succeeded/failed counts, and log file locations.
3. Force one known failure path (e.g., locked workbook on import or `PW_AXIS_HOME` pointing to an empty directory) and confirm the alert includes next steps and support log paths.
4. Confirm `%LOCALAPPDATA%\Pascall-Watson\Axis\Logs\axis-ui.log` and `%LOCALAPPDATA%\Pascall-Watson\Axis\Logs\axis-backend.log` share a matching `operationId`.
5. Validate rollback by closing Revit, uninstalling the current **Pascall-Watson Axis** release, installing a previously known-good `Axis.msi`, and reopening Revit.

## Limitations

### Read-Only Parameters

Some Revit parameters are read-only when controlled by Revit. Editing those cells in Excel will not update Revit. Read-only parameters are shaded gray and locked during export so they are easy to distinguish.

### Import Constraints

Import only supports workbooks exported in bidirectional mode by Axis, so not all schedules are importable. Only existing exported rows and columns are recognised on import; adding rows or columns will be ignored, though filling previously empty cells within exported rows/columns is supported.
