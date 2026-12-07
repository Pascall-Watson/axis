# Axis

## C# Backend & Per-Machine Installer (Revit 2024-2027)

This repository (`Pascall-Watson/axis`) is the canonical home for the Axis C# backend (`ExcelExporterImporter`), its versioned CLR interop contract (`InteropContractVersion = "1.0"`), and the per-machine `Axis.msi` installer. The Axis pyRevit UI (`data.panel`) lives in `Pascall-Watson/spectrum`.

Key repository components:

- C# backend & CLR interop facade: `ExcelExporterImporter/` (`ExcelExporterImporter.2024`–`2027.csproj`)
- Hoisted default settings: `Defaults/ParametersSettings.xml`
- Build, decoupled staging & MSI script: `scripts/Build-PyRevitHybrid.ps1`
- Per-machine WiX v4 MSI project: `installer/AxisMsi/Axis.wixproj`

The C# backend ships as version-specific projects (`2024`, `2025`, `2026`, `2027`) and stages versioned binaries under `staging\axis\` for `Axis.msi` packaging or local `PW_AXIS_HOME` development against Spectrum's `data.panel`.

## Deployment & Path Standardisation

Axis follows the Pascall-Watson Toolset Deployment & Path Baseline Specification (v1.0):

- **Per-machine binaries & defaults (read-only for users):** `C:\Program Files\Pascall-Watson\Axis\`
  - `manifest.json` (`"schemaVersion": "1.0"`, `"interopContractVersion": "1.0"`)
  - `Defaults\ParametersSettings.xml` (single hoisted default, not duplicated per Revit version)
  - `Bin\Revit2024\` .. `Bin\Revit2027\`
- **Discovery registry (64-bit):** `HKLM\SOFTWARE\Pascall-Watson\Axis` (`InstallPath`, `Version`, `BuildId`)
- **Spectrum Python loader discovery order (`Pascall-Watson/spectrum`):**
  1. `PW_AXIS_HOME` environment variable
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
  - `axis-ui.log` (Python UI, `5 MB × 5` rolling, `yyyy-MM-dd HH:mm:ss.fff [LEVEL] [Axis.UI] ...`)
  - `axis-backend.log` (C# backend, `5 MB × 10` rolling, `yyyy-MM-dd HH:mm:ss.fff [LEVEL] [Axis.Backend] ...`)

Both logs retain searchable `key="value"` fields (`operationId`, `event`, `document`, file paths) for support triage.

See `docs/OPERATIONS.md` for pilot rollout, rollback, troubleshooting, log collection, and regression checks.

---

## Sprint 2: C# Backend Facade (interop boundary)

Sprint 2 adds a clean, WPF-free backend API in
`ExcelExporterImporter/Interop/ExcelExporterImporterInterop.cs`.
Python scripts can call these methods directly via `pythonnet` / `clr.AddReference`
without needing window handles, dialog types, or any WPF assembly.

### Public types (`ExcelExporterImporter.Interop` namespace)

| Type | Purpose |
| --- | --- |
| `ScheduleInfo` | Describes a schedule returned by `GetExportableSchedules` |
| `ImportWorkbookItem` | One worksheet in an import workbook (importable or read-only) |
| `ImportWorkbookInspection` | Result of `InspectImportWorkbook` |
| `ExportSchedulesRequest` | Input for `ExecuteExportSchedules` |
| `ImportRequest` | Input for `ExecuteImport` |
| `OperationResult` | Result returned by all Execute* methods |
| `ProgressInfo` | Progress notification passed to the `onProgress` callback |

### Service methods & contract version on `ExcelExporterImporterInterop`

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

### Calling the backend from Python (example)

```python
import clr
clr.AddReference("ExcelExporterImporter")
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

---

### Build, stage, and package MSI

Target frameworks are aligned with pyRevit 7:

- Revit 2024: `net48`
- Revit 2025 / 2026: `net8.0-windows`
- Revit 2027: `net10.0-windows`

```powershell
# Decoupled staging (default; outputs staging\axis\ with Bin\Revit2024-2027\, Defaults\ParametersSettings.xml, manifest.json):
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release

# Decoupled staging + per-machine WiX v4 MSI (installer\AxisMsi\bin\x64\Release\Axis.msi):
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -Version 1.0.0.0 -BuildMsi
```

If your dependency binaries are in a custom location:

```powershell
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -DependenciesRootBase "D:\RevitDependencies"
```

What the staging script does:

1. Builds the version-specific project (`ExcelExporterImporter.<version>.csproj`) for each requested Revit version.
2. Uses `RevitAPI.dll` from the repo `dependencies/<version>` folder.
3. Does not generate or deploy `.addin` manifests.
4. Hoists `Defaults\ParametersSettings.xml` once instead of duplicating it per Revit year.
5. Stages `Bin/Revit20xx`, `Defaults/ParametersSettings.xml`, and `manifest.json` under `staging/axis` (default `-StageTarget Decoupled`), and optionally builds the per-machine `Axis.msi` writing `HKLM\SOFTWARE\Pascall-Watson\Axis`.

To stage only one supported Revit version:

```powershell
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -RevitVersions 2024
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -RevitVersions 2025
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -RevitVersions 2026
./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -RevitVersions 2027
```

### Production-safe baseline workflow

Use this sequence when validating a decoupled Axis backend build against Spectrum's `data.panel`.

1. Run the staging script from PowerShell (`./scripts/Build-PyRevitHybrid.ps1 -Configuration Release`, adding `-Version <x.y.z.w> -BuildMsi` when packaging `Axis.msi`).
2. Confirm the staged payload exists for each target version:
    - `staging/axis/manifest.json`
    - `staging/axis/Defaults/ParametersSettings.xml`
    - `staging/axis/Bin/Revit2024/ExcelExporterImporter.2024.dll`
    - `staging/axis/Bin/Revit2025/ExcelExporterImporter.2025.dll`
    - `staging/axis/Bin/Revit2026/ExcelExporterImporter.2026.dll`
    - `staging/axis/Bin/Revit2027/ExcelExporterImporter.2027.dll`
3. For production validation, install `Axis.msi` (per-machine under `C:\Program Files\Pascall-Watson\Axis\`); for local developer testing, point `PW_AXIS_HOME` to `staging\axis`.
4. Open Revit 2024, Revit 2025, Revit 2026, or Revit 2027 with Spectrum loaded and launch Axis from Spectrum's `data.panel`.
5. Confirm the workflow opens and you can choose Export Schedules or Import Workbook.

### Rollback

If a backend release needs to be rolled back:

1. Close Revit.
2. Uninstall the current **Pascall-Watson Axis** release (required because `Axis.msi` sets `AllowDowngrades="no"` and blocks installing an older version over a newer one), then install the previous known-good `Axis.msi` (or in local development, repoint `PW_AXIS_HOME` to a known-good `staging\axis` payload or unset `PW_AXIS_HOME` to fall back to the installed MSI).
3. Reopen Revit and verify Spectrum's `data.panel` loads the expected backend version.

### Manual smoke tests

Run these tests in each supported version (Revit 2024, Revit 2025, Revit 2026, and Revit 2027).

1. Workflow smoke test
   - Build and stage with `./scripts/Build-PyRevitHybrid.ps1 -Configuration Release` (and install `Axis.msi` or point `PW_AXIS_HOME` at `staging\axis`).
   - Open Revit with Spectrum loaded and open a model with an active document.
   - Launch Axis from Spectrum's `data.panel` and confirm the workflow chooser appears.

2. Export schedules smoke test
   - In the workflow, choose `Export Schedules`.
   - Select at least one known-good schedule and complete export.
   - Confirm the file is created and opens in Excel.

3. Import smoke test
   - Start from a workbook created by the add-in in bidirectional mode.
   - Change one writable value only.
   - In the workflow, choose `Import Workbook` and import the updated sheet.
   - Confirm the updated value appears in Revit.

4. Failure-path smoke test
   - If assembly loading fails, confirm the alert reports the paths searched (`PW_AXIS_HOME`, `HKLM\SOFTWARE\Pascall-Watson\Axis\InstallPath`, `C:\Program Files\Pascall-Watson\Axis\Bin\Revit{version}\`) and the support log paths.

### Release regression checks

Run these checks before widening rollout beyond a pilot group:

1. Confirm Spectrum's `data.panel` Axis command opens the workflow chooser.
2. Run one successful schedule export and one successful import. Confirm the result dialog includes a status, requested/succeeded/failed counts, and log file locations.
3. Force one known failure path, such as selecting a locked workbook for import or temporarily pointing `PW_AXIS_HOME` to an empty directory. Confirm the alert includes next steps and the support log paths.
4. Check `%LOCALAPPDATA%\Pascall-Watson\Axis\Logs\axis-ui.log` and `%LOCALAPPDATA%\Pascall-Watson\Axis\Logs\axis-backend.log` for a matching `operationId` on the failed or successful workflow.
5. Validate rollback by closing Revit, uninstalling the current **Pascall-Watson Axis** release, installing a previously known-good `Axis.msi`, and reopening Revit.

## Description

Axis allows you to manage Revit schedule data outside of Revit. Export schedules to an Excel workbook, modify writable values in Excel (or other compatible spreadsheets), and import the workbook back into Revit to update the model.

## Addin limitations

### Read-only

Some Revit parameters are considered "read-only" when their value is controlled by Revit. You will not be able to modify this type of parameter even if you modify it in the Excel file because you are not authorized to write in these parameters. Read-only parameters are colored gray and locked when exported to Excel so that you can distinguish them from others.

### Import constraints

The import works only with files that have been exported in bidirectional mode using this add-in. The schedules are therefore not all importable.

Once the file has been exported, you can only modify the existing data in the fields generated during the export. Adding rows / columns will not work because they will not be recognized by Revit. However, you can fill in empty fields as long as they belong to a row / column generated by the export tool.
