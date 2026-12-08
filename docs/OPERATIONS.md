# Excel Exporter Importer Operations Guide

## Scope

This guide covers decoupled backend rollout, packaging (`Axis.msi`), and support for Pascall-Watson Axis. The pyRevit UI (`data.panel`) is hosted in `Pascall-Watson/spectrum`; this repository provides the versioned C# backend (`ExcelExporterImporter`) and per-machine `Axis.msi` installer.

For automated GitHub Actions verification (`.github/workflows/ci.yml`), version tagging, WiX ICE pre-release checks, and publishing `Axis.msi` + `SHA256SUMS.txt` to GitHub Releases (`.github/workflows/release.yml`), see [docs/RELEASE.md](./RELEASE.md).

## Pilot rollout

Use a conservative rollout sequence.

1. Build, stage, and package the decoupled backend with `./scripts/Build-PyRevitHybrid.ps1 -Configuration Release -Version <x.y.z.w> -BuildMsi` (or omit `-BuildMsi` for local `staging/axis` testing).
2. Confirm the staged payload exists under `staging/axis`:
   - `staging/axis/manifest.json`
   - `staging/axis/Defaults/ParametersSettings.xml`
   - `staging/axis/Bin/Revit2024`, `staging/axis/Bin/Revit2025`, `staging/axis/Bin/Revit2026`, and `staging/axis/Bin/Revit2027`
3. Deploy `Axis.msi` to a small pilot group with known-good test models and one support contact who can collect logs (or use `PW_AXIS_HOME` pointing to `staging/axis` in developer testing).
4. Communicate rollback steps (close Revit, uninstall the current `Axis.msi`, install the previous known-good `Axis.msi`, and reopen Revit) before pilot starts.
5. Require the pilot group to report the operation ID shown in the result dialog for any failure or unexpected skip.

## Rollback

Rollback is installer-based (or environment-based in dev) and does not require code changes.

1. Close Revit.
2. Uninstall the current **Pascall-Watson Axis** release (required because `Axis.msi` sets `AllowDowngrades="no"` and blocks installing an older version over a newer one), then install the last known-good `Axis.msi` (or in local development, repoint `PW_AXIS_HOME` to a known-good `staging/axis` payload or unset `PW_AXIS_HOME` to use the installed MSI).
3. Reopen Revit and verify Spectrum's `data.panel` loads the expected backend version.
4. Keep the failed payload and support logs available for investigation until triage is complete.

## Log collection

Collect both log files from `%LOCALAPPDATA%\Pascall-Watson\Axis\Logs` (or the directory configured via `PW_AXIS_LOG_DIR`).

1. `axis-ui.log`
2. `axis-backend.log`

*(Legacy pre-standardisation logs may still exist in `%APPDATA%\Pascall-Watson\Axis\` as `python-ui.log` / `backend.log`; Axis leaves them untouched and logs a one-time notice.)*

Ask the user for:

1. Revit version.
2. Which Python workflow operation they ran (export schedules or import workbook).
3. The operation ID shown in the result dialog or error alert.
4. The workbook path or export target path involved.

The log line format is `yyyy-MM-dd HH:mm:ss.fff [LEVEL] [Component] key="value" ...`. Search for `operationId="..."` first, then review adjacent `event="..."` lines.

## Troubleshooting

### DLL not found or assembly load failure

1. Confirm Pascall-Watson Axis is installed under `C:\Program Files\Pascall-Watson\Axis\Bin\Revit20xx\` and registered in `HKLM\SOFTWARE\Pascall-Watson\Axis\InstallPath` (or for local development, run `./scripts/Build-PyRevitHybrid.ps1 -Configuration Release` and set `PW_AXIS_HOME` to `staging\axis`).
2. Confirm the matching DLL exists for the active Revit version:
   - `Bin/Revit2024/ExcelExporterImporter.2024.dll`
   - `Bin/Revit2025/ExcelExporterImporter.2025.dll`
   - `Bin/Revit2026/ExcelExporterImporter.2026.dll`
   - `Bin/Revit2027/ExcelExporterImporter.2027.dll`
3. Restart Revit (required if `PW_AXIS_HOME` was changed) or reload pyRevit.
4. If the issue persists, collect `axis-ui.log` and confirm the searched paths in the alert match the expected install or `PW_AXIS_HOME` payload.

### Import failed because workbook is locked

1. Close Excel or any other process holding the workbook open.
2. Rerun the import.
3. If the workflow still fails, collect both logs and the operation ID.

### Partial success with warnings or skipped items

1. Review the result dialog counts first.
2. Search both logs for the operation ID.
3. Check whether the skipped items were missing from the workbook, read-only by design, or absent from the active Revit model.
4. If production work is blocked, close Revit, uninstall the current **Pascall-Watson Axis** release, install the previous known-good `Axis.msi`, and reopen Revit while investigating.

## Regression checks

Run these checks for every release candidate.

1. Spectrum's `data.panel` Axis workflow opens and completes one schedule export.
2. Workflow completes one import from a workbook exported by the tool.
3. Failure alert shows support log paths when the backend DLL cannot be resolved.
4. Both `axis-ui.log` and `axis-backend.log` receive new entries under `%LOCALAPPDATA%\Pascall-Watson\Axis\Logs`.

## Automated tests and limits

Automated coverage in this repo is intentionally limited to pure support, configuration, path resolution, build/staging contract, and result-formatting logic that does not require a live Revit process or Revit API document.

What is automated:

1. Structured log message formatting and `SupportLog` path / override / rotation configuration (`ExcelExporterImporter.Tests`).
2. `ParametersSettings.xml` 4-tier lookup and machine/user JSON config persistence (`ExcelExporterImporter.Tests`).
3. Operation result metadata behavior for cancellation and support context display fields (`ExcelExporterImporter.Tests`).
4. Public CLR interop contract, `InteropContractVersion` (`"1.0"`), manifest generation, and decoupled-only build script contract (`ExcelExporterImporter.Tests/InteropContractTests.cs`).
5. Zero-dependency OOXML spreadsheet round-trip, worksheet formatting, `ColorLegend`, legacy workbook reading, and conflicting `EPPlus 7.x` coexistence regression tests (`ExcelExporterImporter.Tests/SpreadsheetRegressionTests.cs`).

*(Python UI loader, settings, and `axis-ui.log` tests live alongside the Spectrum-hosted UI in `Pascall-Watson/spectrum`.)*

What remains manual:

1. Revit document inventory and workbook inspection against live models.
2. Export and import workflows that require Revit API transactions.
3. Spectrum `data.panel` pyRevit UI interaction and dialog behavior.

This split is deliberate. It keeps the automated tests stable in CI while leaving Revit-hosted behavior in the documented manual regression pack.
