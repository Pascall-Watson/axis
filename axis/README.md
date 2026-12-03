# ExcelExporterImporter pyRevit extension

This folder contains the pyRevit extension wrapper used for the hybrid rollout.

## Commands

- `Excel Exporter Importer`: Python-owned workflow for export/import using the C# interop backend.

## Support logs

The command writes support logs under `%LOCALAPPDATA%\Pascall-Watson\Axis\Logs` (overridable via `PW_AXIS_LOG_DIR`).

- `axis-ui.log`: pyRevit command entry, workflow choice, user-facing failures (`5 MB × 5` rolling).
- `axis-backend.log`: C# interop and backend workflow events, item-level failures, startup events (`5 MB × 10` rolling).

When support is investigating an issue, ask for both files and the operation ID shown in the result dialog.

## Assembly discovery

`axis/axis.extension/lib/loader.py` locates compiled Axis binaries in order:

1. `PW_AXIS_HOME`
2. `HKLM\SOFTWARE\Pascall-Watson\Axis\InstallPath`
3. `C:\Program Files\Pascall-Watson\Axis\Bin\Revit{version}\`
4. Local developer extension fallback (`axis\axis.extension\bin\Revit{version}\`)

## Rollback shortcut

If the Python workflow blocks production work, reinstall the previous `Axis.msi` (or restore the previously staged `axis/axis.extension/bin/Revit20xx` payload in dev) and reload pyRevit.
