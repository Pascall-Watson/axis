using System;
using System.Collections.Generic;
using System.Threading;
using Autodesk.Revit.DB;
using ExcelExporterImporter.Services;
using ExcelExporterImporter.Support;

namespace ExcelExporterImporter.Interop
{
    public static class ExcelExporterImporterInterop
    {
        /// <summary>
        /// Semantic version (major.minor) of the public CLR interop contract consumed by
        /// external UI hosts such as Pascall-Watson Spectrum.
        /// </summary>
        public const string InteropContractVersion = "1.0";

        private static readonly DocumentInventoryService InventoryService = new DocumentInventoryService();
        private static readonly BackendWorkflowService WorkflowService = new BackendWorkflowService();

        public static string GetBackendLogFilePath()
        {
            SupportLog.EnsureConfigured();
            return SupportLog.LogFilePath;
        }

        /// <summary>
        /// Returns all schedules in <paramref name="document"/> that are candidates for
        /// export or import. Titleblock revision schedules are excluded from this list.
        /// </summary>
        public static IReadOnlyList<ScheduleInfo> GetExportableSchedules(Document document)
        {
            SupportLog.EnsureConfigured();
            return InventoryService.GetExportableSchedules(document);
        }

        /// <summary>
        /// Opens a workbook and returns which items it contains and whether each can be
        /// imported into <paramref name="document"/>. The file is opened read-only and
        /// released before this method returns.
        /// </summary>
        /// <param name="document">The Revit document that is the import target.</param>
        /// <param name="filePath">Absolute path to the .xlsx workbook.</param>
        public static ImportWorkbookInspection InspectImportWorkbook(Document document, string filePath)
        {
            SupportLog.EnsureConfigured();
            return InventoryService.InspectImportWorkbook(document, filePath);
        }

        /// <summary>
        /// Exports selected schedules to an Excel file without showing any dialog.
        /// Calls <paramref name="onProgress"/> (if not null) to report progress.
        /// The operation respects <paramref name="cancellationToken"/>.
        /// </summary>
        public static OperationResult ExecuteExportSchedules(
            Document document,
            ExportSchedulesRequest request,
            Action<ProgressInfo> onProgress,
            CancellationToken cancellationToken)
        {
            var context = SupportLog.StartOperation(
                "export-schedules",
                "pyrevit",
                document != null ? document.Title : null,
                request != null ? request.OutputFilePath : null,
                request != null && request.ScheduleUniqueIds != null ? request.ScheduleUniqueIds.Count : 0);

            try
            {
                var progress = WorkflowService.CreateCallbackProgress(
                    onProgress,
                    WorkflowService.EstimateScheduleExportProgressMaximum(request));
                var result = WorkflowService.ExecuteExportSchedules(document, request, cancellationToken, progress);
                return SupportLog.CompleteOperation(context, result);
            }
            catch (Exception exception)
            {
                return SupportLog.FailOperation(
                    context,
                    "Unexpected backend error during schedule export. Review the backend log and rerun the workflow.",
                    exception);
            }
        }

        /// <summary>
        /// Imports items from a workbook into <paramref name="document"/> without showing
        /// any dialog. Calls <paramref name="onProgress"/> (if not null) to report progress.
        /// The operation respects <paramref name="cancellationToken"/>.
        /// </summary>
        public static OperationResult ExecuteImport(
            Document document,
            ImportRequest request,
            Action<ProgressInfo> onProgress,
            CancellationToken cancellationToken)
        {
            var context = SupportLog.StartOperation(
                "import-workbook",
                "pyrevit",
                document != null ? document.Title : null,
                request != null ? request.WorkbookFilePath : null,
                request != null && request.ItemUniqueIds != null ? request.ItemUniqueIds.Count : 0);

            try
            {
                var progress = WorkflowService.CreateCallbackProgress(
                    onProgress,
                    WorkflowService.EstimateImportProgressMaximum(request));
                var result = WorkflowService.ExecuteImport(document, request, cancellationToken, progress);
                return SupportLog.CompleteOperation(context, result);
            }
            catch (Exception exception)
            {
                return SupportLog.FailOperation(
                    context,
                    "Unexpected backend error during import. Review the backend log and rerun the workflow.",
                    exception);
            }
        }
    }
}
