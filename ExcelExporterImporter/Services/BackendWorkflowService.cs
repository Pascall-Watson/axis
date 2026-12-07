using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Threading;
using Autodesk.Revit.DB;
using ExcelExporterImporter.Common;
using ExcelExporterImporter.Common.Spreadsheet;
using ExcelExporterImporter.Configuration;
using ExcelExporterImporter.Interop;
using ExcelExporterImporter.Support;

namespace ExcelExporterImporter.Services
{
    public class DocumentInventoryService
    {
        private static bool IsExportableSchedule(ViewSchedule schedule)
        {
            return schedule != null
                   && !schedule.IsTemplate
                   && !schedule.IsTitleblockRevisionSchedule;
        }

        public IReadOnlyList<ScheduleInfo> GetExportableSchedules(Document document)
        {
            if (document == null) throw new ArgumentNullException("document");

            var result = new List<ScheduleInfo>();
            foreach (ViewSchedule schedule in new FilteredElementCollector(document).OfClass(typeof(ViewSchedule)))
            {
                if (!IsExportableSchedule(schedule))
                    continue;

                result.Add(new ScheduleInfo(
                    schedule.Id.ToString(),
                    schedule.UniqueId,
                    schedule.Name,
                    isTitleblockRevisionSchedule: false,
                    isMaterialTakeoff: schedule.Definition.IsMaterialTakeoff));
            }

            return result;
        }

        public ImportWorkbookInspection InspectImportWorkbook(Document document, string filePath)
        {
            if (document == null) throw new ArgumentNullException("document");
            if (string.IsNullOrEmpty(filePath)) throw new ArgumentNullException("filePath");

            var importableItems = new List<ImportWorkbookItem>();
            var readOnlyItems = new List<ImportWorkbookItem>();
            var isValid = false;

            var schedulesInModel = BuildScheduleLookup(document);

            using (var workbook = SpreadsheetWorkbook.OpenReadOnly(filePath))
            {
                foreach (var worksheet in workbook.Worksheets)
                {
                    var uniqueId = Convert.ToString(worksheet.GetCellValue(1, 1));

                    if (Constants.LegendUniqueId == uniqueId)
                    {
                        isValid = true;
                    }
                    else if (!string.IsNullOrEmpty(uniqueId) && schedulesInModel.ContainsKey(uniqueId))
                    {
                        isValid = true;
                        var schedule = schedulesInModel[uniqueId];
                        if (schedule.IsTitleblockRevisionSchedule || schedule.Definition.IsMaterialTakeoff)
                        {
                            readOnlyItems.Add(new ImportWorkbookItem(
                                uniqueId,
                                schedule.Name,
                                canImport: false,
                                reason: "Titleblock revision schedules and material takeoffs cannot be imported."));
                        }
                        else
                        {
                            importableItems.Add(new ImportWorkbookItem(uniqueId, schedule.Name, canImport: true));
                        }
                    }
                    else
                    {
                        readOnlyItems.Add(new ImportWorkbookItem(
                            worksheet.Name,
                            worksheet.Name,
                            canImport: false,
                            reason: "Sheet was not recognised as a known schedule."));
                    }
                }
            }

            return new ImportWorkbookInspection(isValid, importableItems, readOnlyItems);
        }

        internal Dictionary<string, ViewSchedule> BuildScheduleLookup(Document document)
        {
            var result = new Dictionary<string, ViewSchedule>();
            foreach (ViewSchedule schedule in new FilteredElementCollector(document).OfClass(typeof(ViewSchedule)))
            {
                if (!IsExportableSchedule(schedule))
                    continue;

                result[schedule.UniqueId] = schedule;
            }

            return result;
        }
    }

    public class BackendWorkflowService
    {
        private const int ImportWorksheetOverheadUnits = 10;
        private const int ScheduleImportFirstDataRow = 5;

        private readonly DocumentInventoryService inventoryService = new DocumentInventoryService();

        public ParametersSettings LoadParametersSettings()
        {
            var assemblyFolder = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            return LoadParametersSettings(assemblyFolder);
        }

        public ParametersSettings LoadParametersSettings(string assemblyFolder)
        {
            try
            {
                var resolution = ParametersSettingsResolver.Resolve(
                    assemblyFolder,
                    onWarning: SupportLog.Warn);
                return resolution.Settings;
            }
            catch (Exception exception)
            {
                SupportLog.Warn(
                    "parameters-settings-load-failed",
                    new Dictionary<string, object>
                    {
                        { "settingsFile", AxisPaths.ParametersSettingsFileName },
                        { "message", exception.Message },
                    });
                return new ParametersSettings();
            }
        }

        public int EstimateScheduleExportProgressMaximum(ExportSchedulesRequest request)
        {
            return Math.Max((request?.ScheduleUniqueIds?.Count ?? 0) * 10, 1);
        }

        public int EstimateImportProgressMaximum(ImportRequest request)
        {
            if (request == null || string.IsNullOrEmpty(request.WorkbookFilePath) || request.ItemUniqueIds == null)
                return 1;

            using (var workbook = SpreadsheetWorkbook.OpenReadOnly(request.WorkbookFilePath))
            {
                var selectedIds = new HashSet<string>(request.ItemUniqueIds);
                var worksheets = workbook.Worksheets
                    .Where(worksheet => selectedIds.Contains(Convert.ToString(worksheet.GetCellValue(1, 1))))
                    .ToList();

                var rowCounts = worksheets.Sum(GetImportWorkUnits);
                return Math.Max(worksheets.Count * ImportWorksheetOverheadUnits + rowCounts, 1);
            }
        }

        public OperationResult ExecuteExportSchedules(
            Document document,
            ExportSchedulesRequest request,
            CancellationToken cancellationToken,
            Progress progress)
        {
            if (document == null) throw new ArgumentNullException("document");
            if (request == null) throw new ArgumentNullException("request");
            if (string.IsNullOrEmpty(request.OutputFilePath))
                return Fail("OutputFilePath must be set.", request.ScheduleUniqueIds == null ? 0 : request.ScheduleUniqueIds.Count);
            if (request.ScheduleUniqueIds == null || request.ScheduleUniqueIds.Count == 0)
                return Fail("No schedules selected for export.", 0);

            EnsureParentDirectoryExists(request.OutputFilePath);

            var schedulesInModel = inventoryService.BuildScheduleLookup(document);
            var parametersSettings = LoadParametersSettings();
            var errors = new List<string>();
            var warnings = new List<string>();
            var requestedCount = request.ScheduleUniqueIds.Count;
            var succeededCount = 0;
            var skippedCount = 0;

            using (var workbook = SpreadsheetWorkbook.OpenOrCreate(request.OutputFilePath))
            {
                var worksheetNames = new HashSet<string>(
                    workbook.Worksheets.Select(worksheet => worksheet.Name),
                    StringComparer.OrdinalIgnoreCase);
                var scheduleExporter = new ScheduleExporter(cancellationToken);

                foreach (var uniqueId in request.ScheduleUniqueIds)
                {
                    if (cancellationToken.IsCancellationRequested)
                        return OperationResult.Cancelled;

                    if (!schedulesInModel.ContainsKey(uniqueId))
                    {
                        errors.Add("Schedule not found in model: " + uniqueId);
                        skippedCount++;
                        continue;
                    }

                    var schedule = schedulesInModel[uniqueId];
                    var worksheetName = SanitizeWorksheetName(schedule.Name, worksheetNames);
                    worksheetNames.Add(worksheetName);

                    Increment(progress, 5);
                    SetStatus(progress, string.Format(Resources.ExportProgressExporting, schedule.Name));

                    try
                    {
                        var worksheet = workbook.AddWorksheet(worksheetName);
                        scheduleExporter.ExportViewSchedule(document, schedule, worksheet, parametersSettings);
                        succeededCount++;
                    }
                    catch (Exception ex)
                    {
                        errors.Add("Error exporting '" + schedule.Name + "': " + ex.Message);
                        SupportLog.Error(
                            "schedule-export-item-failed",
                            ex,
                            new Dictionary<string, object>
                            {
                                { "scheduleName", schedule.Name },
                                { "scheduleUniqueId", uniqueId },
                                { "targetPath", request.OutputFilePath },
                            });
                    }

                    Increment(progress, 5);
                }

                if (!cancellationToken.IsCancellationRequested)
                {
                    var legendName = SanitizeWorksheetName(Resources.clLegend, worksheetNames);
                    worksheetNames.Add(legendName);
                    var legendWorksheet = workbook.AddWorksheet(legendName);
                    ColorLegend.Add(legendWorksheet);
                }

                workbook.Save();
            }

            return CompleteResult(requestedCount, succeededCount, skippedCount, errors, warnings);
        }

        public OperationResult ExecuteImport(
            Document document,
            ImportRequest request,
            CancellationToken cancellationToken,
            Progress progress)
        {
            if (document == null) throw new ArgumentNullException("document");
            if (request == null) throw new ArgumentNullException("request");
            if (string.IsNullOrEmpty(request.WorkbookFilePath))
                return Fail("WorkbookFilePath must be set.", request.ItemUniqueIds == null ? 0 : request.ItemUniqueIds.Count);
            if (request.ItemUniqueIds == null || request.ItemUniqueIds.Count == 0)
                return Fail("No items selected for import.", 0);

            var workbookFile = new FileInfo(request.WorkbookFilePath);
            if (!workbookFile.Exists)
                return Fail("The workbook file does not exist: " + request.WorkbookFilePath, request.ItemUniqueIds.Count);
            if (workbookFile.IsFileLocked())
                return Fail("The workbook file is locked or in use: " + request.WorkbookFilePath, request.ItemUniqueIds.Count);

            var parametersSettings = LoadParametersSettings();
            var schedulesInModel = inventoryService.BuildScheduleLookup(document);
            var requestedIds = new HashSet<string>(request.ItemUniqueIds);
            var errors = new List<string>();
            var warnings = new List<string>();
            var succeededCount = 0;
            var skippedCount = 0;

            using (var workbook = SpreadsheetWorkbook.OpenReadOnly(workbookFile.FullName))
            {
                var selectedWorksheets = workbook.Worksheets
                    .Where(worksheet => requestedIds.Contains(Convert.ToString(worksheet.GetCellValue(1, 1))))
                    .ToList();

                if (selectedWorksheets.Count == 0)
                    return Fail("None of the selected workbook items were found in the workbook.", request.ItemUniqueIds.Count);

                var discoveredIds = new HashSet<string>(selectedWorksheets.Select(worksheet => Convert.ToString(worksheet.GetCellValue(1, 1))));
                foreach (var missingId in requestedIds.Where(id => !discoveredIds.Contains(id)))
                {
                    warnings.Add("Selected workbook item was not found and was skipped: " + missingId);
                    skippedCount++;
                }

                var scheduleImporter = new ScheduleImporter(cancellationToken);

                foreach (var worksheet in selectedWorksheets)
                {
                    if (cancellationToken.IsCancellationRequested)
                        return OperationResult.Cancelled;

                    var uniqueId = Convert.ToString(worksheet.GetCellValue(1, 1));

                    if (schedulesInModel.ContainsKey(uniqueId))
                    {
                        var schedule = schedulesInModel[uniqueId];
                        Increment(progress, 5);
                        try
                        {
                            scheduleImporter.ImportViewSchedule(document, worksheet, schedule, progress, parametersSettings);
                            succeededCount++;
                        }
                        catch (Exception ex)
                        {
                            errors.Add(string.Format(Resources.Schedule2, schedule.Name, ex.Message));
                            SupportLog.Error(
                                "schedule-import-item-failed",
                                ex,
                                new Dictionary<string, object>
                                {
                                    { "scheduleName", schedule.Name },
                                    { "scheduleUniqueId", uniqueId },
                                    { "workbookPath", request.WorkbookFilePath },
                                });
                        }

                        Increment(progress, 5);
                    }
                    else
                    {
                        skippedCount++;
                        errors.Add("Unrecognised sheet in workbook: " + worksheet.Name);
                    }
                }
            }

            return CompleteResult(request.ItemUniqueIds.Count, succeededCount, skippedCount, errors, warnings);
        }

        internal Progress CreateCallbackProgress(Action<ProgressInfo> callback, int maxValue)
        {
            if (callback == null)
                return null;

            return new CallbackProgress(callback, maxValue);
        }

        private static int GetImportWorkUnits(SpreadsheetWorksheet worksheet)
        {
            if (worksheet == null || worksheet.Dimension == null)
                return 0;

            if (worksheet.Dimension.EndRow < ScheduleImportFirstDataRow)
                return 0;

            var count = 0;
            for (var rowIndex = ScheduleImportFirstDataRow; rowIndex <= worksheet.Dimension.EndRow; rowIndex++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(worksheet.GetCellValue(rowIndex, 1))))
                    count++;
            }

            return count;
        }

        private static OperationResult Fail(string message, int requestedCount)
        {
            return new OperationResult(
                false,
                new List<string> { message },
                null,
                new OperationSummary(requestedCount, 0, 1, 0));
        }

        private static OperationResult CompleteResult(
            int requestedCount,
            int succeededCount,
            int skippedCount,
            IList<string> errors,
            IList<string> warnings)
        {
            var failedCount = errors == null ? 0 : errors.Count;
            return new OperationResult(
                failedCount == 0,
                errors,
                warnings,
                new OperationSummary(requestedCount, succeededCount, failedCount, skippedCount));
        }

        private static void EnsureParentDirectoryExists(string filePath)
        {
            var directoryPath = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(directoryPath) && !Directory.Exists(directoryPath))
                Directory.CreateDirectory(directoryPath);
        }

        private static void Increment(Progress progress, int value)
        {
            if (progress == null)
                return;

            progress.Increment(value);
        }

        private static void SetStatus(Progress progress, string status)
        {
            if (progress == null)
                return;

            progress.SetStatus(status);
        }

        private static string SanitizeWorksheetName(string rawName, ISet<string> usedNames)
        {
            var safeRawName = string.IsNullOrWhiteSpace(rawName) ? "Sheet" : rawName.Trim();
            var name = Regex.Replace(safeRawName, ":|\\?|/|\\\\|\\[|\\]|\\*", " ");
            name = name.Length > 31 ? name.Substring(0, 28) + "001" : name;

            var suffixNumber = 2;
            while (usedNames.Contains(name))
            {
                var suffix = suffixNumber++.ToString().PadLeft(3, '0');
                name = name.Substring(0, Math.Min(name.Length, 28)) + suffix;
            }

            return name;
        }
    }
}