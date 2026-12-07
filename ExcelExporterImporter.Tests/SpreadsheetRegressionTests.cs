using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Runtime.Loader;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using ExcelExporterImporter.Common;
using ExcelExporterImporter.Common.Spreadsheet;
using Xunit;

namespace ExcelExporterImporter.Tests
{
    public class SpreadsheetRegressionTests
    {
        [Fact]
        public void BuiltBackendAssemblies_HaveZeroEPPlusOrOpenXmlSdkReferences()
        {
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var configuration = GetAssemblyMetadata("AxisBuildConfiguration");
            var targetAssemblyPath = Path.Combine(
                repoRoot,
                "ExcelExporterImporter",
                "bin",
                configuration,
                "Revit2025",
                "net8.0-windows",
                "ExcelExporterImporter.2025.dll");

            Assert.True(File.Exists(targetAssemblyPath), $"Expected compiled backend at {targetAssemblyPath}");

            // Check Revit2025 (always built as ProjectReference) plus any other built Revit years present.
            var candidates = new[]
            {
                ("2024", "net48"),
                ("2025", "net8.0-windows"),
                ("2026", "net8.0-windows"),
                ("2027", "net10.0-windows"),
            };

            var checkedCount = 0;
            foreach (var (year, tfm) in candidates)
            {
                var outputDir = Path.Combine(repoRoot, "ExcelExporterImporter", "bin", configuration, $"Revit{year}", tfm);
                var dllPath = Path.Combine(outputDir, $"ExcelExporterImporter.{year}.dll");
                if (!File.Exists(dllPath))
                    continue;

                checkedCount++;
                var epplusInOutput = Directory.GetFiles(outputDir, "*EPPlus*.dll", SearchOption.AllDirectories);
                Assert.Empty(epplusInOutput);

                var openXmlInOutput = Directory.GetFiles(outputDir, "*DocumentFormat.OpenXml*.dll", SearchOption.AllDirectories);
                Assert.Empty(openXmlInOutput);

                var paths = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var dll in Directory.GetFiles(outputDir, "*.dll"))
                    paths[Path.GetFileName(dll)] = dll;
                var revitApi = Path.Combine(repoRoot, "dependencies", year, "RevitAPI.dll");
                if (File.Exists(revitApi))
                    paths["RevitAPI.dll"] = revitApi;
                foreach (var dll in Directory.GetFiles(Path.GetDirectoryName(typeof(object).Assembly.Location), "*.dll"))
                    paths.TryAdd(Path.GetFileName(dll), dll);

                using var mlc = new MetadataLoadContext(new PathAssemblyResolver(paths.Values), typeof(object).Assembly.GetName().Name);
                var asm = mlc.LoadFromAssemblyPath(dllPath);
                var referencedNames = asm.GetReferencedAssemblies().Select(a => a.Name).ToList();

                Assert.DoesNotContain(referencedNames, n =>
                    n != null && n.StartsWith("EPPlus", StringComparison.OrdinalIgnoreCase));
                Assert.DoesNotContain(referencedNames, n =>
                    n != null && n.StartsWith("DocumentFormat.OpenXml", StringComparison.OrdinalIgnoreCase));
            }

            Assert.True(checkedCount >= 1, "Expected at least Revit2025 backend assembly to be verified.");
        }

        [Fact]
        public void PreloadedConflictingEPPlus7_DoesNotBreakCompiledBackendColorLegendFormattingOrRoundTrip()
        {
            // 1. Pre-load a conflicting EPPlus 7.6.1.0 into the process BEFORE touching the compiled Axis backend.
            //    If Autodesk AIT's real EPPlus 7.6.1.0 is installed locally, load it too; always also verify an
            //    EPPlus 7.6.1.0 assembly with an incompatible ExcelWorksheet.Dimension return type is loaded.
            EnsureConflictingEPPlus7Loaded();

            var loadedEPPlus = AppDomain.CurrentDomain.GetAssemblies()
                .Where(a => string.Equals(a.GetName().Name, "EPPlus", StringComparison.OrdinalIgnoreCase))
                .ToList();
            Assert.NotEmpty(loadedEPPlus);
            Assert.Contains(loadedEPPlus, a => a.GetName().Version >= new Version(7, 0, 0, 0));

            // 2. Load the compiled ExcelExporterImporter.2025.dll into the default load context alongside EPPlus 7.x.
            var repoRoot = GetAssemblyMetadata("AxisRepoRoot");
            var configuration = GetAssemblyMetadata("AxisBuildConfiguration");
            var outputDir = Path.Combine(repoRoot, "ExcelExporterImporter", "bin", configuration, "Revit2025", "net8.0-windows");
            var backendPath = Path.Combine(outputDir, "ExcelExporterImporter.2025.dll");
            Assert.True(File.Exists(backendPath), $"Built backend not found at {backendPath}");

            Assembly ResolveFromOutput(AssemblyLoadContext ctx, AssemblyName name)
            {
                var candidate = Path.Combine(outputDir, name.Name + ".dll");
                return File.Exists(candidate) ? ctx.LoadFromAssemblyPath(candidate) : null;
            }

            AssemblyLoadContext.Default.Resolving += ResolveFromOutput;
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_epplus7_coexist_{Guid.NewGuid():N}.xlsx");
            try
            {
                var backendAsm = AssemblyLoadContext.Default.LoadFromAssemblyPath(backendPath);

                var workbookType = backendAsm.GetType("ExcelExporterImporter.Common.Spreadsheet.SpreadsheetWorkbook", throwOnError: true);
                var worksheetType = backendAsm.GetType("ExcelExporterImporter.Common.Spreadsheet.SpreadsheetWorksheet", throwOnError: true);
                var colorLegendType = backendAsm.GetType("ExcelExporterImporter.Common.ColorLegend", throwOnError: true);
                var formattingType = backendAsm.GetType("ExcelExporterImporter.Common.WorksheetFormatting", throwOnError: true);
                var extType = backendAsm.GetType("ExcelExporterImporter.Common.WorksheetExtensions", throwOnError: true);

                var openOrCreate = workbookType.GetMethod("OpenOrCreate", BindingFlags.Public | BindingFlags.Static);
                var openReadOnly = workbookType.GetMethod("OpenReadOnly", BindingFlags.Public | BindingFlags.Static, null, new[] { typeof(string) }, null);
                var addWorksheet = workbookType.GetMethod("AddWorksheet", BindingFlags.Public | BindingFlags.Instance);
                var save = workbookType.GetMethod("Save", BindingFlags.Public | BindingFlags.Instance);

                // Create workbook via compiled backend: schedule sheet + ColorLegend sheet
                using (var wb = (IDisposable)openOrCreate.Invoke(null, new object[] { tempXlsx }))
                {
                    var scheduleWs = addWorksheet.Invoke(wb, new object[] { "Door Schedule" });
                    var dt = new DataTable();
                    dt.Columns.Add("ID", typeof(string));
                    dt.Columns.Add("FamilyAndType", typeof(string));
                    dt.Columns.Add("Mark", typeof(string));
                    dt.Columns.Add("Area", typeof(double));
                    dt.Rows.Add("elem-uid-1", "Single-Flush: 900x2100", "D-01", 1.89);
                    dt.Rows.Add("elem-uid-2", "Single-Flush: 900x2100", "D-02", 2.10);

                    worksheetType.GetMethod("LoadFromDataTable").Invoke(scheduleWs, new object[] { dt, true });
                    worksheetType.GetMethod("InsertRow").Invoke(scheduleWs, new object[] { 1, 1 });
                    worksheetType.GetMethod("SetCellValue").Invoke(scheduleWs, new object[] { 1, 1, "schedule-guid-123" });

                    // Exercise the exact formatting helpers that previously threw MissingMethodException under EPPlus 7.x
                    formattingType.GetMethod("FormatingTable").Invoke(null, new[] { scheduleWs });
                    formattingType.GetMethod("LockColumn").Invoke(null, new object[] { scheduleWs, 4 });
                    formattingType.GetMethod("FormattingColElementType").Invoke(null, new object[] { scheduleWs, 3 });
                    formattingType.GetMethod("UnlockCell").Invoke(null, new object[] { scheduleWs, 4, 3 });

                    worksheetType.GetMethod("InsertRow").Invoke(scheduleWs, new object[] { 3, 2 });
                    worksheetType.GetMethod("SetCellValue").Invoke(scheduleWs, new object[] { 3, 3, "Door Mark" });
                    worksheetType.GetMethod("SetCellValue").Invoke(scheduleWs, new object[] { 3, 4, "Area" });
                    worksheetType.GetMethod("SetCellValue").Invoke(scheduleWs, new object[] { 4, 3, "Text" });
                    worksheetType.GetMethod("SetCellValue").Invoke(scheduleWs, new object[] { 4, 4, "Area" });

                    formattingType.GetMethod("FormattingTheHeader").Invoke(null, new object[] { scheduleWs, 3 });
                    formattingType.GetMethod("LockRow").Invoke(null, new object[] { scheduleWs, 4 });
                    formattingType.GetMethod("FormattingTheHeaderTypeField").Invoke(null, new object[] { scheduleWs, 4 });
                    formattingType.GetMethod("LockRow").Invoke(null, new object[] { scheduleWs, 2 });
                    formattingType.GetMethod("FreezeRow").Invoke(null, new object[] { scheduleWs, 5 });
                    extType.GetMethod("ApplyDefaultProtection").Invoke(null, new[] { scheduleWs });
                    formattingType.GetMethod("AutoFitAllCol").Invoke(null, new[] { scheduleWs });

                    var legendWs = addWorksheet.Invoke(wb, new object[] { "Legend" });
                    colorLegendType.GetMethod("Add").Invoke(null, new[] { legendWs });

                    save.Invoke(wb, null);
                }

                Assert.True(File.Exists(tempXlsx));

                // Re-open via compiled backend and confirm full round-trip integrity
                using (var wbRead = (IDisposable)openReadOnly.Invoke(null, new object[] { tempXlsx }))
                {
                    var sheets = ((System.Collections.IEnumerable)workbookType.GetProperty("Worksheets").GetValue(wbRead))
                        .Cast<object>()
                        .ToList();
                    Assert.Equal(2, sheets.Count);

                    var getCellValue = worksheetType.GetMethod("GetCellValue", new[] { typeof(int), typeof(int) });
                    Assert.Equal("schedule-guid-123", getCellValue.Invoke(sheets[0], new object[] { 1, 1 }));
                    Assert.Equal("Mark", getCellValue.Invoke(sheets[0], new object[] { 2, 3 }));
                    Assert.Equal("Door Mark", getCellValue.Invoke(sheets[0], new object[] { 3, 3 }));
                    Assert.Equal("elem-uid-1", getCellValue.Invoke(sheets[0], new object[] { 5, 1 }));
                    Assert.Equal("D-01", getCellValue.Invoke(sheets[0], new object[] { 5, 3 }));
                    Assert.Equal(1.89, (double)getCellValue.Invoke(sheets[0], new object[] { 5, 4 }), 6);

                    Assert.Equal(Constants.LegendUniqueId, getCellValue.Invoke(sheets[1], new object[] { 1, 1 }));
                }
            }
            finally
            {
                AssemblyLoadContext.Default.Resolving -= ResolveFromOutput;
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        [Fact]
        public void ScheduleWorksheet_RoundTripPreservesMetadataFormulasProtectionOutlinesAndSchemaOrder()
        {
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_roundtrip_{Guid.NewGuid():N}.xlsx");
            try
            {
                using (var wb = SpreadsheetWorkbook.OpenOrCreate(tempXlsx))
                {
                    var ws = wb.AddWorksheet("Wall Schedule");
                    var dt = new DataTable();
                    dt.Columns.Add("ID", typeof(string));
                    dt.Columns.Add("FamilyAndType", typeof(string));
                    dt.Columns.Add("Comments", typeof(string));
                    dt.Columns.Add("Area", typeof(double));
                    dt.Columns.Add("TypeMark", typeof(string));

                    dt.Rows.Add("uid-1", "Basic Wall: Generic 200", "North", 12.5, "W1");
                    dt.Rows.Add("uid-2", "Basic Wall: Generic 200", "South", 8.25, "W1");

                    ws.LoadFromDataTable(dt, true);
                    ws.InsertRow(1, 1);
                    ws.SetCellValue(1, 1, "sched-uid-001");
                    ws.Row(1).Hidden = true;
                    ws.Column(1).Hidden = true;
                    ws.Column(2).Hidden = true;

                    // Column formatting + ElementType formula + number format
                    ws.Column(4).ApplyStyle(s => s.NumberFormat = "0.00 \"m²\"");
                    ws.Column(3).ApplyStyle(s => s.Locked = false);
                    ws.Column(5).ApplyStyle(s =>
                    {
                        s.Locked = true;
                        s.FillPattern = SpreadsheetFillPattern.Solid;
                        s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.ColElementType);
                    });
                    ws.SetCellFormula(3, 5, "=E4");
                    ws.Cell(4, 5).Style.Locked = false;

                    // Outline + subtotal + total
                    ws.Row(3).OutlineLevel = 1;
                    ws.Row(3).Collapsed = true;
                    ws.Row(4).OutlineLevel = 1;
                    ws.Row(4).Collapsed = true;

                    ws.InsertRow(5, 1);
                    ws.SetCellFormula(5, 4, "=SUBTOTAL(9,D3:D4)");

                    // Insert custom header + type rows at row 3 (pushes rows 3..5 -> 5..7)
                    ws.InsertRow(3, 2);
                    ws.SetCellValue(3, 3, "Wall Comments");
                    ws.SetCellValue(4, 3, "Text");
                    ws.Row(2).Hidden = true;
                    ws.FreezePanes(5, 1);
                    ws.OutlineApplyStyle = true;
                    ws.ApplyDefaultProtection();
                    ws.MergeCells(9, 2, 9, 5);
                    ws.SetCellValue(9, 2, "Formula warning banner");
                    ws.Row(9).Height *= 2;
                    ws.Column(3).AutoFit();

                    wb.Save();
                }

                // Verify OOXML XML structure directly
                using (var zip = ZipFile.OpenRead(tempXlsx))
                {
                    var stylesDoc = ReadZipXml(zip, "xl/styles.xml");
                    var fills = stylesDoc.Root.Elements().First(e => e.Name.LocalName == "fills").Elements().ToList();
                    Assert.True(fills.Count >= 2);
                    Assert.Equal("none", (string)fills[0].Elements().First().Attribute("patternType"));
                    Assert.Equal("gray125", (string)fills[1].Elements().First().Attribute("patternType"));

                    var sheetDoc = ReadZipXml(zip, "xl/worksheets/sheet1.xml");
                    var childNames = sheetDoc.Root.Elements().Select(e => e.Name.LocalName).ToList();
                    Assert.True(childNames.IndexOf("sheetData") < childNames.IndexOf("sheetProtection"));
                    Assert.True(childNames.IndexOf("sheetProtection") < childNames.IndexOf("mergeCells"));
                    Assert.True(childNames.IndexOf("sheetViews") < childNames.IndexOf("cols"));
                    Assert.True(childNames.IndexOf("cols") < childNames.IndexOf("sheetData"));

                    var prot = sheetDoc.Root.Elements().First(e => e.Name.LocalName == "sheetProtection");
                    Assert.Equal("1", (string)prot.Attribute("sheet"));
                    Assert.Equal("0", (string)prot.Attribute("formatCells"));
                    Assert.Equal("0", (string)prot.Attribute("sort"));
                    Assert.Equal("0", (string)prot.Attribute("autoFilter"));
                    Assert.Equal("1", (string)prot.Attribute("objects"));
                    Assert.Equal("1", (string)prot.Attribute("scenarios"));

                    // Formulas written without leading '=' per ECMA-376
                    var formulas = sheetDoc.Descendants().Where(e => e.Name.LocalName == "f").Select(e => e.Value).ToList();
                    Assert.Contains("E6", formulas);
                    Assert.Contains("SUBTOTAL(9,D5:D6)", formulas);
                }

                // Re-open with reader and verify full fidelity
                using (var wbRead = SpreadsheetWorkbook.OpenReadOnly(tempXlsx))
                {
                    var ws = Assert.Single(wbRead.Worksheets);
                    Assert.Equal("Wall Schedule", ws.Name);
                    Assert.Equal("sched-uid-001", ws.GetCellValue(1, 1));
                    Assert.True(ws.Row(1).Hidden);
                    Assert.True(ws.Row(2).Hidden);
                    Assert.True(ws.Column(1).Hidden);
                    Assert.True(ws.Column(2).Hidden);
                    Assert.Equal("Comments", ws.GetCellValue(2, 3));
                    Assert.Equal("Wall Comments", ws.GetCellValue(3, 3));
                    Assert.Equal("Text", ws.GetCellValue(4, 3));
                    Assert.Equal("uid-1", ws.GetCellValue(5, 1));
                    Assert.Equal("North", ws.GetCellValue(5, 3));
                    Assert.Equal(12.5, (double)ws.GetCellValue(5, 4), 6);
                    Assert.Equal("=E6", ws.GetCellFormula(5, 5));
                    Assert.Equal("=SUBTOTAL(9,D5:D6)", ws.GetCellFormula(7, 4));
                    Assert.Equal("0.00 \"m²\"", ws.Cell(5, 4).Style.NumberFormat);
                    Assert.False(ws.Cell(5, 3).Style.Locked);
                    Assert.True(ws.Cell(5, 5).Style.Locked);
                    Assert.False(ws.Cell(6, 5).Style.Locked);
                    Assert.Equal(5, ws.FreezeRow);
                    Assert.True(ws.OutlineApplyStyle);
                    Assert.Equal(1, ws.Row(5).OutlineLevel);
                    Assert.True(ws.Row(5).Collapsed);
                    Assert.True(ws.Protection.IsProtected);
                    Assert.True(ws.Protection.AllowFormatCells);
                    Assert.True(ws.Protection.AllowSort);
                    Assert.True(ws.Protection.AllowAutoFilter);
                    Assert.False(ws.Protection.AllowInsertRows);
                    Assert.False(ws.Protection.AllowDeleteRows);
                    Assert.False(ws.Protection.AllowEditObject);
                    Assert.Contains(ws.MergedCells, m => m.Address == "B9:E9");
                    Assert.Equal(30.0, ws.Row(9).Height, 2);
                }
            }
            finally
            {
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        [Fact]
        public void OpenOrCreate_AppendsToExistingWorkbookWithoutLosingExistingSheets()
        {
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_append_{Guid.NewGuid():N}.xlsx");
            try
            {
                using (var wb = SpreadsheetWorkbook.OpenOrCreate(tempXlsx))
                {
                    var s1 = wb.AddWorksheet("Existing");
                    s1.SetCellValue(1, 1, "existing-uid");
                    s1.SetCellValue(5, 3, "KeepMe");
                    wb.Save();
                }

                using (var wb = SpreadsheetWorkbook.OpenOrCreate(tempXlsx))
                {
                    var s2 = wb.AddWorksheet("Added");
                    s2.SetCellValue(1, 1, "added-uid");
                    s2.SetCellValue(5, 3, 42.5);
                    wb.Save();
                }

                using (var wbRead = SpreadsheetWorkbook.OpenReadOnly(tempXlsx))
                {
                    Assert.Equal(2, wbRead.Worksheets.Count);
                    Assert.Equal("existing-uid", wbRead.Worksheets[0].GetCellValue(1, 1));
                    Assert.Equal("KeepMe", wbRead.Worksheets[0].GetCellValue(5, 3));
                    Assert.Equal("added-uid", wbRead.Worksheets[1].GetCellValue(1, 1));
                    Assert.Equal(42.5, (double)wbRead.Worksheets[1].GetCellValue(5, 3), 6);
                }
            }
            finally
            {
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        [Fact]
        public void Reader_SupportsLegacyEPPlusAndExcelEditedWorkbookQuirks()
        {
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_legacy_epplus_{Guid.NewGuid():N}.xlsx");
            try
            {
                // Construct an authentic legacy EPPlus/Excel-edited .xlsx with:
                // - leading slash targets in workbook.xml.rels (/xl/worksheets/sheet1.xml)
                // - rich-text sharedStrings (<si><r><t>...</t></r></si>)
                // - inlineStr, boolean, numeric, cached string formula result, and EPPlus <f>=C6</f>
                using (var fs = File.Create(tempXlsx))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    WriteTextEntry(zip, "[Content_Types].xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                        "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>" +
                        "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                        "<Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                        "</Types>");

                    WriteTextEntry(zip, "_rels/.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"/xl/workbook.xml\"/>" +
                        "</Relationships>");

                    WriteTextEntry(zip, "xl/workbook.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<sheets>" +
                        "<sheet name=\"Rooms\" sheetId=\"1\" r:id=\"rId1\"/>" +
                        "<sheet name=\"Legend\" sheetId=\"2\" r:id=\"rId2\"/>" +
                        "</sheets>" +
                        "</workbook>");

                    WriteTextEntry(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"/xl/worksheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>" +
                        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>" +
                        "</Relationships>");

                    WriteTextEntry(zip, "xl/sharedStrings.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"4\" uniqueCount=\"4\">" +
                        "<si><t>legacy-schedule-guid</t></si>" +
                        "<si><r><t>Room </t></r><r><t xml:space=\"preserve\">Name</t></r></si>" +
                        "<si><t>elem-100</t></si>" +
                        $"<si><t>{Constants.LegendUniqueId}</t></si>" +
                        "</sst>");

                    WriteTextEntry(zip, "xl/worksheets/sheet1.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<sheetData>" +
                        "<row r=\"1\" hidden=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>" +
                        "<row r=\"2\" hidden=\"1\"><c r=\"C2\" t=\"s\"><v>1</v></c><c r=\"D2\" t=\"inlineStr\"><is><t>IsOccupied</t></is></c><c r=\"E2\" t=\"inlineStr\"><is><t>Area</t></is></c></row>" +
                        "<row r=\"5\"><c r=\"A5\" t=\"s\"><v>2</v></c><c r=\"C5\" t=\"str\"><f>=C6</f><v>Conference</v></c><c r=\"D5\" t=\"b\"><v>1</v></c><c r=\"E5\"><v>34.75</v></c></row>" +
                        "</sheetData>" +
                        "</worksheet>");

                    WriteTextEntry(zip, "xl/worksheets/sheet2.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<sheetData>" +
                        "<row r=\"1\" hidden=\"1\"><c r=\"A1\" t=\"s\"><v>3</v></c></row>" +
                        "</sheetData>" +
                        "</worksheet>");
                }

                using (var wb = SpreadsheetWorkbook.OpenReadOnly(tempXlsx))
                {
                    Assert.Equal(2, wb.Worksheets.Count);
                    var rooms = wb.Worksheets[0];
                    Assert.Equal("Rooms", rooms.Name);
                    Assert.Equal("legacy-schedule-guid", rooms.GetCellValue(1, 1));
                    Assert.Equal("Room Name", rooms.GetCellValue(2, 3));
                    Assert.Equal("IsOccupied", rooms.GetCellValue(2, 4));
                    Assert.Equal("Area", rooms.GetCellValue(2, 5));
                    Assert.Equal("elem-100", rooms.GetCellValue(5, 1));
                    Assert.Equal("Conference", rooms.GetCellValue(5, 3));
                    Assert.Equal("=C6", rooms.GetCellFormula(5, 3));
                    Assert.Equal(true, rooms.GetCellValue(5, 4));
                    Assert.Equal(34.75, (double)rooms.GetCellValue(5, 5), 6);

                    var legend = wb.Worksheets[1];
                    Assert.Equal(Constants.LegendUniqueId, legend.GetCellValue(1, 1));
                }
            }
            finally
            {
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        [Fact]
        public void AddressAndFormulaRowShift_HandleEdgeCasesCorrectly()
        {
            Assert.Equal("A", SpreadsheetAddress.ColumnIndexToLetters(1));
            Assert.Equal("Z", SpreadsheetAddress.ColumnIndexToLetters(26));
            Assert.Equal("AA", SpreadsheetAddress.ColumnIndexToLetters(27));
            Assert.Equal("ZZ", SpreadsheetAddress.ColumnIndexToLetters(702));
            Assert.Equal("AAA", SpreadsheetAddress.ColumnIndexToLetters(703));

            Assert.Equal(1, SpreadsheetAddress.ColumnLettersToIndex("A"));
            Assert.Equal(27, SpreadsheetAddress.ColumnLettersToIndex("AA"));
            Assert.Equal(703, SpreadsheetAddress.ColumnLettersToIndex("AAA"));

            // Shifts references at or below insertAtRow, preserves earlier rows, skips strings, sheet names, and function names
            Assert.Equal("=SUBTOTAL(9,C5:C12)", SpreadsheetAddress.ShiftFormulaRows("=SUBTOTAL(9,C3:C10)", 3, 2));
            Assert.Equal("=$C$7+B2+LOG10(D5)", SpreadsheetAddress.ShiftFormulaRows("=$C$5+B2+LOG10(D3)", 3, 2));
            Assert.Equal("=IF(C5=\"C3\",C5,\"A10\")", SpreadsheetAddress.ShiftFormulaRows("=IF(C3=\"C3\",C3,\"A10\")", 3, 2));
            Assert.Equal("=S1!A5+S3!B2", SpreadsheetAddress.ShiftFormulaRows("=S1!A3+S3!B2", 3, 2));

            // Shared-formula relative reference offset preserves absolute anchors and sheet names
            Assert.Equal("=A4+$B$1+C$2+$D4+S1!E4", SpreadsheetAddress.OffsetFormulaReferences("=A2+$B$1+C$2+$D2+S1!E2", 2, 0));
            Assert.Equal("=C3+$B$1+E$2+$D3", SpreadsheetAddress.OffsetFormulaReferences("=A2+$B$1+C$2+$D2", 1, 2));
        }

        [Fact]
        public void UnicodeSurrogatesAndSpreadsheetEscapes_RoundTripAccuratelyAcrossStringTypes()
        {
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_unicode_escapes_{Guid.NewGuid():N}.xlsx");
            try
            {
                const string emojiAndCjk = "Door 🚪 𠮷 😀";
                const string literalEscape = "Part_x0041_";
                const string nestedLiteralEscape = "_x005F_x0041_";
                const string multilineCrLf = "Line1\r\nLine2";
                var withUnpairedSurrogate = "A" + '\uD83D' + "B";

                using (var wb = SpreadsheetWorkbook.OpenOrCreate(tempXlsx))
                {
                    var ws = wb.AddWorksheet("🚪 𠮷");
                    ws.SetCellValue(1, 1, emojiAndCjk);
                    ws.SetCellValue(2, 1, literalEscape);
                    ws.SetCellValue(3, 1, nestedLiteralEscape);
                    ws.SetCellValue(4, 1, multilineCrLf);
                    ws.SetCellValue(5, 1, withUnpairedSurrogate);

                    // Cached formula string results (t="str") must also preserve surrogates and escape _xHHHH_
                    ws.SetCellFormula(6, 1, "=A2");
                    ws.SetCellValue(6, 1, literalEscape);
                    ws.SetCellFormula(7, 1, "=A1");
                    ws.SetCellValue(7, 1, emojiAndCjk);
                    ws.SetCellFormula(8, 1, "=A4");
                    ws.SetCellValue(8, 1, multilineCrLf);

                    wb.Save();
                }

                // Verify raw XML escapes literal _x0041_ so Excel will not decode it as 'A'
                using (var zip = ZipFile.OpenRead(tempXlsx))
                {
                    var ssDoc = ReadZipXml(zip, "xl/sharedStrings.xml");
                    var rawSharedStrings = ssDoc.Descendants().Where(e => e.Name.LocalName == "t").Select(e => e.Value).ToList();
                    Assert.Contains(emojiAndCjk, rawSharedStrings);
                    Assert.Contains("Part_x005F_x0041_", rawSharedStrings);
                    Assert.Contains("_x005F_x005F_x005F_x0041_", rawSharedStrings);
                    Assert.Contains("Line1_x000D_\nLine2", rawSharedStrings);

                    var sheetDoc = ReadZipXml(zip, "xl/worksheets/sheet1.xml");
                    var cachedValues = sheetDoc.Descendants()
                        .Where(e => e.Name.LocalName == "c" && (string)e.Attribute("t") == "str")
                        .Select(e => e.Elements().First(c => c.Name.LocalName == "v").Value)
                        .ToList();
                    Assert.Contains("Part_x005F_x0041_", cachedValues);
                    Assert.Contains(emojiAndCjk, cachedValues);
                    Assert.Contains("Line1_x000D_\nLine2", cachedValues);
                }

                using (var wbRead = SpreadsheetWorkbook.OpenReadOnly(tempXlsx))
                {
                    var ws = Assert.Single(wbRead.Worksheets);
                    Assert.Equal("🚪 𠮷", ws.Name);
                    Assert.Equal(emojiAndCjk, ws.GetCellValue(1, 1));
                    Assert.Equal(literalEscape, ws.GetCellValue(2, 1));
                    Assert.Equal(nestedLiteralEscape, ws.GetCellValue(3, 1));
                    Assert.Equal(multilineCrLf, ws.GetCellValue(4, 1));
                    Assert.Equal("AB", ws.GetCellValue(5, 1));
                    Assert.Equal(literalEscape, ws.GetCellValue(6, 1));
                    Assert.Equal(emojiAndCjk, ws.GetCellValue(7, 1));
                    Assert.Equal(multilineCrLf, ws.GetCellValue(8, 1));
                }
            }
            finally
            {
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        [Fact]
        public void Reader_ExcludesPhoneticRunsDecodesEscapesResolvesSharedFormulasBuiltInFormatsDatesAndDefaultCellStyle()
        {
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_ooxml_fidelity_{Guid.NewGuid():N}.xlsx");
            try
            {
                using (var fs = File.Create(tempXlsx))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    WriteTextEntry(zip, "[Content_Types].xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                        "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                        "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>" +
                        "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                        "</Types>");

                    WriteTextEntry(zip, "_rels/.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                        "</Relationships>");

                    WriteTextEntry(zip, "xl/workbook.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                        "</workbook>");

                    WriteTextEntry(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>" +
                        "</Relationships>");

                    // styles:
                    // xf 0: default (locked=true)
                    // xf 1: unlocked
                    // xf 2: built-in numFmtId=10 (0.00%)
                    // xf 3: built-in numFmtId=14 (date)
                    // xf 4: custom unit format 0.00 "m²" (must stay numeric, NOT DateTime)
                    WriteTextEntry(zip, "xl/styles.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"0.00 &quot;m²&quot;\"/></numFmts>" +
                        "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                        "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                        "<cellXfs count=\"5\">" +
                        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyProtection=\"1\"><protection locked=\"0\"/></xf>" +
                        "<xf numFmtId=\"10\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                        "<xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                        "<xf numFmtId=\"164\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                        "</cellXfs>" +
                        "</styleSheet>");

                    WriteTextEntry(zip, "xl/sharedStrings.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"2\" uniqueCount=\"2\">" +
                        "<si><t>東京</t><rPh sb=\"0\" eb=\"2\"><t>トウキョウ</t></rPh><phoneticPr fontId=\"0\"/></si>" +
                        "<si><t>Line1_x000D_\nLine2 _x005F_x0041_</t></si>" +
                        "</sst>");

                    WriteTextEntry(zip, "xl/worksheets/sheet1.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<cols><col min=\"1\" max=\"1\" width=\"12\" style=\"1\"/></cols>" +
                        "<sheetData>" +
                        "<row r=\"1\" collapsed=\"1\">" +
                        "<c r=\"A1\" t=\"s\"><v>0</v></c>" +
                        "<c r=\"B1\" t=\"s\"><v>1</v></c>" +
                        "<c r=\"C1\" t=\"inlineStr\"><is><t>大阪</t><rPh sb=\"0\" eb=\"2\"><t>オオサカ</t></rPh></is></c>" +
                        "<c r=\"D1\" t=\"inlineStr\"><is><t>A_x000D_B</t></is></c>" +
                        "</row>" +
                        "<row r=\"2\">" +
                        "<c r=\"A2\" s=\"2\"><v>0.25</v></c>" +
                        "<c r=\"B2\" s=\"3\"><v>45000</v></c>" +
                        "<c r=\"C2\" s=\"4\"><v>12.5</v></c>" +
                        "<c r=\"D2\" t=\"str\"><f t=\"shared\" ref=\"D2:D3\" si=\"0\">A2+$B$1</f><v>R_x000D_1</v></c>" +
                        "<c r=\"E2\" t=\"e\"><v>#REF!</v></c>" +
                        "</row>" +
                        "<row r=\"3\">" +
                        "<c r=\"D3\"><f t=\"shared\" si=\"0\"/><v>42</v></c>" +
                        "</row>" +
                        "</sheetData>" +
                        "</worksheet>");
                }

                using (var wb = SpreadsheetWorkbook.OpenReadOnly(tempXlsx))
                {
                    var ws = Assert.Single(wb.Worksheets);

                    // Phonetic runs excluded from both sharedStrings and inlineStr
                    Assert.Equal("東京", ws.GetCellValue(1, 1));
                    Assert.Equal("大阪", ws.GetCellValue(1, 3));

                    // Single-pass SpreadsheetML _xHHHH_ decoding for sharedStrings, inlineStr, and cached t="str"
                    Assert.Equal("Line1\r\nLine2 _x0041_", ws.GetCellValue(1, 2));
                    Assert.Equal("A\rB", ws.GetCellValue(1, 4));
                    Assert.Equal("R\r1", ws.GetCellValue(2, 4));
                    Assert.Equal("#REF!", ws.GetCellValue(2, 5));

                    // Explicit <c> without s attribute uses cellXfs[0] (locked=true), NOT col 1's unlocked style
                    Assert.False(ws.Column(1).Style.Locked);
                    Assert.True(ws.Cell(1, 1).Style.Locked);

                    // Built-in formats preserved and date serial converted to DateTime while m² remains double
                    Assert.Equal(10, ws.Cell(2, 1).Style.NumberFormatId);
                    Assert.Equal("0.00%", ws.Cell(2, 1).Style.NumberFormat);
                    Assert.Equal(0.25, (double)ws.GetCellValue(2, 1), 6);

                    Assert.Equal(14, ws.Cell(2, 2).Style.NumberFormatId);
                    Assert.Equal(new DateTime(2023, 3, 15), Assert.IsType<DateTime>(ws.GetCellValue(2, 2)));

                    Assert.Equal(12.5, Assert.IsType<double>(ws.GetCellValue(2, 3)), 6);

                    // Shared-formula master and follower expanded properly
                    Assert.Equal("=A2+$B$1", ws.GetCellFormula(2, 4));
                    Assert.Equal("=A3+$B$1", ws.GetCellFormula(3, 4));

                    // Collapsed row is not implicitly hidden
                    Assert.True(ws.Row(1).Collapsed);
                    Assert.False(ws.Row(1).Hidden);
                }
            }
            finally
            {
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        [Fact]
        public void CollapsedRow_DoesNotEmitHiddenAttributeUnlessExplicitlyHidden()
        {
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_collapsed_{Guid.NewGuid():N}.xlsx");
            try
            {
                using (var wb = SpreadsheetWorkbook.OpenOrCreate(tempXlsx))
                {
                    var ws = wb.AddWorksheet("Summary");
                    ws.SetCellValue(1, 1, "Detail");
                    ws.Row(1).OutlineLevel = 1;
                    ws.Row(1).Hidden = true;

                    ws.SetCellValue(2, 1, "Subtotal");
                    ws.Row(2).Collapsed = true;
                    ws.Row(2).Hidden = false;
                    wb.Save();
                }

                using (var zip = ZipFile.OpenRead(tempXlsx))
                {
                    var sheetDoc = ReadZipXml(zip, "xl/worksheets/sheet1.xml");
                    var rows = sheetDoc.Descendants().Where(e => e.Name.LocalName == "row").ToDictionary(e => (string)e.Attribute("r"));
                    Assert.Equal("1", (string)rows["1"].Attribute("hidden"));
                    Assert.Null(rows["1"].Attribute("collapsed"));

                    Assert.Null(rows["2"].Attribute("hidden"));
                    Assert.Equal("1", (string)rows["2"].Attribute("collapsed"));
                }
            }
            finally
            {
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        [Fact]
        public void OpenOrCreate_AppendingSchedulePreservesUnmodeledExcelPackagePartsAndMetadata()
        {
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_package_preserve_{Guid.NewGuid():N}.xlsx");
            try
            {
                // Build a realistic Excel workbook containing definedNames, a chart, a table, worksheet rels, and hidden sheet state.
                using (var fs = File.Create(tempXlsx))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    WriteTextEntry(zip, "[Content_Types].xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                        "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                        "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>" +
                        "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                        "<Override PartName=\"/xl/charts/chart1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>" +
                        "<Override PartName=\"/xl/tables/table1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>" +
                        "</Types>");

                    WriteTextEntry(zip, "_rels/.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                        "</Relationships>");

                    WriteTextEntry(zip, "xl/workbook.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<sheets><sheet name=\"Dashboard\" sheetId=\"1\" state=\"visible\" r:id=\"rId1\"/></sheets>" +
                        "<definedNames><definedName name=\"TotalArea\">Dashboard!$B$2</definedName></definedNames>" +
                        "</workbook>");

                    WriteTextEntry(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                        "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>" +
                        "</Relationships>");

                    WriteTextEntry(zip, "xl/styles.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                        "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                        "<cellXfs count=\"2\">" +
                        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                        "<xf numFmtId=\"10\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                        "</cellXfs>" +
                        "</styleSheet>");

                    WriteTextEntry(zip, "xl/sharedStrings.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"1\" uniqueCount=\"1\">" +
                        "<si><t>KPI</t></si>" +
                        "</sst>");

                    WriteTextEntry(zip, "xl/worksheets/sheet1.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<sheetData>" +
                        "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>" +
                        "<row r=\"2\"><c r=\"B2\" s=\"1\"><v>0.75</v></c></row>" +
                        "</sheetData>" +
                        "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts>" +
                        "</worksheet>");

                    WriteTextEntry(zip, "xl/worksheets/_rels/sheet1.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table1.xml\"/>" +
                        "</Relationships>");

                    WriteTextEntry(zip, "xl/charts/chart1.xml", "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>");
                    WriteTextEntry(zip, "xl/tables/table1.xml", "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"1\" name=\"Table1\" displayName=\"Table1\" ref=\"A1:B2\"/>");
                }

                // Append a new schedule sheet via OpenOrCreate + Save
                using (var wb = SpreadsheetWorkbook.OpenOrCreate(tempXlsx))
                {
                    var added = wb.AddWorksheet("Door Schedule");
                    added.SetCellValue(1, 1, "door-sched-uid");
                    added.SetCellValue(5, 3, "D-101");
                    added.Cell(5, 3).Style.Bold = true;
                    added.Cell(5, 3).Style.FillPattern = SpreadsheetFillPattern.Solid;
                    added.Cell(5, 3).Style.FillBackgroundRgb = "FFCCFFCC";
                    added.SetCellFormula(6, 3, "=C5");
                    wb.Save();
                }

                // Verify all unmodeled original parts and metadata survived verbatim alongside the new sheet
                using (var zip = ZipFile.OpenRead(tempXlsx))
                {
                    Assert.NotNull(zip.GetEntry("xl/charts/chart1.xml"));
                    Assert.NotNull(zip.GetEntry("xl/tables/table1.xml"));
                    Assert.NotNull(zip.GetEntry("xl/worksheets/_rels/sheet1.xml.rels"));

                    var wbDoc = ReadZipXml(zip, "xl/workbook.xml");
                    var definedName = wbDoc.Descendants().FirstOrDefault(e => e.Name.LocalName == "definedName");
                    Assert.NotNull(definedName);
                    Assert.Equal("TotalArea", (string)definedName.Attribute("name"));
                    Assert.Equal("Dashboard!$B$2", definedName.Value);

                    var sheet1Doc = ReadZipXml(zip, "xl/worksheets/sheet1.xml");
                    Assert.NotNull(sheet1Doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "tableParts"));
                }

                using (var wbRead = SpreadsheetWorkbook.OpenReadOnly(tempXlsx))
                {
                    Assert.Equal(2, wbRead.Worksheets.Count);
                    Assert.Equal("Dashboard", wbRead.Worksheets[0].Name);
                    Assert.Equal("KPI", wbRead.Worksheets[0].GetCellValue(1, 1));
                    Assert.Equal(0.75, (double)wbRead.Worksheets[0].GetCellValue(2, 2), 6);
                    Assert.Equal("0.00%", wbRead.Worksheets[0].Cell(2, 2).Style.NumberFormat);

                    Assert.Equal("Door Schedule", wbRead.Worksheets[1].Name);
                    Assert.Equal("door-sched-uid", wbRead.Worksheets[1].GetCellValue(1, 1));
                    Assert.Equal("D-101", wbRead.Worksheets[1].GetCellValue(5, 3));
                    Assert.True(wbRead.Worksheets[1].Cell(5, 3).Style.Bold);
                    Assert.Equal("=C5", wbRead.Worksheets[1].GetCellFormula(6, 3));
                }
            }
            finally
            {
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        [Fact]
        public void Reader_RejectsWorkbookPartsContainingDtdDeclarations()
        {
            using var ms = new MemoryStream();
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
            {
                WriteTextEntry(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                    "<!DOCTYPE workbook [ <!ENTITY lol \"lol\"> ]>" +
                    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheets/></workbook>");
            }

            ms.Position = 0;
            Assert.Throws<XmlException>(() => SpreadsheetWorkbook.OpenReadOnly(ms));
        }

        [Fact]
        public void InsertRowAndDimension_ScaleCleanlyForLargeGroupedSchedules()
        {
            var ws = new SpreadsheetWorksheet("LargeSchedule");
            const int initialRows = 2000;
            const int cols = 20;

            for (var r = 1; r <= initialRows; r++)
            {
                ws.SetCellValue(r, 1, "uid-" + r);
                for (var c = 2; c <= cols; c++)
                    ws.SetCellValue(r, c, r * c);
            }

            ws.SetCellFormula(initialRows, 2, "=SUM(B1:B1999)");

            var sw = Stopwatch.StartNew();
            const int groupFooters = 200;
            for (var g = 0; g < groupFooters; g++)
            {
                var insertAt = 10 + (g * 11);
                ws.InsertRow(insertAt, 1);
                ws.SetCellFormula(insertAt, 2, $"=SUBTOTAL(9,B{insertAt - 9}:B{insertAt - 1})");
            }

            // Simulate repeated Dimension checks (e.g. progress estimation)
            var endRow = 0;
            for (var i = 0; i < initialRows + groupFooters; i++)
                endRow = ws.Dimension.EndRow;

            sw.Stop();

            Assert.Equal(initialRows + groupFooters, endRow);
            Assert.Equal(cols, ws.Dimension.EndColumn);
            // At g=199, insertAt=2199 falls between B2198 and the total cell at row 2199, so B1999 shifts 199 times to B2198.
            Assert.Equal("=SUM(B1:B2198)", ws.GetCellFormula(initialRows + groupFooters, 2));
            Assert.True(sw.Elapsed < TimeSpan.FromSeconds(5), $"Expected fast grouped InsertRow/Dimension, took {sw.Elapsed}");
        }

        [Fact]
        public void ReaderAndWriter_Respect1904DateSystem()
        {
            var tempXlsx = Path.Combine(Path.GetTempPath(), $"axis_date1904_{Guid.NewGuid():N}.xlsx");
            try
            {
                using (var fs = File.Create(tempXlsx))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    WriteTextEntry(zip, "[Content_Types].xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                        "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                        "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                        "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                        "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                        "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                        "</Types>");

                    WriteTextEntry(zip, "_rels/.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                        "</Relationships>");

                    WriteTextEntry(zip, "xl/workbook.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                        "<workbookPr date1904=\"1\"/>" +
                        "<sheets><sheet name=\"Dates\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                        "</workbook>");

                    WriteTextEntry(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                        "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                        "</Relationships>");

                    WriteTextEntry(zip, "xl/styles.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                        "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                        "<cellXfs count=\"2\">" +
                        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                        "<xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
                        "</cellXfs>" +
                        "</styleSheet>");

                    // Serial 10 in 1904 date system = 1904-01-11
                    WriteTextEntry(zip, "xl/worksheets/sheet1.xml",
                        "<?xml version=\"1.0\" encoding=\"utf-8\"?>" +
                        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                        "<sheetData><row r=\"1\"><c r=\"A1\" s=\"1\"><v>10</v></c></row></sheetData>" +
                        "</worksheet>");
                }

                using (var wb = SpreadsheetWorkbook.OpenOrCreate(tempXlsx))
                {
                    Assert.True(wb.Use1904DateSystem);
                    Assert.Equal(new DateTime(1904, 1, 11), Assert.IsType<DateTime>(wb.Worksheets[0].GetCellValue(1, 1)));

                    var added = wb.AddWorksheet("Added");
                    added.SetCellValue(1, 1, new DateTime(2025, 6, 15));
                    added.Cell(1, 1).Style.NumberFormatId = 14;
                    wb.Save();
                }

                using (var wbRead = SpreadsheetWorkbook.OpenReadOnly(tempXlsx))
                {
                    Assert.True(wbRead.Use1904DateSystem);
                    Assert.Equal(new DateTime(1904, 1, 11), Assert.IsType<DateTime>(wbRead.Worksheets[0].GetCellValue(1, 1)));
                    Assert.Equal(new DateTime(2025, 6, 15), Assert.IsType<DateTime>(wbRead.Worksheets[1].GetCellValue(1, 1)));
                }
            }
            finally
            {
                if (File.Exists(tempXlsx))
                    File.Delete(tempXlsx);
            }
        }

        private static void EnsureConflictingEPPlus7Loaded()
        {
            var alreadyLoaded = AppDomain.CurrentDomain.GetAssemblies()
                .Any(a => string.Equals(a.GetName().Name, "EPPlus", StringComparison.OrdinalIgnoreCase)
                          && a.GetName().Version >= new Version(7, 0, 0, 0));
            if (alreadyLoaded)
                return;

            // Prefer loading the real Autodesk AIT EPPlus 7.6.1.0 if installed on this machine.
            var aitCandidates = new[]
            {
                @"C:\Program Files (x86)\Autodesk\AIT\2025\EPPlus.dll",
                @"C:\Program Files (x86)\Autodesk\AIT\2026\EPPlus.dll",
                @"C:\Program Files (x86)\Autodesk\AIT\2024\EPPlus.dll",
            };

            foreach (var aitPath in aitCandidates)
            {
                if (!File.Exists(aitPath))
                    continue;

                try
                {
                    AssemblyLoadContext.Default.LoadFromAssemblyPath(aitPath);
                    return;
                }
                catch
                {
                    // Fall back to emitting an in-memory conflicting EPPlus 7.6.1.0 below.
                }
            }

            // Deterministic CI-safe fallback: emit an in-memory EPPlus 7.6.1.0 with the exact breaking signature
            // (OfficeOpenXml.ExcelWorksheet.Dimension returning a different type than EPPlus 4.5.3.2's ExcelAddressBase).
            var asmName = new AssemblyName("EPPlus") { Version = new Version(7, 6, 1, 0) };
            var ab = AssemblyBuilder.DefineDynamicAssembly(asmName, AssemblyBuilderAccess.Run);
            var mb = ab.DefineDynamicModule("EPPlus.dll");
            var excelAddress = mb.DefineType("OfficeOpenXml.ExcelAddress", TypeAttributes.Public).CreateType();
            var wsBuilder = mb.DefineType("OfficeOpenXml.ExcelWorksheet", TypeAttributes.Public);
            var getDim = wsBuilder.DefineMethod("get_Dimension", MethodAttributes.Public, excelAddress, Type.EmptyTypes);
            var il = getDim.GetILGenerator();
            il.Emit(OpCodes.Ldnull);
            il.Emit(OpCodes.Ret);
            wsBuilder.CreateType();
        }

        private static XDocument ReadZipXml(ZipArchive zip, string entryName)
        {
            var entry = zip.GetEntry(entryName);
            Assert.NotNull(entry);
            using var stream = entry.Open();
            return XDocument.Load(stream);
        }

        private static void WriteTextEntry(ZipArchive zip, string entryName, string content)
        {
            var entry = zip.CreateEntry(entryName);
            using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
            writer.Write(content);
        }

        private static string GetAssemblyMetadata(string key)
        {
            var attribute = typeof(SpreadsheetRegressionTests).Assembly
                .GetCustomAttributes<AssemblyMetadataAttribute>()
                .FirstOrDefault(a => string.Equals(a.Key, key, StringComparison.Ordinal));

            Assert.NotNull(attribute);
            return attribute.Value;
        }
    }
}
