using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Runtime.Loader;
using System.Text;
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

            // Shifts references at or below insertAtRow, preserves earlier rows, skips strings and function names
            Assert.Equal("=SUBTOTAL(9,C5:C12)", SpreadsheetAddress.ShiftFormulaRows("=SUBTOTAL(9,C3:C10)", 3, 2));
            Assert.Equal("=$C$7+B2+LOG10(D5)", SpreadsheetAddress.ShiftFormulaRows("=$C$5+B2+LOG10(D3)", 3, 2));
            Assert.Equal("=IF(C5=\"C3\",C5,\"A10\")", SpreadsheetAddress.ShiftFormulaRows("=IF(C3=\"C3\",C3,\"A10\")", 3, 2));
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
