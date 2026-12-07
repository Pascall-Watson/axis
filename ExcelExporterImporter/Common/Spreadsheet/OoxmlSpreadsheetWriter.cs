using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace ExcelExporterImporter.Common.Spreadsheet
{
    internal static class OoxmlSpreadsheetWriter
    {
        private static readonly XNamespace NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XNamespace NsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace NsPkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace NsContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

        public static void Write(SpreadsheetWorkbook workbook, Stream outputStream)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));

            var sharedStrings = new SharedStringBuilder();
            var styleTable = new StyleTableBuilder();

            var sheets = workbook.Worksheets.Count > 0
                ? workbook.Worksheets
                : new[] { new SpreadsheetWorksheet("Sheet1") };

            var sheetDocs = new List<XDocument>(sheets.Count);
            for (var i = 0; i < sheets.Count; i++)
            {
                sheetDocs.Add(BuildWorksheetDocument(sheets[i], i == 0, sharedStrings, styleTable));
            }

            using (var archive = new ZipArchive(outputStream, ZipArchiveMode.Create, leaveOpen: true))
            {
                WriteXmlEntry(archive, "[Content_Types].xml", BuildContentTypes(sheets.Count, sharedStrings.Count > 0));
                WriteXmlEntry(archive, "_rels/.rels", BuildRootRels());
                WriteXmlEntry(archive, "xl/workbook.xml", BuildWorkbookDocument(sheets));
                WriteXmlEntry(archive, "xl/_rels/workbook.xml.rels", BuildWorkbookRels(sheets.Count, sharedStrings.Count > 0));
                WriteXmlEntry(archive, "xl/styles.xml", styleTable.BuildDocument());

                if (sharedStrings.Count > 0)
                {
                    WriteXmlEntry(archive, "xl/sharedStrings.xml", sharedStrings.BuildDocument());
                }

                for (var i = 0; i < sheetDocs.Count; i++)
                {
                    WriteXmlEntry(archive, $"xl/worksheets/sheet{i + 1}.xml", sheetDocs[i]);
                }
            }
        }

        private static void WriteXmlEntry(ZipArchive archive, string entryName, XDocument document)
        {
            var entry = archive.CreateEntry(entryName, CompressionLevel.Optimal);
            using (var stream = entry.Open())
            using (var writer = XmlWriter.Create(stream, new XmlWriterSettings
            {
                Encoding = Utf8NoBom,
                Indent = false,
                OmitXmlDeclaration = false,
                CloseOutput = false
            }))
            {
                document.Save(writer);
            }
        }

        private static XDocument BuildContentTypes(int sheetCount, bool hasSharedStrings)
        {
            var root = new XElement(NsContentTypes + "Types",
                new XElement(NsContentTypes + "Default",
                    new XAttribute("Extension", "rels"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
                new XElement(NsContentTypes + "Default",
                    new XAttribute("Extension", "xml"),
                    new XAttribute("ContentType", "application/xml")),
                new XElement(NsContentTypes + "Override",
                    new XAttribute("PartName", "/xl/workbook.xml"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")),
                new XElement(NsContentTypes + "Override",
                    new XAttribute("PartName", "/xl/styles.xml"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml")));

            if (hasSharedStrings)
            {
                root.Add(new XElement(NsContentTypes + "Override",
                    new XAttribute("PartName", "/xl/sharedStrings.xml"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")));
            }

            for (var i = 1; i <= sheetCount; i++)
            {
                root.Add(new XElement(NsContentTypes + "Override",
                    new XAttribute("PartName", $"/xl/worksheets/sheet{i}.xml"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
            }

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XDocument BuildRootRels()
        {
            var root = new XElement(NsPkgRel + "Relationships",
                new XElement(NsPkgRel + "Relationship",
                    new XAttribute("Id", "rId1"),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"),
                    new XAttribute("Target", "xl/workbook.xml")));

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XDocument BuildWorkbookDocument(IReadOnlyList<SpreadsheetWorksheet> sheets)
        {
            var sheetsEl = new XElement(NsMain + "sheets");
            for (var i = 0; i < sheets.Count; i++)
            {
                sheetsEl.Add(new XElement(NsMain + "sheet",
                    new XAttribute("name", SanitizeXmlText(sheets[i].Name)),
                    new XAttribute("sheetId", (i + 1).ToString(CultureInfo.InvariantCulture)),
                    new XAttribute(NsRel + "id", $"rId{i + 1}")));
            }

            var root = new XElement(NsMain + "workbook",
                new XAttribute(XNamespace.Xmlns + "r", NsRel.NamespaceName),
                sheetsEl);

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XDocument BuildWorkbookRels(int sheetCount, bool hasSharedStrings)
        {
            var root = new XElement(NsPkgRel + "Relationships");
            for (var i = 1; i <= sheetCount; i++)
            {
                root.Add(new XElement(NsPkgRel + "Relationship",
                    new XAttribute("Id", $"rId{i}"),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"),
                    new XAttribute("Target", $"worksheets/sheet{i}.xml")));
            }

            var nextId = sheetCount + 1;
            root.Add(new XElement(NsPkgRel + "Relationship",
                new XAttribute("Id", $"rId{nextId++}"),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"),
                new XAttribute("Target", "styles.xml")));

            if (hasSharedStrings)
            {
                root.Add(new XElement(NsPkgRel + "Relationship",
                    new XAttribute("Id", $"rId{nextId}"),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"),
                    new XAttribute("Target", "sharedStrings.xml")));
            }

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XDocument BuildWorksheetDocument(
            SpreadsheetWorksheet worksheet,
            bool isFirstSheet,
            SharedStringBuilder sharedStrings,
            StyleTableBuilder styleTable)
        {
            var root = new XElement(NsMain + "worksheet",
                new XAttribute(XNamespace.Xmlns + "r", NsRel.NamespaceName));

            // 1. sheetPr
            if (worksheet.OutlineApplyStyle)
            {
                root.Add(new XElement(NsMain + "sheetPr",
                    new XElement(NsMain + "outlinePr", new XAttribute("applyStyles", "1"))));
            }

            // 2. dimension
            var dim = worksheet.Dimension;
            root.Add(new XElement(NsMain + "dimension",
                new XAttribute("ref", dim != null ? dim.Address : "A1")));

            // 3. sheetViews
            var sheetView = new XElement(NsMain + "sheetView", new XAttribute("workbookViewId", "0"));
            if (isFirstSheet)
                sheetView.Add(new XAttribute("tabSelected", "1"));

            if (worksheet.FreezeRow > 1 || worksheet.FreezeColumn > 1)
            {
                var ySplit = Math.Max(0, worksheet.FreezeRow - 1);
                var xSplit = Math.Max(0, worksheet.FreezeColumn - 1);
                var topLeftRow = ySplit + 1;
                var topLeftCol = xSplit + 1;
                var activePane = xSplit > 0 && ySplit > 0
                    ? "bottomRight"
                    : ySplit > 0 ? "bottomLeft" : "topRight";

                var pane = new XElement(NsMain + "pane");
                if (xSplit > 0) pane.Add(new XAttribute("xSplit", xSplit.ToString(CultureInfo.InvariantCulture)));
                if (ySplit > 0) pane.Add(new XAttribute("ySplit", ySplit.ToString(CultureInfo.InvariantCulture)));
                pane.Add(new XAttribute("topLeftCell", SpreadsheetAddress.FormatCell(topLeftRow, topLeftCol)));
                pane.Add(new XAttribute("activePane", activePane));
                pane.Add(new XAttribute("state", "frozen"));

                sheetView.Add(pane);
                sheetView.Add(new XElement(NsMain + "selection",
                    new XAttribute("pane", activePane),
                    new XAttribute("activeCell", "A1"),
                    new XAttribute("sqref", "A1")));
            }

            root.Add(new XElement(NsMain + "sheetViews", sheetView));

            // 4. sheetFormatPr
            var maxOutlineLevel = worksheet.RowsMap.Count > 0
                ? worksheet.RowsMap.Values.Max(r => r.OutlineLevel)
                : 0;
            var sheetFormatPr = new XElement(NsMain + "sheetFormatPr",
                new XAttribute("defaultRowHeight", "15"));
            if (maxOutlineLevel > 0)
            {
                sheetFormatPr.Add(new XAttribute("outlineLevelRow", maxOutlineLevel.ToString(CultureInfo.InvariantCulture)));
            }
            root.Add(sheetFormatPr);

            // 5. cols
            var nonDefaultCols = worksheet.ColumnsMap.Values
                .Where(c => c.HasNonDefaultProperties)
                .OrderBy(c => c.ColumnIndex)
                .ToList();
            if (nonDefaultCols.Count > 0)
            {
                var colsEl = new XElement(NsMain + "cols");
                foreach (var col in nonDefaultCols)
                {
                    var colIdxStr = col.ColumnIndex.ToString(CultureInfo.InvariantCulture);
                    var colEl = new XElement(NsMain + "col",
                        new XAttribute("min", colIdxStr),
                        new XAttribute("max", colIdxStr),
                        new XAttribute("width", (col.Width ?? SpreadsheetColumn.DefaultWidth).ToString("0.##", CultureInfo.InvariantCulture)));

                    if (col.Width.HasValue)
                        colEl.Add(new XAttribute("customWidth", "1"));
                    if (col.Hidden)
                        colEl.Add(new XAttribute("hidden", "1"));
                    if (!col.Style.IsDefault())
                        colEl.Add(new XAttribute("style", styleTable.GetOrAddStyle(col.Style).ToString(CultureInfo.InvariantCulture)));

                    colsEl.Add(colEl);
                }

                root.Add(colsEl);
            }

            // 6. sheetData
            var sheetData = new XElement(NsMain + "sheetData");
            var cellsByRow = worksheet.CellsMap.Values
                .GroupBy(c => c.Row)
                .ToDictionary(g => g.Key, g => g.OrderBy(c => c.Column).ToList());

            var allRowNumbers = new SortedSet<int>(cellsByRow.Keys);
            foreach (var r in worksheet.RowsMap.Values)
            {
                if (r.HasNonDefaultProperties)
                    allRowNumbers.Add(r.RowIndex);
            }

            foreach (var rowNum in allRowNumbers)
            {
                var rowEl = new XElement(NsMain + "row",
                    new XAttribute("r", rowNum.ToString(CultureInfo.InvariantCulture)));

                if (worksheet.RowsMap.TryGetValue(rowNum, out var rowMeta))
                {
                    if (!rowMeta.Style.IsDefault())
                    {
                        var styleIdx = styleTable.GetOrAddStyle(rowMeta.Style);
                        rowEl.Add(new XAttribute("s", styleIdx.ToString(CultureInfo.InvariantCulture)));
                        rowEl.Add(new XAttribute("customFormat", "1"));
                    }

                    if (rowMeta.CustomHeight.HasValue)
                    {
                        rowEl.Add(new XAttribute("ht", rowMeta.CustomHeight.Value.ToString("0.##", CultureInfo.InvariantCulture)));
                        rowEl.Add(new XAttribute("customHeight", "1"));
                    }

                    if (rowMeta.Hidden || rowMeta.Collapsed)
                        rowEl.Add(new XAttribute("hidden", "1"));

                    if (rowMeta.OutlineLevel > 0)
                        rowEl.Add(new XAttribute("outlineLevel", rowMeta.OutlineLevel.ToString(CultureInfo.InvariantCulture)));

                    if (rowMeta.Collapsed)
                        rowEl.Add(new XAttribute("collapsed", "1"));
                }

                if (cellsByRow.TryGetValue(rowNum, out var rowCells))
                {
                    foreach (var cell in rowCells)
                    {
                        var cellEl = BuildCellElement(cell, sharedStrings, styleTable);
                        if (cellEl != null)
                            rowEl.Add(cellEl);
                    }
                }

                sheetData.Add(rowEl);
            }

            root.Add(sheetData);

            // 7. sheetProtection (must follow sheetData and precede mergeCells)
            if (worksheet.Protection.IsProtected)
            {
                root.Add(BuildProtectionElement(worksheet.Protection));
            }

            // 8. mergeCells
            if (worksheet.MergedCells.Count > 0)
            {
                var mergeEl = new XElement(NsMain + "mergeCells",
                    new XAttribute("count", worksheet.MergedCells.Count.ToString(CultureInfo.InvariantCulture)));
                foreach (var merge in worksheet.MergedCells)
                {
                    mergeEl.Add(new XElement(NsMain + "mergeCell", new XAttribute("ref", merge.Address)));
                }

                root.Add(mergeEl);
            }

            return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
        }

        private static XElement BuildCellElement(
            SpreadsheetCell cell,
            SharedStringBuilder sharedStrings,
            StyleTableBuilder styleTable)
        {
            var hasFormula = !string.IsNullOrEmpty(cell.Formula);
            var hasValue = cell.Value != null;
            var styleIdx = cell.Style.IsDefault() ? 0 : styleTable.GetOrAddStyle(cell.Style);

            if (!hasFormula && !hasValue && styleIdx == 0)
                return null;

            var cellEl = new XElement(NsMain + "c", new XAttribute("r", cell.Address));
            if (styleIdx != 0)
                cellEl.Add(new XAttribute("s", styleIdx.ToString(CultureInfo.InvariantCulture)));

            if (hasFormula)
            {
                var cleanFormula = cell.Formula.StartsWith("=", StringComparison.Ordinal)
                    ? cell.Formula.Substring(1)
                    : cell.Formula;
                cellEl.Add(new XElement(NsMain + "f", SanitizeXmlText(cleanFormula)));

                if (hasValue)
                {
                    AppendCachedFormulaValue(cellEl, cell.Value);
                }

                return cellEl;
            }

            if (!hasValue)
                return cellEl;

            switch (cell.Value)
            {
                case string s:
                    cellEl.Add(new XAttribute("t", "s"));
                    cellEl.Add(new XElement(NsMain + "v", sharedStrings.GetOrAdd(s).ToString(CultureInfo.InvariantCulture)));
                    break;
                case bool b:
                    cellEl.Add(new XAttribute("t", "b"));
                    cellEl.Add(new XElement(NsMain + "v", b ? "1" : "0"));
                    break;
                case double d when !double.IsNaN(d) && !double.IsInfinity(d):
                    cellEl.Add(new XElement(NsMain + "v", d.ToString("R", CultureInfo.InvariantCulture)));
                    break;
                case float f when !float.IsNaN(f) && !float.IsInfinity(f):
                    cellEl.Add(new XElement(NsMain + "v", f.ToString("R", CultureInfo.InvariantCulture)));
                    break;
                case decimal dec:
                    cellEl.Add(new XElement(NsMain + "v", dec.ToString(CultureInfo.InvariantCulture)));
                    break;
                case int i:
                    cellEl.Add(new XElement(NsMain + "v", i.ToString(CultureInfo.InvariantCulture)));
                    break;
                case long l:
                    cellEl.Add(new XElement(NsMain + "v", l.ToString(CultureInfo.InvariantCulture)));
                    break;
                case short sh:
                    cellEl.Add(new XElement(NsMain + "v", sh.ToString(CultureInfo.InvariantCulture)));
                    break;
                case byte by:
                    cellEl.Add(new XElement(NsMain + "v", by.ToString(CultureInfo.InvariantCulture)));
                    break;
                case DateTime dt:
                    cellEl.Add(new XElement(NsMain + "v", dt.ToOADate().ToString("R", CultureInfo.InvariantCulture)));
                    break;
                default:
                    var fallback = Convert.ToString(cell.Value, CultureInfo.InvariantCulture) ?? string.Empty;
                    cellEl.Add(new XAttribute("t", "s"));
                    cellEl.Add(new XElement(NsMain + "v", sharedStrings.GetOrAdd(fallback).ToString(CultureInfo.InvariantCulture)));
                    break;
            }

            return cellEl;
        }

        private static void AppendCachedFormulaValue(XElement cellEl, object value)
        {
            switch (value)
            {
                case string s:
                    cellEl.Add(new XAttribute("t", "str"));
                    cellEl.Add(new XElement(NsMain + "v", SanitizeXmlText(s)));
                    break;
                case bool b:
                    cellEl.Add(new XAttribute("t", "b"));
                    cellEl.Add(new XElement(NsMain + "v", b ? "1" : "0"));
                    break;
                case double d when !double.IsNaN(d) && !double.IsInfinity(d):
                    cellEl.Add(new XElement(NsMain + "v", d.ToString("R", CultureInfo.InvariantCulture)));
                    break;
                case int i:
                    cellEl.Add(new XElement(NsMain + "v", i.ToString(CultureInfo.InvariantCulture)));
                    break;
                case long l:
                    cellEl.Add(new XElement(NsMain + "v", l.ToString(CultureInfo.InvariantCulture)));
                    break;
                case decimal dec:
                    cellEl.Add(new XElement(NsMain + "v", dec.ToString(CultureInfo.InvariantCulture)));
                    break;
                default:
                    cellEl.Add(new XAttribute("t", "str"));
                    cellEl.Add(new XElement(NsMain + "v", SanitizeXmlText(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty)));
                    break;
            }
        }

        private static XElement BuildProtectionElement(SpreadsheetProtection p)
        {
            var el = new XElement(NsMain + "sheetProtection", new XAttribute("sheet", "1"));

            // Per ECMA-376 §18.3.1.85:
            // objects & scenarios default to 0 (allowed), so set "1" when disallowed.
            if (!p.AllowEditObject) el.Add(new XAttribute("objects", "1"));
            if (!p.AllowEditScenarios) el.Add(new XAttribute("scenarios", "1"));

            // selectLockedCells & selectUnlockedCells default to 0 (allowed), so set "1" when disallowed.
            if (!p.AllowSelectLockedCells) el.Add(new XAttribute("selectLockedCells", "1"));
            if (!p.AllowSelectUnlockedCells) el.Add(new XAttribute("selectUnlockedCells", "1"));

            // Remaining flags default to 1 (disallowed), so set "0" when allowed.
            if (p.AllowFormatCells) el.Add(new XAttribute("formatCells", "0"));
            if (p.AllowFormatColumns) el.Add(new XAttribute("formatColumns", "0"));
            if (p.AllowFormatRows) el.Add(new XAttribute("formatRows", "0"));
            if (p.AllowInsertColumns) el.Add(new XAttribute("insertColumns", "0"));
            if (p.AllowInsertRows) el.Add(new XAttribute("insertRows", "0"));
            if (p.AllowInsertHyperlinks) el.Add(new XAttribute("insertHyperlinks", "0"));
            if (p.AllowDeleteColumns) el.Add(new XAttribute("deleteColumns", "0"));
            if (p.AllowDeleteRows) el.Add(new XAttribute("deleteRows", "0"));
            if (p.AllowSort) el.Add(new XAttribute("sort", "0"));
            if (p.AllowAutoFilter) el.Add(new XAttribute("autoFilter", "0"));
            if (p.AllowPivotTables) el.Add(new XAttribute("pivotTables", "0"));

            return el;
        }

        internal static string SanitizeXmlText(string input)
        {
            if (string.IsNullOrEmpty(input))
                return string.Empty;

            StringBuilder sb = null;
            for (var i = 0; i < input.Length; i++)
            {
                var ch = input[i];
                var valid = ch == 0x9 || ch == 0xA || ch == 0xD || (ch >= 0x20 && ch <= 0xD7FF) || (ch >= 0xE000 && ch <= 0xFFFD);
                if (!valid)
                {
                    if (sb == null)
                    {
                        sb = new StringBuilder(input.Length);
                        sb.Append(input, 0, i);
                    }
                }
                else
                {
                    sb?.Append(ch);
                }
            }

            return sb != null ? sb.ToString() : input;
        }

        private sealed class SharedStringBuilder
        {
            private readonly Dictionary<string, int> indexMap = new Dictionary<string, int>(StringComparer.Ordinal);
            private readonly List<string> strings = new List<string>();
            private int totalCount;

            public int Count => strings.Count;

            public int GetOrAdd(string raw)
            {
                var clean = SanitizeXmlText(raw ?? string.Empty);
                totalCount++;
                if (!indexMap.TryGetValue(clean, out var idx))
                {
                    idx = strings.Count;
                    indexMap[clean] = idx;
                    strings.Add(clean);
                }

                return idx;
            }

            public XDocument BuildDocument()
            {
                var sst = new XElement(NsMain + "sst",
                    new XAttribute("count", totalCount.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("uniqueCount", strings.Count.ToString(CultureInfo.InvariantCulture)));

                foreach (var value in strings)
                {
                    var t = new XElement(NsMain + "t", value);
                    if (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1]) || value.Contains("\n")))
                    {
                        t.Add(new XAttribute(XNamespace.Xml + "space", "preserve"));
                    }

                    sst.Add(new XElement(NsMain + "si", t));
                }

                return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), sst);
            }
        }

        private sealed class StyleTableBuilder
        {
            private readonly Dictionary<string, int> numFmtIds = new Dictionary<string, int>(StringComparer.Ordinal);
            private readonly List<(int Id, string Code)> customNumFmts = new List<(int, string)>();
            private int nextNumFmtId = 164;

            private readonly Dictionary<FontKey, int> fontMap = new Dictionary<FontKey, int>();
            private readonly List<FontKey> fonts = new List<FontKey>();

            private readonly Dictionary<FillKey, int> fillMap = new Dictionary<FillKey, int>();
            private readonly List<FillKey> fills = new List<FillKey>();

            private readonly Dictionary<BorderKey, int> borderMap = new Dictionary<BorderKey, int>();
            private readonly List<BorderKey> borders = new List<BorderKey>();

            private readonly Dictionary<CellStyleData, int> xfMap = new Dictionary<CellStyleData, int>();
            private readonly List<XfEntry> xfs = new List<XfEntry>();

            public StyleTableBuilder()
            {
                // Index 0 default font
                var defaultFont = new FontKey(CellStyleData.DefaultFontName, CellStyleData.DefaultFontSize, false, false, null);
                fontMap[defaultFont] = 0;
                fonts.Add(defaultFont);

                // Required Excel built-in fills: 0 = none, 1 = gray125
                var fillNone = new FillKey("none", null);
                var fillGray125 = new FillKey("gray125", null);
                fillMap[fillNone] = 0;
                fills.Add(fillNone);
                fillMap[fillGray125] = 1;
                fills.Add(fillGray125);

                // Index 0 empty border
                var defaultBorder = new BorderKey(default, default, default, default);
                borderMap[defaultBorder] = 0;
                borders.Add(defaultBorder);

                // Index 0 default xf
                var defaultStyle = new CellStyleData();
                xfMap[defaultStyle] = 0;
                xfs.Add(new XfEntry(0, 0, 0, 0, defaultStyle));
            }

            public int GetOrAddStyle(CellStyleData style)
            {
                if (style == null || style.IsDefault())
                    return 0;

                if (xfMap.TryGetValue(style, out var existingIdx))
                    return existingIdx;

                var numFmtId = GetOrAddNumFmt(style.NumberFormat);
                var fontId = GetOrAddFont(new FontKey(
                    string.IsNullOrWhiteSpace(style.FontName) ? CellStyleData.DefaultFontName : style.FontName,
                    style.FontSize > 0 ? style.FontSize : CellStyleData.DefaultFontSize,
                    style.Bold,
                    style.Italic,
                    CellStyleData.NormalizeRgb(style.FontColorRgb)));

                var fillId = style.FillPattern == SpreadsheetFillPattern.Solid && !string.IsNullOrEmpty(style.FillBackgroundRgb)
                    ? GetOrAddFill(new FillKey("solid", CellStyleData.NormalizeRgb(style.FillBackgroundRgb)))
                    : 0;

                var borderId = GetOrAddBorder(new BorderKey(style.BorderLeft, style.BorderRight, style.BorderTop, style.BorderBottom));

                var idx = xfs.Count;
                var cloned = style.Clone();
                xfMap[cloned] = idx;
                xfs.Add(new XfEntry(numFmtId, fontId, fillId, borderId, cloned));
                return idx;
            }

            public XDocument BuildDocument()
            {
                var root = new XElement(NsMain + "styleSheet");

                // 1. numFmts
                if (customNumFmts.Count > 0)
                {
                    var numFmtsEl = new XElement(NsMain + "numFmts",
                        new XAttribute("count", customNumFmts.Count.ToString(CultureInfo.InvariantCulture)));
                    foreach (var fmt in customNumFmts)
                    {
                        numFmtsEl.Add(new XElement(NsMain + "numFmt",
                            new XAttribute("numFmtId", fmt.Id.ToString(CultureInfo.InvariantCulture)),
                            new XAttribute("formatCode", SanitizeXmlText(fmt.Code))));
                    }

                    root.Add(numFmtsEl);
                }

                // 2. fonts
                var fontsEl = new XElement(NsMain + "fonts",
                    new XAttribute("count", fonts.Count.ToString(CultureInfo.InvariantCulture)));
                foreach (var f in fonts)
                {
                    var fEl = new XElement(NsMain + "font");
                    if (f.Bold) fEl.Add(new XElement(NsMain + "b"));
                    if (f.Italic) fEl.Add(new XElement(NsMain + "i"));
                    fEl.Add(new XElement(NsMain + "sz", new XAttribute("val", f.Size.ToString("0.##", CultureInfo.InvariantCulture))));
                    if (!string.IsNullOrEmpty(f.ColorRgb))
                        fEl.Add(new XElement(NsMain + "color", new XAttribute("rgb", f.ColorRgb)));
                    fEl.Add(new XElement(NsMain + "name", new XAttribute("val", SanitizeXmlText(f.Name))));
                    fontsEl.Add(fEl);
                }
                root.Add(fontsEl);

                // 3. fills
                var fillsEl = new XElement(NsMain + "fills",
                    new XAttribute("count", fills.Count.ToString(CultureInfo.InvariantCulture)));
                foreach (var fill in fills)
                {
                    var pf = new XElement(NsMain + "patternFill", new XAttribute("patternType", fill.PatternType));
                    if (string.Equals(fill.PatternType, "solid", StringComparison.Ordinal) && !string.IsNullOrEmpty(fill.ColorRgb))
                    {
                        pf.Add(new XElement(NsMain + "fgColor", new XAttribute("rgb", fill.ColorRgb)));
                        pf.Add(new XElement(NsMain + "bgColor", new XAttribute("indexed", "64")));
                    }

                    fillsEl.Add(new XElement(NsMain + "fill", pf));
                }
                root.Add(fillsEl);

                // 4. borders (strict ECMA-376 order: left, right, top, bottom, diagonal)
                var bordersEl = new XElement(NsMain + "borders",
                    new XAttribute("count", borders.Count.ToString(CultureInfo.InvariantCulture)));
                foreach (var b in borders)
                {
                    bordersEl.Add(new XElement(NsMain + "border",
                        BuildBorderEdge("left", b.Left),
                        BuildBorderEdge("right", b.Right),
                        BuildBorderEdge("top", b.Top),
                        BuildBorderEdge("bottom", b.Bottom),
                        new XElement(NsMain + "diagonal")));
                }
                root.Add(bordersEl);

                // 5. cellStyleXfs
                root.Add(new XElement(NsMain + "cellStyleXfs",
                    new XAttribute("count", "1"),
                    new XElement(NsMain + "xf",
                        new XAttribute("numFmtId", "0"),
                        new XAttribute("fontId", "0"),
                        new XAttribute("fillId", "0"),
                        new XAttribute("borderId", "0"))));

                // 6. cellXfs
                var cellXfsEl = new XElement(NsMain + "cellXfs",
                    new XAttribute("count", xfs.Count.ToString(CultureInfo.InvariantCulture)));
                foreach (var xf in xfs)
                {
                    var xfEl = new XElement(NsMain + "xf",
                        new XAttribute("numFmtId", xf.NumFmtId.ToString(CultureInfo.InvariantCulture)),
                        new XAttribute("fontId", xf.FontId.ToString(CultureInfo.InvariantCulture)),
                        new XAttribute("fillId", xf.FillId.ToString(CultureInfo.InvariantCulture)),
                        new XAttribute("borderId", xf.BorderId.ToString(CultureInfo.InvariantCulture)),
                        new XAttribute("xfId", "0"));

                    if (xf.NumFmtId != 0) xfEl.Add(new XAttribute("applyNumberFormat", "1"));
                    if (xf.FontId != 0) xfEl.Add(new XAttribute("applyFont", "1"));
                    if (xf.FillId != 0) xfEl.Add(new XAttribute("applyFill", "1"));
                    if (xf.BorderId != 0) xfEl.Add(new XAttribute("applyBorder", "1"));

                    var hasAlignment = xf.Style.HorizontalAlignment != SpreadsheetHorizontalAlignment.General
                                       || xf.Style.VerticalAlignment != SpreadsheetVerticalAlignment.Bottom
                                       || xf.Style.WrapText;
                    if (hasAlignment)
                    {
                        xfEl.Add(new XAttribute("applyAlignment", "1"));
                        var alignEl = new XElement(NsMain + "alignment");
                        if (xf.Style.HorizontalAlignment != SpreadsheetHorizontalAlignment.General)
                            alignEl.Add(new XAttribute("horizontal", ToHorizontalXml(xf.Style.HorizontalAlignment)));
                        if (xf.Style.VerticalAlignment != SpreadsheetVerticalAlignment.Bottom)
                            alignEl.Add(new XAttribute("vertical", ToVerticalXml(xf.Style.VerticalAlignment)));
                        if (xf.Style.WrapText)
                            alignEl.Add(new XAttribute("wrapText", "1"));
                        xfEl.Add(alignEl);
                    }

                    if (!xf.Style.Locked)
                    {
                        xfEl.Add(new XAttribute("applyProtection", "1"));
                        xfEl.Add(new XElement(NsMain + "protection", new XAttribute("locked", "0")));
                    }

                    cellXfsEl.Add(xfEl);
                }
                root.Add(cellXfsEl);

                // 7. cellStyles
                root.Add(new XElement(NsMain + "cellStyles",
                    new XAttribute("count", "1"),
                    new XElement(NsMain + "cellStyle",
                        new XAttribute("name", "Normal"),
                        new XAttribute("xfId", "0"),
                        new XAttribute("builtinId", "0"))));

                return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), root);
            }

            private static XElement BuildBorderEdge(string edgeName, BorderEdgeStyle edge)
            {
                var el = new XElement(NsMain + edgeName);
                if (edge.Style != SpreadsheetBorderStyle.None)
                {
                    el.Add(new XAttribute("style", ToBorderStyleXml(edge.Style)));
                    var rgb = CellStyleData.NormalizeRgb(edge.ColorRgb);
                    if (!string.IsNullOrEmpty(rgb))
                    {
                        el.Add(new XElement(NsMain + "color", new XAttribute("rgb", rgb)));
                    }
                }

                return el;
            }

            private static string ToBorderStyleXml(SpreadsheetBorderStyle style)
            {
                switch (style)
                {
                    case SpreadsheetBorderStyle.Thin: return "thin";
                    case SpreadsheetBorderStyle.Medium: return "medium";
                    case SpreadsheetBorderStyle.Thick: return "thick";
                    default: return "none";
                }
            }

            private static string ToHorizontalXml(SpreadsheetHorizontalAlignment align)
            {
                switch (align)
                {
                    case SpreadsheetHorizontalAlignment.Left: return "left";
                    case SpreadsheetHorizontalAlignment.Center: return "center";
                    case SpreadsheetHorizontalAlignment.Right: return "right";
                    default: return "general";
                }
            }

            private static string ToVerticalXml(SpreadsheetVerticalAlignment align)
            {
                switch (align)
                {
                    case SpreadsheetVerticalAlignment.Top: return "top";
                    case SpreadsheetVerticalAlignment.Center: return "center";
                    default: return "bottom";
                }
            }

            private int GetOrAddNumFmt(string formatCode)
            {
                if (string.IsNullOrWhiteSpace(formatCode) ||
                    string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase))
                    return 0;

                if (!numFmtIds.TryGetValue(formatCode, out var id))
                {
                    id = nextNumFmtId++;
                    numFmtIds[formatCode] = id;
                    customNumFmts.Add((id, formatCode));
                }

                return id;
            }

            private int GetOrAddFont(FontKey key)
            {
                if (!fontMap.TryGetValue(key, out var idx))
                {
                    idx = fonts.Count;
                    fontMap[key] = idx;
                    fonts.Add(key);
                }

                return idx;
            }

            private int GetOrAddFill(FillKey key)
            {
                if (!fillMap.TryGetValue(key, out var idx))
                {
                    idx = fills.Count;
                    fillMap[key] = idx;
                    fills.Add(key);
                }

                return idx;
            }

            private int GetOrAddBorder(BorderKey key)
            {
                if (!borderMap.TryGetValue(key, out var idx))
                {
                    idx = borders.Count;
                    borderMap[key] = idx;
                    borders.Add(key);
                }

                return idx;
            }

            private readonly struct FontKey : IEquatable<FontKey>
            {
                public readonly string Name;
                public readonly double Size;
                public readonly bool Bold;
                public readonly bool Italic;
                public readonly string ColorRgb;

                public FontKey(string name, double size, bool bold, bool italic, string colorRgb)
                {
                    Name = name;
                    Size = size;
                    Bold = bold;
                    Italic = italic;
                    ColorRgb = colorRgb;
                }

                public bool Equals(FontKey other) =>
                    string.Equals(Name, other.Name, StringComparison.OrdinalIgnoreCase)
                    && Size.Equals(other.Size)
                    && Bold == other.Bold
                    && Italic == other.Italic
                    && string.Equals(ColorRgb, other.ColorRgb, StringComparison.OrdinalIgnoreCase);

                public override bool Equals(object obj) => obj is FontKey other && Equals(other);

                public override int GetHashCode()
                {
                    unchecked
                    {
                        var h = 17;
                        h = h * 31 + (Name != null ? StringComparer.OrdinalIgnoreCase.GetHashCode(Name) : 0);
                        h = h * 31 + Size.GetHashCode();
                        h = h * 31 + Bold.GetHashCode();
                        h = h * 31 + Italic.GetHashCode();
                        h = h * 31 + (ColorRgb != null ? StringComparer.OrdinalIgnoreCase.GetHashCode(ColorRgb) : 0);
                        return h;
                    }
                }
            }

            private readonly struct FillKey : IEquatable<FillKey>
            {
                public readonly string PatternType;
                public readonly string ColorRgb;

                public FillKey(string patternType, string colorRgb)
                {
                    PatternType = patternType;
                    ColorRgb = colorRgb;
                }

                public bool Equals(FillKey other) =>
                    string.Equals(PatternType, other.PatternType, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(ColorRgb, other.ColorRgb, StringComparison.OrdinalIgnoreCase);

                public override bool Equals(object obj) => obj is FillKey other && Equals(other);

                public override int GetHashCode()
                {
                    unchecked
                    {
                        return ((PatternType != null ? StringComparer.OrdinalIgnoreCase.GetHashCode(PatternType) : 0) * 397)
                               ^ (ColorRgb != null ? StringComparer.OrdinalIgnoreCase.GetHashCode(ColorRgb) : 0);
                    }
                }
            }

            private readonly struct BorderKey : IEquatable<BorderKey>
            {
                public readonly BorderEdgeStyle Left;
                public readonly BorderEdgeStyle Right;
                public readonly BorderEdgeStyle Top;
                public readonly BorderEdgeStyle Bottom;

                public BorderKey(BorderEdgeStyle left, BorderEdgeStyle right, BorderEdgeStyle top, BorderEdgeStyle bottom)
                {
                    Left = left;
                    Right = right;
                    Top = top;
                    Bottom = bottom;
                }

                public bool Equals(BorderKey other) =>
                    Left.Equals(other.Left) && Right.Equals(other.Right) && Top.Equals(other.Top) && Bottom.Equals(other.Bottom);

                public override bool Equals(object obj) => obj is BorderKey other && Equals(other);

                public override int GetHashCode()
                {
                    unchecked
                    {
                        var h = Left.GetHashCode();
                        h = h * 31 + Right.GetHashCode();
                        h = h * 31 + Top.GetHashCode();
                        h = h * 31 + Bottom.GetHashCode();
                        return h;
                    }
                }
            }

            private sealed class XfEntry
            {
                public XfEntry(int numFmtId, int fontId, int fillId, int borderId, CellStyleData style)
                {
                    NumFmtId = numFmtId;
                    FontId = fontId;
                    FillId = fillId;
                    BorderId = borderId;
                    Style = style;
                }

                public int NumFmtId { get; }
                public int FontId { get; }
                public int FillId { get; }
                public int BorderId { get; }
                public CellStyleData Style { get; }
            }
        }
    }
}
