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
    internal static class OoxmlSpreadsheetReader
    {
        private static readonly XNamespace NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XNamespace NsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace NsPkgRel = "http://schemas.openxmlformats.org/package/2006/relationships";

        public static SpreadsheetWorkbook Read(Stream stream, string sourcePath)
        {
            var workbook = new SpreadsheetWorkbook();

            using (var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true))
            {
                var entries = BuildEntryLookup(archive);
                var workbookPath = ResolveWorkbookPath(entries);
                var workbookDoc = LoadXmlEntry(entries, workbookPath);
                if (workbookDoc == null)
                    throw new InvalidDataException($"Invalid .xlsx package: '{workbookPath}' was not found.");

                var workbookPr = workbookDoc.Root?.Elements().FirstOrDefault(e => e.Name.LocalName == "workbookPr");
                if (workbookPr != null)
                {
                    workbook.Use1904DateSystem = ParseBoolAttribute(workbookPr.Attribute("date1904"), false);
                }

                var workbookDir = GetDirectoryPart(workbookPath);
                var workbookRelsPath = CombinePartPath(workbookDir, "_rels/" + GetFileNamePart(workbookPath) + ".rels");
                var relMap = ReadRelationships(entries, workbookRelsPath, workbookDir);

                var sharedStrings = ReadSharedStrings(entries, relMap, workbookDir);
                var styles = ReadStyles(entries, relMap, workbookDir);

                var sheetsEl = workbookDoc.Root?.Element(NsMain + "sheets")
                               ?? workbookDoc.Root?.Elements().FirstOrDefault(e => e.Name.LocalName == "sheets");
                if (sheetsEl == null)
                    return workbook;

                foreach (var sheetEl in sheetsEl.Elements().Where(e => e.Name.LocalName == "sheet"))
                {
                    var name = (string)sheetEl.Attribute("name");
                    var relId = (string)sheetEl.Attribute(NsRel + "id")
                                ?? sheetEl.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value;

                    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(relId))
                        continue;

                    if (!relMap.TryGetValue(relId, out var targetPath))
                        continue;

                    var sheetDoc = LoadXmlEntry(entries, targetPath);
                    if (sheetDoc == null)
                        continue;

                    var ws = workbook.AddWorksheet(name);
                    ParseWorksheet(sheetDoc, ws, sharedStrings, styles, workbook.Use1904DateSystem);
                    ws.MarkLoadedFromSource(targetPath, relId);
                }
            }

            return workbook;
        }

        private static Dictionary<string, ZipArchiveEntry> BuildEntryLookup(ZipArchive archive)
        {
            var map = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
            foreach (var entry in archive.Entries)
            {
                var normalized = NormalizePartPath(entry.FullName);
                if (!map.ContainsKey(normalized))
                    map[normalized] = entry;
            }

            return map;
        }

        private static string ResolveWorkbookPath(Dictionary<string, ZipArchiveEntry> entries)
        {
            var rootRels = LoadXmlEntry(entries, "_rels/.rels");
            if (rootRels?.Root != null)
            {
                foreach (var rel in rootRels.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
                {
                    var type = (string)rel.Attribute("Type") ?? string.Empty;
                    if (type.EndsWith("/officeDocument", StringComparison.OrdinalIgnoreCase))
                    {
                        var target = (string)rel.Attribute("Target");
                        if (!string.IsNullOrWhiteSpace(target))
                            return NormalizePartPath(target);
                    }
                }
            }

            return "xl/workbook.xml";
        }

        private static Dictionary<string, string> ReadRelationships(
            Dictionary<string, ZipArchiveEntry> entries,
            string relsPath,
            string baseDir)
        {
            var map = new Dictionary<string, string>(StringComparer.Ordinal);
            var doc = LoadXmlEntry(entries, relsPath);
            if (doc?.Root == null)
                return map;

            foreach (var rel in doc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
            {
                var id = (string)rel.Attribute("Id");
                var target = (string)rel.Attribute("Target");
                var targetMode = (string)rel.Attribute("TargetMode");
                if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(target) ||
                    string.Equals(targetMode, "External", StringComparison.OrdinalIgnoreCase))
                    continue;

                var resolved = target.StartsWith("/", StringComparison.Ordinal)
                    ? NormalizePartPath(target)
                    : CombinePartPath(baseDir, target);

                map[id] = resolved;
            }

            return map;
        }

        private static List<string> ReadSharedStrings(
            Dictionary<string, ZipArchiveEntry> entries,
            Dictionary<string, string> relMap,
            string workbookDir)
        {
            var list = new List<string>();
            var sharedStringsPath = relMap.Values.FirstOrDefault(p =>
                p.EndsWith("sharedStrings.xml", StringComparison.OrdinalIgnoreCase))
                ?? CombinePartPath(workbookDir, "sharedStrings.xml");

            var doc = LoadXmlEntry(entries, sharedStringsPath);
            if (doc?.Root == null)
                return list;

            foreach (var si in doc.Root.Elements().Where(e => e.Name.LocalName == "si"))
            {
                list.Add(ExtractRichText(si));
            }

            return list;
        }

        private static string ExtractRichText(XElement container)
        {
            var sb = new StringBuilder();
            foreach (var child in container.Elements())
            {
                var localName = child.Name.LocalName;
                if (localName == "t")
                {
                    sb.Append(child.Value);
                }
                else if (localName == "r")
                {
                    foreach (var rChild in child.Elements())
                    {
                        if (rChild.Name.LocalName == "t")
                            sb.Append(rChild.Value);
                    }
                }
                // Skip <rPh> phonetic runs and <phoneticPr> annotations.
            }

            return DecodeSpreadsheetString(sb.ToString());
        }

        internal static string DecodeSpreadsheetString(string input)
        {
            if (string.IsNullOrEmpty(input) || input.IndexOf("_x", StringComparison.Ordinal) < 0)
                return input;

            StringBuilder sb = null;
            for (var i = 0; i < input.Length; i++)
            {
                if (input[i] == '_' &&
                    i + 6 < input.Length &&
                    input[i + 1] == 'x' &&
                    input[i + 6] == '_' &&
                    TryParseHex4(input, i + 2, out var codeUnit))
                {
                    if (sb == null)
                    {
                        sb = new StringBuilder(input.Length);
                        sb.Append(input, 0, i);
                    }

                    sb.Append((char)codeUnit);
                    i += 6;
                    continue;
                }

                sb?.Append(input[i]);
            }

            return sb != null ? sb.ToString() : input;
        }

        internal static bool TryParseHex4(string text, int startIndex, out int value)
        {
            value = 0;
            for (var i = 0; i < 4; i++)
            {
                var ch = text[startIndex + i];
                int digit;
                if (ch >= '0' && ch <= '9')
                    digit = ch - '0';
                else if (ch >= 'A' && ch <= 'F')
                    digit = ch - 'A' + 10;
                else if (ch >= 'a' && ch <= 'f')
                    digit = ch - 'a' + 10;
                else
                    return false;

                value = (value << 4) | digit;
            }

            return true;
        }

        private static List<CellStyleData> ReadStyles(
            Dictionary<string, ZipArchiveEntry> entries,
            Dictionary<string, string> relMap,
            string workbookDir)
        {
            var result = new List<CellStyleData>();
            var stylesPath = relMap.Values.FirstOrDefault(p =>
                p.EndsWith("styles.xml", StringComparison.OrdinalIgnoreCase))
                ?? CombinePartPath(workbookDir, "styles.xml");

            var doc = LoadXmlEntry(entries, stylesPath);
            if (doc?.Root == null)
                return result;

            var numFmts = new Dictionary<int, string>();
            var numFmtsEl = doc.Root.Elements().FirstOrDefault(e => e.Name.LocalName == "numFmts");
            if (numFmtsEl != null)
            {
                foreach (var nf in numFmtsEl.Elements().Where(e => e.Name.LocalName == "numFmt"))
                {
                    if (int.TryParse((string)nf.Attribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id))
                    {
                        numFmts[id] = (string)nf.Attribute("formatCode");
                    }
                }
            }

            var fonts = new List<(string Name, double Size, bool Bold, bool Italic, string ColorRgb)>();
            var fontsEl = doc.Root.Elements().FirstOrDefault(e => e.Name.LocalName == "fonts");
            if (fontsEl != null)
            {
                foreach (var f in fontsEl.Elements().Where(e => e.Name.LocalName == "font"))
                {
                    var bold = f.Elements().Any(e => e.Name.LocalName == "b" && (string)e.Attribute("val") != "0");
                    var italic = f.Elements().Any(e => e.Name.LocalName == "i" && (string)e.Attribute("val") != "0");
                    var szEl = f.Elements().FirstOrDefault(e => e.Name.LocalName == "sz");
                    var size = double.TryParse((string)szEl?.Attribute("val"), NumberStyles.Float, CultureInfo.InvariantCulture, out var parsedSize)
                        ? parsedSize
                        : CellStyleData.DefaultFontSize;
                    var nameEl = f.Elements().FirstOrDefault(e => e.Name.LocalName == "name");
                    var fontName = (string)nameEl?.Attribute("val") ?? CellStyleData.DefaultFontName;
                    var colorEl = f.Elements().FirstOrDefault(e => e.Name.LocalName == "color");
                    var rgb = CellStyleData.NormalizeRgb((string)colorEl?.Attribute("rgb"));
                    fonts.Add((fontName, size, bold, italic, rgb));
                }
            }

            var fills = new List<(SpreadsheetFillPattern Pattern, string ColorRgb)>();
            var fillsEl = doc.Root.Elements().FirstOrDefault(e => e.Name.LocalName == "fills");
            if (fillsEl != null)
            {
                foreach (var fill in fillsEl.Elements().Where(e => e.Name.LocalName == "fill"))
                {
                    var pf = fill.Elements().FirstOrDefault(e => e.Name.LocalName == "patternFill");
                    var patternType = (string)pf?.Attribute("patternType");
                    if (string.Equals(patternType, "solid", StringComparison.OrdinalIgnoreCase))
                    {
                        var fg = pf.Elements().FirstOrDefault(e => e.Name.LocalName == "fgColor");
                        var rgb = CellStyleData.NormalizeRgb((string)fg?.Attribute("rgb"));
                        fills.Add((SpreadsheetFillPattern.Solid, rgb));
                    }
                    else
                    {
                        fills.Add((SpreadsheetFillPattern.None, null));
                    }
                }
            }

            var borders = new List<(BorderEdgeStyle Left, BorderEdgeStyle Right, BorderEdgeStyle Top, BorderEdgeStyle Bottom)>();
            var bordersEl = doc.Root.Elements().FirstOrDefault(e => e.Name.LocalName == "borders");
            if (bordersEl != null)
            {
                foreach (var b in bordersEl.Elements().Where(e => e.Name.LocalName == "border"))
                {
                    borders.Add((
                        ParseBorderEdge(b.Elements().FirstOrDefault(e => e.Name.LocalName == "left")),
                        ParseBorderEdge(b.Elements().FirstOrDefault(e => e.Name.LocalName == "right")),
                        ParseBorderEdge(b.Elements().FirstOrDefault(e => e.Name.LocalName == "top")),
                        ParseBorderEdge(b.Elements().FirstOrDefault(e => e.Name.LocalName == "bottom"))));
                }
            }

            var cellXfsEl = doc.Root.Elements().FirstOrDefault(e => e.Name.LocalName == "cellXfs");
            if (cellXfsEl != null)
            {
                foreach (var xf in cellXfsEl.Elements().Where(e => e.Name.LocalName == "xf"))
                {
                    var style = new CellStyleData();

                    if (int.TryParse((string)xf.Attribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var numFmtId)
                        && numFmtId > 0)
                    {
                        style.NumberFormatId = numFmtId;
                        if (numFmts.TryGetValue(numFmtId, out var formatCode))
                            style.NumberFormat = formatCode;
                        else if (SpreadsheetBuiltInFormats.TryGetFormatCode(numFmtId, out var builtInCode))
                            style.NumberFormat = builtInCode;
                    }

                    if (int.TryParse((string)xf.Attribute("fontId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var fontId)
                        && fontId >= 0 && fontId < fonts.Count)
                    {
                        var f = fonts[fontId];
                        style.FontName = f.Name;
                        style.FontSize = f.Size;
                        style.Bold = f.Bold;
                        style.Italic = f.Italic;
                        style.FontColorRgb = f.ColorRgb;
                    }

                    if (int.TryParse((string)xf.Attribute("fillId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var fillId)
                        && fillId >= 0 && fillId < fills.Count)
                    {
                        var fl = fills[fillId];
                        style.FillPattern = fl.Pattern;
                        style.FillBackgroundRgb = fl.ColorRgb;
                    }

                    if (int.TryParse((string)xf.Attribute("borderId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var borderId)
                        && borderId >= 0 && borderId < borders.Count)
                    {
                        var bd = borders[borderId];
                        style.BorderLeft = bd.Left;
                        style.BorderRight = bd.Right;
                        style.BorderTop = bd.Top;
                        style.BorderBottom = bd.Bottom;
                    }

                    var align = xf.Elements().FirstOrDefault(e => e.Name.LocalName == "alignment");
                    if (align != null)
                    {
                        style.HorizontalAlignment = ParseHorizontalAlignment((string)align.Attribute("horizontal"));
                        style.VerticalAlignment = ParseVerticalAlignment((string)align.Attribute("vertical"));
                        style.WrapText = ParseBoolAttribute(align.Attribute("wrapText"), false);
                    }

                    var prot = xf.Elements().FirstOrDefault(e => e.Name.LocalName == "protection");
                    if (prot != null)
                    {
                        style.Locked = ParseBoolAttribute(prot.Attribute("locked"), true);
                    }

                    result.Add(style);
                }
            }

            return result;
        }

        private static void ParseWorksheet(
            XDocument doc,
            SpreadsheetWorksheet ws,
            List<string> sharedStrings,
            List<CellStyleData> styles,
            bool use1904DateSystem)
        {
            var root = doc.Root;
            if (root == null)
                return;

            // sheetPr / outlinePr
            var sheetPr = root.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetPr");
            var outlinePr = sheetPr?.Elements().FirstOrDefault(e => e.Name.LocalName == "outlinePr");
            if (outlinePr != null)
            {
                ws.OutlineApplyStyle = ParseBoolAttribute(outlinePr.Attribute("applyStyles"), false);
            }

            // sheetViews / pane
            var sheetViews = root.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetViews");
            var firstView = sheetViews?.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetView");
            var pane = firstView?.Elements().FirstOrDefault(e => e.Name.LocalName == "pane");
            if (pane != null && string.Equals((string)pane.Attribute("state"), "frozen", StringComparison.OrdinalIgnoreCase))
            {
                var ySplit = int.TryParse((string)pane.Attribute("ySplit"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var y) ? y : 0;
                var xSplit = int.TryParse((string)pane.Attribute("xSplit"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var x) ? x : 0;
                ws.FreezePanes(ySplit + 1, xSplit + 1);
            }

            // cols
            var colsEl = root.Elements().FirstOrDefault(e => e.Name.LocalName == "cols");
            if (colsEl != null)
            {
                foreach (var colEl in colsEl.Elements().Where(e => e.Name.LocalName == "col"))
                {
                    if (!int.TryParse((string)colEl.Attribute("min"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var minCol))
                        continue;
                    if (!int.TryParse((string)colEl.Attribute("max"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var maxCol))
                        maxCol = minCol;

                    // Avoid expanding huge Excel sentinel ranges (e.g. min=10 max=16384) unless small.
                    var cappedMax = Math.Min(maxCol, minCol + 512);
                    var hidden = ParseBoolAttribute(colEl.Attribute("hidden"), false);
                    var customWidth = ParseBoolAttribute(colEl.Attribute("customWidth"), false);
                    double? width = double.TryParse((string)colEl.Attribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out var w)
                        ? w
                        : (double?)null;
                    var hasStyle = int.TryParse((string)colEl.Attribute("style"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var styleIdx)
                                   && styleIdx >= 0 && styleIdx < styles.Count;

                    for (var c = minCol; c <= cappedMax; c++)
                    {
                        var col = ws.Column(c);
                        col.Hidden = hidden;
                        if (customWidth && width.HasValue)
                            col.Width = width.Value;
                        if (hasStyle)
                            col.Style = styles[styleIdx].Clone();
                    }
                }
            }

            // sheetData
            var sheetData = root.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetData");
            if (sheetData != null)
            {
                var sharedFormulas = new Dictionary<int, (int MasterRow, int MasterCol, string Formula)>();
                var sequentialRow = 0;
                foreach (var rowEl in sheetData.Elements().Where(e => e.Name.LocalName == "row"))
                {
                    var rowIdx = int.TryParse((string)rowEl.Attribute("r"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsedRow)
                        ? parsedRow
                        : sequentialRow + 1;
                    sequentialRow = rowIdx;

                    var hidden = ParseBoolAttribute(rowEl.Attribute("hidden"), false);
                    var collapsed = ParseBoolAttribute(rowEl.Attribute("collapsed"), false);
                    var outlineLevel = int.TryParse((string)rowEl.Attribute("outlineLevel"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var ol) ? ol : 0;
                    var customHeight = ParseBoolAttribute(rowEl.Attribute("customHeight"), false);
                    double? ht = double.TryParse((string)rowEl.Attribute("ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out var parsedHt)
                        ? parsedHt
                        : (double?)null;
                    var hasRowStyle = int.TryParse((string)rowEl.Attribute("s"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var rowStyleIdx)
                                      && rowStyleIdx >= 0 && rowStyleIdx < styles.Count;

                    if (hidden || collapsed || outlineLevel > 0 || (customHeight && ht.HasValue) || hasRowStyle)
                    {
                        var rowMeta = ws.Row(rowIdx);
                        rowMeta.Hidden = hidden;
                        rowMeta.Collapsed = collapsed;
                        rowMeta.OutlineLevel = outlineLevel;
                        if (customHeight && ht.HasValue)
                            rowMeta.CustomHeight = ht.Value;
                        if (hasRowStyle)
                            rowMeta.Style = styles[rowStyleIdx].Clone();
                    }

                    var sequentialCol = 0;
                    foreach (var cellEl in rowEl.Elements().Where(e => e.Name.LocalName == "c"))
                    {
                        var refAttr = (string)cellEl.Attribute("r");
                        int cRow;
                        int cCol;
                        if (!string.IsNullOrEmpty(refAttr) && SpreadsheetAddress.TryParseCell(refAttr, out cRow, out cCol))
                        {
                            sequentialCol = cCol;
                        }
                        else
                        {
                            cRow = rowIdx;
                            cCol = ++sequentialCol;
                        }

                        // Per OOXML, an explicit <c> without an s attribute uses cellXfs[0] (default style),
                        // not the row or column style.
                        var cell = ws.CreateCellRaw(cRow, cCol);

                        if (int.TryParse((string)cellEl.Attribute("s"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var cellStyleIdx)
                            && cellStyleIdx >= 0 && cellStyleIdx < styles.Count)
                        {
                            cell.Style = styles[cellStyleIdx].Clone();
                        }
                        else if (styles.Count > 0)
                        {
                            cell.Style = styles[0].Clone();
                        }

                        var formulaEl = cellEl.Elements().FirstOrDefault(e => e.Name.LocalName == "f");
                        if (formulaEl != null)
                        {
                            var formulaType = (string)formulaEl.Attribute("t");
                            var hasSi = int.TryParse((string)formulaEl.Attribute("si"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var si);
                            if (string.Equals(formulaType, "shared", StringComparison.OrdinalIgnoreCase) && hasSi)
                            {
                                if (!string.IsNullOrWhiteSpace(formulaEl.Value))
                                {
                                    sharedFormulas[si] = (cRow, cCol, formulaEl.Value);
                                    cell.Formula = formulaEl.Value;
                                }
                                else if (sharedFormulas.TryGetValue(si, out var master))
                                {
                                    cell.Formula = SpreadsheetAddress.OffsetFormulaReferences(
                                        master.Formula,
                                        cRow - master.MasterRow,
                                        cCol - master.MasterCol);
                                }
                            }
                            else if (!string.IsNullOrWhiteSpace(formulaEl.Value))
                            {
                                cell.Formula = formulaEl.Value;
                            }
                        }

                        var typeAttr = (string)cellEl.Attribute("t");
                        var valueEl = cellEl.Elements().FirstOrDefault(e => e.Name.LocalName == "v");

                        if (string.Equals(typeAttr, "s", StringComparison.Ordinal))
                        {
                            if (valueEl != null &&
                                int.TryParse(valueEl.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var ssIdx) &&
                                ssIdx >= 0 && ssIdx < sharedStrings.Count)
                            {
                                cell.Value = sharedStrings[ssIdx];
                            }
                        }
                        else if (string.Equals(typeAttr, "inlineStr", StringComparison.Ordinal))
                        {
                            var isEl = cellEl.Elements().FirstOrDefault(e => e.Name.LocalName == "is");
                            if (isEl != null)
                            {
                                cell.Value = ExtractRichText(isEl);
                            }
                        }
                        else if (string.Equals(typeAttr, "str", StringComparison.Ordinal))
                        {
                            cell.Value = valueEl != null ? DecodeSpreadsheetString(valueEl.Value) : null;
                        }
                        else if (string.Equals(typeAttr, "e", StringComparison.Ordinal))
                        {
                            cell.Value = valueEl?.Value;
                        }
                        else if (string.Equals(typeAttr, "b", StringComparison.Ordinal))
                        {
                            if (valueEl != null)
                            {
                                cell.Value = valueEl.Value == "1" ||
                                             string.Equals(valueEl.Value, "true", StringComparison.OrdinalIgnoreCase);
                            }
                        }
                        else if (valueEl != null && !string.IsNullOrEmpty(valueEl.Value))
                        {
                            if (double.TryParse(valueEl.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var num))
                            {
                                if (SpreadsheetBuiltInFormats.IsDateTimeFormat(cell.Style.NumberFormatId, cell.Style.NumberFormat) &&
                                    SpreadsheetBuiltInFormats.TryExcelSerialToDateTime(num, use1904DateSystem, out var dtValue))
                                {
                                    cell.Value = dtValue;
                                }
                                else
                                {
                                    cell.Value = num;
                                }
                            }
                            else
                            {
                                cell.Value = valueEl.Value;
                            }
                        }
                    }
                }
            }

            // sheetProtection
            var protEl = root.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetProtection");
            if (protEl != null)
            {
                ws.Protection.IsProtected = ParseBoolAttribute(protEl.Attribute("sheet"), false);
                ws.Protection.AllowEditObject = !ParseBoolAttribute(protEl.Attribute("objects"), false);
                ws.Protection.AllowEditScenarios = !ParseBoolAttribute(protEl.Attribute("scenarios"), false);
                ws.Protection.AllowSelectLockedCells = !ParseBoolAttribute(protEl.Attribute("selectLockedCells"), false);
                ws.Protection.AllowSelectUnlockedCells = !ParseBoolAttribute(protEl.Attribute("selectUnlockedCells"), false);
                ws.Protection.AllowFormatCells = !ParseBoolAttribute(protEl.Attribute("formatCells"), true);
                ws.Protection.AllowFormatColumns = !ParseBoolAttribute(protEl.Attribute("formatColumns"), true);
                ws.Protection.AllowFormatRows = !ParseBoolAttribute(protEl.Attribute("formatRows"), true);
                ws.Protection.AllowInsertColumns = !ParseBoolAttribute(protEl.Attribute("insertColumns"), true);
                ws.Protection.AllowInsertRows = !ParseBoolAttribute(protEl.Attribute("insertRows"), true);
                ws.Protection.AllowInsertHyperlinks = !ParseBoolAttribute(protEl.Attribute("insertHyperlinks"), true);
                ws.Protection.AllowDeleteColumns = !ParseBoolAttribute(protEl.Attribute("deleteColumns"), true);
                ws.Protection.AllowDeleteRows = !ParseBoolAttribute(protEl.Attribute("deleteRows"), true);
                ws.Protection.AllowSort = !ParseBoolAttribute(protEl.Attribute("sort"), true);
                ws.Protection.AllowAutoFilter = !ParseBoolAttribute(protEl.Attribute("autoFilter"), true);
                ws.Protection.AllowPivotTables = !ParseBoolAttribute(protEl.Attribute("pivotTables"), true);
            }

            // mergeCells
            var mergeCellsEl = root.Elements().FirstOrDefault(e => e.Name.LocalName == "mergeCells");
            if (mergeCellsEl != null)
            {
                foreach (var mc in mergeCellsEl.Elements().Where(e => e.Name.LocalName == "mergeCell"))
                {
                    var rangeStr = (string)mc.Attribute("ref");
                    if (SpreadsheetAddress.TryParseRange(rangeStr, out var r1, out var c1, out var r2, out var c2))
                    {
                        ws.AddMergedRangeDirect(new MergedCellRange(r1, c1, r2, c2));
                    }
                }
            }
        }

        private static BorderEdgeStyle ParseBorderEdge(XElement edgeEl)
        {
            if (edgeEl == null)
                return default;

            var styleStr = (string)edgeEl.Attribute("style");
            var colorEl = edgeEl.Elements().FirstOrDefault(e => e.Name.LocalName == "color");
            return new BorderEdgeStyle
            {
                Style = ParseBorderStyle(styleStr),
                ColorRgb = CellStyleData.NormalizeRgb((string)colorEl?.Attribute("rgb"))
            };
        }

        private static SpreadsheetBorderStyle ParseBorderStyle(string value)
        {
            if (string.IsNullOrEmpty(value))
                return SpreadsheetBorderStyle.None;

            switch (value.ToLowerInvariant())
            {
                case "thin":
                case "hair":
                case "dotted":
                case "dashed":
                    return SpreadsheetBorderStyle.Thin;
                case "medium":
                case "mediumdashed":
                    return SpreadsheetBorderStyle.Medium;
                case "thick":
                case "double":
                    return SpreadsheetBorderStyle.Thick;
                default:
                    return SpreadsheetBorderStyle.None;
            }
        }

        private static SpreadsheetHorizontalAlignment ParseHorizontalAlignment(string value)
        {
            if (string.IsNullOrEmpty(value))
                return SpreadsheetHorizontalAlignment.General;

            switch (value.ToLowerInvariant())
            {
                case "left": return SpreadsheetHorizontalAlignment.Left;
                case "center": return SpreadsheetHorizontalAlignment.Center;
                case "right": return SpreadsheetHorizontalAlignment.Right;
                default: return SpreadsheetHorizontalAlignment.General;
            }
        }

        private static SpreadsheetVerticalAlignment ParseVerticalAlignment(string value)
        {
            if (string.IsNullOrEmpty(value))
                return SpreadsheetVerticalAlignment.Bottom;

            switch (value.ToLowerInvariant())
            {
                case "top": return SpreadsheetVerticalAlignment.Top;
                case "center": return SpreadsheetVerticalAlignment.Center;
                default: return SpreadsheetVerticalAlignment.Bottom;
            }
        }

        private static bool ParseBoolAttribute(XAttribute attr, bool defaultValue)
        {
            if (attr == null)
                return defaultValue;

            var v = attr.Value.Trim();
            if (v == "1" || string.Equals(v, "true", StringComparison.OrdinalIgnoreCase))
                return true;
            if (v == "0" || string.Equals(v, "false", StringComparison.OrdinalIgnoreCase))
                return false;

            return defaultValue;
        }

        internal static XDocument LoadSafeXml(Stream stream)
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            };

            using (var reader = XmlReader.Create(stream, settings))
            {
                return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
            }
        }

        private static XDocument LoadXmlEntry(Dictionary<string, ZipArchiveEntry> entries, string partPath)
        {
            var normalized = NormalizePartPath(partPath);
            if (!entries.TryGetValue(normalized, out var entry))
                return null;

            using (var s = entry.Open())
            {
                return LoadSafeXml(s);
            }
        }

        internal static string NormalizePartPath(string path)
        {
            var cleaned = Uri.UnescapeDataString((path ?? string.Empty).Replace('\\', '/')).TrimStart('/');
            var parts = cleaned.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
            var stack = new Stack<string>();
            foreach (var part in parts)
            {
                if (part == ".") continue;
                if (part == "..")
                {
                    if (stack.Count > 0) stack.Pop();
                }
                else
                {
                    stack.Push(part);
                }
            }

            return string.Join("/", stack.Reverse());
        }

        internal static string GetDirectoryPart(string partPath)
        {
            var normalized = NormalizePartPath(partPath);
            var idx = normalized.LastIndexOf('/');
            return idx < 0 ? string.Empty : normalized.Substring(0, idx);
        }

        internal static string GetFileNamePart(string partPath)
        {
            var normalized = NormalizePartPath(partPath);
            var idx = normalized.LastIndexOf('/');
            return idx < 0 ? normalized : normalized.Substring(idx + 1);
        }

        internal static string CombinePartPath(string baseDir, string relativePath)
        {
            if (string.IsNullOrEmpty(baseDir))
                return NormalizePartPath(relativePath);

            return NormalizePartPath(baseDir + "/" + relativePath);
        }
    }
}
