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

            if (!string.IsNullOrEmpty(workbook.SourcePackagePath) && File.Exists(workbook.SourcePackagePath))
            {
                WriteWithSourcePackage(workbook, workbook.SourcePackagePath, outputStream);
                return;
            }

            WriteNew(workbook, outputStream);
        }

        private static void WriteNew(SpreadsheetWorkbook workbook, Stream outputStream)
        {
            var sharedStrings = new SharedStringBuilder();
            var styleTable = new StyleTableBuilder();

            var sheets = workbook.Worksheets.Count > 0
                ? workbook.Worksheets
                : new[] { new SpreadsheetWorksheet("Sheet1") };

            using (var archive = new ZipArchive(outputStream, ZipArchiveMode.Create, leaveOpen: true))
            {
                // Stream each worksheet directly into the archive before emitting shared strings and styles,
                // avoiding holding multiple full-sheet XML DOM trees in memory simultaneously.
                for (var i = 0; i < sheets.Count; i++)
                {
                    var partPath = $"xl/worksheets/sheet{i + 1}.xml";
                    WriteWorksheetEntry(archive, partPath, sheets[i], i == 0, workbook.Use1904DateSystem, sharedStrings, styleTable);
                    sheets[i].MarkSaved(partPath, $"rId{i + 1}");
                }

                WriteXmlEntry(archive, "[Content_Types].xml", BuildContentTypes(sheets.Count, sharedStrings.Count > 0));
                WriteXmlEntry(archive, "_rels/.rels", BuildRootRels());
                WriteXmlEntry(archive, "xl/workbook.xml", BuildWorkbookDocument(sheets, workbook.Use1904DateSystem));
                WriteXmlEntry(archive, "xl/_rels/workbook.xml.rels", BuildWorkbookRels(sheets.Count, sharedStrings.Count > 0));
                WriteXmlEntry(archive, "xl/styles.xml", styleTable.BuildDocument());

                if (sharedStrings.Count > 0)
                {
                    WriteXmlEntry(archive, "xl/sharedStrings.xml", sharedStrings.BuildDocument());
                }
            }
        }

        private static void WriteWithSourcePackage(SpreadsheetWorkbook workbook, string sourcePackagePath, Stream outputStream)
        {
            using (var sourceStream = new FileStream(sourcePackagePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var sourceArchive = new ZipArchive(sourceStream, ZipArchiveMode.Read))
            {
                var sourceEntries = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
                foreach (var entry in sourceArchive.Entries)
                {
                    var normalized = OoxmlSpreadsheetReader.NormalizePartPath(entry.FullName);
                    if (!sourceEntries.ContainsKey(normalized))
                        sourceEntries[normalized] = entry;
                }

                var workbookPath = ResolveWorkbookPathFromEntries(sourceEntries);
                var workbookDoc = LoadSafeXmlEntry(sourceEntries, workbookPath);
                var contentTypesDoc = LoadSafeXmlEntry(sourceEntries, "[Content_Types].xml");
                if (workbookDoc?.Root == null || contentTypesDoc?.Root == null)
                {
                    WriteNew(workbook, outputStream);
                    return;
                }

                var workbookDir = OoxmlSpreadsheetReader.GetDirectoryPart(workbookPath);
                var workbookRelsPath = OoxmlSpreadsheetReader.CombinePartPath(
                    workbookDir,
                    "_rels/" + OoxmlSpreadsheetReader.GetFileNamePart(workbookPath) + ".rels");
                var workbookRelsDoc = LoadSafeXmlEntry(sourceEntries, workbookRelsPath)
                    ?? new XDocument(new XDeclaration("1.0", "utf-8", "yes"), new XElement(NsPkgRel + "Relationships"));

                var stylesPath = FindRelationshipTarget(workbookRelsDoc, workbookDir, "/styles")
                    ?? OoxmlSpreadsheetReader.CombinePartPath(workbookDir, "styles.xml");
                var existingStylesDoc = LoadSafeXmlEntry(sourceEntries, stylesPath);

                var sharedStringsPath = FindRelationshipTarget(workbookRelsDoc, workbookDir, "/sharedStrings")
                    ?? OoxmlSpreadsheetReader.CombinePartPath(workbookDir, "sharedStrings.xml");
                var existingSharedStringsDoc = LoadSafeXmlEntry(sourceEntries, sharedStringsPath);
                var hadSharedStringsPart = sourceEntries.ContainsKey(sharedStringsPath);

                var calcChainPath = FindRelationshipTarget(workbookRelsDoc, workbookDir, "/calcChain");

                var sharedStrings = SharedStringBuilder.FromExisting(existingSharedStringsDoc);
                var styleTable = StyleTableBuilder.FromExisting(existingStylesDoc);

                var wbNs = workbookDoc.Root.Name.Namespace;
                if (wbNs == XNamespace.None) wbNs = NsMain;
                var relsNs = workbookRelsDoc.Root.Name.Namespace;
                if (relsNs == XNamespace.None) relsNs = NsPkgRel;
                var ctNs = contentTypesDoc.Root.Name.Namespace;
                if (ctNs == XNamespace.None) ctNs = NsContentTypes;

                var sheetsEl = workbookDoc.Root.Elements().FirstOrDefault(e => e.Name.LocalName == "sheets");
                if (sheetsEl == null)
                {
                    sheetsEl = new XElement(wbNs + "sheets");
                    workbookDoc.Root.Add(sheetsEl);
                }

                var maxSheetId = 0;
                foreach (var sheetEl in sheetsEl.Elements().Where(e => e.Name.LocalName == "sheet"))
                {
                    if (int.TryParse((string)sheetEl.Attribute("sheetId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var sid) && sid > maxSheetId)
                        maxSheetId = sid;
                }

                var usedRelIds = new HashSet<string>(
                    workbookRelsDoc.Root.Elements()
                        .Where(e => e.Name.LocalName == "Relationship")
                        .Select(e => (string)e.Attribute("Id"))
                        .Where(id => !string.IsNullOrEmpty(id)),
                    StringComparer.OrdinalIgnoreCase);

                var usedPartPaths = new HashSet<string>(sourceEntries.Keys, StringComparer.OrdinalIgnoreCase);

                var modifiedSheetParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var anyNewOrModifiedWithFormulas = false;
                var anyExistingModified = false;

                foreach (var ws in workbook.Worksheets)
                {
                    if (ws.SourcePartPath != null)
                    {
                        if (ws.IsModified)
                        {
                            modifiedSheetParts.Add(OoxmlSpreadsheetReader.NormalizePartPath(ws.SourcePartPath));
                            anyExistingModified = true;
                            if (ws.HasFormulas)
                                anyNewOrModifiedWithFormulas = true;
                        }

                        if (!string.Equals(ws.Name, ws.SourceOriginalName, StringComparison.Ordinal) && !string.IsNullOrEmpty(ws.SourceRelId))
                        {
                            var matchingSheetEl = sheetsEl.Elements()
                                .FirstOrDefault(e => e.Name.LocalName == "sheet" &&
                                    string.Equals(
                                        (string)e.Attribute(NsRel + "id") ?? e.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value,
                                        ws.SourceRelId,
                                        StringComparison.Ordinal));
                            matchingSheetEl?.SetAttributeValue("name", SanitizeXmlText(ws.Name));
                        }
                    }
                    else if (ws.HasFormulas)
                    {
                        anyNewOrModifiedWithFormulas = true;
                    }
                }

                var dropCalcChain = !string.IsNullOrEmpty(calcChainPath) && (anyNewOrModifiedWithFormulas || anyExistingModified);
                if (dropCalcChain)
                {
                    RemoveRelationshipsBySuffix(workbookRelsDoc, "/calcChain");
                    RemoveContentTypeOverride(contentTypesDoc, "/" + calcChainPath);
                }

                var replacedParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                {
                    "[Content_Types].xml",
                    workbookPath,
                    workbookRelsPath,
                    stylesPath
                };

                if (hadSharedStringsPart)
                    replacedParts.Add(sharedStringsPath);
                if (dropCalcChain)
                    replacedParts.Add(calcChainPath);
                foreach (var modPath in modifiedSheetParts)
                    replacedParts.Add(modPath);

                using (var destArchive = new ZipArchive(outputStream, ZipArchiveMode.Create, leaveOpen: true))
                {
                    // 1. Copy every untouched original package part verbatim (charts, tables, drawings,
                    //    comments, themes, defined names, untouched sheets, worksheet .rels, etc.).
                    foreach (var kv in sourceEntries)
                    {
                        if (replacedParts.Contains(kv.Key))
                            continue;

                        var destEntry = destArchive.CreateEntry(kv.Value.FullName, CompressionLevel.Optimal);
                        using (var src = kv.Value.Open())
                        using (var dst = destEntry.Open())
                        {
                            src.CopyTo(dst);
                        }
                    }

                    // 2. Rewrite any modified existing worksheets and stream newly added worksheets.
                    var nextSheetFileNumber = 1;
                    var nextRelNumber = 1;

                    for (var i = 0; i < workbook.Worksheets.Count; i++)
                    {
                        var ws = workbook.Worksheets[i];
                        if (ws.SourcePartPath != null)
                        {
                            if (ws.IsModified)
                            {
                                var normalizedPart = OoxmlSpreadsheetReader.NormalizePartPath(ws.SourcePartPath);
                                WriteWorksheetEntry(destArchive, normalizedPart, ws, i == 0, workbook.Use1904DateSystem, sharedStrings, styleTable);
                                ws.MarkSaved(normalizedPart, ws.SourceRelId);
                            }

                            continue;
                        }

                        // Allocate unique part path, sheetId, and r:id for newly added worksheet.
                        string newPartPath;
                        string relativeSheetTarget;
                        do
                        {
                            relativeSheetTarget = $"worksheets/sheet{nextSheetFileNumber++}.xml";
                            newPartPath = OoxmlSpreadsheetReader.CombinePartPath(workbookDir, relativeSheetTarget);
                        }
                        while (usedPartPaths.Contains(newPartPath));
                        usedPartPaths.Add(newPartPath);

                        string newRelId;
                        do
                        {
                            newRelId = $"rId{nextRelNumber++}";
                        }
                        while (usedRelIds.Contains(newRelId));
                        usedRelIds.Add(newRelId);

                        var newSheetId = ++maxSheetId;

                        WriteWorksheetEntry(destArchive, newPartPath, ws, i == 0 && sheetsEl.Elements().All(e => e.Name.LocalName != "sheet"), workbook.Use1904DateSystem, sharedStrings, styleTable);
                        ws.MarkSaved(newPartPath, newRelId);

                        sheetsEl.Add(new XElement(wbNs + "sheet",
                            new XAttribute("name", SanitizeXmlText(ws.Name)),
                            new XAttribute("sheetId", newSheetId.ToString(CultureInfo.InvariantCulture)),
                            new XAttribute(NsRel + "id", newRelId)));

                        workbookRelsDoc.Root.Add(new XElement(relsNs + "Relationship",
                            new XAttribute("Id", newRelId),
                            new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"),
                            new XAttribute("Target", relativeSheetTarget)));

                        EnsureContentTypeOverride(
                            contentTypesDoc,
                            ctNs,
                            "/" + newPartPath,
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
                    }

                    // 3. Emit updated sharedStrings.xml (creating relationship/content-type if newly introduced).
                    if (hadSharedStringsPart || sharedStrings.Count > 0)
                    {
                        var updatedSharedStringsDoc = existingSharedStringsDoc != null
                            ? sharedStrings.MergeInto(existingSharedStringsDoc)
                            : sharedStrings.BuildDocument();

                        WriteXmlEntry(destArchive, sharedStringsPath, updatedSharedStringsDoc);

                        if (!hadSharedStringsPart)
                        {
                            string ssRelId;
                            do
                            {
                                ssRelId = $"rId{nextRelNumber++}";
                            }
                            while (usedRelIds.Contains(ssRelId));
                            usedRelIds.Add(ssRelId);

                            var ssTarget = GetRelativeTargetFromDir(workbookDir, sharedStringsPath);
                            workbookRelsDoc.Root.Add(new XElement(relsNs + "Relationship",
                                new XAttribute("Id", ssRelId),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"),
                                new XAttribute("Target", ssTarget)));

                            EnsureContentTypeOverride(
                                contentTypesDoc,
                                ctNs,
                                "/" + sharedStringsPath,
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
                        }
                    }

                    // 4. Emit updated styles.xml (preserving existing styles and appending new ones after base indices).
                    var updatedStylesDoc = existingStylesDoc != null
                        ? styleTable.MergeInto(existingStylesDoc)
                        : styleTable.BuildDocument();
                    WriteXmlEntry(destArchive, stylesPath, updatedStylesDoc);

                    if (!sourceEntries.ContainsKey(stylesPath))
                    {
                        if (FindRelationshipTarget(workbookRelsDoc, workbookDir, "/styles") == null)
                        {
                            string stRelId;
                            do
                            {
                                stRelId = $"rId{nextRelNumber++}";
                            }
                            while (usedRelIds.Contains(stRelId));
                            usedRelIds.Add(stRelId);

                            workbookRelsDoc.Root.Add(new XElement(relsNs + "Relationship",
                                new XAttribute("Id", stRelId),
                                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"),
                                new XAttribute("Target", GetRelativeTargetFromDir(workbookDir, stylesPath))));
                        }

                        EnsureContentTypeOverride(
                            contentTypesDoc,
                            ctNs,
                            "/" + stylesPath,
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
                    }

                    // 5. Emit updated workbook, workbook rels, and [Content_Types].xml.
                    WriteXmlEntry(destArchive, workbookPath, workbookDoc);
                    WriteXmlEntry(destArchive, workbookRelsPath, workbookRelsDoc);
                    WriteXmlEntry(destArchive, "[Content_Types].xml", contentTypesDoc);
                }
            }
        }

        private static string ResolveWorkbookPathFromEntries(Dictionary<string, ZipArchiveEntry> entries)
        {
            var rootRels = LoadSafeXmlEntry(entries, "_rels/.rels");
            if (rootRels?.Root != null)
            {
                foreach (var rel in rootRels.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
                {
                    var type = (string)rel.Attribute("Type") ?? string.Empty;
                    if (type.EndsWith("/officeDocument", StringComparison.OrdinalIgnoreCase))
                    {
                        var target = (string)rel.Attribute("Target");
                        if (!string.IsNullOrWhiteSpace(target))
                            return OoxmlSpreadsheetReader.NormalizePartPath(target);
                    }
                }
            }

            return "xl/workbook.xml";
        }

        private static XDocument LoadSafeXmlEntry(Dictionary<string, ZipArchiveEntry> entries, string partPath)
        {
            var normalized = OoxmlSpreadsheetReader.NormalizePartPath(partPath);
            if (!entries.TryGetValue(normalized, out var entry))
                return null;

            using (var s = entry.Open())
            {
                return OoxmlSpreadsheetReader.LoadSafeXml(s);
            }
        }

        private static string FindRelationshipTarget(XDocument relsDoc, string baseDir, string typeSuffix)
        {
            if (relsDoc?.Root == null)
                return null;

            foreach (var rel in relsDoc.Root.Elements().Where(e => e.Name.LocalName == "Relationship"))
            {
                var type = (string)rel.Attribute("Type") ?? string.Empty;
                if (!type.EndsWith(typeSuffix, StringComparison.OrdinalIgnoreCase))
                    continue;

                var target = (string)rel.Attribute("Target");
                if (string.IsNullOrEmpty(target))
                    continue;

                return target.StartsWith("/", StringComparison.Ordinal)
                    ? OoxmlSpreadsheetReader.NormalizePartPath(target)
                    : OoxmlSpreadsheetReader.CombinePartPath(baseDir, target);
            }

            return null;
        }

        private static string GetRelativeTargetFromDir(string baseDir, string fullPartPath)
        {
            var normalizedFull = OoxmlSpreadsheetReader.NormalizePartPath(fullPartPath);
            if (string.IsNullOrEmpty(baseDir))
                return normalizedFull;

            var prefix = baseDir.TrimEnd('/') + "/";
            if (normalizedFull.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                return normalizedFull.Substring(prefix.Length);

            return "/" + normalizedFull;
        }

        private static void RemoveRelationshipsBySuffix(XDocument relsDoc, string typeSuffix)
        {
            if (relsDoc?.Root == null)
                return;

            var toRemove = relsDoc.Root.Elements()
                .Where(e => e.Name.LocalName == "Relationship" &&
                            (((string)e.Attribute("Type")) ?? string.Empty).EndsWith(typeSuffix, StringComparison.OrdinalIgnoreCase))
                .ToList();
            foreach (var el in toRemove)
                el.Remove();
        }

        private static void RemoveContentTypeOverride(XDocument contentTypesDoc, string partName)
        {
            if (contentTypesDoc?.Root == null)
                return;

            var toRemove = contentTypesDoc.Root.Elements()
                .Where(e => e.Name.LocalName == "Override" &&
                            string.Equals((string)e.Attribute("PartName"), partName, StringComparison.OrdinalIgnoreCase))
                .ToList();
            foreach (var el in toRemove)
                el.Remove();
        }

        private static void EnsureContentTypeOverride(XDocument contentTypesDoc, XNamespace ctNs, string partName, string contentType)
        {
            var existing = contentTypesDoc.Root.Elements()
                .FirstOrDefault(e => e.Name.LocalName == "Override" &&
                                     string.Equals((string)e.Attribute("PartName"), partName, StringComparison.OrdinalIgnoreCase));
            if (existing != null)
            {
                existing.SetAttributeValue("ContentType", contentType);
                return;
            }

            contentTypesDoc.Root.Add(new XElement(ctNs + "Override",
                new XAttribute("PartName", partName),
                new XAttribute("ContentType", contentType)));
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

        private static XDocument BuildWorkbookDocument(IReadOnlyList<SpreadsheetWorksheet> sheets, bool use1904DateSystem)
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
                new XAttribute(XNamespace.Xmlns + "r", NsRel.NamespaceName));

            if (use1904DateSystem)
            {
                root.Add(new XElement(NsMain + "workbookPr", new XAttribute("date1904", "1")));
            }

            root.Add(sheetsEl);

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

        private static void WriteWorksheetEntry(
            ZipArchive archive,
            string entryName,
            SpreadsheetWorksheet worksheet,
            bool isFirstSheet,
            bool use1904DateSystem,
            SharedStringBuilder sharedStrings,
            StyleTableBuilder styleTable)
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
                writer.WriteStartDocument(standalone: true);
                writer.WriteStartElement("worksheet", NsMain.NamespaceName);
                writer.WriteAttributeString("xmlns", "r", null, NsRel.NamespaceName);

                // 1. sheetPr
                if (worksheet.OutlineApplyStyle)
                {
                    writer.WriteStartElement("sheetPr", NsMain.NamespaceName);
                    writer.WriteStartElement("outlinePr", NsMain.NamespaceName);
                    writer.WriteAttributeString("applyStyles", "1");
                    writer.WriteEndElement();
                    writer.WriteEndElement();
                }

                // 2. dimension
                var dim = worksheet.Dimension;
                writer.WriteStartElement("dimension", NsMain.NamespaceName);
                writer.WriteAttributeString("ref", dim != null ? dim.Address : "A1");
                writer.WriteEndElement();

                // 3. sheetViews
                writer.WriteStartElement("sheetViews", NsMain.NamespaceName);
                writer.WriteStartElement("sheetView", NsMain.NamespaceName);
                writer.WriteAttributeString("workbookViewId", "0");
                if (isFirstSheet)
                    writer.WriteAttributeString("tabSelected", "1");

                if (worksheet.FreezeRow > 1 || worksheet.FreezeColumn > 1)
                {
                    var ySplit = Math.Max(0, worksheet.FreezeRow - 1);
                    var xSplit = Math.Max(0, worksheet.FreezeColumn - 1);
                    var topLeftRow = ySplit + 1;
                    var topLeftCol = xSplit + 1;
                    var activePane = xSplit > 0 && ySplit > 0
                        ? "bottomRight"
                        : ySplit > 0 ? "bottomLeft" : "topRight";

                    writer.WriteStartElement("pane", NsMain.NamespaceName);
                    if (xSplit > 0) writer.WriteAttributeString("xSplit", xSplit.ToString(CultureInfo.InvariantCulture));
                    if (ySplit > 0) writer.WriteAttributeString("ySplit", ySplit.ToString(CultureInfo.InvariantCulture));
                    writer.WriteAttributeString("topLeftCell", SpreadsheetAddress.FormatCell(topLeftRow, topLeftCol));
                    writer.WriteAttributeString("activePane", activePane);
                    writer.WriteAttributeString("state", "frozen");
                    writer.WriteEndElement();

                    writer.WriteStartElement("selection", NsMain.NamespaceName);
                    writer.WriteAttributeString("pane", activePane);
                    writer.WriteAttributeString("activeCell", "A1");
                    writer.WriteAttributeString("sqref", "A1");
                    writer.WriteEndElement();
                }

                writer.WriteEndElement(); // sheetView
                writer.WriteEndElement(); // sheetViews

                // 4. sheetFormatPr
                var maxOutlineLevel = worksheet.RowsMap.Count > 0
                    ? worksheet.RowsMap.Values.Max(r => r.OutlineLevel)
                    : 0;
                writer.WriteStartElement("sheetFormatPr", NsMain.NamespaceName);
                writer.WriteAttributeString("defaultRowHeight", "15");
                if (maxOutlineLevel > 0)
                    writer.WriteAttributeString("outlineLevelRow", maxOutlineLevel.ToString(CultureInfo.InvariantCulture));
                writer.WriteEndElement();

                // 5. cols
                var nonDefaultCols = worksheet.ColumnsMap.Values
                    .Where(c => c.HasNonDefaultProperties)
                    .OrderBy(c => c.ColumnIndex)
                    .ToList();
                if (nonDefaultCols.Count > 0)
                {
                    writer.WriteStartElement("cols", NsMain.NamespaceName);
                    foreach (var col in nonDefaultCols)
                    {
                        var colIdxStr = col.ColumnIndex.ToString(CultureInfo.InvariantCulture);
                        writer.WriteStartElement("col", NsMain.NamespaceName);
                        writer.WriteAttributeString("min", colIdxStr);
                        writer.WriteAttributeString("max", colIdxStr);
                        writer.WriteAttributeString("width", (col.Width ?? SpreadsheetColumn.DefaultWidth).ToString("0.##", CultureInfo.InvariantCulture));

                        if (col.Width.HasValue)
                            writer.WriteAttributeString("customWidth", "1");
                        if (col.Hidden)
                            writer.WriteAttributeString("hidden", "1");
                        if (!col.Style.IsDefault())
                            writer.WriteAttributeString("style", styleTable.GetOrAddStyle(col.Style).ToString(CultureInfo.InvariantCulture));

                        writer.WriteEndElement();
                    }

                    writer.WriteEndElement(); // cols
                }

                // 6. sheetData
                writer.WriteStartElement("sheetData", NsMain.NamespaceName);
                var allRowNumbers = new SortedSet<int>(worksheet.RowBucketsMap.Keys);
                foreach (var r in worksheet.RowsMap.Values)
                {
                    if (r.HasNonDefaultProperties)
                        allRowNumbers.Add(r.RowIndex);
                }

                var sortedRowCells = new List<SpreadsheetCell>();
                foreach (var rowNum in allRowNumbers)
                {
                    writer.WriteStartElement("row", NsMain.NamespaceName);
                    writer.WriteAttributeString("r", rowNum.ToString(CultureInfo.InvariantCulture));

                    if (worksheet.RowsMap.TryGetValue(rowNum, out var rowMeta))
                    {
                        if (!rowMeta.Style.IsDefault())
                        {
                            var styleIdx = styleTable.GetOrAddStyle(rowMeta.Style);
                            writer.WriteAttributeString("s", styleIdx.ToString(CultureInfo.InvariantCulture));
                            writer.WriteAttributeString("customFormat", "1");
                        }

                        if (rowMeta.CustomHeight.HasValue)
                        {
                            writer.WriteAttributeString("ht", rowMeta.CustomHeight.Value.ToString("0.##", CultureInfo.InvariantCulture));
                            writer.WriteAttributeString("customHeight", "1");
                        }

                        // hidden and collapsed are independent OOXML flags: a visible summary row may set collapsed="1".
                        if (rowMeta.Hidden)
                            writer.WriteAttributeString("hidden", "1");

                        if (rowMeta.OutlineLevel > 0)
                            writer.WriteAttributeString("outlineLevel", rowMeta.OutlineLevel.ToString(CultureInfo.InvariantCulture));

                        if (rowMeta.Collapsed)
                            writer.WriteAttributeString("collapsed", "1");
                    }

                    if (worksheet.RowBucketsMap.TryGetValue(rowNum, out var bucket) && bucket.Cells.Count > 0)
                    {
                        sortedRowCells.Clear();
                        foreach (var cell in bucket.Cells.Values)
                            sortedRowCells.Add(cell);
                        sortedRowCells.Sort((a, b) => a.Column.CompareTo(b.Column));

                        for (var cIdx = 0; cIdx < sortedRowCells.Count; cIdx++)
                        {
                            WriteCellElement(writer, sortedRowCells[cIdx], use1904DateSystem, sharedStrings, styleTable);
                        }
                    }

                    writer.WriteEndElement(); // row
                }

                writer.WriteEndElement(); // sheetData

                // 7. sheetProtection (must follow sheetData and precede mergeCells)
                if (worksheet.Protection.IsProtected)
                {
                    WriteProtectionElement(writer, worksheet.Protection);
                }

                // 8. mergeCells
                if (worksheet.MergedCells.Count > 0)
                {
                    writer.WriteStartElement("mergeCells", NsMain.NamespaceName);
                    writer.WriteAttributeString("count", worksheet.MergedCells.Count.ToString(CultureInfo.InvariantCulture));
                    foreach (var merge in worksheet.MergedCells)
                    {
                        writer.WriteStartElement("mergeCell", NsMain.NamespaceName);
                        writer.WriteAttributeString("ref", merge.Address);
                        writer.WriteEndElement();
                    }

                    writer.WriteEndElement();
                }

                writer.WriteEndElement(); // worksheet
                writer.WriteEndDocument();
            }
        }

        private static void WriteCellElement(
            XmlWriter writer,
            SpreadsheetCell cell,
            bool use1904DateSystem,
            SharedStringBuilder sharedStrings,
            StyleTableBuilder styleTable)
        {
            var hasFormula = !string.IsNullOrEmpty(cell.Formula);
            var hasValue = cell.Value != null;
            var styleIdx = cell.Style.IsDefault() ? 0 : styleTable.GetOrAddStyle(cell.Style);

            if (!hasFormula && !hasValue && styleIdx == 0)
                return;

            writer.WriteStartElement("c", NsMain.NamespaceName);
            writer.WriteAttributeString("r", cell.Address);

            if (styleIdx != 0)
                writer.WriteAttributeString("s", styleIdx.ToString(CultureInfo.InvariantCulture));

            if (hasFormula)
            {
                var cleanFormula = cell.Formula.StartsWith("=", StringComparison.Ordinal)
                    ? cell.Formula.Substring(1)
                    : cell.Formula;

                if (hasValue)
                {
                    WriteCachedFormulaCellTypeAttribute(writer, cell.Value, out var cachedValueText);
                    writer.WriteElementString("f", NsMain.NamespaceName, SanitizeXmlText(cleanFormula));
                    if (cachedValueText != null)
                        writer.WriteElementString("v", NsMain.NamespaceName, cachedValueText);
                }
                else
                {
                    writer.WriteElementString("f", NsMain.NamespaceName, SanitizeXmlText(cleanFormula));
                }

                writer.WriteEndElement();
                return;
            }

            if (!hasValue)
            {
                writer.WriteEndElement();
                return;
            }

            switch (cell.Value)
            {
                case string s:
                    writer.WriteAttributeString("t", "s");
                    writer.WriteElementString("v", NsMain.NamespaceName, sharedStrings.GetOrAdd(s).ToString(CultureInfo.InvariantCulture));
                    break;
                case bool b:
                    writer.WriteAttributeString("t", "b");
                    writer.WriteElementString("v", NsMain.NamespaceName, b ? "1" : "0");
                    break;
                case double d when !double.IsNaN(d) && !double.IsInfinity(d):
                    writer.WriteElementString("v", NsMain.NamespaceName, d.ToString("R", CultureInfo.InvariantCulture));
                    break;
                case float f when !float.IsNaN(f) && !float.IsInfinity(f):
                    writer.WriteElementString("v", NsMain.NamespaceName, f.ToString("R", CultureInfo.InvariantCulture));
                    break;
                case decimal dec:
                    writer.WriteElementString("v", NsMain.NamespaceName, dec.ToString(CultureInfo.InvariantCulture));
                    break;
                case int i:
                    writer.WriteElementString("v", NsMain.NamespaceName, i.ToString(CultureInfo.InvariantCulture));
                    break;
                case long l:
                    writer.WriteElementString("v", NsMain.NamespaceName, l.ToString(CultureInfo.InvariantCulture));
                    break;
                case short sh:
                    writer.WriteElementString("v", NsMain.NamespaceName, sh.ToString(CultureInfo.InvariantCulture));
                    break;
                case byte by:
                    writer.WriteElementString("v", NsMain.NamespaceName, by.ToString(CultureInfo.InvariantCulture));
                    break;
                case DateTime dt:
                    writer.WriteElementString("v", NsMain.NamespaceName,
                        SpreadsheetBuiltInFormats.DateTimeToExcelSerial(dt, use1904DateSystem).ToString("R", CultureInfo.InvariantCulture));
                    break;
                default:
                    var fallback = Convert.ToString(cell.Value, CultureInfo.InvariantCulture) ?? string.Empty;
                    writer.WriteAttributeString("t", "s");
                    writer.WriteElementString("v", NsMain.NamespaceName, sharedStrings.GetOrAdd(fallback).ToString(CultureInfo.InvariantCulture));
                    break;
            }

            writer.WriteEndElement();
        }

        private static void WriteCachedFormulaCellTypeAttribute(XmlWriter writer, object value, out string valueText)
        {
            switch (value)
            {
                case string s:
                    writer.WriteAttributeString("t", "str");
                    valueText = EncodeSpreadsheetString(s);
                    break;
                case bool b:
                    writer.WriteAttributeString("t", "b");
                    valueText = b ? "1" : "0";
                    break;
                case double d when !double.IsNaN(d) && !double.IsInfinity(d):
                    valueText = d.ToString("R", CultureInfo.InvariantCulture);
                    break;
                case int i:
                    valueText = i.ToString(CultureInfo.InvariantCulture);
                    break;
                case long l:
                    valueText = l.ToString(CultureInfo.InvariantCulture);
                    break;
                case decimal dec:
                    valueText = dec.ToString(CultureInfo.InvariantCulture);
                    break;
                default:
                    writer.WriteAttributeString("t", "str");
                    valueText = EncodeSpreadsheetString(Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty);
                    break;
            }
        }

        private static void WriteProtectionElement(XmlWriter writer, SpreadsheetProtection p)
        {
            writer.WriteStartElement("sheetProtection", NsMain.NamespaceName);
            writer.WriteAttributeString("sheet", "1");

            // Per ECMA-376 §18.3.1.85:
            // objects & scenarios default to 0 (allowed), so set "1" when disallowed.
            if (!p.AllowEditObject) writer.WriteAttributeString("objects", "1");
            if (!p.AllowEditScenarios) writer.WriteAttributeString("scenarios", "1");

            // selectLockedCells & selectUnlockedCells default to 0 (allowed), so set "1" when disallowed.
            if (!p.AllowSelectLockedCells) writer.WriteAttributeString("selectLockedCells", "1");
            if (!p.AllowSelectUnlockedCells) writer.WriteAttributeString("selectUnlockedCells", "1");

            // Remaining flags default to 1 (disallowed), so set "0" when allowed.
            if (p.AllowFormatCells) writer.WriteAttributeString("formatCells", "0");
            if (p.AllowFormatColumns) writer.WriteAttributeString("formatColumns", "0");
            if (p.AllowFormatRows) writer.WriteAttributeString("formatRows", "0");
            if (p.AllowInsertColumns) writer.WriteAttributeString("insertColumns", "0");
            if (p.AllowInsertRows) writer.WriteAttributeString("insertRows", "0");
            if (p.AllowInsertHyperlinks) writer.WriteAttributeString("insertHyperlinks", "0");
            if (p.AllowDeleteColumns) writer.WriteAttributeString("deleteColumns", "0");
            if (p.AllowDeleteRows) writer.WriteAttributeString("deleteRows", "0");
            if (p.AllowSort) writer.WriteAttributeString("sort", "0");
            if (p.AllowAutoFilter) writer.WriteAttributeString("autoFilter", "0");
            if (p.AllowPivotTables) writer.WriteAttributeString("pivotTables", "0");

            writer.WriteEndElement();
        }

        internal static string SanitizeXmlText(string input)
        {
            if (string.IsNullOrEmpty(input))
                return string.Empty;

            StringBuilder sb = null;
            for (var i = 0; i < input.Length; i++)
            {
                var ch = input[i];
                if (char.IsHighSurrogate(ch))
                {
                    if (i + 1 < input.Length && char.IsLowSurrogate(input[i + 1]))
                    {
                        if (sb != null)
                        {
                            sb.Append(ch);
                            sb.Append(input[i + 1]);
                        }

                        i++;
                        continue;
                    }

                    if (sb == null)
                    {
                        sb = new StringBuilder(input.Length);
                        sb.Append(input, 0, i);
                    }

                    continue;
                }

                if (char.IsLowSurrogate(ch))
                {
                    if (sb == null)
                    {
                        sb = new StringBuilder(input.Length);
                        sb.Append(input, 0, i);
                    }

                    continue;
                }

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

        /// <summary>
        /// Encodes text for OOXML SpreadsheetML ST_Xstring elements (shared strings and cached formula strings):
        /// preserves valid UTF-16 surrogate pairs, drops unpaired surrogates / non-characters, encodes CR and XML-illegal
        /// control characters as <c>_xHHHH_</c>, and escapes literal <c>_xHHHH_</c> introducers as <c>_x005F_</c>.
        /// </summary>
        internal static string EncodeSpreadsheetString(string input)
        {
            if (string.IsNullOrEmpty(input))
                return string.Empty;

            StringBuilder sb = null;
            for (var i = 0; i < input.Length; i++)
            {
                var ch = input[i];
                if (char.IsHighSurrogate(ch))
                {
                    if (i + 1 < input.Length && char.IsLowSurrogate(input[i + 1]))
                    {
                        if (sb != null)
                        {
                            sb.Append(ch);
                            sb.Append(input[i + 1]);
                        }

                        i++;
                        continue;
                    }

                    if (sb == null)
                    {
                        sb = new StringBuilder(input.Length + 8);
                        sb.Append(input, 0, i);
                    }

                    continue;
                }

                if (char.IsLowSurrogate(ch) || ch == 0xFFFE || ch == 0xFFFF)
                {
                    if (sb == null)
                    {
                        sb = new StringBuilder(input.Length + 8);
                        sb.Append(input, 0, i);
                    }

                    continue;
                }

                // Encode CR (0x0D) and XML 1.0 illegal control characters (0x00..0x08, 0x0B, 0x0C, 0x0E..0x1F) as _xHHHH_.
                if (ch == 0xD || (ch < 0x20 && ch != 0x9 && ch != 0xA))
                {
                    if (sb == null)
                    {
                        sb = new StringBuilder(input.Length + 8);
                        sb.Append(input, 0, i);
                    }

                    sb.Append("_x");
                    sb.Append(((int)ch).ToString("X4", CultureInfo.InvariantCulture));
                    sb.Append('_');
                    continue;
                }

                // Escape literal _xHHHH_ introducer so Excel does not decode it on open.
                if (ch == '_' &&
                    i + 6 < input.Length &&
                    input[i + 1] == 'x' &&
                    input[i + 6] == '_' &&
                    OoxmlSpreadsheetReader.TryParseHex4(input, i + 2, out _))
                {
                    if (sb == null)
                    {
                        sb = new StringBuilder(input.Length + 8);
                        sb.Append(input, 0, i);
                    }

                    sb.Append("_x005F_");
                    continue;
                }

                sb?.Append(ch);
            }

            return sb != null ? sb.ToString() : input;
        }

        private sealed class SharedStringBuilder
        {
            private readonly Dictionary<string, int> indexMap = new Dictionary<string, int>(StringComparer.Ordinal);
            private readonly List<string> strings = new List<string>();
            private readonly int baseUniqueCount;
            private readonly int baseTotalCount;
            private int addedTotalCount;

            public SharedStringBuilder()
            {
            }

            private SharedStringBuilder(int baseUniqueCount, int baseTotalCount)
            {
                this.baseUniqueCount = baseUniqueCount;
                this.baseTotalCount = baseTotalCount;
            }

            public static SharedStringBuilder FromExisting(XDocument existingDoc)
            {
                if (existingDoc?.Root == null)
                    return new SharedStringBuilder();

                var existingUnique = existingDoc.Root.Elements().Count(e => e.Name.LocalName == "si");
                var existingTotal = int.TryParse((string)existingDoc.Root.Attribute("count"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
                    ? Math.Max(parsed, existingUnique)
                    : existingUnique;

                return new SharedStringBuilder(existingUnique, existingTotal);
            }

            public int Count => baseUniqueCount + strings.Count;

            public int GetOrAdd(string raw)
            {
                var encoded = EncodeSpreadsheetString(raw ?? string.Empty);
                addedTotalCount++;
                if (!indexMap.TryGetValue(encoded, out var idx))
                {
                    idx = baseUniqueCount + strings.Count;
                    indexMap[encoded] = idx;
                    strings.Add(encoded);
                }

                return idx;
            }

            public XDocument BuildDocument()
            {
                var sst = new XElement(NsMain + "sst",
                    new XAttribute("count", (baseTotalCount + addedTotalCount).ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("uniqueCount", (baseUniqueCount + strings.Count).ToString(CultureInfo.InvariantCulture)));

                foreach (var value in strings)
                {
                    sst.Add(BuildSharedStringItem(NsMain, value));
                }

                return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), sst);
            }

            public XDocument MergeInto(XDocument existingDoc)
            {
                if (existingDoc?.Root == null)
                    return BuildDocument();

                var ns = existingDoc.Root.Name.Namespace;
                if (ns == XNamespace.None) ns = NsMain;

                foreach (var value in strings)
                {
                    existingDoc.Root.Add(BuildSharedStringItem(ns, value));
                }

                existingDoc.Root.SetAttributeValue("count", (baseTotalCount + addedTotalCount).ToString(CultureInfo.InvariantCulture));
                existingDoc.Root.SetAttributeValue("uniqueCount", (baseUniqueCount + strings.Count).ToString(CultureInfo.InvariantCulture));
                return existingDoc;
            }

            private static XElement BuildSharedStringItem(XNamespace ns, string encodedValue)
            {
                var t = new XElement(ns + "t", encodedValue);
                if (encodedValue.Length > 0 &&
                    (char.IsWhiteSpace(encodedValue[0]) ||
                     char.IsWhiteSpace(encodedValue[encodedValue.Length - 1]) ||
                     encodedValue.IndexOf('\n') >= 0 ||
                     encodedValue.IndexOf('\t') >= 0))
                {
                    t.Add(new XAttribute(XNamespace.Xml + "space", "preserve"));
                }

                return new XElement(ns + "si", t);
            }
        }

        private sealed class StyleTableBuilder
        {
            private readonly Dictionary<string, int> numFmtIds = new Dictionary<string, int>(StringComparer.Ordinal);
            private readonly List<(int Id, string Code)> customNumFmts = new List<(int, string)>();
            private int nextNumFmtId = 164;

            private readonly Dictionary<FontKey, int> fontMap = new Dictionary<FontKey, int>();
            private readonly List<FontKey> fonts = new List<FontKey>();
            private readonly int baseFontCount;

            private readonly Dictionary<FillKey, int> fillMap = new Dictionary<FillKey, int>();
            private readonly List<FillKey> fills = new List<FillKey>();
            private readonly int baseFillCount;

            private readonly Dictionary<BorderKey, int> borderMap = new Dictionary<BorderKey, int>();
            private readonly List<BorderKey> borders = new List<BorderKey>();
            private readonly int baseBorderCount;

            private readonly Dictionary<CellStyleData, int> xfMap = new Dictionary<CellStyleData, int>();
            private readonly List<XfEntry> xfs = new List<XfEntry>();
            private readonly int baseXfCount;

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

            private StyleTableBuilder(int baseFontCount, int baseFillCount, int baseBorderCount, int baseXfCount, int nextNumFmtId)
            {
                this.baseFontCount = baseFontCount;
                this.baseFillCount = baseFillCount;
                this.baseBorderCount = baseBorderCount;
                this.baseXfCount = baseXfCount;
                this.nextNumFmtId = nextNumFmtId;
            }

            public static StyleTableBuilder FromExisting(XDocument existingDoc)
            {
                if (existingDoc?.Root == null)
                    return new StyleTableBuilder();

                var root = existingDoc.Root;
                var maxNumFmtId = 163;
                var numFmtsEl = root.Elements().FirstOrDefault(e => e.Name.LocalName == "numFmts");
                if (numFmtsEl != null)
                {
                    foreach (var nf in numFmtsEl.Elements().Where(e => e.Name.LocalName == "numFmt"))
                    {
                        if (int.TryParse((string)nf.Attribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) && id > maxNumFmtId)
                            maxNumFmtId = id;
                    }
                }

                var existingFonts = root.Elements().FirstOrDefault(e => e.Name.LocalName == "fonts")?.Elements().Count(e => e.Name.LocalName == "font") ?? 0;
                var existingFills = root.Elements().FirstOrDefault(e => e.Name.LocalName == "fills")?.Elements().Count(e => e.Name.LocalName == "fill") ?? 0;
                var existingBorders = root.Elements().FirstOrDefault(e => e.Name.LocalName == "borders")?.Elements().Count(e => e.Name.LocalName == "border") ?? 0;
                var existingXfs = root.Elements().FirstOrDefault(e => e.Name.LocalName == "cellXfs")?.Elements().Count(e => e.Name.LocalName == "xf") ?? 0;

                if (existingFonts == 0 || existingFills == 0 || existingBorders == 0 || existingXfs == 0)
                    return new StyleTableBuilder();

                return new StyleTableBuilder(existingFonts, existingFills, existingBorders, existingXfs, maxNumFmtId + 1);
            }

            public int GetOrAddStyle(CellStyleData style)
            {
                if (style == null || style.IsDefault())
                    return 0;

                if (xfMap.TryGetValue(style, out var existingIdx))
                    return existingIdx;

                var numFmtId = GetOrAddNumFmt(style);
                var fontId = GetOrAddFont(new FontKey(
                    string.IsNullOrWhiteSpace(style.FontName) ? CellStyleData.DefaultFontName : style.FontName,
                    style.FontSize > 0 ? style.FontSize : CellStyleData.DefaultFontSize,
                    style.Bold,
                    style.Italic,
                    CellStyleData.NormalizeRgb(style.FontColorRgb)));

                var fillId = style.FillPattern == SpreadsheetFillPattern.Solid && !string.IsNullOrEmpty(style.FillBackgroundRgb)
                    ? GetOrAddFill(new FillKey("solid", CellStyleData.NormalizeRgb(style.FillBackgroundRgb)))
                    : 0;

                var borderKey = new BorderKey(style.BorderLeft, style.BorderRight, style.BorderTop, style.BorderBottom);
                var borderId = borderKey.Left.IsEmpty && borderKey.Right.IsEmpty && borderKey.Top.IsEmpty && borderKey.Bottom.IsEmpty
                    ? 0
                    : GetOrAddBorder(borderKey);

                var idx = baseXfCount + xfs.Count;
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
                        numFmtsEl.Add(BuildNumFmtElement(NsMain, fmt.Id, fmt.Code));
                    }

                    root.Add(numFmtsEl);
                }

                // 2. fonts
                var fontsEl = new XElement(NsMain + "fonts",
                    new XAttribute("count", fonts.Count.ToString(CultureInfo.InvariantCulture)));
                foreach (var f in fonts)
                {
                    fontsEl.Add(BuildFontElement(NsMain, f));
                }
                root.Add(fontsEl);

                // 3. fills
                var fillsEl = new XElement(NsMain + "fills",
                    new XAttribute("count", fills.Count.ToString(CultureInfo.InvariantCulture)));
                foreach (var fill in fills)
                {
                    fillsEl.Add(BuildFillElement(NsMain, fill));
                }
                root.Add(fillsEl);

                // 4. borders (strict ECMA-376 order: left, right, top, bottom, diagonal)
                var bordersEl = new XElement(NsMain + "borders",
                    new XAttribute("count", borders.Count.ToString(CultureInfo.InvariantCulture)));
                foreach (var b in borders)
                {
                    bordersEl.Add(BuildBorderElement(NsMain, b));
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
                    cellXfsEl.Add(BuildXfElement(NsMain, xf));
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

            public XDocument MergeInto(XDocument existingDoc)
            {
                if (existingDoc?.Root == null || (baseFontCount == 0 && baseXfCount == 0))
                    return BuildDocument();

                var root = existingDoc.Root;
                var ns = root.Name.Namespace;
                if (ns == XNamespace.None) ns = NsMain;

                if (customNumFmts.Count > 0)
                {
                    var numFmtsEl = root.Elements().FirstOrDefault(e => e.Name.LocalName == "numFmts");
                    if (numFmtsEl == null)
                    {
                        numFmtsEl = new XElement(ns + "numFmts");
                        root.AddFirst(numFmtsEl);
                    }

                    foreach (var fmt in customNumFmts)
                        numFmtsEl.Add(BuildNumFmtElement(ns, fmt.Id, fmt.Code));

                    numFmtsEl.SetAttributeValue("count", numFmtsEl.Elements().Count(e => e.Name.LocalName == "numFmt").ToString(CultureInfo.InvariantCulture));
                }

                if (fonts.Count > 0)
                {
                    var fontsEl = root.Elements().First(e => e.Name.LocalName == "fonts");
                    foreach (var f in fonts)
                        fontsEl.Add(BuildFontElement(ns, f));
                    fontsEl.SetAttributeValue("count", fontsEl.Elements().Count(e => e.Name.LocalName == "font").ToString(CultureInfo.InvariantCulture));
                }

                if (fills.Count > 0)
                {
                    var fillsEl = root.Elements().First(e => e.Name.LocalName == "fills");
                    foreach (var fill in fills)
                        fillsEl.Add(BuildFillElement(ns, fill));
                    fillsEl.SetAttributeValue("count", fillsEl.Elements().Count(e => e.Name.LocalName == "fill").ToString(CultureInfo.InvariantCulture));
                }

                if (borders.Count > 0)
                {
                    var bordersEl = root.Elements().First(e => e.Name.LocalName == "borders");
                    foreach (var b in borders)
                        bordersEl.Add(BuildBorderElement(ns, b));
                    bordersEl.SetAttributeValue("count", bordersEl.Elements().Count(e => e.Name.LocalName == "border").ToString(CultureInfo.InvariantCulture));
                }

                if (xfs.Count > 0)
                {
                    var cellXfsEl = root.Elements().First(e => e.Name.LocalName == "cellXfs");
                    foreach (var xf in xfs)
                        cellXfsEl.Add(BuildXfElement(ns, xf));
                    cellXfsEl.SetAttributeValue("count", cellXfsEl.Elements().Count(e => e.Name.LocalName == "xf").ToString(CultureInfo.InvariantCulture));
                }

                return existingDoc;
            }

            private static XElement BuildNumFmtElement(XNamespace ns, int id, string code)
            {
                return new XElement(ns + "numFmt",
                    new XAttribute("numFmtId", id.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("formatCode", SanitizeXmlText(code)));
            }

            private static XElement BuildFontElement(XNamespace ns, FontKey f)
            {
                var fEl = new XElement(ns + "font");
                if (f.Bold) fEl.Add(new XElement(ns + "b"));
                if (f.Italic) fEl.Add(new XElement(ns + "i"));
                fEl.Add(new XElement(ns + "sz", new XAttribute("val", f.Size.ToString("0.##", CultureInfo.InvariantCulture))));
                if (!string.IsNullOrEmpty(f.ColorRgb))
                    fEl.Add(new XElement(ns + "color", new XAttribute("rgb", f.ColorRgb)));
                fEl.Add(new XElement(ns + "name", new XAttribute("val", SanitizeXmlText(f.Name))));
                return fEl;
            }

            private static XElement BuildFillElement(XNamespace ns, FillKey fill)
            {
                var pf = new XElement(ns + "patternFill", new XAttribute("patternType", fill.PatternType));
                if (string.Equals(fill.PatternType, "solid", StringComparison.Ordinal) && !string.IsNullOrEmpty(fill.ColorRgb))
                {
                    pf.Add(new XElement(ns + "fgColor", new XAttribute("rgb", fill.ColorRgb)));
                    pf.Add(new XElement(ns + "bgColor", new XAttribute("indexed", "64")));
                }

                return new XElement(ns + "fill", pf);
            }

            private static XElement BuildBorderElement(XNamespace ns, BorderKey b)
            {
                return new XElement(ns + "border",
                    BuildBorderEdge(ns, "left", b.Left),
                    BuildBorderEdge(ns, "right", b.Right),
                    BuildBorderEdge(ns, "top", b.Top),
                    BuildBorderEdge(ns, "bottom", b.Bottom),
                    new XElement(ns + "diagonal"));
            }

            private static XElement BuildXfElement(XNamespace ns, XfEntry xf)
            {
                var xfEl = new XElement(ns + "xf",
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
                    var alignEl = new XElement(ns + "alignment");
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
                    xfEl.Add(new XElement(ns + "protection", new XAttribute("locked", "0")));
                }

                return xfEl;
            }

            private static XElement BuildBorderEdge(XNamespace ns, string edgeName, BorderEdgeStyle edge)
            {
                var el = new XElement(ns + edgeName);
                if (edge.Style != SpreadsheetBorderStyle.None)
                {
                    el.Add(new XAttribute("style", ToBorderStyleXml(edge.Style)));
                    var rgb = CellStyleData.NormalizeRgb(edge.ColorRgb);
                    if (!string.IsNullOrEmpty(rgb))
                    {
                        el.Add(new XElement(ns + "color", new XAttribute("rgb", rgb)));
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

            private int GetOrAddNumFmt(CellStyleData style)
            {
                if (style.NumberFormatId.HasValue &&
                    style.NumberFormatId.Value > 0 &&
                    style.NumberFormatId.Value < 164)
                {
                    if (string.IsNullOrWhiteSpace(style.NumberFormat) ||
                        (SpreadsheetBuiltInFormats.TryGetFormatCode(style.NumberFormatId.Value, out var builtInCode) &&
                         string.Equals(builtInCode, style.NumberFormat, StringComparison.Ordinal)))
                    {
                        return style.NumberFormatId.Value;
                    }
                }

                var formatCode = style.NumberFormat;
                if (string.IsNullOrWhiteSpace(formatCode) ||
                    string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase))
                    return 0;

                if (SpreadsheetBuiltInFormats.TryGetBuiltInId(formatCode, out var builtInId))
                    return builtInId;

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
                    idx = baseFontCount + fonts.Count;
                    fontMap[key] = idx;
                    fonts.Add(key);
                }

                return idx;
            }

            private int GetOrAddFill(FillKey key)
            {
                if (!fillMap.TryGetValue(key, out var idx))
                {
                    idx = baseFillCount + fills.Count;
                    fillMap[key] = idx;
                    fills.Add(key);
                }

                return idx;
            }

            private int GetOrAddBorder(BorderKey key)
            {
                if (!borderMap.TryGetValue(key, out var idx))
                {
                    idx = baseBorderCount + borders.Count;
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
