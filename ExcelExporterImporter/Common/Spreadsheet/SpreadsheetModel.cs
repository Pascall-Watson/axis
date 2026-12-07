using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;

namespace ExcelExporterImporter.Common.Spreadsheet
{
    internal sealed class SpreadsheetDimension
    {
        public SpreadsheetDimension(int startRow, int startColumn, int endRow, int endColumn)
        {
            StartRow = startRow;
            StartColumn = startColumn;
            EndRow = endRow;
            EndColumn = endColumn;
        }

        public int StartRow { get; }
        public int StartColumn { get; }
        public int EndRow { get; }
        public int EndColumn { get; }
        public int Rows => EndRow - StartRow + 1;
        public int Columns => EndColumn - StartColumn + 1;
        public string Address => SpreadsheetAddress.FormatRange(StartRow, StartColumn, EndRow, EndColumn);
    }

    internal sealed class MergedCellRange
    {
        public MergedCellRange(int fromRow, int fromColumn, int toRow, int toColumn)
        {
            FromRow = Math.Min(fromRow, toRow);
            ToRow = Math.Max(fromRow, toRow);
            FromColumn = Math.Min(fromColumn, toColumn);
            ToColumn = Math.Max(fromColumn, toColumn);
        }

        public int FromRow { get; set; }
        public int FromColumn { get; set; }
        public int ToRow { get; set; }
        public int ToColumn { get; set; }

        public string Address => SpreadsheetAddress.FormatRange(FromRow, FromColumn, ToRow, ToColumn);

        public bool Contains(int row, int col)
        {
            return row >= FromRow && row <= ToRow && col >= FromColumn && col <= ToColumn;
        }

        public bool SpansMultipleColumns => ToColumn > FromColumn;
    }

    internal sealed class RowBucket
    {
        public RowBucket(int rowIndex)
        {
            RowIndex = rowIndex;
        }

        public int RowIndex { get; set; }
        public Dictionary<int, SpreadsheetCell> Cells { get; } = new Dictionary<int, SpreadsheetCell>();
    }

    internal sealed class SpreadsheetCell
    {
        private readonly SpreadsheetWorksheet worksheet;
        private readonly RowBucket rowBucket;
        private object value;
        private string formula;
        private CellStyleData style;

        internal SpreadsheetCell(SpreadsheetWorksheet worksheet, RowBucket rowBucket, int column, CellStyleData style = null)
        {
            this.worksheet = worksheet;
            this.rowBucket = rowBucket;
            Column = column;
            this.style = style != null ? style.Clone() : new CellStyleData();
        }

        public int Row => rowBucket.RowIndex;
        public int Column { get; }
        public string Address => SpreadsheetAddress.FormatCell(Row, Column);

        public object Value
        {
            get => value;
            set
            {
                this.value = value;
                worksheet.MarkModified();
            }
        }

        public string Formula
        {
            get => formula;
            set
            {
                string normalized;
                if (string.IsNullOrWhiteSpace(value))
                {
                    normalized = null;
                }
                else
                {
                    var trimmed = value.Trim();
                    normalized = trimmed.StartsWith("=", StringComparison.Ordinal) ? trimmed : "=" + trimmed;
                }

                var hadFormula = !string.IsNullOrEmpty(formula);
                var hasFormula = !string.IsNullOrEmpty(normalized);
                formula = normalized;

                if (!hadFormula && hasFormula)
                    worksheet.RegisterFormulaCell(this);
                else if (hadFormula && !hasFormula)
                    worksheet.UnregisterFormulaCell(this);

                worksheet.MarkModified();
            }
        }

        internal void SetFormulaInternal(string normalizedFormula)
        {
            formula = normalizedFormula;
        }

        public CellStyleData Style
        {
            get => style;
            set
            {
                style = value ?? new CellStyleData();
                worksheet.MarkModified();
            }
        }

        internal bool HasContent => value != null || !string.IsNullOrEmpty(formula);
    }

    internal sealed class SpreadsheetRow
    {
        public const double DefaultHeight = 15.0;

        private bool hidden;
        private double? customHeight;
        private int outlineLevel;
        private bool collapsed;
        private CellStyleData style;

        public SpreadsheetRow(SpreadsheetWorksheet worksheet, int rowIndex)
        {
            Worksheet = worksheet;
            RowIndex = rowIndex;
            style = new CellStyleData();
        }

        internal SpreadsheetWorksheet Worksheet { get; }
        public int RowIndex { get; internal set; }

        public bool Hidden
        {
            get => hidden;
            set
            {
                hidden = value;
                Worksheet.MarkModified();
            }
        }

        public double? CustomHeight
        {
            get => customHeight;
            set
            {
                customHeight = value;
                Worksheet.MarkModified();
            }
        }

        public int OutlineLevel
        {
            get => outlineLevel;
            set
            {
                outlineLevel = value;
                Worksheet.MarkModified();
            }
        }

        public bool Collapsed
        {
            get => collapsed;
            set
            {
                collapsed = value;
                Worksheet.MarkModified();
            }
        }

        public CellStyleData Style
        {
            get => style;
            set
            {
                style = value ?? new CellStyleData();
                Worksheet.MarkModified();
            }
        }

        public double Height
        {
            get => customHeight ?? DefaultHeight;
            set
            {
                customHeight = value;
                Worksheet.MarkModified();
            }
        }

        public void ApplyStyle(Action<CellStyleData> mutator)
        {
            mutator(style);
            Worksheet.ApplyStyleToRowCells(RowIndex, mutator);
            Worksheet.MarkModified();
        }

        internal bool HasNonDefaultProperties =>
            hidden || customHeight.HasValue || outlineLevel > 0 || collapsed || !style.IsDefault();
    }

    internal sealed class SpreadsheetColumn
    {
        public const double DefaultWidth = 8.43;

        private bool hidden;
        private double? width;
        private CellStyleData style;

        public SpreadsheetColumn(SpreadsheetWorksheet worksheet, int columnIndex)
        {
            Worksheet = worksheet;
            ColumnIndex = columnIndex;
            style = new CellStyleData();
        }

        internal SpreadsheetWorksheet Worksheet { get; }
        public int ColumnIndex { get; internal set; }

        public bool Hidden
        {
            get => hidden;
            set
            {
                hidden = value;
                Worksheet.MarkModified();
            }
        }

        public double? Width
        {
            get => width;
            set
            {
                width = value;
                Worksheet.MarkModified();
            }
        }

        public CellStyleData Style
        {
            get => style;
            set
            {
                style = value ?? new CellStyleData();
                Worksheet.MarkModified();
            }
        }

        public void ApplyStyle(Action<CellStyleData> mutator)
        {
            mutator(style);
            Worksheet.ApplyStyleToColumnCells(ColumnIndex, mutator);
            Worksheet.MarkModified();
        }

        public void AutoFit()
        {
            Worksheet.AutoFitColumn(ColumnIndex);
        }

        internal bool HasNonDefaultProperties =>
            hidden || width.HasValue || !style.IsDefault();
    }

    internal sealed class SpreadsheetWorksheet
    {
        private readonly Dictionary<int, RowBucket> rowBuckets = new Dictionary<int, RowBucket>();
        private readonly Dictionary<int, SpreadsheetRow> rows = new Dictionary<int, SpreadsheetRow>();
        private readonly Dictionary<int, SpreadsheetColumn> columns = new Dictionary<int, SpreadsheetColumn>();
        private readonly List<MergedCellRange> mergedCells = new List<MergedCellRange>();
        private readonly HashSet<SpreadsheetCell> formulaCells = new HashSet<SpreadsheetCell>();

        private string name;
        private bool outlineApplyStyle;
        private bool hasDimension;
        private int minRow = int.MaxValue;
        private int minCol = int.MaxValue;
        private int maxRow;
        private int maxCol;
        private SpreadsheetDimension cachedDimension;

        public SpreadsheetWorksheet(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                throw new ArgumentException("Worksheet name cannot be empty.", nameof(name));

            this.name = name;
        }

        public string Name
        {
            get => name;
            set
            {
                if (string.IsNullOrWhiteSpace(value))
                    throw new ArgumentException("Worksheet name cannot be empty.", nameof(value));

                if (!string.Equals(name, value, StringComparison.Ordinal))
                {
                    name = value;
                    MarkModified();
                }
            }
        }

        public bool OutlineApplyStyle
        {
            get => outlineApplyStyle;
            set
            {
                outlineApplyStyle = value;
                MarkModified();
            }
        }

        public int FreezeRow { get; private set; }
        public int FreezeColumn { get; private set; }
        public SpreadsheetProtection Protection { get; } = new SpreadsheetProtection();
        public IReadOnlyList<MergedCellRange> MergedCells => mergedCells;

        internal IReadOnlyDictionary<int, RowBucket> RowBucketsMap => rowBuckets;
        internal IReadOnlyDictionary<int, SpreadsheetRow> RowsMap => rows;
        internal IReadOnlyDictionary<int, SpreadsheetColumn> ColumnsMap => columns;
        internal bool HasFormulas => formulaCells.Count > 0;

        internal string SourcePartPath { get; private set; }
        internal string SourceRelId { get; private set; }
        internal string SourceOriginalName { get; private set; }
        internal bool IsModified { get; private set; }

        internal void MarkLoadedFromSource(string partPath, string relId)
        {
            SourcePartPath = partPath;
            SourceRelId = relId;
            SourceOriginalName = name;
            IsModified = false;
        }

        internal void MarkSaved(string partPath, string relId)
        {
            SourcePartPath = partPath;
            SourceRelId = relId;
            SourceOriginalName = name;
            IsModified = false;
        }

        internal void MarkModified()
        {
            IsModified = true;
        }

        internal void RegisterFormulaCell(SpreadsheetCell cell)
        {
            formulaCells.Add(cell);
        }

        internal void UnregisterFormulaCell(SpreadsheetCell cell)
        {
            formulaCells.Remove(cell);
        }

        public SpreadsheetDimension Dimension
        {
            get
            {
                if (!hasDimension)
                    return null;

                return cachedDimension ?? (cachedDimension = new SpreadsheetDimension(minRow, minCol, maxRow, maxCol));
            }
        }

        public SpreadsheetCell Cell(int row, int column)
        {
            if (row < 1) throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 1) throw new ArgumentOutOfRangeException(nameof(column));

            var bucket = GetOrCreateRowBucket(row);
            if (!bucket.Cells.TryGetValue(column, out var cell))
            {
                var baseStyle = ResolveInheritedStyle(row, column);
                cell = new SpreadsheetCell(this, bucket, column, baseStyle);
                bucket.Cells[column] = cell;
                ExpandBounds(row, column);
            }

            return cell;
        }

        internal SpreadsheetCell CreateCellRaw(int row, int column)
        {
            if (row < 1) throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 1) throw new ArgumentOutOfRangeException(nameof(column));

            var bucket = GetOrCreateRowBucket(row);
            if (!bucket.Cells.TryGetValue(column, out var cell))
            {
                cell = new SpreadsheetCell(this, bucket, column, null);
                bucket.Cells[column] = cell;
                ExpandBounds(row, column);
            }

            return cell;
        }

        public SpreadsheetCell Cell(string address)
        {
            SpreadsheetAddress.ParseCell(address, out var row, out var column);
            return Cell(row, column);
        }

        public bool TryGetCell(int row, int column, out SpreadsheetCell cell)
        {
            if (rowBuckets.TryGetValue(row, out var bucket))
                return bucket.Cells.TryGetValue(column, out cell);

            cell = null;
            return false;
        }

        public object GetCellValue(int row, int column)
        {
            return TryGetCell(row, column, out var cell) ? cell.Value : null;
        }

        public object GetCellValue(string address)
        {
            if (!SpreadsheetAddress.TryParseCell(address, out var row, out var column))
                return null;

            return GetCellValue(row, column);
        }

        public string GetCellFormula(int row, int column)
        {
            return TryGetCell(row, column, out var cell) ? cell.Formula : null;
        }

        public void SetCellValue(int row, int column, object value)
        {
            Cell(row, column).Value = value == DBNull.Value ? null : value;
        }

        public void SetCellFormula(int row, int column, string formula)
        {
            Cell(row, column).Formula = formula;
        }

        public SpreadsheetRow Row(int rowIndex)
        {
            if (rowIndex < 1) throw new ArgumentOutOfRangeException(nameof(rowIndex));

            if (!rows.TryGetValue(rowIndex, out var row))
            {
                row = new SpreadsheetRow(this, rowIndex);
                rows[rowIndex] = row;
            }

            return row;
        }

        public SpreadsheetColumn Column(int columnIndex)
        {
            if (columnIndex < 1) throw new ArgumentOutOfRangeException(nameof(columnIndex));

            if (!columns.TryGetValue(columnIndex, out var column))
            {
                column = new SpreadsheetColumn(this, columnIndex);
                columns[columnIndex] = column;
            }

            return column;
        }

        public void ApplyStyleToRange(int fromRow, int fromColumn, int toRow, int toColumn, Action<CellStyleData> mutator)
        {
            var r1 = Math.Min(fromRow, toRow);
            var r2 = Math.Max(fromRow, toRow);
            var c1 = Math.Min(fromColumn, toColumn);
            var c2 = Math.Max(fromColumn, toColumn);

            for (var r = r1; r <= r2; r++)
            {
                for (var c = c1; c <= c2; c++)
                {
                    mutator(Cell(r, c).Style);
                }
            }

            MarkModified();
        }

        public void MergeCells(int fromRow, int fromColumn, int toRow, int toColumn)
        {
            var range = new MergedCellRange(fromRow, fromColumn, toRow, toColumn);
            if (range.FromRow == range.ToRow && range.FromColumn == range.ToColumn)
                return;

            // Ensure boundary cells exist so styling and dimension calculations include the merge.
            for (var r = range.FromRow; r <= range.ToRow; r++)
            {
                for (var c = range.FromColumn; c <= range.ToColumn; c++)
                {
                    Cell(r, c);
                }
            }

            var existing = mergedCells.FirstOrDefault(m =>
                m.FromRow == range.FromRow &&
                m.FromColumn == range.FromColumn &&
                m.ToRow == range.ToRow &&
                m.ToColumn == range.ToColumn);

            if (existing == null)
            {
                mergedCells.Add(range);
                ExpandBounds(range.FromRow, range.FromColumn);
                ExpandBounds(range.ToRow, range.ToColumn);
                MarkModified();
            }
        }

        public void FreezePanes(int row, int column)
        {
            FreezeRow = Math.Max(0, row);
            FreezeColumn = Math.Max(0, column);
            MarkModified();
        }

        public void LoadFromDataTable(DataTable dataTable, bool printHeaders)
        {
            if (dataTable == null)
                throw new ArgumentNullException(nameof(dataTable));

            var currentRow = 1;
            if (printHeaders)
            {
                for (var colIndex = 0; colIndex < dataTable.Columns.Count; colIndex++)
                {
                    SetCellValue(currentRow, colIndex + 1, dataTable.Columns[colIndex].ColumnName);
                }

                currentRow++;
            }

            foreach (DataRow dataRow in dataTable.Rows)
            {
                for (var colIndex = 0; colIndex < dataTable.Columns.Count; colIndex++)
                {
                    var raw = dataRow[colIndex];
                    if (raw != null && raw != DBNull.Value)
                    {
                        SetCellValue(currentRow, colIndex + 1, raw);
                    }
                    else
                    {
                        // Create cell so table dimensions include empty trailing columns.
                        Cell(currentRow, colIndex + 1);
                    }
                }

                currentRow++;
            }
        }

        public void InsertRow(int rowFrom, int rowCount)
        {
            if (rowFrom < 1) throw new ArgumentOutOfRangeException(nameof(rowFrom));
            if (rowCount <= 0) return;

            if (rowBuckets.Count > 0 && maxRow >= rowFrom)
            {
                ShiftRowKeyedDictionary(rowBuckets, rowFrom, rowCount, maxRow, (bucket, newIndex) => bucket.RowIndex = newIndex);
            }

            if (rows.Count > 0)
            {
                ShiftRowKeyedDictionary(rows, rowFrom, rowCount, null, (row, newIndex) => row.RowIndex = newIndex);
            }

            if (formulaCells.Count > 0)
            {
                foreach (var cell in formulaCells)
                {
                    var current = cell.Formula;
                    if (string.IsNullOrEmpty(current))
                        continue;

                    var shifted = SpreadsheetAddress.ShiftFormulaRows(current, rowFrom, rowCount);
                    if (!ReferenceEquals(shifted, current))
                        cell.SetFormulaInternal(shifted);
                }
            }

            foreach (var merge in mergedCells)
            {
                if (merge.FromRow >= rowFrom)
                    merge.FromRow += rowCount;
                if (merge.ToRow >= rowFrom)
                    merge.ToRow += rowCount;
            }

            if (hasDimension)
            {
                if (minRow >= rowFrom)
                    minRow += rowCount;
                if (maxRow >= rowFrom)
                    maxRow += rowCount;
                cachedDimension = null;
            }

            MarkModified();
        }

        public void AutoFitColumn(int columnIndex)
        {
            if (columnIndex < 1) throw new ArgumentOutOfRangeException(nameof(columnIndex));

            var maxWidth = SpreadsheetColumn.DefaultWidth;
            foreach (var bucket in rowBuckets.Values)
            {
                if (!bucket.Cells.TryGetValue(columnIndex, out var cell))
                    continue;

                if (IsInsideHorizontalMerge(bucket.RowIndex, columnIndex))
                    continue;

                var text = GetDisplayTextForAutoFit(cell);
                if (string.IsNullOrEmpty(text))
                    continue;

                var fontScale = cell.Style.FontSize / CellStyleData.DefaultFontSize;
                if (cell.Style.Bold)
                    fontScale *= 1.08;

                var longestLine = 0;
                foreach (var line in text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None))
                {
                    if (line.Length > longestLine)
                        longestLine = line.Length;
                }

                var estimatedWidth = (longestLine * fontScale * 1.12) + 2.5;
                if (estimatedWidth > maxWidth)
                    maxWidth = estimatedWidth;
            }

            Column(columnIndex).Width = Math.Min(Math.Round(maxWidth, 2), 255.0);
        }

        internal void ApplyStyleToRowCells(int rowIndex, Action<CellStyleData> mutator)
        {
            if (rowBuckets.TryGetValue(rowIndex, out var bucket))
            {
                foreach (var cell in bucket.Cells.Values)
                    mutator(cell.Style);
            }
        }

        internal void ApplyStyleToColumnCells(int columnIndex, Action<CellStyleData> mutator)
        {
            foreach (var bucket in rowBuckets.Values)
            {
                if (bucket.Cells.TryGetValue(columnIndex, out var cell))
                    mutator(cell.Style);
            }
        }

        internal void AddMergedRangeDirect(MergedCellRange range)
        {
            mergedCells.Add(range);
            ExpandBounds(range.FromRow, range.FromColumn);
            ExpandBounds(range.ToRow, range.ToColumn);
        }

        private RowBucket GetOrCreateRowBucket(int row)
        {
            if (!rowBuckets.TryGetValue(row, out var bucket))
            {
                bucket = new RowBucket(row);
                rowBuckets[row] = bucket;
            }

            return bucket;
        }

        private void ExpandBounds(int row, int column)
        {
            if (!hasDimension)
            {
                hasDimension = true;
                minRow = maxRow = row;
                minCol = maxCol = column;
                cachedDimension = null;
                return;
            }

            var changed = false;
            if (row < minRow) { minRow = row; changed = true; }
            if (row > maxRow) { maxRow = row; changed = true; }
            if (column < minCol) { minCol = column; changed = true; }
            if (column > maxCol) { maxCol = column; changed = true; }
            if (changed)
                cachedDimension = null;
        }

        private static void ShiftRowKeyedDictionary<T>(
            Dictionary<int, T> map,
            int rowFrom,
            int rowCount,
            int? knownMaxKey,
            Action<T, int> updateKey)
        {
            if (knownMaxKey.HasValue && (knownMaxKey.Value - rowFrom) <= Math.Max(map.Count * 4, 1024))
            {
                for (var r = knownMaxKey.Value; r >= rowFrom; r--)
                {
                    if (map.TryGetValue(r, out var entry))
                    {
                        map.Remove(r);
                        var newIndex = r + rowCount;
                        updateKey(entry, newIndex);
                        map[newIndex] = entry;
                    }
                }

                return;
            }

            var affectedKeys = new List<int>();
            foreach (var key in map.Keys)
            {
                if (key >= rowFrom)
                    affectedKeys.Add(key);
            }

            if (affectedKeys.Count == 0)
                return;

            affectedKeys.Sort((a, b) => b.CompareTo(a));
            foreach (var r in affectedKeys)
            {
                var entry = map[r];
                map.Remove(r);
                var newIndex = r + rowCount;
                updateKey(entry, newIndex);
                map[newIndex] = entry;
            }
        }

        private bool IsInsideHorizontalMerge(int row, int col)
        {
            foreach (var merge in mergedCells)
            {
                if (merge.SpansMultipleColumns && merge.Contains(row, col))
                    return true;
            }

            return false;
        }

        private static string GetDisplayTextForAutoFit(SpreadsheetCell cell)
        {
            if (cell.Value == null)
                return string.Empty;

            if (cell.Value is double d)
                return d.ToString("G", CultureInfo.InvariantCulture);

            if (cell.Value is bool b)
                return b ? "TRUE" : "FALSE";

            return Convert.ToString(cell.Value, CultureInfo.CurrentCulture) ?? string.Empty;
        }

        private CellStyleData ResolveInheritedStyle(int row, int column)
        {
            if (rows.TryGetValue(row, out var r) && !r.Style.IsDefault())
                return r.Style.Clone();

            if (columns.TryGetValue(column, out var c) && !c.Style.IsDefault())
                return c.Style.Clone();

            return new CellStyleData();
        }
    }

    internal sealed class SpreadsheetWorkbook : IDisposable
    {
        private readonly List<SpreadsheetWorksheet> worksheets = new List<SpreadsheetWorksheet>();
        private string filePath;

        public SpreadsheetWorkbook()
        {
        }

        private SpreadsheetWorkbook(string filePath)
        {
            this.filePath = filePath;
        }

        public IReadOnlyList<SpreadsheetWorksheet> Worksheets => worksheets;
        internal string SourcePackagePath { get; set; }
        internal bool Use1904DateSystem { get; set; }

        public SpreadsheetWorksheet AddWorksheet(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                throw new ArgumentException("Worksheet name cannot be empty.", nameof(name));

            if (worksheets.Any(w => string.Equals(w.Name, name, StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException($"A worksheet named '{name}' already exists.");

            var ws = new SpreadsheetWorksheet(name);
            worksheets.Add(ws);
            return ws;
        }

        public SpreadsheetWorksheet GetWorksheet(string name)
        {
            return worksheets.FirstOrDefault(w => string.Equals(w.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        public static SpreadsheetWorkbook OpenReadOnly(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentNullException(nameof(filePath));

            using (var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                return OoxmlSpreadsheetReader.Read(stream, filePath);
            }
        }

        public static SpreadsheetWorkbook OpenReadOnly(Stream stream)
        {
            if (stream == null)
                throw new ArgumentNullException(nameof(stream));

            return OoxmlSpreadsheetReader.Read(stream, null);
        }

        public static SpreadsheetWorkbook OpenOrCreate(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentNullException(nameof(filePath));

            var info = new FileInfo(filePath);
            if (info.Exists && info.Length > 0)
            {
                var loaded = OpenReadOnly(filePath);
                loaded.filePath = filePath;
                loaded.SourcePackagePath = filePath;
                return loaded;
            }

            return new SpreadsheetWorkbook(filePath);
        }

        public void Save()
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new InvalidOperationException("Workbook has no associated file path. Use SaveAs(filePath).");

            SaveAs(filePath);
        }

        public void SaveAs(string targetFilePath)
        {
            if (string.IsNullOrWhiteSpace(targetFilePath))
                throw new ArgumentNullException(nameof(targetFilePath));

            var dir = Path.GetDirectoryName(targetFilePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            var tempPath = targetFilePath + ".tmp." + Guid.NewGuid().ToString("N");
            try
            {
                using (var stream = new FileStream(tempPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                {
                    OoxmlSpreadsheetWriter.Write(this, stream);
                }

                if (File.Exists(targetFilePath))
                {
                    File.Replace(tempPath, targetFilePath, destinationBackupFileName: null, ignoreMetadataErrors: true);
                }
                else
                {
                    File.Move(tempPath, targetFilePath);
                }

                filePath = targetFilePath;
                SourcePackagePath = targetFilePath;
            }
            catch
            {
                try
                {
                    if (File.Exists(tempPath))
                        File.Delete(tempPath);
                }
                catch
                {
                    // Best-effort cleanup of temp file.
                }

                throw;
            }
        }

        public void SaveToStream(Stream stream)
        {
            if (stream == null)
                throw new ArgumentNullException(nameof(stream));

            OoxmlSpreadsheetWriter.Write(this, stream);
        }

        public void Dispose()
        {
            // All streams are closed immediately on read/save; kept IDisposable for using-block ergonomics.
        }
    }
}
