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

    internal sealed class SpreadsheetCell
    {
        private string formula;

        public SpreadsheetCell(int row, int column, CellStyleData style = null)
        {
            Row = row;
            Column = column;
            Style = style != null ? style.Clone() : new CellStyleData();
        }

        public int Row { get; internal set; }
        public int Column { get; internal set; }
        public string Address => SpreadsheetAddress.FormatCell(Row, Column);
        public object Value { get; set; }

        public string Formula
        {
            get => formula;
            set
            {
                if (string.IsNullOrWhiteSpace(value))
                {
                    formula = null;
                    return;
                }

                var trimmed = value.Trim();
                formula = trimmed.StartsWith("=", StringComparison.Ordinal) ? trimmed : "=" + trimmed;
            }
        }

        public CellStyleData Style { get; set; }

        internal bool HasContent => Value != null || !string.IsNullOrEmpty(Formula);
    }

    internal sealed class SpreadsheetRow
    {
        public const double DefaultHeight = 15.0;

        public SpreadsheetRow(SpreadsheetWorksheet worksheet, int rowIndex)
        {
            Worksheet = worksheet;
            RowIndex = rowIndex;
            Style = new CellStyleData();
        }

        internal SpreadsheetWorksheet Worksheet { get; }
        public int RowIndex { get; internal set; }
        public bool Hidden { get; set; }
        public double? CustomHeight { get; set; }
        public int OutlineLevel { get; set; }
        public bool Collapsed { get; set; }
        public CellStyleData Style { get; set; }

        public double Height
        {
            get => CustomHeight ?? DefaultHeight;
            set => CustomHeight = value;
        }

        public void ApplyStyle(Action<CellStyleData> mutator)
        {
            mutator(Style);
            Worksheet.ApplyStyleToRowCells(RowIndex, mutator);
        }

        internal bool HasNonDefaultProperties =>
            Hidden || CustomHeight.HasValue || OutlineLevel > 0 || Collapsed || !Style.IsDefault();
    }

    internal sealed class SpreadsheetColumn
    {
        public const double DefaultWidth = 8.43;

        public SpreadsheetColumn(SpreadsheetWorksheet worksheet, int columnIndex)
        {
            Worksheet = worksheet;
            ColumnIndex = columnIndex;
            Style = new CellStyleData();
        }

        internal SpreadsheetWorksheet Worksheet { get; }
        public int ColumnIndex { get; internal set; }
        public bool Hidden { get; set; }
        public double? Width { get; set; }
        public CellStyleData Style { get; set; }

        public void ApplyStyle(Action<CellStyleData> mutator)
        {
            mutator(Style);
            Worksheet.ApplyStyleToColumnCells(ColumnIndex, mutator);
        }

        public void AutoFit()
        {
            Worksheet.AutoFitColumn(ColumnIndex);
        }

        internal bool HasNonDefaultProperties =>
            Hidden || Width.HasValue || !Style.IsDefault();
    }

    internal sealed class SpreadsheetWorksheet
    {
        private readonly Dictionary<long, SpreadsheetCell> cells = new Dictionary<long, SpreadsheetCell>();
        private readonly Dictionary<int, SpreadsheetRow> rows = new Dictionary<int, SpreadsheetRow>();
        private readonly Dictionary<int, SpreadsheetColumn> columns = new Dictionary<int, SpreadsheetColumn>();
        private readonly List<MergedCellRange> mergedCells = new List<MergedCellRange>();

        public SpreadsheetWorksheet(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
                throw new ArgumentException("Worksheet name cannot be empty.", nameof(name));

            Name = name;
        }

        public string Name { get; set; }
        public bool OutlineApplyStyle { get; set; }
        public int FreezeRow { get; private set; }
        public int FreezeColumn { get; private set; }
        public SpreadsheetProtection Protection { get; } = new SpreadsheetProtection();
        public IReadOnlyList<MergedCellRange> MergedCells => mergedCells;

        internal IReadOnlyDictionary<long, SpreadsheetCell> CellsMap => cells;
        internal IReadOnlyDictionary<int, SpreadsheetRow> RowsMap => rows;
        internal IReadOnlyDictionary<int, SpreadsheetColumn> ColumnsMap => columns;

        public SpreadsheetDimension Dimension
        {
            get
            {
                if (cells.Count == 0 && mergedCells.Count == 0)
                    return null;

                var minRow = int.MaxValue;
                var minCol = int.MaxValue;
                var maxRow = 0;
                var maxCol = 0;

                foreach (var cell in cells.Values)
                {
                    if (cell.Row < minRow) minRow = cell.Row;
                    if (cell.Column < minCol) minCol = cell.Column;
                    if (cell.Row > maxRow) maxRow = cell.Row;
                    if (cell.Column > maxCol) maxCol = cell.Column;
                }

                foreach (var merge in mergedCells)
                {
                    if (merge.FromRow < minRow) minRow = merge.FromRow;
                    if (merge.FromColumn < minCol) minCol = merge.FromColumn;
                    if (merge.ToRow > maxRow) maxRow = merge.ToRow;
                    if (merge.ToColumn > maxCol) maxCol = merge.ToColumn;
                }

                return maxRow == 0 ? null : new SpreadsheetDimension(minRow, minCol, maxRow, maxCol);
            }
        }

        public SpreadsheetCell Cell(int row, int column)
        {
            if (row < 1) throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 1) throw new ArgumentOutOfRangeException(nameof(column));

            var key = PackKey(row, column);
            if (!cells.TryGetValue(key, out var cell))
            {
                var baseStyle = ResolveInheritedStyle(row, column);
                cell = new SpreadsheetCell(row, column, baseStyle);
                cells[key] = cell;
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
            return cells.TryGetValue(PackKey(row, column), out cell);
        }

        public object GetCellValue(int row, int column)
        {
            return cells.TryGetValue(PackKey(row, column), out var cell) ? cell.Value : null;
        }

        public object GetCellValue(string address)
        {
            if (!SpreadsheetAddress.TryParseCell(address, out var row, out var column))
                return null;

            return GetCellValue(row, column);
        }

        public string GetCellFormula(int row, int column)
        {
            return cells.TryGetValue(PackKey(row, column), out var cell) ? cell.Formula : null;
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
                mergedCells.Add(range);
        }

        public void FreezePanes(int row, int column)
        {
            FreezeRow = Math.Max(0, row);
            FreezeColumn = Math.Max(0, column);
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

            var updatedCells = new Dictionary<long, SpreadsheetCell>(cells.Count);
            foreach (var cell in cells.Values)
            {
                if (cell.Row >= rowFrom)
                    cell.Row += rowCount;

                if (!string.IsNullOrEmpty(cell.Formula))
                    cell.Formula = SpreadsheetAddress.ShiftFormulaRows(cell.Formula, rowFrom, rowCount);

                updatedCells[PackKey(cell.Row, cell.Column)] = cell;
            }

            cells.Clear();
            foreach (var kv in updatedCells)
                cells[kv.Key] = kv.Value;

            var updatedRows = new Dictionary<int, SpreadsheetRow>(rows.Count);
            foreach (var row in rows.Values)
            {
                if (row.RowIndex >= rowFrom)
                    row.RowIndex += rowCount;

                updatedRows[row.RowIndex] = row;
            }

            rows.Clear();
            foreach (var kv in updatedRows)
                rows[kv.Key] = kv.Value;

            foreach (var merge in mergedCells)
            {
                if (merge.FromRow >= rowFrom)
                    merge.FromRow += rowCount;
                if (merge.ToRow >= rowFrom)
                    merge.ToRow += rowCount;
            }
        }

        public void AutoFitColumn(int columnIndex)
        {
            if (columnIndex < 1) throw new ArgumentOutOfRangeException(nameof(columnIndex));

            var maxWidth = SpreadsheetColumn.DefaultWidth;
            foreach (var cell in cells.Values)
            {
                if (cell.Column != columnIndex)
                    continue;

                if (IsInsideHorizontalMerge(cell.Row, cell.Column))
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
            foreach (var cell in cells.Values)
            {
                if (cell.Row == rowIndex)
                    mutator(cell.Style);
            }
        }

        internal void ApplyStyleToColumnCells(int columnIndex, Action<CellStyleData> mutator)
        {
            foreach (var cell in cells.Values)
            {
                if (cell.Column == columnIndex)
                    mutator(cell.Style);
            }
        }

        internal void AddMergedRangeDirect(MergedCellRange range)
        {
            mergedCells.Add(range);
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

        internal static long PackKey(int row, int column)
        {
            return ((long)row << 20) | (uint)column;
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
                    File.Delete(targetFilePath);
                }

                File.Move(tempPath, targetFilePath);
                filePath = targetFilePath;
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
