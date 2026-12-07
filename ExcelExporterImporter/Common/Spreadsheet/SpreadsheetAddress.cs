using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelExporterImporter.Common.Spreadsheet
{
    internal static class SpreadsheetAddress
    {
        private static readonly Regex CellReferencePattern = new Regex(
            @"^(?<colAbs>\$?)(?<col>[A-Za-z]{1,3})(?<rowAbs>\$?)(?<row>\d+)$",
            RegexOptions.Compiled);

        public static string ColumnIndexToLetters(int columnIndex)
        {
            if (columnIndex < 1)
                throw new ArgumentOutOfRangeException(nameof(columnIndex), "Column index must be >= 1.");

            var sb = new StringBuilder();
            var current = columnIndex;
            while (current > 0)
            {
                current--;
                sb.Insert(0, (char)('A' + (current % 26)));
                current /= 26;
            }

            return sb.ToString();
        }

        public static int ColumnLettersToIndex(string columnLetters)
        {
            if (string.IsNullOrWhiteSpace(columnLetters))
                throw new ArgumentException("Column letters cannot be empty.", nameof(columnLetters));

            var result = 0;
            foreach (var ch in columnLetters.Trim().ToUpperInvariant())
            {
                if (ch < 'A' || ch > 'Z')
                    throw new FormatException($"Invalid column reference '{columnLetters}'.");

                result = (result * 26) + (ch - 'A' + 1);
            }

            return result;
        }

        public static string FormatCell(int row, int column)
        {
            if (row < 1)
                throw new ArgumentOutOfRangeException(nameof(row), "Row index must be >= 1.");

            return ColumnIndexToLetters(column) + row.ToString(CultureInfo.InvariantCulture);
        }

        public static string FormatRange(int fromRow, int fromColumn, int toRow, int toColumn)
        {
            var r1 = Math.Min(fromRow, toRow);
            var r2 = Math.Max(fromRow, toRow);
            var c1 = Math.Min(fromColumn, toColumn);
            var c2 = Math.Max(fromColumn, toColumn);

            if (r1 == r2 && c1 == c2)
                return FormatCell(r1, c1);

            return FormatCell(r1, c1) + ":" + FormatCell(r2, c2);
        }

        public static bool TryParseCell(string address, out int row, out int column)
        {
            row = 0;
            column = 0;
            if (string.IsNullOrWhiteSpace(address))
                return false;

            var match = CellReferencePattern.Match(address.Trim());
            if (!match.Success)
                return false;

            if (!int.TryParse(match.Groups["row"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out row) || row < 1)
                return false;

            column = ColumnLettersToIndex(match.Groups["col"].Value);
            return column >= 1;
        }

        public static void ParseCell(string address, out int row, out int column)
        {
            if (!TryParseCell(address, out row, out column))
                throw new FormatException($"Invalid cell address '{address}'.");
        }

        public static bool TryParseRange(string range, out int fromRow, out int fromCol, out int toRow, out int toCol)
        {
            fromRow = fromCol = toRow = toCol = 0;
            if (string.IsNullOrWhiteSpace(range))
                return false;

            var parts = range.Trim().Split(':');
            if (parts.Length == 1)
            {
                if (!TryParseCell(parts[0], out fromRow, out fromCol))
                    return false;

                toRow = fromRow;
                toCol = fromCol;
                return true;
            }

            if (parts.Length == 2)
            {
                if (!TryParseCell(parts[0], out fromRow, out fromCol) ||
                    !TryParseCell(parts[1], out toRow, out toCol))
                    return false;

                return true;
            }

            return false;
        }

        /// <summary>
        /// Shifts A1-style row references in a formula when <paramref name="rowCount"/> rows are inserted at <paramref name="insertAtRow"/>.
        /// Skips quoted string literals, sheet names, and function names.
        /// </summary>
        public static string ShiftFormulaRows(string formula, int insertAtRow, int rowCount)
        {
            if (string.IsNullOrEmpty(formula) || rowCount == 0)
                return formula;

            return TransformFormulaReferences(formula, (colAbs, colIdx, rowAbs, rowNum) =>
            {
                if (rowNum < insertAtRow)
                    return (colIdx, rowNum, false);

                return (colIdx, Math.Max(1, Math.Min(1048576, rowNum + rowCount)), true);
            });
        }

        /// <summary>
        /// Translates relative A1-style cell references in a shared-formula master by (<paramref name="rowDelta"/>, <paramref name="colDelta"/>).
        /// Absolute references marked with '$' are preserved unchanged.
        /// </summary>
        public static string OffsetFormulaReferences(string formula, int rowDelta, int colDelta)
        {
            if (string.IsNullOrEmpty(formula) || (rowDelta == 0 && colDelta == 0))
                return formula;

            return TransformFormulaReferences(formula, (colAbs, colIdx, rowAbs, rowNum) =>
            {
                var newCol = colAbs ? colIdx : Math.Max(1, Math.Min(16384, colIdx + colDelta));
                var newRow = rowAbs ? rowNum : Math.Max(1, Math.Min(1048576, rowNum + rowDelta));
                return (newCol, newRow, newCol != colIdx || newRow != rowNum);
            });
        }

        private static string TransformFormulaReferences(
            string formula,
            Func<bool, int, bool, int, (int NewCol, int NewRow, bool Changed)> transform)
        {
            StringBuilder sb = null;
            var i = 0;
            while (i < formula.Length)
            {
                var ch = formula[i];

                // Skip quoted string literals ("...")
                if (ch == '"')
                {
                    var start = i;
                    i++;
                    while (i < formula.Length)
                    {
                        if (formula[i] == '"')
                        {
                            i++;
                            if (i < formula.Length && formula[i] == '"')
                            {
                                i++;
                                continue;
                            }

                            break;
                        }

                        i++;
                    }

                    sb?.Append(formula, start, i - start);
                    continue;
                }

                // Skip single-quoted sheet names ('Sheet 1'!)
                if (ch == '\'')
                {
                    var start = i;
                    i++;
                    while (i < formula.Length)
                    {
                        if (formula[i] == '\'')
                        {
                            i++;
                            if (i < formula.Length && formula[i] == '\'')
                            {
                                i++;
                                continue;
                            }

                            break;
                        }

                        i++;
                    }

                    sb?.Append(formula, start, i - start);
                    continue;
                }

                // Check for potential A1 cell reference start
                var canStartRef = i == 0 || !IsIdentifierChar(formula[i - 1]);
                if (canStartRef && (ch == '$' || IsAsciiLetter(ch)))
                {
                    var pos = i;
                    var colAbs = false;
                    if (formula[pos] == '$')
                    {
                        colAbs = true;
                        pos++;
                    }

                    var colStart = pos;
                    while (pos < formula.Length && IsAsciiLetter(formula[pos]) && (pos - colStart) < 3)
                        pos++;

                    var colLen = pos - colStart;
                    if (colLen > 0 && pos < formula.Length)
                    {
                        var rowAbs = false;
                        if (formula[pos] == '$')
                        {
                            rowAbs = true;
                            pos++;
                        }

                        var rowStart = pos;
                        while (pos < formula.Length && char.IsDigit(formula[pos]))
                            pos++;

                        var rowLen = pos - rowStart;
                        var validEnd = pos == formula.Length ||
                                       (!IsIdentifierChar(formula[pos]) && formula[pos] != '(' && formula[pos] != '!');
                        if (rowLen > 0 && validEnd)
                        {
                            var colLetters = formula.Substring(colStart, colLen);
                            var colIdx = ColumnLettersToIndex(colLetters);
                            var rowText = formula.Substring(rowStart, rowLen);
                            if (colIdx <= 16384 &&
                                int.TryParse(rowText, NumberStyles.None, CultureInfo.InvariantCulture, out var rowNum) &&
                                rowNum >= 1 && rowNum <= 1048576)
                            {
                                var (newCol, newRow, changed) = transform(colAbs, colIdx, rowAbs, rowNum);
                                if (changed)
                                {
                                    if (sb == null)
                                    {
                                        sb = new StringBuilder(formula.Length + 8);
                                        sb.Append(formula, 0, i);
                                    }

                                    if (colAbs) sb.Append('$');
                                    sb.Append(newCol == colIdx ? colLetters : ColumnIndexToLetters(newCol));
                                    if (rowAbs) sb.Append('$');
                                    sb.Append(newRow.ToString(CultureInfo.InvariantCulture));
                                }
                                else
                                {
                                    sb?.Append(formula, i, pos - i);
                                }

                                i = pos;
                                continue;
                            }
                        }
                    }
                }

                sb?.Append(ch);
                i++;
            }

            return sb != null ? sb.ToString() : formula;
        }

        private static bool IsAsciiLetter(char ch)
        {
            return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');
        }

        private static bool IsIdentifierChar(char ch)
        {
            return IsAsciiLetter(ch) || char.IsDigit(ch) || ch == '_' || ch == '.';
        }
    }
}
