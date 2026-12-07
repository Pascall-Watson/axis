using System;
using System.Collections.Generic;
using System.Drawing;

namespace ExcelExporterImporter.Common.Spreadsheet
{
    internal enum SpreadsheetFillPattern
    {
        None = 0,
        Solid = 1
    }

    internal enum SpreadsheetBorderStyle
    {
        None = 0,
        Thin = 1,
        Medium = 2,
        Thick = 3
    }

    internal enum SpreadsheetHorizontalAlignment
    {
        General = 0,
        Left = 1,
        Center = 2,
        Right = 3
    }

    internal enum SpreadsheetVerticalAlignment
    {
        Bottom = 0,
        Center = 1,
        Top = 2
    }

    internal struct BorderEdgeStyle : IEquatable<BorderEdgeStyle>
    {
        public SpreadsheetBorderStyle Style;
        public string ColorRgb;

        public bool IsEmpty => Style == SpreadsheetBorderStyle.None && string.IsNullOrEmpty(ColorRgb);

        public bool Equals(BorderEdgeStyle other)
        {
            return Style == other.Style && string.Equals(ColorRgb, other.ColorRgb, StringComparison.OrdinalIgnoreCase);
        }

        public override bool Equals(object obj)
        {
            return obj is BorderEdgeStyle other && Equals(other);
        }

        public override int GetHashCode()
        {
            unchecked
            {
                var hash = ((int)Style) * 397;
                hash ^= ColorRgb != null ? StringComparer.OrdinalIgnoreCase.GetHashCode(ColorRgb) : 0;
                return hash;
            }
        }
    }

    internal sealed class CellStyleData : IEquatable<CellStyleData>
    {
        public const string DefaultFontName = "Calibri";
        public const double DefaultFontSize = 11.0;

        public string FontName { get; set; } = DefaultFontName;
        public double FontSize { get; set; } = DefaultFontSize;
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public string FontColorRgb { get; set; }

        public SpreadsheetFillPattern FillPattern { get; set; } = SpreadsheetFillPattern.None;
        public string FillBackgroundRgb { get; set; }

        public BorderEdgeStyle BorderTop { get; set; }
        public BorderEdgeStyle BorderBottom { get; set; }
        public BorderEdgeStyle BorderLeft { get; set; }
        public BorderEdgeStyle BorderRight { get; set; }

        public SpreadsheetHorizontalAlignment HorizontalAlignment { get; set; } = SpreadsheetHorizontalAlignment.General;
        public SpreadsheetVerticalAlignment VerticalAlignment { get; set; } = SpreadsheetVerticalAlignment.Bottom;
        public bool WrapText { get; set; }

        public bool Locked { get; set; } = true;
        public string NumberFormat { get; set; }
        public int? NumberFormatId { get; set; }

        public CellStyleData Clone()
        {
            return new CellStyleData
            {
                FontName = FontName,
                FontSize = FontSize,
                Bold = Bold,
                Italic = Italic,
                FontColorRgb = FontColorRgb,
                FillPattern = FillPattern,
                FillBackgroundRgb = FillBackgroundRgb,
                BorderTop = BorderTop,
                BorderBottom = BorderBottom,
                BorderLeft = BorderLeft,
                BorderRight = BorderRight,
                HorizontalAlignment = HorizontalAlignment,
                VerticalAlignment = VerticalAlignment,
                WrapText = WrapText,
                Locked = Locked,
                NumberFormat = NumberFormat,
                NumberFormatId = NumberFormatId
            };
        }

        public bool IsDefault()
        {
            return Equals(Default);
        }

        public static readonly CellStyleData Default = new CellStyleData();

        public static string ToArgbHex(Color color)
        {
            return $"FF{color.R:X2}{color.G:X2}{color.B:X2}";
        }

        public static string NormalizeRgb(string rgb)
        {
            if (string.IsNullOrWhiteSpace(rgb))
                return null;

            var trimmed = rgb.Trim().TrimStart('#').ToUpperInvariant();
            if (trimmed.Length == 6)
                return "FF" + trimmed;

            return trimmed.Length == 8 ? trimmed : null;
        }

        public bool Equals(CellStyleData other)
        {
            if (ReferenceEquals(null, other)) return false;
            if (ReferenceEquals(this, other)) return true;

            return string.Equals(FontName, other.FontName, StringComparison.OrdinalIgnoreCase)
                   && FontSize.Equals(other.FontSize)
                   && Bold == other.Bold
                   && Italic == other.Italic
                   && string.Equals(FontColorRgb, other.FontColorRgb, StringComparison.OrdinalIgnoreCase)
                   && FillPattern == other.FillPattern
                   && string.Equals(FillBackgroundRgb, other.FillBackgroundRgb, StringComparison.OrdinalIgnoreCase)
                   && BorderTop.Equals(other.BorderTop)
                   && BorderBottom.Equals(other.BorderBottom)
                   && BorderLeft.Equals(other.BorderLeft)
                   && BorderRight.Equals(other.BorderRight)
                   && HorizontalAlignment == other.HorizontalAlignment
                   && VerticalAlignment == other.VerticalAlignment
                   && WrapText == other.WrapText
                   && Locked == other.Locked
                   && string.Equals(NumberFormat ?? string.Empty, other.NumberFormat ?? string.Empty, StringComparison.Ordinal)
                   && NumberFormatId == other.NumberFormatId;
        }

        public override bool Equals(object obj)
        {
            return obj is CellStyleData other && Equals(other);
        }

        public override int GetHashCode()
        {
            unchecked
            {
                var hash = 17;
                hash = hash * 31 + (FontName != null ? StringComparer.OrdinalIgnoreCase.GetHashCode(FontName) : 0);
                hash = hash * 31 + FontSize.GetHashCode();
                hash = hash * 31 + Bold.GetHashCode();
                hash = hash * 31 + Italic.GetHashCode();
                hash = hash * 31 + (FontColorRgb != null ? StringComparer.OrdinalIgnoreCase.GetHashCode(FontColorRgb) : 0);
                hash = hash * 31 + (int)FillPattern;
                hash = hash * 31 + (FillBackgroundRgb != null ? StringComparer.OrdinalIgnoreCase.GetHashCode(FillBackgroundRgb) : 0);
                hash = hash * 31 + BorderTop.GetHashCode();
                hash = hash * 31 + BorderBottom.GetHashCode();
                hash = hash * 31 + BorderLeft.GetHashCode();
                hash = hash * 31 + BorderRight.GetHashCode();
                hash = hash * 31 + (int)HorizontalAlignment;
                hash = hash * 31 + (int)VerticalAlignment;
                hash = hash * 31 + WrapText.GetHashCode();
                hash = hash * 31 + Locked.GetHashCode();
                hash = hash * 31 + (NumberFormat ?? string.Empty).GetHashCode();
                hash = hash * 31 + (NumberFormatId ?? 0);
                return hash;
            }
        }
    }

    internal static class SpreadsheetBuiltInFormats
    {
        private static readonly Dictionary<int, string> IdToCode = new Dictionary<int, string>
        {
            [0] = "General",
            [1] = "0",
            [2] = "0.00",
            [3] = "#,##0",
            [4] = "#,##0.00",
            [9] = "0%",
            [10] = "0.00%",
            [11] = "0.00E+00",
            [12] = "# ?/?",
            [13] = "# ??/??",
            [14] = "mm-dd-yy",
            [15] = "d-mmm-yy",
            [16] = "d-mmm",
            [17] = "mmm-yy",
            [18] = "h:mm AM/PM",
            [19] = "h:mm:ss AM/PM",
            [20] = "h:mm",
            [21] = "h:mm:ss",
            [22] = "m/d/yy h:mm",
            [37] = "#,##0 ;(#,##0)",
            [38] = "#,##0 ;[Red](#,##0)",
            [39] = "#,##0.00;(#,##0.00)",
            [40] = "#,##0.00;[Red](#,##0.00)",
            [45] = "mm:ss",
            [46] = "[h]:mm:ss",
            [47] = "mmss.0",
            [48] = "##0.0E+0",
            [49] = "@"
        };

        private static readonly Dictionary<string, int> CodeToId = BuildReverseMap();

        private static Dictionary<string, int> BuildReverseMap()
        {
            var map = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (var kv in IdToCode)
            {
                if (!map.ContainsKey(kv.Value))
                    map[kv.Value] = kv.Key;
            }

            return map;
        }

        public static bool TryGetFormatCode(int numFmtId, out string formatCode)
        {
            return IdToCode.TryGetValue(numFmtId, out formatCode);
        }

        public static bool TryGetBuiltInId(string formatCode, out int numFmtId)
        {
            if (string.IsNullOrEmpty(formatCode))
            {
                numFmtId = 0;
                return false;
            }

            return CodeToId.TryGetValue(formatCode, out numFmtId);
        }

        public static bool IsDateTimeFormat(int? numFmtId, string formatCode)
        {
            if (numFmtId.HasValue)
            {
                var id = numFmtId.Value;
                if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47))
                    return true;

                // Explicitly non-date built-in IDs when no custom override code is given
                if (id < 164 && IdToCode.ContainsKey(id))
                    return false;
            }

            if (string.IsNullOrWhiteSpace(formatCode) ||
                string.Equals(formatCode, "General", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(formatCode, "@", StringComparison.Ordinal))
            {
                return false;
            }

            // Inspect the first section (positive numbers) after stripping quoted literals, escaped chars, and non-elapsed bracket tokens.
            var inQuotes = false;
            for (var i = 0; i < formatCode.Length; i++)
            {
                var ch = formatCode[i];
                if (inQuotes)
                {
                    if (ch == '"')
                        inQuotes = false;
                    continue;
                }

                if (ch == '"')
                {
                    inQuotes = true;
                    continue;
                }

                if (ch == '\\' || ch == '_' || ch == '*')
                {
                    i++;
                    continue;
                }

                if (ch == ';')
                    break;

                if (ch == '[')
                {
                    var closeIdx = formatCode.IndexOf(']', i + 1);
                    if (closeIdx < 0)
                        break;

                    var token = formatCode.Substring(i + 1, closeIdx - i - 1).Trim();
                    if (IsElapsedTimeToken(token))
                        return true;

                    i = closeIdx;
                    continue;
                }

                var lower = char.ToLowerInvariant(ch);
                if (lower == 'y' || lower == 'm' || lower == 'd' || lower == 'h' || lower == 's')
                    return true;
            }

            return false;
        }

        private static bool IsElapsedTimeToken(string token)
        {
            if (string.IsNullOrEmpty(token))
                return false;

            var first = char.ToLowerInvariant(token[0]);
            if (first != 'h' && first != 'm' && first != 's')
                return false;

            for (var i = 1; i < token.Length; i++)
            {
                if (char.ToLowerInvariant(token[i]) != first)
                    return false;
            }

            return true;
        }

        public static bool TryExcelSerialToDateTime(double serial, bool use1904DateSystem, out DateTime value)
        {
            value = default;
            if (double.IsNaN(serial) || double.IsInfinity(serial) || serial < 0)
                return false;

            if (use1904DateSystem)
            {
                if (serial >= 2957004.0)
                    return false;

                value = new DateTime(1904, 1, 1).AddDays(serial);
                return true;
            }

            if (serial >= 2958466.0)
                return false;

            // Excel 1900 date system includes the non-existent 1900-02-29 (serial 60).
            if (serial >= 60.0)
            {
                value = new DateTime(1899, 12, 30).AddDays(serial);
                return true;
            }

            if (serial >= 1.0)
            {
                value = new DateTime(1899, 12, 31).AddDays(serial);
                return true;
            }

            value = new DateTime(1899, 12, 30).AddDays(serial);
            return true;
        }

        public static double DateTimeToExcelSerial(DateTime value, bool use1904DateSystem)
        {
            if (use1904DateSystem)
                return (value - new DateTime(1904, 1, 1)).TotalDays;

            if (value >= new DateTime(1900, 3, 1))
                return (value - new DateTime(1899, 12, 30)).TotalDays;

            if (value >= new DateTime(1900, 1, 1))
                return (value - new DateTime(1899, 12, 31)).TotalDays;

            return value.ToOADate();
        }
    }

    internal sealed class SpreadsheetProtection
    {
        public bool IsProtected { get; set; }
        public bool AllowSelectUnlockedCells { get; set; } = true;
        public bool AllowSelectLockedCells { get; set; } = true;
        public bool AllowFormatCells { get; set; }
        public bool AllowFormatRows { get; set; }
        public bool AllowFormatColumns { get; set; }
        public bool AllowInsertColumns { get; set; }
        public bool AllowInsertRows { get; set; }
        public bool AllowInsertHyperlinks { get; set; }
        public bool AllowDeleteColumns { get; set; }
        public bool AllowDeleteRows { get; set; }
        public bool AllowSort { get; set; }
        public bool AllowAutoFilter { get; set; }
        public bool AllowPivotTables { get; set; }
        public bool AllowEditObject { get; set; }
        public bool AllowEditScenarios { get; set; }
    }
}
