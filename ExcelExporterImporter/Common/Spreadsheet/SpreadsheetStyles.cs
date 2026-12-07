using System;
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
                NumberFormat = NumberFormat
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
                   && string.Equals(NumberFormat ?? string.Empty, other.NumberFormat ?? string.Empty, StringComparison.Ordinal);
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
                return hash;
            }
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
