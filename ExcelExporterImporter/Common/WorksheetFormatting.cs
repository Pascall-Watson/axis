using System.Drawing;
using ExcelExporterImporter.Common.Spreadsheet;

namespace ExcelExporterImporter.Common
{
    internal static class WorksheetFormatting
    {
        public static void InsertMsgNotBeImported(SpreadsheetWorksheet worksheet)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            var iColCnt = dim.EndColumn;
            var iRowCnt = dim.EndRow;
            var row = iRowCnt + 1;
            worksheet.MergeCells(row, 1, row, iColCnt);
            worksheet.SetCellValue(row, 1, Resources.ThisSheetCanNotBeImported);
            worksheet.ApplyStyleToRange(row, 1, row, iColCnt, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.MsgNotBeImported);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.MsgNotBeImported);
            });
        }

        public static void LockAllColumns(SpreadsheetWorksheet worksheet)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            for (var x = 1; x <= dim.EndColumn; x++)
                LockColumn(worksheet, x);
        }

        public static void LockColumn(SpreadsheetWorksheet worksheet, int iCol)
        {
            worksheet.Column(iCol).ApplyStyle(s =>
            {
                s.Locked = true;
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.CellLocked);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.CellLocked);
            });
        }

        public static void FormattingColElementType(SpreadsheetWorksheet worksheet, int iCol)
        {
            worksheet.Column(iCol).ApplyStyle(s =>
            {
                s.Locked = true;
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.ColElementType);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.ColElementType);
            });
        }

        public static void FormattingColFormula(SpreadsheetWorksheet worksheet, int iRowStart, int iRowEnd, int iCol)
        {
            worksheet.ApplyStyleToRange(iRowStart, iCol, iRowEnd, iCol, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.TypeFormula);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.TypeFormula);
            });
        }

        public static void FormattingRowWarningFormula(SpreadsheetWorksheet worksheet, int iRowStart, int iColStart,
            int iRowEnd, int iColEnd)
        {
            var borderColor = CellStyleData.ToArgbHex(Styles.BorderColor.TypeFormula);
            var thinEdge = new BorderEdgeStyle { Style = SpreadsheetBorderStyle.Thin, ColorRgb = borderColor };

            worksheet.ApplyStyleToRange(iRowStart, iColStart, iRowEnd, iColEnd, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.TypeFormula);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.TypeFormula);
                s.BorderLeft = thinEdge;
                s.BorderRight = thinEdge;
                s.BorderTop = thinEdge;
                s.BorderBottom = thinEdge;
            });
        }

        public static void FormattingTheHeader(SpreadsheetWorksheet worksheet, int iRow)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            var cols = dim.EndColumn;
            var headerCellBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Thin,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.HeaderCell)
            };
            var headerTopBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Thin,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.Header)
            };
            var headerBottomBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Thick,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.Header)
            };

            worksheet.ApplyStyleToRange(iRow, 1, iRow, cols, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.Header);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.Header);
                s.BorderLeft = headerCellBorder;
                s.BorderRight = headerCellBorder;
                s.BorderTop = headerTopBorder;
                s.BorderBottom = headerBottomBorder;
            });

            worksheet.Cell(iRow, 1).Style.BorderLeft = headerTopBorder;
            worksheet.Cell(iRow, cols).Style.BorderRight = headerTopBorder;
        }

        public static void FormatingTable(SpreadsheetWorksheet worksheet)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            var thinCellBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Thin,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.Cell)
            };

            worksheet.ApplyStyleToRange(1, 1, dim.EndRow, dim.EndColumn, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.General);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.General);
                s.BorderTop = thinCellBorder;
                s.BorderBottom = thinCellBorder;
                s.BorderLeft = thinCellBorder;
                s.BorderRight = thinCellBorder;
            });
        }

        public static void AutoFitAllCol(SpreadsheetWorksheet worksheet)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            for (var x = 1; x <= dim.EndColumn; x++)
                worksheet.Column(x).AutoFit();
        }

        public static void LockRow(SpreadsheetWorksheet worksheet, int iRow)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            worksheet.Row(iRow).ApplyStyle(s => s.Locked = true);
            worksheet.ApplyStyleToRange(iRow, 1, iRow, dim.EndColumn, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.CellLocked);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.CellLocked);
            });
        }

        public static void Unlock(SpreadsheetWorksheet worksheet, int iRow)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            worksheet.Row(iRow).ApplyStyle(s => s.Locked = false);
            worksheet.ApplyStyleToRange(iRow, 1, iRow, dim.EndColumn, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.CellUnlocked);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.CellUnlocked);
            });
        }

        public static void UnlockCell(SpreadsheetWorksheet worksheet, int iRow, int iCol)
        {
            var style = worksheet.Cell(iRow, iCol).Style;
            style.Locked = false;
            style.FillPattern = SpreadsheetFillPattern.Solid;
            style.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.CellUnlocked);
            style.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.CellUnlocked);
        }

        public static void FormattingTheHeaderTypeField(SpreadsheetWorksheet worksheet, int iRow)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            var cols = dim.EndColumn;
            var innerBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Thin,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.HeaderTypeFieldCell)
            };
            var outerBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Thin,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.HeaderTypeField)
            };
            var bottomBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Medium,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.HeaderTypeField)
            };

            worksheet.ApplyStyleToRange(iRow, 1, iRow, cols, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.HeaderTypeField);
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.HeaderTypeField);
                s.Italic = true;
                s.BorderLeft = innerBorder;
                s.BorderRight = innerBorder;
                s.BorderBottom = bottomBorder;
            });

            worksheet.Cell(iRow, 1).Style.BorderLeft = outerBorder;
            worksheet.Cell(iRow, cols).Style.BorderRight = outerBorder;
        }

        public static void FormatingLevel1(SpreadsheetWorksheet worksheet, int iRow)
        {
            FormatSummaryRow(
                worksheet,
                iRow,
                Styles.FontColor.Level1,
                Styles.BackgroundColor.Level1,
                Styles.BorderColor.Level1,
                SpreadsheetBorderStyle.Medium);
        }

        public static void FormatingLevel2(SpreadsheetWorksheet worksheet, int iRow)
        {
            FormatSummaryRow(
                worksheet,
                iRow,
                Styles.FontColor.Level2,
                Styles.BackgroundColor.Level2,
                Styles.BorderColor.Level2,
                SpreadsheetBorderStyle.Medium);
        }

        public static void FormatingTotalRow(SpreadsheetWorksheet worksheet, int iRow)
        {
            FormatSummaryRow(
                worksheet,
                iRow,
                Styles.FontColor.Total,
                Styles.BackgroundColor.Total,
                Styles.BorderColor.Total,
                SpreadsheetBorderStyle.Thick);
        }

        public static void FreezeRow(SpreadsheetWorksheet worksheet, int iRow)
        {
            worksheet.FreezePanes(iRow, 1);
        }

        private static void FormatSummaryRow(
            SpreadsheetWorksheet worksheet,
            int iRow,
            Color fontColor,
            Color backgroundColor,
            Color borderColor,
            SpreadsheetBorderStyle topBottomStyle)
        {
            var dim = worksheet.Dimension;
            if (dim == null)
                return;

            var cols = dim.EndColumn;
            var borderRgb = CellStyleData.ToArgbHex(borderColor);
            var topBottomEdge = new BorderEdgeStyle { Style = topBottomStyle, ColorRgb = borderRgb };
            var sideEdge = new BorderEdgeStyle { Style = SpreadsheetBorderStyle.Thin, ColorRgb = borderRgb };

            worksheet.ApplyStyleToRange(iRow, 1, iRow, cols, s =>
            {
                s.Locked = true;
                s.Bold = true;
                s.FontColorRgb = CellStyleData.ToArgbHex(fontColor);
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(backgroundColor);
                s.BorderTop = topBottomEdge;
                s.BorderBottom = topBottomEdge;
            });

            worksheet.Cell(iRow, 1).Style.BorderLeft = sideEdge;
            worksheet.Cell(iRow, cols).Style.BorderRight = sideEdge;
        }
    }
}
