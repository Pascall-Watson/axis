using System.Drawing;
using ExcelExporterImporter.Common.Spreadsheet;

namespace ExcelExporterImporter.Common
{
    internal static class ColorLegend
    {
        /// <summary>
        ///     Addition of the color legend in the legend tab
        /// </summary>
        /// <param name="Worksheet">Excel table</param>
        public static void Add(SpreadsheetWorksheet Worksheet)
        {
            var iRow = 2;
            var iCol = 2;
            //Table title
            Worksheet.SetCellValue(iRow, iCol, Resources.clLegendTitle);
            FormatTitleLegend(Worksheet, iRow, iCol, iRow, iCol + 1);
            //Column titles
            iRow += 1;
            Worksheet.SetCellValue(iRow, iCol, Resources.clColTitleColor);
            Worksheet.SetCellValue(iRow, iCol + 1, Resources.clColTitleDescription);
            FormatTitleColumn(Worksheet, iRow, iCol, iRow, iCol + 1);

            //Description: Column title
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescColumnTitle, Styles.BackgroundColor.Header);

            //Description : Value title
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescValueType,
                Styles.BackgroundColor.HeaderTypeField);

            //Description : Parameter value locked
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescParameterValueLocked,
                Styles.BackgroundColor.CellLocked);

            //Description : Value of a locked element type parameter
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescValueLockedElementType,
                Styles.BackgroundColor.ColElementType);

            //Description : Value of a parameter which cannot be exported
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescValueParameterNotExported,
                Styles.BackgroundColor.TypeFormula);

            //Description : Changing the value of the parameter is allowed
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescChangingValueParameterAllowed,
                Styles.BackgroundColor.CellUnlocked);

            //Description : Sub-total level 1
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescSubTotalLevel1, Styles.BackgroundColor.Level1);

            //Couleur Niveau 2 et plus
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescSubTotalLevel2, Styles.BackgroundColor.Level2);

            //Couleur Total
            AddDescriptionRow(Worksheet, ref iRow, iCol, Resources.clDescTotal, Styles.BackgroundColor.Total);

            //Format Last Line
            FormatLastDescriptionLine(Worksheet, iRow, iCol, iRow, iCol + 1);
            AjustColumnWidth(Worksheet);
            //Insert Legend Key
            Worksheet.SetCellValue(1, 1, Constants.LegendUniqueId);
            Worksheet.Row(1).Hidden = true;
        }

        /// <summary>
        ///     Format the title area
        /// </summary>
        private static void FormatTitleLegend(SpreadsheetWorksheet Worksheet, int iRow, int iCol, int iRow2, int iCol2)
        {
            var thickBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Thick,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.clLegendTitle)
            };

            Worksheet.MergeCells(iRow, iCol, iRow2, iCol2);
            Worksheet.ApplyStyleToRange(iRow, iCol, iRow2, iCol2, s =>
            {
                s.HorizontalAlignment = SpreadsheetHorizontalAlignment.Center;
                s.Locked = true;
                s.Bold = true;
                s.FontSize = 16;
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.clLegendTitle);
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.clLegendTitle);
                s.BorderTop = thickBorder;
                s.BorderBottom = thickBorder;
            });

            Worksheet.Cell(iRow, iCol).Style.BorderLeft = thickBorder;
            Worksheet.Cell(iRow, iCol2).Style.BorderRight = thickBorder;
        }

        /// <summary>
        ///     Format column headings
        /// </summary>
        private static void FormatTitleColumn(SpreadsheetWorksheet Worksheet, int iRow, int iCol, int iRow2, int iCol2)
        {
            var borderRgb = CellStyleData.ToArgbHex(Styles.BorderColor.clColumnTitle);
            var thickBorder = new BorderEdgeStyle { Style = SpreadsheetBorderStyle.Thick, ColorRgb = borderRgb };
            var thinBorder = new BorderEdgeStyle { Style = SpreadsheetBorderStyle.Thin, ColorRgb = borderRgb };
            var mediumBorder = new BorderEdgeStyle { Style = SpreadsheetBorderStyle.Medium, ColorRgb = borderRgb };

            Worksheet.ApplyStyleToRange(iRow, iCol, iRow2, iCol2, s =>
            {
                s.HorizontalAlignment = SpreadsheetHorizontalAlignment.Center;
                s.Locked = true;
                s.Bold = true;
                s.FontSize = 14;
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.clColumnTitle);
                s.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.clColumnTitle);
                s.BorderBottom = mediumBorder;
            });

            Worksheet.Cell(iRow, iCol).Style.BorderLeft = thickBorder;
            Worksheet.Cell(iRow, iCol).Style.BorderRight = thinBorder;
            Worksheet.Cell(iRow, iCol2).Style.BorderRight = thickBorder;
        }

        private static void FormatDescriptionLine(SpreadsheetWorksheet Worksheet, int iRow, int iCol, int iRow2, int iCol2)
        {
            var borderRgb = CellStyleData.ToArgbHex(Styles.BorderColor.clDescriptionRow);
            var thickBorder = new BorderEdgeStyle { Style = SpreadsheetBorderStyle.Thick, ColorRgb = borderRgb };
            var thinBorder = new BorderEdgeStyle { Style = SpreadsheetBorderStyle.Thin, ColorRgb = borderRgb };

            Worksheet.ApplyStyleToRange(iRow, iCol, iRow2, iCol2, s =>
            {
                s.FillPattern = SpreadsheetFillPattern.Solid;
                s.BorderBottom = thinBorder;
                s.BorderTop = thinBorder;
            });

            var descStyle = Worksheet.Cell(iRow2, iCol2).Style;
            descStyle.FontColorRgb = CellStyleData.ToArgbHex(Styles.FontColor.clDescriptionRow);
            descStyle.FillBackgroundRgb = CellStyleData.ToArgbHex(Styles.BackgroundColor.clDescriptionRow);

            Worksheet.Cell(iRow, iCol).Style.BorderLeft = thickBorder;
            Worksheet.Cell(iRow, iCol).Style.BorderRight = thinBorder;
            Worksheet.Cell(iRow, iCol2).Style.BorderRight = thickBorder;
        }

        /// <summary>
        ///     Replaces bottom cell line with thicker line
        /// </summary>
        private static void FormatLastDescriptionLine(SpreadsheetWorksheet Worksheet, int iRow, int iCol, int iRow2,
            int iCol2)
        {
            var thickBorder = new BorderEdgeStyle
            {
                Style = SpreadsheetBorderStyle.Thick,
                ColorRgb = CellStyleData.ToArgbHex(Styles.BorderColor.clDescriptionRow)
            };

            Worksheet.ApplyStyleToRange(iRow, iCol, iRow2, iCol2, s =>
            {
                s.BorderBottom = thickBorder;
            });
        }

        /// <summary>
        ///     Automatically adjust column width
        /// </summary>
        private static void AjustColumnWidth(SpreadsheetWorksheet Worksheet)
        {
            var dim = Worksheet.Dimension;
            if (dim == null)
                return;

            for (var x = 1; x <= dim.EndColumn; x++)
                Worksheet.Column(x).AutoFit();
        }

        private static void AddDescriptionRow(SpreadsheetWorksheet Worksheet, ref int iRow, int iCol, string sDescription,
            Color cColorCell)
        {
            iRow += 1;
            Worksheet.SetCellValue(iRow, iCol, "");
            Worksheet.SetCellValue(iRow, iCol + 1, sDescription);
            var swatchStyle = Worksheet.Cell(iRow, iCol).Style;
            swatchStyle.FillPattern = SpreadsheetFillPattern.Solid;
            swatchStyle.FillBackgroundRgb = CellStyleData.ToArgbHex(cColorCell);
            FormatDescriptionLine(Worksheet, iRow, iCol, iRow, iCol + 1);
        }
    }
}