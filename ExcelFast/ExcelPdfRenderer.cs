namespace ExcelFast;

using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Spreadsheet;
using PdfSharp;
using PdfSharp.Drawing;
using PdfSharp.Pdf;

public sealed class ExcelPdfRenderer
{
    private const double LeftMargin = 24d;
    private const double RightMargin = 24d;
    private const double TopMargin = 24d;
    private const double BottomMargin = 24d;
    private const double HeaderHeight = 20d;
    private const double CellPadding = 2.5d;
    private const double A4LandscapeWidth = 841.89d;
    private const double A4LandscapeHeight = 595.28d;

    public PdfDocument Render(ExcelDocument document, ExcelPdfPageLayoutManifest manifest)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(manifest);

        ExcelPdfFontSettings.EnsureRegistered();
        PdfDocument pdfDocument = new PdfDocument();

        foreach (ExcelPdfWorksheetLayout layout in manifest.GetResolvedLayouts(document))
        {
            ExcelWorksheet worksheet = document.Worksheets[layout.WorksheetName];
            RenderWorksheet(pdfDocument, worksheet, layout);
        }

        return pdfDocument;
    }

    public void Save(ExcelDocument document, string outputPath, ExcelPdfPageLayoutManifest manifest)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);
        ArgumentNullException.ThrowIfNull(manifest);

        string fullPath = Path.GetFullPath(outputPath);
        string? directory = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrWhiteSpace(directory))
        {
            Directory.CreateDirectory(directory);
        }

        using PdfDocument pdfDocument = Render(document, manifest);
        pdfDocument.Save(fullPath);
    }

    private static void RenderWorksheet(PdfDocument pdfDocument, ExcelWorksheet worksheet, ExcelPdfWorksheetLayout layout)
    {
        List<ExcelRow> rows = worksheet.Rows.Ordered
            .Where(static row => row._row.Hidden?.Value != true)
            .OrderBy(static row => row.RowIndex)
            .ToList();

        int maxColumnIndex = rows
            .SelectMany(static row => row.Cells)
            .DefaultIfEmpty()
            .Max(cell => cell?.CellReference.ColumnIndex ?? 0);

        if (maxColumnIndex <= 0)
        {
            maxColumnIndex = layout.PageEndColumnIndexes.LastOrDefault();
        }

        if (maxColumnIndex <= 0)
        {
            maxColumnIndex = 1;
        }

        WorksheetRenderContext context = new WorksheetRenderContext(worksheet);
        List<ColumnPageSegment> columnSegments = BuildColumnSegments(layout.PageEndColumnIndexes, maxColumnIndex);

        int pageNumberWithinSheet = 1;
        foreach (ColumnPageSegment segment in columnSegments)
        {
            double unscaledWidth = context.GetTotalColumnWidthPoints(segment.StartColumnIndex, segment.EndColumnIndex);
            if (unscaledWidth <= 0)
            {
                unscaledWidth = 1d;
            }

            double availableWidth = A4LandscapeWidth - LeftMargin - RightMargin;
            double availableHeight = A4LandscapeHeight - TopMargin - BottomMargin - HeaderHeight;
            double scale = Math.Min(1d, availableWidth / unscaledWidth);

            if (rows.Count == 0)
            {
                DrawPage(pdfDocument, worksheet, context, segment, Array.Empty<ExcelRow>(), scale, pageNumberWithinSheet, 1);
                pageNumberWithinSheet++;
                continue;
            }

            int rowStart = 0;
            while (rowStart < rows.Count)
            {
                double consumedHeight = 0d;
                int rowEnd = rowStart;

                while (rowEnd < rows.Count)
                {
                    double rowHeight = context.GetRowHeightPoints(rows[rowEnd]) * scale;
                    if (rowEnd > rowStart && consumedHeight + rowHeight > availableHeight)
                    {
                        break;
                    }

                    consumedHeight += rowHeight;
                    rowEnd++;
                }

                if (rowEnd == rowStart)
                {
                    rowEnd++;
                }

                DrawPage(pdfDocument, worksheet, context, segment, rows.GetRange(rowStart, rowEnd - rowStart), scale, pageNumberWithinSheet, columnSegments.Count);
                pageNumberWithinSheet++;
                rowStart = rowEnd;
            }
        }
    }

    private static void DrawPage(
        PdfDocument pdfDocument,
        ExcelWorksheet worksheet,
        WorksheetRenderContext context,
        ColumnPageSegment segment,
        IReadOnlyList<ExcelRow> rows,
        double scale,
        int pageNumberWithinSheet,
        int horizontalPageCount)
    {
        PdfPage page = pdfDocument.AddPage();
        page.Size = PageSize.A4;
        page.Orientation = PageOrientation.Landscape;

        using XGraphics graphics = XGraphics.FromPdfPage(page);

        string header = horizontalPageCount > 1
            ? $"{worksheet.Name}  ({ExcelCellReference.ColumnNameFromIndex(segment.StartColumnIndex)}:{ExcelCellReference.ColumnNameFromIndex(segment.EndColumnIndex)})"
            : worksheet.Name;

        XFont headerFont = new XFont(ExcelPdfFontResolver.DefaultSansFontFamily, 12);
        graphics.DrawString(header, headerFont, XBrushes.Black, new XRect(LeftMargin, TopMargin - 2d, page.Width.Point - LeftMargin - RightMargin, HeaderHeight), XStringFormats.CenterLeft);
        graphics.DrawString($"Page {pageNumberWithinSheet}", headerFont, XBrushes.Black, new XRect(LeftMargin, TopMargin - 2d, page.Width.Point - LeftMargin - RightMargin, HeaderHeight), XStringFormats.CenterRight);

        double y = TopMargin + HeaderHeight;
        foreach (ExcelRow row in rows)
        {
            double rowHeight = context.GetRowHeightPoints(row) * scale;
            Dictionary<int, ExcelCell> cellsByColumn = row.Cells.ToDictionary(cell => cell.CellReference.ColumnIndex, cell => cell);
            double x = LeftMargin;

            for (int columnIndex = segment.StartColumnIndex; columnIndex <= segment.EndColumnIndex; columnIndex++)
            {
                double columnWidth = context.GetColumnWidthPoints(columnIndex) * scale;
                XRect bounds = new XRect(x, y, columnWidth, rowHeight);
                cellsByColumn.TryGetValue(columnIndex, out ExcelCell? cell);
                DrawCell(graphics, context, cell, bounds, scale);
                x += columnWidth;
            }

            y += rowHeight;
        }
    }

    private static void DrawCell(XGraphics graphics, WorksheetRenderContext context, ExcelCell? cell, XRect bounds, double scale)
    {
        CellRenderStyle style = context.GetCellStyle(cell);

        if (style.FillColor is XColor fillColor)
        {
            XBrush fillBrush = new XSolidBrush(fillColor);
            graphics.DrawRectangle(fillBrush, bounds);
        }

        DrawBorder(graphics, bounds, style.LeftBorder, BorderSide.Left, scale);
        DrawBorder(graphics, bounds, style.TopBorder, BorderSide.Top, scale);
        DrawBorder(graphics, bounds, style.RightBorder, BorderSide.Right, scale);
        DrawBorder(graphics, bounds, style.BottomBorder, BorderSide.Bottom, scale);

        string text = cell?.Value ?? string.Empty;
        if (string.IsNullOrEmpty(text))
        {
            return;
        }

        double fontSize = Math.Max(6d, style.FontSize * scale);
        XFont font = context.GetFont(style, fontSize);
        XBrush textBrush = new XSolidBrush(style.TextColor);

        XRect textBounds = new XRect(
            bounds.X + CellPadding,
            bounds.Y + CellPadding,
            Math.Max(0d, bounds.Width - (CellPadding * 2d)),
            Math.Max(0d, bounds.Height - (CellPadding * 2d)));

        graphics.DrawString(text, font, textBrush, textBounds, GetStringFormat(style, text));
    }

    private static void DrawBorder(XGraphics graphics, XRect bounds, BorderEdgeStyle edgeStyle, BorderSide side, double scale)
    {
        if (!edgeStyle.IsVisible)
        {
            return;
        }

        XPen pen = new XPen(edgeStyle.Color, Math.Max(0.25d, edgeStyle.Width * scale))
        {
            DashStyle = edgeStyle.DashStyle
        };

        switch (side)
        {
            case BorderSide.Left:
                graphics.DrawLine(pen, bounds.Left, bounds.Top, bounds.Left, bounds.Bottom);
                break;
            case BorderSide.Top:
                graphics.DrawLine(pen, bounds.Left, bounds.Top, bounds.Right, bounds.Top);
                break;
            case BorderSide.Right:
                graphics.DrawLine(pen, bounds.Right, bounds.Top, bounds.Right, bounds.Bottom);
                break;
            case BorderSide.Bottom:
                graphics.DrawLine(pen, bounds.Left, bounds.Bottom, bounds.Right, bounds.Bottom);
                break;
        }
    }

    private static XStringFormat GetStringFormat(CellRenderStyle style, string text)
    {
        XStringAlignment horizontalAlignment;
        if (style.HorizontalAlignment == HorizontalAlignmentValues.Center || style.HorizontalAlignment == HorizontalAlignmentValues.CenterContinuous)
        {
            horizontalAlignment = XStringAlignment.Center;
        }
        else if (style.HorizontalAlignment == HorizontalAlignmentValues.Right)
        {
            horizontalAlignment = XStringAlignment.Far;
        }
        else if (style.HorizontalAlignment == HorizontalAlignmentValues.Left ||
                 style.HorizontalAlignment == HorizontalAlignmentValues.Justify ||
                 style.HorizontalAlignment == HorizontalAlignmentValues.Distributed)
        {
            horizontalAlignment = XStringAlignment.Near;
        }
        else
        {
            horizontalAlignment = double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out _)
                ? XStringAlignment.Far
                : XStringAlignment.Near;
        }

        XLineAlignment verticalAlignment;
        if (style.VerticalAlignment == VerticalAlignmentValues.Center)
        {
            verticalAlignment = XLineAlignment.Center;
        }
        else if (style.VerticalAlignment == VerticalAlignmentValues.Top ||
                 style.VerticalAlignment == VerticalAlignmentValues.Justify ||
                 style.VerticalAlignment == VerticalAlignmentValues.Distributed)
        {
            verticalAlignment = XLineAlignment.Near;
        }
        else
        {
            verticalAlignment = XLineAlignment.Far;
        }

        return new XStringFormat
        {
            Alignment = horizontalAlignment,
            LineAlignment = verticalAlignment
        };
    }

    private static List<ColumnPageSegment> BuildColumnSegments(IReadOnlyList<int> pageEndColumnIndexes, int maxColumnIndex)
    {
        List<ColumnPageSegment> segments = new();
        int startColumn = 1;

        foreach (int pageEndColumnIndex in pageEndColumnIndexes.Where(static index => index > 0).Distinct().OrderBy(static index => index))
        {
            if (pageEndColumnIndex < startColumn)
            {
                continue;
            }

            segments.Add(new ColumnPageSegment(startColumn, Math.Min(pageEndColumnIndex, maxColumnIndex)));
            startColumn = pageEndColumnIndex + 1;
        }

        if (startColumn <= maxColumnIndex || segments.Count == 0)
        {
            segments.Add(new ColumnPageSegment(startColumn <= maxColumnIndex ? startColumn : 1, maxColumnIndex));
        }

        return segments;
    }

    private enum BorderSide
    {
        Left,
        Top,
        Right,
        Bottom
    }

    private readonly record struct ColumnPageSegment(int StartColumnIndex, int EndColumnIndex);

    private sealed class WorksheetRenderContext
    {
        private readonly Stylesheet? _stylesheet;
        private readonly ThemePart? _themePart;
        private readonly List<Column> _columns;
        private readonly Dictionary<uint, CellRenderStyle> _styleCache = new();
        private readonly Dictionary<string, XFont> _fontCache = new(StringComparer.Ordinal);
        private readonly double _defaultColumnWidth;
        private readonly double _defaultRowHeight;

        public WorksheetRenderContext(ExcelWorksheet worksheet)
        {
            _stylesheet = worksheet.Document._spreadsheetDocument.WorkbookPart?.WorkbookStylesPart?.Stylesheet;
            _themePart = worksheet.Document._spreadsheetDocument.WorkbookPart?.ThemePart;
            _columns = worksheet._worksheet.Elements<Columns>().SelectMany(group => group.Elements<Column>()).ToList();
            _defaultColumnWidth = worksheet._worksheet.SheetFormatProperties?.DefaultColumnWidth?.Value ?? 8.43d;
            _defaultRowHeight = worksheet._worksheet.SheetFormatProperties?.DefaultRowHeight?.Value ?? 15d;
        }

        public double GetTotalColumnWidthPoints(int startColumnIndex, int endColumnIndex)
        {
            double total = 0d;
            for (int columnIndex = startColumnIndex; columnIndex <= endColumnIndex; columnIndex++)
            {
                total += GetColumnWidthPoints(columnIndex);
            }

            return total;
        }

        public double GetColumnWidthPoints(int columnIndex)
        {
            Column? column = _columns.FirstOrDefault(candidate =>
                candidate.Min?.Value <= columnIndex &&
                candidate.Max?.Value >= columnIndex);

            if (column?.Hidden?.Value == true)
            {
                return 0d;
            }

            double width = column?.Width?.Value ?? _defaultColumnWidth;
            double pixels = Math.Truncate((((256d * width) + Math.Truncate(128d / 7d)) / 256d) * 7d);
            return Math.Max(8d, pixels * 72d / 96d);
        }

        public double GetRowHeightPoints(ExcelRow row)
        {
            return Math.Max(12d, row._row.Height?.Value ?? _defaultRowHeight);
        }

        public XFont GetFont(CellRenderStyle style, double fontSize)
        {
            string key = $"{style.FontName}|{fontSize:F2}|{style.Bold}|{style.Italic}";
            if (_fontCache.TryGetValue(key, out XFont? font))
            {
                return font;
            }

            XFontStyleEx fontStyle = XFontStyleEx.Regular;
            if (style.Bold)
            {
                fontStyle |= XFontStyleEx.Bold;
            }
            if (style.Italic)
            {
                fontStyle |= XFontStyleEx.Italic;
            }

            string familyName = string.IsNullOrWhiteSpace(style.FontName)
                ? ExcelPdfFontResolver.DefaultSansFontFamily
                : style.FontName;

            font = new XFont(familyName, fontSize, fontStyle);
            _fontCache[key] = font;
            return font;
        }

        public CellRenderStyle GetCellStyle(ExcelCell? cell)
        {
            uint styleIndex = cell?._cell?.StyleIndex?.Value ?? 0u;
            if (_styleCache.TryGetValue(styleIndex, out CellRenderStyle cachedStyle))
            {
                return cachedStyle;
            }

            CellFormat? format = _stylesheet?.CellFormats?.Elements<CellFormat>().ElementAtOrDefault((int)styleIndex);
            Border? border = _stylesheet?.Borders?.Elements<Border>().ElementAtOrDefault((int)(format?.BorderId?.Value ?? 0u));
            DocumentFormat.OpenXml.Spreadsheet.Fill? fill = _stylesheet?.Fills?.Elements<DocumentFormat.OpenXml.Spreadsheet.Fill>().ElementAtOrDefault((int)(format?.FillId?.Value ?? 0u));
            Font? font = _stylesheet?.Fonts?.Elements<Font>().ElementAtOrDefault((int)(format?.FontId?.Value ?? 0u));
            Alignment? alignment = format?.Alignment;

            XColor? fillColor = ResolveFillColor(fill);
            XColor textColor = ResolveColor(font?.Color) ?? XColors.Black;

            CellRenderStyle style = new CellRenderStyle(
                fillColor,
                GetBorderEdgeStyle(border?.LeftBorder),
                GetBorderEdgeStyle(border?.TopBorder),
                GetBorderEdgeStyle(border?.RightBorder),
                GetBorderEdgeStyle(border?.BottomBorder),
                alignment?.Horizontal?.Value,
                alignment?.Vertical?.Value,
                alignment?.WrapText?.Value ?? false,
                font?.FontName?.Val?.Value ?? "Helvetica",
                font?.FontSize?.Val?.Value ?? 10d,
                font?.Bold is not null,
                font?.Italic is not null,
                textColor);

            _styleCache[styleIndex] = style;
            return style;
        }

        private XColor? ResolveFillColor(DocumentFormat.OpenXml.Spreadsheet.Fill? fill)
        {
            PatternFill? patternFill = fill?.PatternFill;
            if (patternFill == null)
            {
                return null;
            }

            PatternValues? patternType = patternFill.PatternType?.Value;
            if (patternType == null || patternType == PatternValues.None || patternType == PatternValues.Gray125)
            {
                return null;
            }

            return ResolveColor(patternFill.ForegroundColor) ?? ResolveColor(patternFill.BackgroundColor);
        }

        private XColor? ResolveColor(DocumentFormat.OpenXml.Spreadsheet.Color? color)
        {
            return ResolveColorCore(color?.Rgb?.Value, color?.Theme?.Value, color?.Indexed?.Value, color?.Tint?.Value);
        }

        private XColor? ResolveColor(ForegroundColor? color)
        {
            return ResolveColorCore(color?.Rgb?.Value, color?.Theme?.Value, color?.Indexed?.Value, color?.Tint?.Value);
        }

        private XColor? ResolveColor(BackgroundColor? color)
        {
            return ResolveColorCore(color?.Rgb?.Value, color?.Theme?.Value, color?.Indexed?.Value, color?.Tint?.Value);
        }

        private XColor? ResolveColorCore(string? rgb, uint? theme, uint? indexed, double? tint)
        {
            if (!string.IsNullOrWhiteSpace(rgb) && TryCreateColor(rgb, out XColor rgbColor))
            {
                return ApplyTint(rgbColor, tint);
            }

            if (theme is uint themeIndex)
            {
                string? themeHex = GetThemeColorHex((int)themeIndex);
                if (!string.IsNullOrWhiteSpace(themeHex) && TryCreateColor(themeHex, out XColor themeColor))
                {
                    return ApplyTint(themeColor, tint);
                }
            }

            if (indexed is uint indexedColor)
            {
                string? indexedHex = IndexedPalette.ElementAtOrDefault((int)indexedColor);
                if (!string.IsNullOrWhiteSpace(indexedHex) && TryCreateColor(indexedHex, out XColor indexedResolvedColor))
                {
                    return ApplyTint(indexedResolvedColor, tint);
                }
            }

            return null;
        }

        private string? GetThemeColorHex(int themeIndex)
        {
            A.ColorScheme? colorScheme = _themePart?.Theme?.ThemeElements?.ColorScheme;
            if (colorScheme == null)
            {
                return null;
            }

            OpenXmlCompositeElement? colorElement = themeIndex switch
            {
                0 => colorScheme.Light1Color,
                1 => colorScheme.Dark1Color,
                2 => colorScheme.Light2Color,
                3 => colorScheme.Dark2Color,
                4 => colorScheme.Accent1Color,
                5 => colorScheme.Accent2Color,
                6 => colorScheme.Accent3Color,
                7 => colorScheme.Accent4Color,
                8 => colorScheme.Accent5Color,
                9 => colorScheme.Accent6Color,
                10 => colorScheme.Hyperlink,
                11 => colorScheme.FollowedHyperlinkColor,
                _ => null
            };

            if (colorElement == null)
            {
                return null;
            }

            if (colorElement.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value is string rgbHex)
            {
                return rgbHex;
            }

            if (colorElement.GetFirstChild<A.SystemColor>()?.LastColor?.Value is string systemHex)
            {
                return systemHex;
            }

            return null;
        }

        private BorderEdgeStyle GetBorderEdgeStyle(BorderPropertiesType? border)
        {
            if (border?.Style?.Value == null || border.Style.Value == BorderStyleValues.None)
            {
                return BorderEdgeStyle.None;
            }

            BorderStyleValues styleValue = border.Style.Value;

            XDashStyle dashStyle;
            if (styleValue == BorderStyleValues.Dashed || styleValue == BorderStyleValues.MediumDashed)
            {
                dashStyle = XDashStyle.Dash;
            }
            else if (styleValue == BorderStyleValues.Dotted || styleValue == BorderStyleValues.Hair)
            {
                dashStyle = XDashStyle.Dot;
            }
            else if (styleValue == BorderStyleValues.DashDot || styleValue == BorderStyleValues.MediumDashDot)
            {
                dashStyle = XDashStyle.DashDot;
            }
            else if (styleValue == BorderStyleValues.DashDotDot || styleValue == BorderStyleValues.MediumDashDotDot || styleValue == BorderStyleValues.SlantDashDot)
            {
                dashStyle = XDashStyle.DashDotDot;
            }
            else
            {
                dashStyle = XDashStyle.Solid;
            }

            double width;
            if (styleValue == BorderStyleValues.Hair)
            {
                width = 0.3d;
            }
            else if (styleValue == BorderStyleValues.Thin || styleValue == BorderStyleValues.Dashed || styleValue == BorderStyleValues.Dotted)
            {
                width = 0.6d;
            }
            else if (styleValue == BorderStyleValues.Medium || styleValue == BorderStyleValues.MediumDashed || styleValue == BorderStyleValues.MediumDashDot || styleValue == BorderStyleValues.MediumDashDotDot)
            {
                width = 1d;
            }
            else if (styleValue == BorderStyleValues.Thick || styleValue == BorderStyleValues.Double)
            {
                width = 1.5d;
            }
            else
            {
                width = 0.75d;
            }

            XColor color = ResolveColor(border.Color) ?? XColors.Black;

            return new BorderEdgeStyle(true, color, width, dashStyle);
        }

        private static bool TryCreateColor(string hexValue, out XColor color)
        {
            color = XColors.Transparent;
            if (string.IsNullOrWhiteSpace(hexValue))
            {
                return false;
            }

            string normalized = hexValue.Trim().TrimStart('#');
            if (normalized.Length == 8)
            {
                if (!int.TryParse(normalized[..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int a) ||
                    !int.TryParse(normalized.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int r) ||
                    !int.TryParse(normalized.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int g) ||
                    !int.TryParse(normalized.Substring(6, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int b))
                {
                    return false;
                }

                color = XColor.FromArgb(a, r, g, b);
                return true;
            }

            if (normalized.Length == 6)
            {
                if (!int.TryParse(normalized[..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int r) ||
                    !int.TryParse(normalized.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int g) ||
                    !int.TryParse(normalized.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int b))
                {
                    return false;
                }

                color = XColor.FromArgb(r, g, b);
                return true;
            }

            return false;
        }

        private static XColor ApplyTint(XColor color, double? tint)
        {
            if (tint == null || Math.Abs(tint.Value) < double.Epsilon)
            {
                return color;
            }

            double tintValue = Math.Max(-1d, Math.Min(1d, tint.Value));
            int Transform(int channel)
            {
                if (tintValue < 0)
                {
                    return (int)Math.Round(channel * (1d + tintValue), MidpointRounding.AwayFromZero);
                }

                return (int)Math.Round(channel + ((255 - channel) * tintValue), MidpointRounding.AwayFromZero);
            }

            return XColor.FromArgb((int)color.A, Transform((int)color.R), Transform((int)color.G), Transform((int)color.B));
        }

        private static readonly string[] IndexedPalette =
        [
            "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
            "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
            "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
            "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
            "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
            "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
            "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
            "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333"
        ];
    }

    private readonly record struct CellRenderStyle(
        XColor? FillColor,
        BorderEdgeStyle LeftBorder,
        BorderEdgeStyle TopBorder,
        BorderEdgeStyle RightBorder,
        BorderEdgeStyle BottomBorder,
        HorizontalAlignmentValues? HorizontalAlignment,
        VerticalAlignmentValues? VerticalAlignment,
        bool WrapText,
        string FontName,
        double FontSize,
        bool Bold,
        bool Italic,
        XColor TextColor);

    private readonly record struct BorderEdgeStyle(bool IsVisible, XColor Color, double Width, XDashStyle DashStyle)
    {
        public static BorderEdgeStyle None => new(false, XColors.Transparent, 0d, XDashStyle.Solid);
    }
}
