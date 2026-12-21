using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// How Excel takes a sheet from the screen to the printer (measured with Excel 16 printing to PDF at 600 pixels per inch,
/// tests/corpus/xlsx/print/m-* and s-*, and a workbook for each font and size listed): a sheet's rows and columns are
/// kept in pixels of the screen and grow by what the workbook's default font (the Normal style's) is on the printer
/// against the screen.
/// <list type="bullet">
/// <item>A column grows by the font's widest digit on the printer against the screen, rounded to a pixel: 64 pixels of
/// Calibri or Aptos Narrow at 11 points (7 pixels a digit, 47 at 600 dpi) print 430 pixels wide.</item>
/// <item>A row grows by the default row's height on the printer against the screen: Calibri's 20 pixels print 121,
/// Aptos Narrow's 127, Arial's 17 at 10 points 103. Rows are kept in quarters of a pixel; a row of q quarters prints
/// (q × printer row / screen row) quarters rounded, of which the whole pixels count (a row of 14 pixels of Aptos
/// Narrow prints 89 pixels, 88.9 by the ratio, one of 11 pixels 69, 69.85 by the ratio).</item>
/// <item>The default row on the printer is the font's height there (GDI's ascent, descent and external leading at the
/// size in printer pixels) and 8 pixels, for Calibri, Arial, Times New Roman, Cambria and Courier New at every size
/// measured; Aptos Narrow, Verdana and Segoe UI print taller rows, by a rule not found: their heights are listed. The
/// default row of the screen is listed for the fonts measured, else taken from the file, else the font's height there
/// and 2 pixels.</item>
/// <item>A text prints in its size in whole printer pixels (11 points in 92, so 11.04 points), its characters as wide as
/// the printer's font makes them.</item>
/// <item>A scale other than 100 percent scales the pixels of rows, columns and fonts at 100 percent, each rounded.</item>
/// </list>
/// </summary>
sealed class PrintMetrics
{
    /// <summary>The default row's height on the screen and on the printer, in pixels.</summary>
    public int ScreenRow { get; }

    public int PrinterRow { get; }

    /// <summary>The widest digit of the default font on the screen and on the printer, in pixels.</summary>
    public int ScreenDigit { get; }

    public int PrinterDigit { get; }

    /// <summary>The name of the font Excel prints the default font in (a theme's font named by the theme).</summary>
    public string FontName { get; }

    readonly Workbook book;

    public PrintMetrics(Workbook book, double? fileRowHeight)
    {
        this.book = book;
        var font = book.Styles.DefaultFont;
        FontName = FamilyOf(font, book.Styles);
        var measurer = book.TextMeasurer;
        ScreenDigit = Math.Max(1, measurer.Font(font.Name, font.Family, font.Size, font.Bold, font.Italic).DigitWidth);
        PrinterDigit = Math.Max(1, measurer.Font(FontName, font.Family, PrinterSize(font.Size) * 0.75, font.Bold, font.Italic).DigitWidth);
        var listed = Listed(FontName, font.Size);
        if (listed is var (screen, printer))
            (ScreenRow, PrinterRow) = (screen, printer);
        else
        {
            var data = Font(FontName, font.Family, font.Bold, font.Italic).Data;
            PrinterRow = Height(data, PrinterSize(font.Size)) + 8;
            ScreenRow = fileRowHeight is > 0 and < 410 ? (int)Math.Round(fileRowHeight.Value * 4 / 3, MidpointRounding.AwayFromZero)
                : Height(data, TextMeasurer.PixelsPerEm(font.Size)) + 2;
        }
    }

    /// <summary>A font's size in whole printer pixels.</summary>
    public static int PrinterSize(double points) => Math.Max(1, (int)Math.Round(points * Paper.Dpi / 72, MidpointRounding.AwayFromZero));

    /// <summary>
    /// The family Excel draws a font in: a theme's font is the theme's, and the theme Excel takes for a workbook without
    /// one has Aptos Narrow for body text and Aptos Display for headings.
    /// </summary>
    public static string FamilyOf(CellFont font, Stylesheet styles) => font.Scheme switch
    {
        FontScheme.Minor when styles.MinorFont == null => "Aptos Narrow",
        FontScheme.Major when styles.MajorFont == null => "Aptos Display",
        _ => font.Name,
    };

    /// <summary>GDI's height of a font at a size in pixels: its ascent and descent and its external leading.</summary>
    internal static int Height(FontData data, int pixels)
    {
        var (ascent, descent, leading) = Vertical(data, pixels);
        return ascent + descent + leading;
    }

    /// <summary>
    /// A font's ascent, descent and external leading at a size in pixels as GDI gives them: the ascent and descent of its
    /// Windows metrics, the leading what the line gap of its horizontal header adds to them.
    /// </summary>
    public static (int Ascent, int Descent, int Leading) Vertical(FontData data, int pixels)
    {
        var (ascent, descent) = data.GdiMetrics(pixels);
        var hhea = data.Hhea;
        var leading = Math.Max(0, hhea.LineGap - (data.WinAscent + data.WinDescent - (hhea.Ascender + hhea.Descender)));
        return (ascent, descent, (int)Math.Round(leading * pixels, MidpointRounding.AwayFromZero));
    }

    /// <summary>
    /// The default row's height at 100 percent of a font at a size in points: as measured where the font is listed,
    /// else its height on the printer and 8 pixels.
    /// </summary>
    public int RowOf(string family, double points, bool bold, bool italic)
    {
        if (Listed(family, points) is var (_, printer))
            return printer;
        return Height(Font(family, 0, bold, italic).Data, PrinterSize(points)) + 8;
    }

    /// <summary>
    /// The font Excel prints a family in: the family, or a font with its widths, else the one Windows gives Excel in its
    /// place, Arial, or Courier New for a font whose characters are all of one width (kind 3), as Excel measures them
    /// (see TextMeasurer): LibreOffice's Liberation Sans prints in Arial (chart2-xlsx/testSecondaryAxis).
    /// </summary>
    public static ResolvedFont Font(string family, int kind, bool bold, bool italic) =>
        FontResolver.Default.TryResolveFamily(family, bold, italic) ?? FontResolver.Default.Resolve(kind == 3 ? "Courier New" : "Arial", bold, italic);

    /// <summary>A row's height on the printer at 100 percent, from its height in points (NaN for the default row).</summary>
    public int Row(double points)
    {
        if (double.IsNaN(points))
            return PrinterRow;
        if (points <= 0)
            return 0;
        // Quarters of a screen pixel, scaled and rounded; whole pixels of them.
        var quarters = Math.Round(points * 4 / 3 * 4, MidpointRounding.AwayFromZero);
        var printed = Math.Round(quarters * PrinterRow / ScreenRow, MidpointRounding.AwayFromZero);
        return (int)Math.Floor(printed / 4);
    }

    /// <summary>A column's width on the printer at 100 percent, from its width in screen pixels.</summary>
    public int Column(int pixels) => pixels <= 0 ? 0 : (int)Math.Round((double)pixels * PrinterDigit / ScreenDigit, MidpointRounding.AwayFromZero);

    /// <summary>Printer pixels at 100 percent scaled to a percentage, rounded.</summary>
    public static int Scaled(int pixels, int percent) => percent == 100 ? pixels : (int)Math.Round(pixels * percent / 100.0, MidpointRounding.AwayFromZero);

    /// <summary>
    /// The default rows of the screen and the printer of fonts measured with Excel 16, by size: 6, 7, 8, 9, 10, 11, 12,
    /// 14, 16, 18, 20, 24, 28 and 36 points.
    /// </summary>
    static (int Screen, int Printer)? Listed(string family, double size)
    {
        var at = Array.IndexOf(Sizes, size);
        if (at < 0)
            return null;
        int[]? screen, printer;
        switch (family.ToLowerInvariant())
        {
            case "calibri":
                screen = [11, 12, 15, 16, 17, 20, 21, 25, 28, 31, 35, 42, 48, 62];
                printer = [69, 79, 90, 99, 109, 121, 130, 150, 171, 191, 212, 252, 293, 375];
                break;
            case "aptos narrow":
                screen = [11, 12, 15, 16, 18, 20, 21, 25, 28, 32, 35, 42, 48, 62];
                printer = [72, 84, 95, 106, 116, 127, 137, 159, 180, 201, 225, 267, 309, 396];
                break;
            case "arial":
                screen = [11, 12, 15, 16, 17, 19, 20, 24, 27, 31, 34, 40, 46, 59];
                printer = [67, 76, 85, 93, 103, 114, 123, 143, 161, 181, 200, 238, 275, 354];
                break;
            case "times new roman":
                screen = [11, 12, 15, 16, 17, 20, 21, 25, 27, 31, 35, 41, 47, 61];
                printer = [67, 77, 87, 96, 106, 116, 126, 145, 165, 184, 203, 241, 280, 353];
                break;
            case "segoe ui":
                screen = [11, 12, 14, 16, 19, 22, 23, 27, 34, 35, 41, 50, 54, 70];
                printer = [79, 89, 102, 114, 124, 138, 148, 171, 192, 218, 241, 287, 334, 431];
                break;
            case "verdana":
                screen = [11, 12, 14, 15, 17, 19, 20, 24, 26, 30, 33, 39, 47, 61];
                printer = [68, 80, 88, 100, 108, 122, 129, 150, 169, 189, 210, 249, 289, 375];
                break;
            case "cambria":
                screen = [11, 12, 14, 16, 17, 19, 21, 24, 27, 30, 34, 40, 46, 60];
                printer = [67, 76, 87, 96, 105, 115, 125, 145, 164, 184, 204, 242, 281, 360];
                break;
            case "courier new":
                screen = [11, 12, 15, 16, 18, 20, 21, 25, 28, 32, 35, 42, 48, 62];
                printer = [61, 70, 79, 88, 96, 107, 115, 133, 151, 167, 187, 223, 259, 348];
                break;
            default:
                return null;
        }
        return (screen[at], printer[at]);
    }

    static readonly double[] Sizes = [6, 7, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

    /// <summary>The widths of a font's characters on the printer at a size in printer pixels.</summary>
    public FontWidths Widths(string family, int kind, int pixels, bool bold, bool italic) =>
        book.TextMeasurer.Font(family, kind, pixels * 0.75, bold, italic);
}
