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
/// size in printer pixels) and 8 pixels, and where the ascent is higher than the font's size as much more again: so for
/// the eight fonts and fourteen sizes measured. The default row of the screen follows <see cref="ScreenLine"/>.</item>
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

    /// <summary>What the default font takes below its baseline on the screen, with the line there and the 2 pixels it keeps, and on the printer, with the 8 pixels of a row beside its font.</summary>
    readonly int screenBelow, printerBelow;

    public PrintMetrics(Workbook book)
    {
        this.book = book;
        var font = book.Styles.DefaultFont;
        FontName = FamilyOf(font, book.Styles);
        var measurer = book.TextMeasurer;
        ScreenDigit = Math.Max(1, measurer.Font(font.Name, font.Family, font.Size, font.Bold, font.Italic).DigitWidth);
        PrinterDigit = Math.Max(1, measurer.Font(FontName, font.Family, PrinterSize(font.Size) * 0.75, font.Bold, font.Italic).DigitWidth);
        var data = Font(FontName, font.Family, font.Bold, font.Italic).Data;
        PrinterRow = PrinterLine(data, PrinterSize(font.Size));
        var (above, below) = ScreenLine(data, TextMeasurer.PixelsPerEm(font.Size));
        ScreenRow = above + below;
        var (ascent, descent, _) = Vertical(data, PrinterSize(font.Size));
        (screenBelow, printerBelow) = (below + 3, descent + 8 + Math.Max(0, ascent - PrinterSize(font.Size)));
    }

    /// <summary>
    /// How far above its bottom a row has the baseline its texts share on the printer at 100 percent, of how far its cells
    /// reach below it on the screen (see <see cref="ScreenLine(FontData, int)"/>): 4 pixels for the line there, and those
    /// pixels of the screen and 2 more, grown as what the default font takes below its baseline: 30 pixels for Calibri at
    /// 11 points, 37 where Segoe UI of that size stands in the row. So measured for each of 17 default fonts with 17 others.
    /// </summary>
    public int Baseline(int below) => 4 + (2 * (below + 2) * printerBelow + screenBelow) / (2 * screenBelow);

    /// <summary>The baseline of a row whose cells have the default font, as the headings have it too (c-linescale).</summary>
    public int DefaultBaseline => Baseline(screenBelow - 3);

    /// <summary>
    /// A distance of a baseline from the bottom of its row where a sheet prints smaller or larger: with 4 pixels more it is
    /// scaled, and then has them less: 30 pixels are 13 at 50 percent and 51 at 163 (p-scale50, p-scale163, c-linescale).
    /// </summary>
    public static int ScaledBaseline(int gap, double percent) => Scaled(gap + 4, percent) - 4;

    /// <summary>A font's size in whole printer pixels.</summary>
    public static int PrinterSize(double points) => Math.Max(1, (int)Math.Round(points * Paper.Dpi / 72, MidpointRounding.AwayFromZero));

    /// <summary>
    /// The family Excel draws a font in: a theme's font is the theme's, and the theme Excel takes for a workbook without
    /// one has Aptos Narrow for body text and Aptos Display for headings.
    /// </summary>
    public static string FamilyOf(CellFont font, Stylesheet styles) => font.Scheme switch
    {
        FontScheme.Minor => styles.MinorFont ?? "Aptos Narrow",
        FontScheme.Major => styles.MajorFont ?? "Aptos Display",
        _ => font.Name,
    };

    /// <summary>The height of a default row of a font on the printer at a size in printer pixels.</summary>
    public static int PrinterLine(FontData data, int pixels)
    {
        var (ascent, descent, leading) = Vertical(data, pixels);
        return ascent + descent + leading + 8 + Math.Max(0, ascent - pixels);
    }

    /// <summary>
    /// How far a line of a font on the screen reaches above the baseline the texts of a row share and below it: a row is as
    /// high as the furthest of both among its cells, and a row of one font as high as their sum. Above stands the font's
    /// size, or its ascent where that is higher, and 3 pixels; below its descent less 2 pixels, and as much more as the
    /// ascent is higher than the size; both take a pixel more for a leading of 3 pixels and more. Measured with 20 fonts
    /// at 20 sizes from 8 to 72 points: 398 of the 400 rows are as Excel fits them.
    /// </summary>
    public static (int Above, int Below) ScreenLine(FontData data, int pixels)
    {
        // Below 8 points Excel draws every font with Windows' small bitmap font: rows of 11 and 12 pixels at 6 and 7 points.
        if (pixels < 11)
            return (pixels + 3, 0);
        var (ascent, descent, leading) = Vertical(data, pixels);
        var (rise, spread) = (Math.Max(0, ascent - pixels), leading >= 3 ? 1 : 0);
        return (Math.Max(pixels, ascent) + 3 + spread, descent - 2 + rise + spread);
    }

    /// <summary>
    /// <see cref="ScreenLine(FontData, int)"/> of a cell's font: raised letters have two thirds of the size and stand half of
    /// it higher, lowered ones a fifth of it lower, which counts above as well as below; accounting underlines take three
    /// times their thickness below (measured with the same fonts and sizes: nine of ten as Excel, the others by a pixel).
    /// </summary>
    public static (int Above, int Below) ScreenLine(FontData data, CellFont font)
    {
        var pixels = TextMeasurer.PixelsPerEm(font.Size);
        var (above, below) = ScreenLine(data, pixels);
        if (font.VerticalAlign != FontVerticalAlign.Baseline)
        {
            var (whole, small) = (Vertical(data, pixels), Vertical(data, (int)Math.Round(pixels * 2 / 3.0, MidpointRounding.AwayFromZero)));
            if (font.VerticalAlign == FontVerticalAlign.Superscript)
                above += Math.Max(0, pixels / 2 + small.Ascent - whole.Ascent);
            else
            {
                var lower = Math.Max(0, pixels / 5 + small.Descent - whole.Descent - Math.Max(0, whole.Ascent - pixels));
                (above, below) = (above + lower, below + lower);
            }
        }
        below += font.Underline switch
        {
            UnderlineStyle.SingleAccounting => 3 * Math.Max(1, (int)Math.Round(data.UnderlineThickness * pixels, MidpointRounding.AwayFromZero)),
            UnderlineStyle.DoubleAccounting => 3 * Math.Max(1, (int)Math.Round(pixels / 16.0 - 0.2, MidpointRounding.AwayFromZero)),
            _ => 0,
        };
        return (above, below);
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

    /// <summary>The default row's height on the printer at 100 percent of a font at a size in points.</summary>
    public static int RowOf(string family, double points, bool bold, bool italic) => PrinterLine(Font(family, 0, bold, italic).Data, PrinterSize(points));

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

    /// <summary>The height of so many screen pixels on the printer at 100 percent, as rows map them (header pictures: 107 pixels are 647, n-heads).</summary>
    public int High(int pixels) => (int)Math.Round((double)pixels * PrinterRow / ScreenRow, MidpointRounding.AwayFromZero);

    /// <summary>A column's width on the printer at 100 percent, from its width in screen pixels.</summary>
    public int Column(int pixels) => pixels <= 0 ? 0 : (int)Math.Round((double)pixels * PrinterDigit / ScreenDigit, MidpointRounding.AwayFromZero);

    /// <summary>Printer pixels at 100 percent scaled to a percentage, rounded.</summary>
    public static int Scaled(int pixels, double percent) => percent == 100 ? pixels : (int)Math.Round(pixels * percent / 100.0, MidpointRounding.AwayFromZero);

    /// <summary>The widths of a font's characters on the printer at a size in printer pixels.</summary>
    public FontWidths Widths(string family, int kind, int pixels, bool bold, bool italic) =>
        book.TextMeasurer.Font(family, kind, pixels * 0.75, bold, italic);
}
