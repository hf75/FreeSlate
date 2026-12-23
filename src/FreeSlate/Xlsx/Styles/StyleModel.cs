using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Styles;

/// <summary>How a color of a cell format is given.</summary>
public enum ColorKind : byte
{
    /// <summary>The color the system has for the place: black text, no fill.</summary>
    Automatic,
    /// <summary>A number of the workbook's palette of 64 colors.</summary>
    Indexed,
    /// <summary>One of the twelve colors of the workbook's theme, lightened or darkened by a tint.</summary>
    Theme,
    /// <summary>Red, green and blue.</summary>
    Rgb,
}

/// <summary>
/// A color as a cell format names it: by red, green and blue, by its number in the workbook's palette, or as a color of
/// the theme with a tint. <see cref="Stylesheet.Resolve"/> gives the red, green and blue it stands for.
/// </summary>
public readonly record struct StyleColor(ColorKind Kind, uint Value, double Tint = 0)
{
    /// <summary>The color as alpha, red, green and blue (0xAARRGGBB) of a color given that way.</summary>
    public uint Argb => Kind == ColorKind.Rgb ? Value : 0;

    /// <summary>The number of a palette or theme color.</summary>
    public int Index => Kind is ColorKind.Indexed or ColorKind.Theme ? (int)Value : -1;

    /// <summary>The color the system has for the place: black text, no fill.</summary>
    public static StyleColor Automatic => default;

    /// <summary>A color by its red, green and blue (0xRRGGBB).</summary>
    public static StyleColor FromRgb(uint rgb) => new(ColorKind.Rgb, 0xFF000000 | rgb & 0xFFFFFF);

    /// <summary>
    /// A color of the theme by its number (0 light 1, 1 dark 1, 2 light 2, 3 dark 2, 4 to 9 the accents, 10 hyperlink, 11
    /// followed hyperlink), made lighter by a tint up to 1 or darker by one down to -1. The tint is kept in the steps
    /// Excel keeps it in (measured: 0.4 as 13106/32767).
    /// </summary>
    public static StyleColor FromTheme(int index, double tint = 0)
    {
        if (index is < 0 or > 11)
            throw new ArgumentOutOfRangeException(nameof(index), index, "A theme has twelve colors, counted from zero.");
        if (!(tint >= -1 && tint <= 1))
            throw new ArgumentOutOfRangeException(nameof(tint), tint, "A tint lies between -1 and 1.");
        return new StyleColor(ColorKind.Theme, (uint)index, Math.Truncate(tint * 32767) / 32767);
    }

    /// <summary>A color of the workbook's palette by its number.</summary>
    public static StyleColor FromPalette(int index) => new(ColorKind.Indexed, (uint)Math.Clamp(index, 0, 65));
}

public enum UnderlineStyle : byte
{
    None,
    Single,
    Double,
    /// <summary>A line under the whole cell's width, as bookkeeping draws it.</summary>
    SingleAccounting,
    DoubleAccounting,
}

public enum FontVerticalAlign : byte
{
    Baseline,
    Superscript,
    Subscript,
}

/// <summary>Whether a font is the theme's font for headings or for body text: it changes with the theme.</summary>
public enum FontScheme : byte
{
    None,
    Major,
    Minor,
}

/// <summary>A font of a cell format.</summary>
public sealed record CellFont
{
    public string Name { get; init; } = "Calibri";

    /// <summary>The size in points.</summary>
    public double Size { get; init; } = 11;

    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Strike { get; init; }
    public bool Outline { get; init; }
    public bool Shadow { get; init; }
    public bool Condense { get; init; }
    public bool Extend { get; init; }
    public UnderlineStyle Underline { get; init; }
    public FontVerticalAlign VerticalAlign { get; init; }
    public FontScheme Scheme { get; init; }

    /// <summary>The color; null where the font names none (the text is black, or what the system has for text).</summary>
    public StyleColor? Color { get; init; }

    /// <summary>The font's family as the file numbers it (1 roman, 2 swiss, 3 modern, 4 script, 5 decorative); 0 where it says nothing.</summary>
    public int Family { get; init; }

    /// <summary>The character set as Windows numbers it; -1 where the file says nothing.</summary>
    public int Charset { get; init; } = -1;
}

public enum FillPattern : byte
{
    None,
    Solid,
    MediumGray,
    DarkGray,
    LightGray,
    DarkHorizontal,
    DarkVertical,
    DarkDown,
    DarkUp,
    DarkGrid,
    DarkTrellis,
    LightHorizontal,
    LightVertical,
    LightDown,
    LightUp,
    LightGrid,
    LightTrellis,
    Gray125,
    Gray0625,
}

/// <summary>A color of a gradient and where it stands, from 0 to 1.</summary>
public readonly record struct GradientStop(double Position, StyleColor Color);

/// <summary>A fill that runs from color to color: along a line of an angle, or from a point outwards.</summary>
public sealed record GradientFill
{
    /// <summary>Whether the colors run from a point to the edges (path) and not along a line.</summary>
    public bool Path { get; init; }

    /// <summary>The line's angle in degrees, clockwise from left to right.</summary>
    public double Degree { get; init; }

    /// <summary>For a gradient from a point: the inner rectangle's edges as fractions of the cell.</summary>
    public double Left { get; init; }
    public double Right { get; init; }
    public double Top { get; init; }
    public double Bottom { get; init; }

    public IReadOnlyList<GradientStop> Stops { get; init; } = [];
}

/// <summary>A fill of a cell format: a pattern of two colors (a solid fill is the pattern's foreground color), or a gradient.</summary>
public sealed record CellFill
{
    public FillPattern Pattern { get; init; }

    /// <summary>The pattern's color; of a solid fill, the fill's.</summary>
    public StyleColor? Foreground { get; init; }

    public StyleColor? Background { get; init; }

    public GradientFill? Gradient { get; init; }

    /// <summary>No fill.</summary>
    public static CellFill None { get; } = new();

    /// <summary>A fill of one color.</summary>
    public static CellFill Solid(StyleColor color) => new() { Pattern = FillPattern.Solid, Foreground = color, Background = StyleColor.FromPalette(64) };

    /// <summary>A pattern in a color on a ground of another; null leaves either to the system (black on white).</summary>
    public static CellFill Patterned(FillPattern pattern, StyleColor? ink = null, StyleColor? ground = null) =>
        // A full pattern without a color has that of a window's ground, as Excel gives it.
        new() { Pattern = pattern, Foreground = ink ?? (pattern == FillPattern.Solid ? ground ?? StyleColor.FromPalette(65) : null), Background = ground };

    /// <summary>A fill that runs from color to color along a line of an angle in degrees, clockwise from left to right.</summary>
    public static CellFill Linear(double degree, params GradientStop[] stops) => new() { Gradient = new GradientFill { Degree = degree, Stops = stops } };

    /// <summary>A fill that runs from a rectangle within the cell, its edges given as fractions of the cell, outwards.</summary>
    public static CellFill FromInside(double left, double right, double top, double bottom, params GradientStop[] stops) =>
        new() { Gradient = new GradientFill { Path = true, Left = left, Right = right, Top = top, Bottom = bottom, Stops = stops } };
}

public enum BorderStyle : byte
{
    None,
    Thin,
    Medium,
    Dashed,
    Dotted,
    Thick,
    Double,
    Hair,
    MediumDashed,
    DashDot,
    MediumDashDot,
    DashDotDot,
    MediumDashDotDot,
    SlantDashDot,
}

/// <summary>One line of a border.</summary>
public readonly record struct BorderEdge(BorderStyle Style, StyleColor? Color);

/// <summary>The borders of a cell format: the four edges and the diagonals.</summary>
public sealed record CellBorder
{
    public BorderEdge Left { get; init; }
    public BorderEdge Right { get; init; }
    public BorderEdge Top { get; init; }
    public BorderEdge Bottom { get; init; }

    /// <summary>The line of the diagonals; <see cref="DiagonalUp"/> and <see cref="DiagonalDown"/> say which are drawn.</summary>
    public BorderEdge Diagonal { get; init; }

    /// <summary>The lines between the cells of a range, in formats of conditional formatting and tables.</summary>
    public BorderEdge Vertical { get; init; }
    public BorderEdge Horizontal { get; init; }

    public bool DiagonalUp { get; init; }
    public bool DiagonalDown { get; init; }
}

public enum HorizontalAlignment : byte
{
    /// <summary>Texts at the left, numbers at the right, logical values and errors in the middle.</summary>
    General,
    Left,
    Center,
    Right,
    /// <summary>The content repeated until the cell is full.</summary>
    Fill,
    Justify,
    /// <summary>Centered across the empty cells to the right.</summary>
    CenterContinuous,
    Distributed,
}

public enum VerticalAlignment : byte
{
    Top,
    Center,
    Bottom,
    Justify,
    Distributed,
}

/// <summary>How a cell format places the content in the cell.</summary>
public sealed record CellAlignment
{
    public HorizontalAlignment Horizontal { get; init; }
    public VerticalAlignment Vertical { get; init; } = VerticalAlignment.Bottom;
    public bool WrapText { get; init; }
    public bool ShrinkToFit { get; init; }

    /// <summary>The indent in steps of three blanks.</summary>
    public int Indent { get; init; }

    /// <summary>The text's rotation: 0 to 90 degrees counterclockwise, 91 to 180 for 1 to 90 degrees clockwise, 255 for letters one below the other.</summary>
    public int TextRotation { get; init; }

    /// <summary>The degrees a text is turned by, from 90 for one that rises to -90 for one that falls.</summary>
    internal int Degrees => TextRotation <= 90 ? TextRotation : 90 - TextRotation;

    /// <summary>The reading order: 0 by the content, 1 left to right, 2 right to left.</summary>
    public int ReadingOrder { get; init; }

    public bool JustifyLastLine { get; init; }

    internal static readonly CellAlignment Default = new();
}

/// <summary>What a cell format says for a protected sheet.</summary>
public sealed record CellProtection
{
    /// <summary>The cell cannot be changed once the sheet is protected; cells are locked unless their format says otherwise.</summary>
    public bool Locked { get; init; } = true;

    /// <summary>The cell's formula is not shown once the sheet is protected.</summary>
    public bool Hidden { get; init; }

    internal static readonly CellProtection Default = new();
}

/// <summary>
/// A cell format: the number format, font, fill, border, alignment and protection a cell is shown with. Cells name
/// their format by its place among the workbook's cell formats (see <see cref="Worksheet.StyleIndex"/>); a named
/// style's format is one too.
/// </summary>
public sealed class CellFormat
{
    internal CellFormat(Stylesheet styles) => Styles = styles;

    internal Stylesheet Styles { get; }

    /// <summary>The number of the number format: below 164 one of Excel's built-in formats, from 164 on one the workbook defines.</summary>
    public int NumberFormatId { get; init; }

    /// <summary>
    /// The number format's code in the notation of files: the workbook's own code for the number, or the code Excel
    /// reports for a built-in format ("m/d/yyyy" for the short date, however the user's country writes it).
    /// </summary>
    public string NumberFormatCode => Styles.Code(NumberFormatId);

    /// <summary>
    /// The number format as a culture's Excel shows it: the workbook's own, or what stands behind a built-in format
    /// number in the culture (the short date of a German Excel is dd.mm.yyyy).
    /// </summary>
    public NumberFormat NumberFormat(Culture culture) => Styles.Format(NumberFormatId, culture);

    /// <summary>The font; one of the theme's under the name the theme gives it now.</summary>
    public CellFont Font { get; internal set; } = new();
    public CellFill Fill { get; init; } = new();
    public CellBorder Border { get; init; } = new();
    public CellAlignment Alignment { get; init; } = CellAlignment.Default;
    public CellProtection Protection { get; init; } = CellProtection.Default;

    /// <summary>The place of the named style's format the format is built on, among <see cref="Stylesheet.NamedFormats"/>; -1 for a named style's own format.</summary>
    public int NamedFormatIndex { get; init; } = -1;

    /// <summary>The named style the format is built on ("Normal", "Heading 1"); null where the workbook names none for it.</summary>
    public NamedStyle? NamedStyle => NamedFormatIndex < 0 ? null : Styles.NamedStyles.FirstOrDefault(s => s.FormatIndex == NamedFormatIndex);

    /// <summary>A text typed with an apostrophe in front, which keeps it a text.</summary>
    public bool QuotePrefix { get; init; }

    /// <summary>The cell shows a pivot table's button.</summary>
    public bool PivotButton { get; init; }

    /// <summary>What the cell shows in place of a value's text: a check box.</summary>
    public CellControl Control { get; init; }

    /// <summary>Which parts the format sets itself and does not take from its named style when that changes; of a named style's format, which parts the style includes.</summary>
    public bool ApplyNumberFormat { get; init; }
    public bool ApplyFont { get; init; }
    public bool ApplyFill { get; init; }
    public bool ApplyBorder { get; init; }
    public bool ApplyAlignment { get; init; }
    public bool ApplyProtection { get; init; }

    /// <summary>The parts the format sets itself; of a named style's format, the parts the style includes.</summary>
    internal FormatParts Own => (ApplyNumberFormat ? FormatParts.Number : 0) | (ApplyFont ? FormatParts.Font : 0) | (ApplyFill ? FormatParts.Fill : 0) | (ApplyBorder ? FormatParts.Border : 0)
        | (ApplyAlignment ? FormatParts.Alignment : 0) | (ApplyProtection ? FormatParts.Protection : 0);

    internal int FontId, FillId, BorderId;
}

/// <summary>A named style: a name for a cell format ("Normal", "Currency", "Heading 1") that cell formats are built on.</summary>
public sealed class NamedStyle
{
    public string Name { get; init; } = "";

    /// <summary>The place of the style's format among <see cref="Stylesheet.NamedFormats"/>.</summary>
    public int FormatIndex { get; init; }

    /// <summary>The style's format; null where the workbook does not have it.</summary>
    public CellFormat? Format { get; init; }

    /// <summary>The number of one of Excel's own styles (0 Normal, 3 Comma, 4 Currency, 5 Percent); -1 for a style of the user's.</summary>
    public int BuiltinId { get; init; } = -1;

    /// <summary>The outline level of the row and column level styles.</summary>
    public int OutlineLevel { get; init; }

    public bool Hidden { get; init; }

    /// <summary>One of Excel's own styles that the user changed.</summary>
    public bool CustomBuiltin { get; init; }

    public override string ToString() => Name;
}

/// <summary>
/// A differential format: only what a conditional format, a table style or a filter changes about a cell's format; the
/// parts it does not set are null.
/// </summary>
public sealed class DifferentialFormat
{
    public CellFont? Font { get; init; }

    /// <summary>The number format's code where the format sets one.</summary>
    public string? NumberFormatCode { get; init; }

    public int NumberFormatId { get; init; } = -1;
    public CellFill? Fill { get; init; }
    public CellBorder? Border { get; init; }
    public CellAlignment? Alignment { get; init; }
    public CellProtection? Protection { get; init; }

    /// <summary>What the font sets: a differential format's font has only some of a font's properties.</summary>
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Strike { get; init; }
    public bool? Outline { get; init; }
    public bool? Shadow { get; init; }
    public bool? Condense { get; init; }
    public bool? Extend { get; init; }
    public UnderlineStyle? Underline { get; init; }
    public StyleColor? FontColor { get; init; }

    /// <summary>The face and the size the font names, where it names them (Excel prints them, though it offers neither).</summary>
    public string? FontName { get; init; }
    public double? FontSize { get; init; }

    /// <summary>What else the format names, for where it is laid over a cell's own for good: null, false or no side for what it leaves out.</summary>
    internal FontScheme? Scheme { get; init; }
    internal FontVerticalAlign? VerticalAlign { get; init; }
    internal bool NamesPattern { get; init; }

    /// <summary>The lines the border names: one named without a style takes the cell's away.</summary>
    internal BorderSides Lines { get; init; }

    /// <summary>Whether the lines are those of every cell, not those around a range of them.</summary>
    internal bool EachCell { get; init; }

    /// <summary>The parts of the alignment and the protection the format names.</summary>
    internal FormatChange Rest { get; init; } = Nothing;

    static readonly FormatChange Nothing = new();
}
