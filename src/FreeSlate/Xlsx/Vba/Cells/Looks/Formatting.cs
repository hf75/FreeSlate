using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

using CellBorder = Styles.CellBorder;

/// <summary>
/// A look whose properties are asked for one by one, whatever it is the look of: a cell's format or a font says everything, a rule, a pattern of Find and an
/// element of a table style only what they set. What is not said is null.
/// </summary>
readonly struct Formatting
{
    readonly CellFormat? format;
    readonly CellFont? font;
    readonly FormatChange? change;

    public Formatting(CellFormat format) => (this.format, font) = (format, format.Font);

    /// <summary>A piece of a text, which has a font and nothing else.</summary>
    public Formatting(CellFont font) => this.font = font;

    /// <summary>A cell with a piece of its text, which has a font of its own.</summary>
    public Formatting(CellFormat format, CellFont font) => (this.format, this.font) = (format, font);

    public Formatting(FormatChange change) => this.change = change;

    /// <summary>A format with a change that was not made yet: one of Excel's own styles the workbook does not have.</summary>
    public Formatting(CellFormat format, FormatChange over) : this(new CellFormat(format.Styles)
    {
        NumberFormatId = format.NumberFormatId, NamedFormatIndex = format.NamedFormatIndex, Fill = over.Fill ?? format.Fill, Border = over.Border ?? format.Border, Alignment = format.Alignment,
        Protection = format.Protection, Font = format.Styles.WithChange(format.Font, over),
    })
    {
    }

    /// <summary>All of a look as a change that makes it.</summary>
    public FormatChange AsChange() => change ?? new FormatChange
    {
        NumberFormat = NumberFormat, FontName = FontName, FontScheme = Scheme is FontScheme.None ? null : Scheme, FontSize = FontSize, Bold = Bold, Italic = Italic, Strike = Strike, Underline = Underline,
        VerticalAlign = VerticalAlign, FontOutline = Outline, FontShadow = Shadow, FontColor = FontColor, Fill = Fill, Border = Border, Horizontal = Horizontal, Vertical = Vertical, WrapText = WrapText,
        ShrinkToFit = ShrinkToFit, Indent = Indent, TextRotation = Rotation, ReadingOrder = ReadingOrder, JustifyLastLine = JustifyLastLine, Locked = Locked, FormulaHidden = FormulaHidden,
    };

    public string? FontName => font?.Name ?? change?.FontName;
    public double? FontSize => font?.Size ?? change?.FontSize;
    public bool? Bold => font?.Bold ?? change?.Bold;
    public bool? Italic => font?.Italic ?? change?.Italic;
    public bool? Strike => font?.Strike ?? change?.Strike;
    public bool? Outline => font?.Outline ?? change?.FontOutline;
    public bool? Shadow => font?.Shadow ?? change?.FontShadow;
    public UnderlineStyle? Underline => font?.Underline ?? change?.Underline;
    public FontVerticalAlign? VerticalAlign => font?.VerticalAlign ?? change?.VerticalAlign;
    public FontScheme? Scheme => font?.Scheme ?? change?.FontScheme;

    /// <summary>The text's color; the automatic one where a font names none.</summary>
    public StyleColor? FontColor => font != null ? font.Color ?? StyleColor.Automatic : change?.FontColor;

    public CellFill? Fill => format?.Fill ?? change?.Fill;
    public CellBorder? Border => format?.Border ?? change?.Border;

    public HorizontalAlignment? Horizontal => format?.Alignment.Horizontal ?? change?.Horizontal;
    public VerticalAlignment? Vertical => format?.Alignment.Vertical ?? change?.Vertical;
    public bool? WrapText => format?.Alignment.WrapText ?? change?.WrapText;
    public bool? ShrinkToFit => format?.Alignment.ShrinkToFit ?? change?.ShrinkToFit;
    public int? Indent => format?.Alignment.Indent ?? change?.Indent;

    /// <summary>The text's rotation from -90 to 90 degrees, or 255.</summary>
    public int? Rotation => format?.Alignment.TextRotation is { } turn ? turn is > 90 and <= 180 ? 90 - turn : turn : change?.TextRotation;

    public int? ReadingOrder => format?.Alignment.ReadingOrder ?? change?.ReadingOrder;
    public bool? JustifyLastLine => format?.Alignment.JustifyLastLine ?? change?.JustifyLastLine;
    public bool? Locked => format?.Protection.Locked ?? change?.Locked;
    public bool? FormulaHidden => format?.Protection.Hidden ?? change?.FormulaHidden;

    /// <summary>The number format's code as files write it.</summary>
    public string? NumberFormat => format?.NumberFormatCode ?? change?.NumberFormat;

    /// <summary>The place of the named style it is built on.</summary>
    public int? NamedStyle => format?.NamedFormatIndex;
}
