using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

using CellBorder = Styles.CellBorder;

/// <summary>The sides of a cell that lie on the outline of what a format is given for; the others lie inside it.</summary>
[Flags]
enum Sides : byte { None = 0, Left = 1, Right = 2, Top = 4, Bottom = 8, All = 15 }

/// <summary>
/// What differential formats together make of a cell: each property comes from the first format taken that sets it. A
/// differential format's solid fill is its background color, a fill without a pattern is solid; its font's face and size
/// show too, though Excel offers neither (f-dxf's D1, D2).
/// </summary>
sealed class FormatOverlay
{
    bool? bold, italic, strike;
    UnderlineStyle? underline;
    StyleColor? color;
    string? name;
    double? size;
    BorderEdge? left, right, top, bottom;
    byte leftBy, rightBy, topBy, bottomBy;

    /// <summary>The formats made of cells' own so far: a table has few that differ.</summary>
    readonly Dictionary<CellFormat, CellFormat> under = new(ReferenceEqualityComparer.Instance);

    /// <summary>The fill; a color scale sets its own.</summary>
    public CellFill? Fill;

    /// <summary>
    /// Takes what a format sets that none before it did; its lines inside for the sides inside its range.
    /// <paramref name="strength"/> is what <see cref="Strength"/> says of the lines it gives.
    /// </summary>
    public void Take(DifferentialFormat format, Sides outline = Sides.All, byte strength = 0)
    {
        bold ??= format.Bold;
        italic ??= format.Italic;
        strike ??= format.Strike;
        underline ??= format.Underline;
        color ??= format.FontColor;
        name ??= format.FontName;
        size ??= format.FontSize;
        Fill ??= Solid(format.Fill);
        if (format.Border is { } border)
        {
            Line(ref left, ref leftBy, (outline & Sides.Left) != 0 ? border.Left : border.Vertical);
            Line(ref right, ref rightBy, (outline & Sides.Right) != 0 ? border.Right : border.Vertical);
            Line(ref top, ref topBy, (outline & Sides.Top) != 0 ? border.Top : border.Horizontal);
            Line(ref bottom, ref bottomBy, (outline & Sides.Bottom) != 0 ? border.Bottom : border.Horizontal);
        }

        void Line(ref BorderEdge? line, ref byte by, BorderEdge edge)
        {
            if (line == null && edge.Style != BorderStyle.None)
                (line, by) = (edge, strength);
        }
    }

    /// <summary>The strength of the format that gives a side its line.</summary>
    public byte Strength(Sides side) => side switch { Sides.Left => leftBy, Sides.Right => rightBy, Sides.Top => topBy, _ => bottomBy };

    /// <summary>A differential format's fill as a cell's: its solid fill (or one without a pattern) in the background color.</summary>
    internal static CellFill? Solid(CellFill? fill)
    {
        if (fill == null || fill.Gradient != null)
            return fill;
        if (fill.Pattern is FillPattern.None or FillPattern.Solid)
            return fill.Background is { } ground ? new CellFill { Pattern = FillPattern.Solid, Foreground = ground } : null;
        return fill;
    }

    /// <summary>A cell's format with the overlay's properties over its own: what conditional formats do.</summary>
    public CellFormat Over(CellFormat cell)
    {
        var (font, border) = (cell.Font, cell.Border);
        return With(cell, font with
        {
            Name = name ?? font.Name,
            Size = size ?? font.Size,
            Bold = bold ?? font.Bold,
            Italic = italic ?? font.Italic,
            Strike = strike ?? font.Strike,
            Underline = underline ?? font.Underline,
            Scheme = name != null ? FontScheme.None : font.Scheme,
            Color = color ?? font.Color,
        }, Fill ?? cell.Fill, border with { Left = left ?? border.Left, Right = right ?? border.Right, Top = top ?? border.Top, Bottom = bottom ?? border.Bottom });
    }

    /// <summary>
    /// A cell's format with all that the style of a condition names over its own, as files of other programs mean it: also the
    /// alignment, and that there is no fill or no line (measured with LibreOffice 26.8).
    /// </summary>
    /// <param name="color">The fill a color scale gives, which goes before the style's.</param>
    public static CellFormat Laid(CellFormat cell, DifferentialFormat? look, CellFill? color)
    {
        if (look == null)
            return color == null ? cell : With(cell, cell.Font, color, cell.Border);
        var overlay = new FormatOverlay();
        overlay.Take(look);
        var made = overlay.Over(cell);
        var (border, rest, own) = (cell.Border, look.Rest, cell.Alignment);
        if (look.Border is { } lines)
        {
            BorderEdge Side(BorderSides side, BorderEdge line, BorderEdge before) => (look.Lines & side) != 0 ? line : before;
            border = border with
            {
                Left = Side(BorderSides.Left, lines.Left, border.Left), Right = Side(BorderSides.Right, lines.Right, border.Right),
                Top = Side(BorderSides.Top, lines.Top, border.Top), Bottom = Side(BorderSides.Bottom, lines.Bottom, border.Bottom),
            };
            if ((look.Lines & BorderSides.DiagonalUp) != 0)
                border = border with { Diagonal = lines.Diagonal, DiagonalUp = lines.DiagonalUp, DiagonalDown = lines.DiagonalDown };
        }
        return With(cell, made.Font, color ?? (Solid(look.Fill) == null && look.Fill is { Pattern: FillPattern.None, Gradient: null } ? CellFill.None : made.Fill), border, own with
        {
            Horizontal = rest.Horizontal ?? own.Horizontal, Vertical = rest.Vertical ?? own.Vertical, WrapText = rest.WrapText ?? own.WrapText, ShrinkToFit = rest.ShrinkToFit ?? own.ShrinkToFit,
            Indent = rest.Indent ?? own.Indent, TextRotation = rest.TextRotation is { } turned ? turned < 0 ? 90 - turned : turned : own.TextRotation, ReadingOrder = rest.ReadingOrder ?? own.ReadingOrder,
        });
    }

    /// <summary>
    /// A cell's format with the overlay's properties under its own: what table styles do. What counts as the cell's own
    /// was measured against Excel 16: bold, italic, underlined and struck out where the cell is, never that it is not;
    /// its face and size where they are not the default font's; its fill unless it has the first of the workbook, which is
    /// none; its lines side by side; and its color, unless that is the theme's text color and that of the named style the
    /// format is built on too. The workbook's default format has nothing of its own.
    /// </summary>
    public CellFormat Under(CellFormat cell)
    {
        if (!under.TryGetValue(cell, out var made))
            under.Add(cell, made = Beneath(cell));
        return made;
    }

    CellFormat Beneath(CellFormat cell)
    {
        var (font, border, styles) = (cell.Font, cell.Border, cell.Styles);
        var plain = ReferenceEquals(cell, styles.CellFormat(0));
        var usual = styles.DefaultFont;
        var ownColor = !plain && (!IsText(font.Color) || cell.NamedFormatIndex > 0 && cell.NamedFormatIndex < styles.NamedFormats.Count && !IsText(styles.NamedFormats[cell.NamedFormatIndex].Font.Color));
        var ownName = font.Name != usual.Name;
        return With(cell, font with
        {
            Name = ownName ? font.Name : name ?? font.Name,
            Size = font.Size != usual.Size ? font.Size : size ?? font.Size,
            Bold = !plain && font.Bold || (bold ?? font.Bold),
            Italic = !plain && font.Italic || (italic ?? font.Italic),
            Strike = !plain && font.Strike || (strike ?? font.Strike),
            Underline = !plain && font.Underline != UnderlineStyle.None ? font.Underline : underline ?? font.Underline,
            Scheme = name != null && !ownName ? FontScheme.None : font.Scheme,
            Color = ownColor ? font.Color : color ?? font.Color,
        }, cell.FillId != 0 ? cell.Fill : Fill ?? cell.Fill, border with { Left = Own(border.Left, left), Right = Own(border.Right, right), Top = Own(border.Top, top), Bottom = Own(border.Bottom, bottom) });

        // Files that name no color for their default font name none for the text's (measured).
        bool IsText(StyleColor? color) => color is { Kind: ColorKind.Theme, Value: 1, Tint: 0 } || color == null && usual.Color == null;

        static BorderEdge Own(BorderEdge own, BorderEdge? other) => own.Style != BorderStyle.None ? own : other ?? own;
    }

    static CellFormat With(CellFormat cell, CellFont font, CellFill fill, CellBorder border, CellAlignment? alignment = null) => new(cell.Styles)
    {
        NumberFormatId = cell.NumberFormatId,
        Font = font,
        Fill = fill,
        Border = border,
        Alignment = alignment ?? cell.Alignment,
        Protection = cell.Protection,
        NamedFormatIndex = cell.NamedFormatIndex,
        QuotePrefix = cell.QuotePrefix,
        PivotButton = cell.PivotButton,
        ApplyNumberFormat = cell.ApplyNumberFormat,
        ApplyFont = cell.ApplyFont,
        ApplyFill = cell.ApplyFill,
        ApplyBorder = cell.ApplyBorder,
        ApplyAlignment = cell.ApplyAlignment,
        ApplyProtection = cell.ApplyProtection,
    };
}
