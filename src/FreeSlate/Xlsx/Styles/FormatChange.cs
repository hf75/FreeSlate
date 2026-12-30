namespace FreeSlate.Xlsx.Styles;

/// <summary>
/// What is to change about the formats of cells: each part given takes the place of the cells' own, each part left out
/// (null) stays as it is in every cell. The same words describe a named style and what a conditional format changes.
/// </summary>
public sealed record FormatChange
{
    /// <summary>The number format's code in the notation of files ("0.00", "#,##0", "yyyy-mm-dd").</summary>
    public string? NumberFormat { get; init; }

    /// <summary>The font's name; a font given by name does not change with the theme any more.</summary>
    public string? FontName { get; init; }

    /// <summary>The theme's font for headings or for body text in place of a font by its name.</summary>
    public FontScheme? FontScheme { get; init; }

    /// <summary>The size in points, from 1 to 409.</summary>
    public double? FontSize { get; init; }

    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Strike { get; init; }
    public UnderlineStyle? Underline { get; init; }
    public FontVerticalAlign? VerticalAlign { get; init; }

    /// <summary>
    /// Whether the letters are outlined or cast a shadow, are set closer or wider. Excel for Windows keeps these four for
    /// Excel for the Macintosh and shows none of them, on the screen as little as on paper.
    /// </summary>
    public bool? FontOutline { get; init; }

    /// <inheritdoc cref="FontOutline"/>
    public bool? FontShadow { get; init; }

    /// <inheritdoc cref="FontOutline"/>
    public bool? FontCondense { get; init; }

    /// <inheritdoc cref="FontOutline"/>
    public bool? FontExtend { get; init; }

    /// <summary>The text's color; <see cref="StyleColor.Automatic"/> takes a color away.</summary>
    public StyleColor? FontColor { get; init; }

    /// <summary>The fill; <see cref="CellFill.None"/> takes a fill away.</summary>
    public CellFill? Fill { get; init; }

    /// <summary>The borders of every cell alike. Lines around and between the cells of a range are <see cref="Worksheet.SetBorder(RangeRef, BorderSides, BorderStyle, StyleColor?)"/>'s.</summary>
    public CellBorder? Border { get; init; }

    public HorizontalAlignment? Horizontal { get; init; }
    public VerticalAlignment? Vertical { get; init; }
    public bool? WrapText { get; init; }
    public bool? ShrinkToFit { get; init; }

    /// <summary>The indent in steps, 0 to 250. As in Excel, a cell aligned neither left, right nor distributed becomes one aligned left by an indent.</summary>
    public int? Indent { get; init; }

    /// <summary>The text's rotation: -90 to 90 degrees counterclockwise, or 255 for letters one below the other.</summary>
    public int? TextRotation { get; init; }

    /// <summary>The reading order: 0 by the content, 1 left to right, 2 right to left.</summary>
    public int? ReadingOrder { get; init; }

    public bool? JustifyLastLine { get; init; }

    /// <summary>Whether the cells cannot be changed once their sheet is protected.</summary>
    public bool? Locked { get; init; }

    /// <summary>Whether the cells' formulas are not shown once their sheet is protected.</summary>
    public bool? FormulaHidden { get; init; }

    /// <summary>What a style of a file of another program says beside: then each part the change names stands for itself, and a line without a style takes one away.</summary>
    internal Printing.SaidLook? Said { get; init; }

    /// <summary>The parts of a format the change touches.</summary>
    internal FormatParts Parts =>
        (NumberFormat != null ? FormatParts.Number : 0)
        | (FontName != null || FontScheme != null || FontSize != null || Bold != null || Italic != null || Strike != null || Underline != null || VerticalAlign != null || FontColor != null
            || FontOutline != null || FontShadow != null || FontCondense != null || FontExtend != null ? FormatParts.Font : 0)
        | (Fill != null ? FormatParts.Fill : 0) | (Border != null ? FormatParts.Border : 0)
        | (Horizontal != null || Vertical != null || WrapText != null || ShrinkToFit != null || Indent != null || TextRotation != null || ReadingOrder != null || JustifyLastLine != null ? FormatParts.Alignment : 0)
        | (Locked != null || FormulaHidden != null ? FormatParts.Protection : 0);

    /// <summary>Says what is wrong with a change Excel would not take, before anything is changed.</summary>
    internal void Check()
    {
        if (NumberFormat != null && !Formats.NumberFormat.TryParse(NumberFormat, out _))
            throw new FormatException($"'{NumberFormat}' is no number format.");
        if (FontSize is { } size && !(size >= 1 && size <= 409))
            throw new ArgumentOutOfRangeException(nameof(FontSize), size, "A font has a size of 1 to 409 points.");
        if (FontName is { Length: 0 or > 31 })
            throw new ArgumentException("A font's name has 1 to 31 characters.", nameof(FontName));
        if (Indent is < 0 or > 250)
            throw new ArgumentOutOfRangeException(nameof(Indent), Indent, "An indent has 0 to 250 steps.");
        if (TextRotation is { } turn && turn != 255 && turn is < -90 or > 180 and not 255)
            throw new ArgumentOutOfRangeException(nameof(TextRotation), TextRotation, "A text is turned by -90 to 90 degrees, or 255 for letters one below the other.");
        if (ReadingOrder is < 0 or > 2)
            throw new ArgumentOutOfRangeException(nameof(ReadingOrder), ReadingOrder, "The reading order is 0, 1 or 2.");
    }
}

/// <summary>The parts a cell format is made of: a named style includes some of them, and a cell's format has some of its own.</summary>
[Flags]
public enum FormatParts : byte
{
    None = 0,
    Number = 1,
    Font = 2,
    Fill = 4,
    Border = 8,
    Alignment = 16,
    Protection = 32,
    All = 63,
}

/// <summary>The lines of cells a border is given to: those around a range, those between its cells, and the diagonals of each cell.</summary>
[Flags]
public enum BorderSides
{
    None = 0,
    Left = 1,
    Top = 2,
    Right = 4,
    Bottom = 8,
    InsideVertical = 16,
    InsideHorizontal = 32,
    DiagonalDown = 64,
    DiagonalUp = 128,
    Outline = Left | Top | Right | Bottom,
    Inside = InsideVertical | InsideHorizontal,
    All = Outline | Inside,
}
