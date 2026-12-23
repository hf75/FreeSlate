using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The formats Find looks for and Replace gives (Application.FindFormat and ReplaceFormat). Only what was set counts. All measured: bold and italic are set
/// together, a line at one side is one at all four, a font that is neither bold nor italic and a cell without a fill are looked for like any.
/// </summary>
sealed class CellPattern
{
    /// <summary>What was set.</summary>
    public FormatChange Wanted { get; private set; } = new();

    /// <summary>Whether the cells are to be merged or not; null where that does not count.</summary>
    public bool? Merged { get; set; }

    public bool IsEmpty => Merged == null && Wanted == new FormatChange();

    public void Clear() => (Wanted, Merged) = (new FormatChange(), null);

    public void Change(FormatChange change)
    {
        // Bold and italic are one: the font style.
        if (change.Bold != null || change.Italic != null)
            change = change with { Bold = change.Bold ?? Wanted.Bold ?? false, Italic = change.Italic ?? Wanted.Italic ?? false };
        if (change.Border is { } border)
        {
            var line = new[] { border.Left, border.Right, border.Top, border.Bottom }.FirstOrDefault(edge => edge != (Wanted.Border?.Left ?? default));
            change = change with { Border = border with { Left = line, Right = line, Top = line, Bottom = line } };
        }
        Wanted = Merge(Wanted, change);
    }

    /// <summary>A property counts no longer.</summary>
    public void Forget(string property) => Wanted = Without(Wanted, property);

    /// <summary>What is said without what it says of a property.</summary>
    public static FormatChange Without(FormatChange said, string property) => property switch
    {
        "Bold" or "Italic" or "FontStyle" => said with { Bold = null, Italic = null },
        "Strikethrough" => said with { Strike = null },
        "Superscript" or "Subscript" => said with { VerticalAlign = null },
        "NumberFormat" or "NumberFormatLocal" => said with { NumberFormat = null },
        "HorizontalAlignment" => said with { Horizontal = null },
        "VerticalAlignment" => said with { Vertical = null },
        "WrapText" => said with { WrapText = null },
        "ShrinkToFit" => said with { ShrinkToFit = null },
        "AddIndent" => said with { JustifyLastLine = null },
        "IndentLevel" => said with { Indent = null },
        "Orientation" => said with { TextRotation = null },
        "ReadingOrder" => said with { ReadingOrder = null },
        "Locked" => said with { Locked = null },
        "FormulaHidden" => said with { FormulaHidden = null },
        _ => said,
    };

    /// <summary>What is said in <paramref name="a"/> with what is said in <paramref name="b"/> over it.</summary>
    public static FormatChange Merge(FormatChange a, FormatChange b) => new()
    {
        NumberFormat = b.NumberFormat ?? a.NumberFormat, FontName = b.FontScheme != null ? null : b.FontName ?? a.FontName, FontScheme = b.FontName != null ? null : b.FontScheme ?? a.FontScheme,
        FontSize = b.FontSize ?? a.FontSize, Bold = b.Bold ?? a.Bold, Italic = b.Italic ?? a.Italic, Strike = b.Strike ?? a.Strike, Underline = b.Underline ?? a.Underline,
        VerticalAlign = b.VerticalAlign ?? a.VerticalAlign, FontOutline = b.FontOutline ?? a.FontOutline, FontShadow = b.FontShadow ?? a.FontShadow, FontColor = b.FontColor ?? a.FontColor, Fill = b.Fill ?? a.Fill,
        Border = b.Border ?? a.Border, Horizontal = b.Horizontal ?? a.Horizontal, Vertical = b.Vertical ?? a.Vertical, WrapText = b.WrapText ?? a.WrapText, ShrinkToFit = b.ShrinkToFit ?? a.ShrinkToFit,
        Indent = b.Indent ?? a.Indent, TextRotation = b.TextRotation ?? a.TextRotation, ReadingOrder = b.ReadingOrder ?? a.ReadingOrder, JustifyLastLine = b.JustifyLastLine ?? a.JustifyLastLine,
        Locked = b.Locked ?? a.Locked, FormulaHidden = b.FormulaHidden ?? a.FormulaHidden,
    };

    /// <summary>Whether a cell's format has what was set.</summary>
    public bool Fits(CellFormat format)
    {
        var (want, has) = (Wanted, new Formatting(format));
        var styles = format.Styles;
        bool Same(StyleColor? a, StyleColor? b) => (a is { } one ? styles.Resolve(one) : null) == (b is { } two ? styles.Resolve(two) : null);
        return Is(want.NumberFormat, has.NumberFormat) && Is(want.FontName, has.FontName) && Is(want.FontScheme, has.Scheme) && Is(want.FontSize, has.FontSize)
            && (want is not ({ Bold: true } or { Italic: true }) || want.Bold == has.Bold && want.Italic == has.Italic)
            && Is(want.Strike, has.Strike) && Is(want.Underline, has.Underline) && Is(want.VerticalAlign, has.VerticalAlign)
            && (want.FontColor is not { } color || (styles.Resolve(color) ?? 0) == (styles.Resolve(has.FontColor!.Value) ?? 0))
            && (want.Fill is not { } fill || fill == CellFill.None || (fill.Gradient, has.Fill!.Gradient) switch
            {
                (null, null) => fill.Pattern == has.Fill.Pattern && (fill.Foreground is null or { Kind: ColorKind.Indexed, Value: >= 64 } || Same(fill.Foreground, has.Fill.Foreground))
                    && (fill.Pattern == FillPattern.Solid || fill.Background is null or { Kind: ColorKind.Indexed, Value: >= 64 } || Same(fill.Background, has.Fill.Background)),
                ({ } one, { } other) => InteriorObject.Alike(one, other),
                _ => false,
            })
            && (want.Border is not { } border || Line(border.Left, format.Border.Left) && Line(border.Right, format.Border.Right) && Line(border.Top, format.Border.Top) && Line(border.Bottom, format.Border.Bottom)
                && border.DiagonalUp == format.Border.DiagonalUp && border.DiagonalDown == format.Border.DiagonalDown)
            && Is(want.Horizontal, has.Horizontal) && Is(want.Vertical, has.Vertical) && Is(want.WrapText, has.WrapText) && Is(want.ShrinkToFit, has.ShrinkToFit) && Is(want.Indent, has.Indent)
            && Is(want.TextRotation, has.Rotation) && Is(want.ReadingOrder, has.ReadingOrder) && Is(want.JustifyLastLine, has.JustifyLastLine) && Is(want.Locked, has.Locked)
            && Is(want.FormulaHidden, has.FormulaHidden);

        static bool Is<T>(T? wanted, T? there) => wanted == null || wanted.Equals(there);

        bool Line(BorderEdge wanted, BorderEdge there) => wanted.Style == there.Style && Same(wanted.Color, there.Color);
    }

    /// <summary>Gives cells what was set.</summary>
    public void Give(Worksheet sheet, RangeRef cells) => sheet.Format(cells, Wanted);
}

/// <summary>What macros set of a pattern through the same objects as of cells.</summary>
sealed class PatternLook(CellFormatObject owner, Workbook book, CellPattern pattern) : LookTarget(book, owner)
{
    public CellPattern Pattern => pattern;

    public override IEnumerable<Formatting> Looks => [new Formatting(pattern.Wanted)];

    public override void Change(Func<Formatting, FormatChange> change) => pattern.Change(change(new Formatting(pattern.Wanted)));

    public override void Forget(string property) => pattern.Forget(property);
}

/// <summary>Application.FindFormat and Application.ReplaceFormat.</summary>
sealed class CellFormatObject(ExcelApplication excel, CellPattern pattern, bool finds) : ExcelObject
{
    public static readonly VbaType Described = VbaType.Of<CellFormatObject>("CellFormat", t =>
    {
        t.Get("Font As Font", o => new FontObject(o.Look));
        t.Get("Interior As Interior", o => new InteriorObject(o.Look));
        t.Get("Borders As Borders", o => new BordersObject(o.Look));
        LookProperties.Describe(t, o => o.Look);
        t.Property("MergeCells", o => o.finds ? o.pattern.Merged : throw ExcelErrors.CannotGet("MergeCells", "CellFormat"),
            (o, value) => o.pattern.Merged = !o.finds ? throw ExcelErrors.CannotSet("MergeCells", "CellFormat") : value.IsNull ? null : value.ToBoolean());
        t.Method("Clear", o => o.pattern.Clear());
        t.Inherits(Shared);
    });

    readonly CellPattern pattern = pattern;
    readonly bool finds = finds;

    PatternLook Look => new(this, excel.ActiveWorkbook ?? throw ExcelErrors.Failed(), pattern);

    public override ExcelApplication Excel => excel;

    public override VbaType Type => Described;

    public override object Identity => pattern;
}
