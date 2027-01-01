using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The lines of what has a look: around its cells and between them. Together they are Null where they differ; the lines across the cells count for nothing here
/// (measured).
/// </summary>
sealed class BordersObject(LookTarget target) : BookPart(target.Book)
{
    public static readonly VbaType Described = VbaType.Of<BordersObject>("Borders", t =>
    {
        t.Get("Count As Long", o => o.Sides.Length);
        t.Get("Item(Index As XlBordersIndex) As Border", (o, a) => o.Line(a[0]));
        t.Get("_Default(Index As XlBordersIndex) As Border", (o, a) => o.Line(a[0]));
        t.Hide("_Default");
        t.Default("_Default");
        t.Each(o => o.Sides.Select(place => (VbaObject)new BorderObject(o.Look, place)));
        t.Property("LineStyle", o => o.Read(l => LineKinds.Style(l.Style)), (o, value) => o.Change(b => b.SetStyle(value)));
        t.Property("Value", o => o.Read(l => LineKinds.Style(l.Style)), (o, value) => o.Change(b => b.SetStyle(value)));
        t.Property("Weight", o => o.Read(l => LineKinds.Weight(l.Style)), (o, value) => o.Change(b => b.SetWeight(value)));
        t.Property("Color", o => o.Read(l => (double)o.Look.Number(l.Color)), (o, value) => o.Change(b => b.SetColor(value)));
        t.Property("ColorIndex", o => o.Read(l => l.Style == BorderStyle.None ? -4142 : LookTarget.IsAutomatic(l.Color ?? default) ? -4105 : o.Look.Nearest(l.Color!.Value)), (o, value) => o.Change(b => b.SetColorIndex(value)));
        t.Property("ThemeColor", o => o.Read(l => l.Color is { Kind: ColorKind.Theme } color ? color.Index + 1 : l.Style == BorderStyle.None ? VbaValue.Null : throw ExcelErrors.Invalid()), (o, value) => o.Change(b => b.SetThemeColor(value)));
        t.Property("TintAndShade", o => o.Read(l => l.Style == BorderStyle.None ? VbaValue.Null : l.Color?.Tint ?? 0), (o, value) => o.Change(b => b.SetTint(value)));
        t.Inherits(Shared);
    });

    /// <summary>The lines a range has, in the order For Each goes over them.</summary>
    static readonly BorderPlace[] All = [BorderPlace.Left, BorderPlace.Right, BorderPlace.Top, BorderPlace.Bottom, BorderPlace.DiagonalDown, BorderPlace.DiagonalUp];

    /// <summary>The lines there are: those of a rule have none across the cells (measured).</summary>
    BorderPlace[] Sides => target.HasEdges ? All : All[..4];

    /// <summary>The lines that count for all together.</summary>
    static readonly BorderPlace[] Together = [BorderPlace.Left, BorderPlace.Top, BorderPlace.Bottom, BorderPlace.Right, BorderPlace.InsideVertical, BorderPlace.InsideHorizontal];

    LookTarget Look => target;

    public override VbaType Type => Described;

    public override VbaObject? Parent => target.Owner;

    BorderObject Line(VbaValue index) => new(target, index.ToInt32() switch
    {
        >= 5 and <= 12 when !target.HasEdges => throw ExcelErrors.CannotGet("Item", "Borders"),
        1 or -4131 => BorderPlace.EachLeft,
        2 or -4152 => BorderPlace.EachRight,
        3 or -4160 => BorderPlace.EachTop,
        4 or -4107 => BorderPlace.EachBottom,
        5 => BorderPlace.DiagonalDown,
        6 => BorderPlace.DiagonalUp,
        7 => BorderPlace.Left,
        8 => BorderPlace.Top,
        9 => BorderPlace.Bottom,
        10 => BorderPlace.Right,
        11 => BorderPlace.InsideVertical,
        12 => BorderPlace.InsideHorizontal,
        _ => throw ExcelErrors.CannotGet("Item", "Borders"),
    });

    /// <summary>What all lines have alike; Null where they differ.</summary>
    VbaValue Read(Func<BorderEdge, VbaValue> of)
    {
        BorderEdge? one = null;
        var value = VbaValue.Null;
        foreach (var place in target.Places(Together))
        {
            foreach (var line in target.Lines(place))
            {
                if (line is not { } next)
                    return VbaValue.Null;
                if (one == next)
                    continue;
                var (other, same) = (of(next), one == null);
                if (!same && (value.Kind != other.Kind || !value.IsNull && value.ToDouble() != other.ToDouble()))
                    return VbaValue.Null;
                (one, value) = (next, other);
            }
        }
        return value;
    }

    /// <summary>Changes all lines around the cells and between them.</summary>
    void Change(Action<BorderObject> change)
    {
        foreach (var place in target.Places(Together))
            change(new BorderObject(target, place, LineChange.Together));
    }
}

/// <summary>
/// The line at one side of cells. Of an edge along several cells whose lines differ the first cell's is told (measured).
/// </summary>
/// <param name="how">How the line is changed: by itself, or with all the others.</param>
sealed class BorderObject(LookTarget target, BorderPlace place, LineChange how = LineChange.Alone) : BookPart(target.Book)
{
    public static readonly VbaType Described = VbaType.Of<BorderObject>("Border", t =>
    {
        t.Property("LineStyle", o => o.Now is { } line ? LineKinds.Style(line.Style) : VbaValue.Null, (o, value) => o.SetStyle(value));
        t.Property("Weight", o => o.Now is { } line ? LineKinds.Weight(line.Style) : VbaValue.Null, (o, value) => o.SetWeight(value));
        t.Property("Color", o => (double)o.Look.Number(o.Now?.Color), (o, value) => o.SetColor(value));
        // A line across the cell in the automatic color says it has none (measured).
        t.Property("ColorIndex", o => o.Now is not { Style: not BorderStyle.None } line ? -4142
            : LookTarget.IsAutomatic(line.Color ?? default) ? o.IsAcross ? -4142 : -4105 : o.Look.Nearest(line.Color!.Value), (o, value) => o.SetColorIndex(value));
        t.Property("ThemeColor", o => o.Now is not { Style: not BorderStyle.None } line ? VbaValue.Null : line.Color is { Kind: ColorKind.Theme } color ? color.Index + 1 : throw ExcelErrors.Invalid(), (o, value) => o.SetThemeColor(value));
        t.Property("TintAndShade", o => o.Now is { Style: not BorderStyle.None } line ? line.Color?.Tint ?? 0 : VbaValue.Null, (o, value) => o.SetTint(value));
        t.Inherits(Shared);
    });

    LookTarget Look => target;

    BorderEdge? Now => target.Lines(place).FirstOrDefault();

    bool IsAcross => place is BorderPlace.DiagonalDown or BorderPlace.DiagonalUp;

    public override VbaType Type => Described;

    public override VbaObject? Parent => target.Owner;

    /// <summary>A kind of line: with the weight the line has where there is one of the kind of that weight, else thin (measured).</summary>
    public void SetStyle(VbaValue value)
    {
        if (value.IsNull)
            return;
        // True is a full line, False none.
        var number = value.Kind == VbaKind.Boolean ? value.ToBoolean() ? 1 : -4142 : value.ToInt32();
        if (!LineKinds.IsStyle(number))
            throw ExcelErrors.CannotSet("LineStyle", "Border");
        target.Line(place, line => LineKinds.Of(number, LineKinds.Weight(line.Style)) is var style && style == BorderStyle.None ? default
            : new BorderEdge(style, line.Style == BorderStyle.None ? Automatic : line.Color), how);
    }

    /// <summary>The line's weight; a full line where the kind it has is none of that weight, or where there was none (measured).</summary>
    public void SetWeight(VbaValue value)
    {
        if (value.IsNull)
            return;
        var weight = value.ToInt32() switch { 1 => 1, 2 => 2, 3 or -4138 => -4138, 4 => 4, _ => throw ExcelErrors.CannotSet("Weight", "Border") };
        target.Line(place, line => line with { Style = LineKinds.Weighed(line.Style, weight), Color = line.Color ?? Automatic }, how);
    }

    public void SetColor(VbaValue value)
    {
        if (!value.IsNull)
            Paint(_ => LookTarget.ColorOf(value));
    }

    public void SetColorIndex(VbaValue value)
    {
        if (value.IsNull)
            return;
        switch (value.ToInt32())
        {
            // No color leaves the line, and gives none where there is none (measured).
            case -4142:
                target.Line(place, line => line.Style == BorderStyle.None ? line : line with { Color = Automatic }, Colored);
                break;
            case -4105 or 0:
                Paint(_ => Automatic);
                break;
            case var number:
                var color = target.FromPalette(number);
                Paint(_ => color);
                break;
        }
    }

    public void SetThemeColor(VbaValue value)
    {
        if (value.IsNull)
            return;
        var color = LookTarget.FromTheme(value);
        Paint(_ => color);
    }

    public void SetTint(VbaValue value)
    {
        if (!value.IsNull)
            Paint(line => LookTarget.Shaded(line.Color ?? Automatic, value));
    }

    static readonly StyleColor Automatic = StyleColor.FromPalette(64);

    /// <summary>Gives the line a color; where there is none there is a thin one now (measured).</summary>
    void Paint(Func<BorderEdge, StyleColor> color) =>
        target.Line(place, line => new BorderEdge(line.Style == BorderStyle.None ? BorderStyle.Thin : line.Style, color(line)), Colored);

    LineChange Colored => how == LineChange.Alone ? LineChange.Colored : how;
}

/// <summary>Lines as macros name them, by a kind and a weight (all measured).</summary>
static class LineKinds
{
    static readonly (BorderStyle Line, int Style, int Weight)[] All =
    [
        (BorderStyle.None, -4142, 2), (BorderStyle.Thin, 1, 2), (BorderStyle.Medium, 1, -4138), (BorderStyle.Thick, 1, 4), (BorderStyle.Hair, 1, 1),
        (BorderStyle.Dashed, -4115, 2), (BorderStyle.MediumDashed, -4115, -4138), (BorderStyle.DashDot, 4, 2), (BorderStyle.MediumDashDot, 4, -4138),
        (BorderStyle.DashDotDot, 5, 2), (BorderStyle.MediumDashDotDot, 5, -4138), (BorderStyle.Dotted, -4118, 2), (BorderStyle.Double, -4119, 4), (BorderStyle.SlantDashDot, 13, -4138),
    ];

    public static int Style(BorderStyle line) => All.First(l => l.Line == line).Style;

    public static int Weight(BorderStyle line) => All.First(l => l.Line == line).Weight;

    public static bool IsStyle(int number) => All.Any(l => l.Style == number);

    /// <summary>The line of a kind and a weight, or the first of the kind where it has none of the weight.</summary>
    public static BorderStyle Of(int style, int weight) => All.Where(l => l.Style == style).OrderBy(l => l.Weight == weight ? 0 : 1).First().Line;

    /// <summary>A line with another weight: a full one where its kind has none of that weight.</summary>
    public static BorderStyle Weighed(BorderStyle line, int weight)
    {
        var style = line == BorderStyle.None ? 1 : Style(line);
        return All.FirstOrDefault(l => l.Style == style && l.Weight == weight) is { Weight: not 0 } same ? same.Line : All.First(l => l.Style == 1 && l.Weight == weight).Line;
    }
}
