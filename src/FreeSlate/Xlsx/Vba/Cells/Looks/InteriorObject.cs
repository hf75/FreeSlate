using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The fill of what has a look. What a macro calls the color of a cell is the ground of its pattern: of a full one the pattern's own color. Where cells differ
/// Color is 0, the other properties of the ground are Null, and those of the pattern the first cell's (all measured).
/// </summary>
sealed class InteriorObject(LookTarget target) : BookPart(target.Book)
{
    public static readonly VbaType Described = VbaType.Of<InteriorObject>("Interior", t =>
    {
        // A rule that names a pattern alone has no color of the ground, 0 to macros (measured).
        t.Property("Color", o => o.Same(out var fill) ? (double)(o.Look.Number(Ground(fill)) ?? (o.Look.HasEdges || IsEmpty(fill) ? White : 0)) : 0.0, (o, value) =>
        {
            if (!value.IsNull)
                o.Paint(LookTarget.ColorOf(value));
        });
        t.Property("ColorIndex", o => !o.Same(out var fill) ? VbaValue.Null : IsEmpty(fill) ? NoColor : o.Number(Ground(fill)), (o, value) =>
        {
            if (value.IsNull)
                return;
            switch (value.ToInt32())
            {
                case NoColor or 0:
                    o.Look.Change(new FormatChange { Fill = CellFill.None });
                    break;
                case Automatic:
                    o.Paint(StyleColor.FromPalette(65));
                    break;
                case var number:
                    o.Paint(o.Look.FromPalette(number));
                    break;
            }
        });
        t.Property("ThemeColor", o => !o.Same(out var fill) ? VbaValue.Null : IsEmpty(fill) ? NoColor : ThemeNumber(Ground(fill)), (o, value) =>
        {
            if (!value.IsNull)
                o.Paint(LookTarget.FromTheme(value));
        });
        // The shade is the first cell's color with it, given to all (measured).
        t.Property("TintAndShade", o => o.Same(out var fill) ? Ground(fill).Tint : VbaValue.Null, (o, value) =>
        {
            if (!value.IsNull)
                o.Paint(LookTarget.Shaded(Ground(o.First), value));
        });
        t.Property("Pattern", o => o.Same(out var fill) ? PatternNumber(fill) : VbaValue.Null, (o, value) =>
        {
            if (!value.IsNull)
                o.SetPattern(value.ToInt32());
        });
        t.Property("PatternColor", o => o.IsSilent ? VbaValue.Null : o.Look.Number(Ink(o.First)) ?? 0, (o, value) =>
        {
            if (!value.IsNull)
                o.Draw(LookTarget.ColorOf(value));
        });
        t.Property("PatternColorIndex", o => o.IsSilent ? VbaValue.Null : IsEmpty(o.First) ? NoColor : o.Number(Ink(o.First)), (o, value) =>
        {
            if (value.IsNull)
                return;
            switch (value.ToInt32())
            {
                case NoColor or 0:
                    o.Look.Change(new FormatChange { Fill = CellFill.None });
                    break;
                case Automatic:
                    o.Draw(StyleColor.FromPalette(64));
                    break;
                case var number:
                    o.Draw(o.Look.FromPalette(number));
                    break;
            }
        });
        t.Property("PatternThemeColor", o => o.IsSilent ? VbaValue.Null : IsEmpty(o.First) ? NoColor : ThemeNumber(Ink(o.First)), (o, value) =>
        {
            if (!value.IsNull)
                o.Draw(LookTarget.FromTheme(value));
        });
        t.Property("PatternTintAndShade", o => o.IsSilent ? VbaValue.Null : Ink(o.First).Tint, (o, value) =>
        {
            if (!value.IsNull)
                o.Draw(LookTarget.Shaded(Ink(o.First), value));
        });
        t.Get("Gradient As Object", o => o.Same(out var fill) && fill.Gradient is { } gradient ? gradient.Path ? new RectangularGradientObject(o.Look) : new LinearGradientObject(o.Look) : VbaValue.Nothing);
        // Only the points of a chart have it.
        t.Property("InvertIfNegative", _ => throw ExcelErrors.CannotGet("InvertIfNegative", "Interior"), (_, _) => throw ExcelErrors.CannotSet("InvertIfNegative", "Interior"));
        t.Inherits(Shared);
    });

    const int Automatic = -4105, NoColor = -4142, White = 0xFFFFFF, Linear = 4000, Rectangular = 4001;

    /// <summary>The patterns with the numbers macros have for them; the numbers of the oldest macros, 1 to 18, are taken too.</summary>
    static readonly (FillPattern Pattern, int Number, int Old)[] Patterns =
    [
        (FillPattern.None, -4142, 0), (FillPattern.Solid, 1, 1), (FillPattern.MediumGray, -4125, 2), (FillPattern.DarkGray, -4126, 3), (FillPattern.LightGray, -4124, 4),
        (FillPattern.DarkHorizontal, -4128, 5), (FillPattern.DarkVertical, -4166, 6), (FillPattern.DarkDown, -4121, 7), (FillPattern.DarkUp, -4162, 8), (FillPattern.DarkGrid, 9, 9),
        (FillPattern.DarkTrellis, 10, 10), (FillPattern.LightHorizontal, 11, 11), (FillPattern.LightVertical, 12, 12), (FillPattern.LightDown, 13, 13), (FillPattern.LightUp, 14, 14),
        (FillPattern.LightGrid, 15, 15), (FillPattern.LightTrellis, 16, 16), (FillPattern.Gray125, 17, 17), (FillPattern.Gray0625, 18, 18),
    ];

    LookTarget Look => target;

    CellFill First => target.First.Fill ?? CellFill.None;

    /// <summary>Whether it is a rule that says nothing of the color of its pattern: Null to macros, where cells have the automatic one (measured).</summary>
    bool IsSilent => !target.HasEdges && (target.First.Fill is not { } fill || fill is { Gradient: null, Pattern: not FillPattern.None } && (fill.Pattern == FillPattern.Solid ? fill.Background : fill.Foreground) == null);

    public override VbaType Type => Described;

    public override VbaObject? Parent => target.Owner;

    /// <summary>The fill all cells have; false where they differ or nothing is said of it.</summary>
    bool Same(out CellFill fill)
    {
        // Gradients are the same by their stops, which records of lists do not see.
        if (target.Same(l => l.Fill, out fill))
            return true;
        if (target.First.Fill is not { Gradient: { } one } first || !target.Looks.All(l => l.Fill?.Gradient is { } other && Alike(one, other)))
            return false;
        fill = first;
        return true;
    }

    internal static bool Alike(GradientFill a, GradientFill b) =>
        a.Path == b.Path && a.Degree == b.Degree && a.Left == b.Left && a.Right == b.Right && a.Top == b.Top && a.Bottom == b.Bottom && a.Stops.SequenceEqual(b.Stops);

    static bool IsEmpty(CellFill fill) => fill is { Pattern: FillPattern.None, Gradient: null };

    /// <summary>The color of a fill to a macro: of a full pattern its own, of the others what is behind them.</summary>
    static StyleColor Ground(CellFill fill) => fill.Gradient != null ? StyleColor.FromRgb(0)
        : fill.Pattern == FillPattern.None ? StyleColor.FromPalette(65) : fill.Pattern == FillPattern.Solid ? fill.Foreground ?? StyleColor.FromPalette(65) : fill.Background ?? StyleColor.FromPalette(65);

    /// <summary>The color of a fill's pattern: behind a full one, which hides it, what the file names there.</summary>
    static StyleColor Ink(CellFill fill) => fill.Gradient != null || fill.Pattern == FillPattern.None ? StyleColor.FromPalette(64)
        : fill.Pattern == FillPattern.Solid ? fill.Background is { } hidden && !LookTarget.IsAutomatic(hidden) ? hidden : StyleColor.FromPalette(64) : fill.Foreground ?? StyleColor.FromPalette(64);

    int Number(StyleColor color) => LookTarget.IsAutomatic(color) ? Automatic : target.Nearest(color);

    static int ThemeNumber(StyleColor color) => color.Kind == ColorKind.Theme ? color.Index + 1 : 0;

    static int PatternNumber(CellFill fill)
    {
        if (fill.Gradient is { } gradient)
            return gradient.Path ? Rectangular : Linear;
        return Patterns.First(p => p.Pattern == fill.Pattern).Number;
    }

    /// <summary>A fill of a pattern, its own color and that of its ground.</summary>
    static CellFill Filled(FillPattern pattern, StyleColor ground, StyleColor ink) => pattern == FillPattern.Solid
        ? new CellFill { Pattern = pattern, Foreground = ground, Background = ink }
        : new CellFill { Pattern = pattern, Foreground = LookTarget.IsAutomatic(ink) ? null : ink, Background = LookTarget.IsAutomatic(ground) ? null : ground };

    static FillPattern PatternOf(CellFill fill) => fill.Pattern == FillPattern.None || fill.Gradient != null ? FillPattern.Solid : fill.Pattern;

    /// <summary>Gives the ground a color; a cell without a fill gets a full one, a pattern stays.</summary>
    void Paint(StyleColor ground) => target.Change(l =>
    {
        var fill = l.Fill ?? CellFill.None;
        return new FormatChange { Fill = Filled(PatternOf(fill), ground, Ink(fill)) };
    });

    /// <summary>Gives the pattern a color; a cell without a fill gets a full one, behind which it is not seen (measured).</summary>
    void Draw(StyleColor ink) => target.Change(l =>
    {
        var fill = l.Fill ?? CellFill.None;
        return new FormatChange { Fill = Filled(PatternOf(fill), Ground(fill), ink) };
    });

    void SetPattern(int number)
    {
        if (number is Linear or Rectangular)
        {
            // A gradient has two stops at first (measured); that it goes from white to the color the cell had, or an accent, is decided here.
            target.Change(l => l.Fill?.Gradient is { } there && there.Path == (number == Rectangular) ? new FormatChange() : new FormatChange
            {
                Fill = new CellFill
                {
                    Gradient = new GradientFill
                    {
                        Path = number == Rectangular,
                        Stops = [new GradientStop(0, StyleColor.FromTheme(0)), new GradientStop(1, l.Fill is { } fill && !IsEmpty(fill) && fill.Gradient == null ? Ground(fill) : StyleColor.FromTheme(4))],
                    },
                },
            });
            return;
        }
        var at = Array.FindIndex(Patterns, p => p.Number == number || p.Old == number && number > 0);
        // xlAutomatic is a full pattern (documented).
        var pattern = at >= 0 ? Patterns[at].Pattern : number == Automatic ? FillPattern.Solid : throw ExcelErrors.OutOfRange();
        target.Change(l => new FormatChange
        {
            Fill = pattern == FillPattern.None ? CellFill.None : l.Fill is { Gradient: null } fill ? Filled(pattern, Ground(fill), Ink(fill)) : Filled(pattern, StyleColor.FromPalette(65), StyleColor.FromPalette(64)),
        });
    }
}

/// <summary>What gradients along a line and from a rectangle have in common: they are the fill of a look, read and changed there.</summary>
abstract class GradientObject(LookTarget target) : BookPart(target.Book)
{
    public LookTarget Look => target;

    public override VbaObject? Parent => new InteriorObject(target);

    /// <summary>The gradient as it is now.</summary>
    /// <exception cref="VbaException">Error 1004: the cells have none any more.</exception>
    public GradientFill Now => target.First.Fill?.Gradient ?? throw ExcelErrors.Failed();

    /// <summary>Changes the gradients of the cells to one.</summary>
    public void Put(GradientFill gradient)
    {
        if (gradient.Stops.Any(s => !(s.Position >= 0 && s.Position <= 1)))
            throw ExcelErrors.Failed();
        target.Change(new FormatChange { Fill = new CellFill { Gradient = gradient } });
    }
}

/// <summary>A gradient along a line.</summary>
sealed class LinearGradientObject(LookTarget target) : GradientObject(target)
{
    public static readonly VbaType Described = VbaType.Of<LinearGradientObject>("LinearGradient", t =>
    {
        t.Get("ColorStops As ColorStops", o => new ColorStopsObject(o));
        t.Property("Degree As Double", o => o.Now.Degree, (o, value) => o.Put(o.Now with { Degree = value.ToDouble() }));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>A gradient from a rectangle within the cell outwards.</summary>
sealed class RectangularGradientObject(LookTarget target) : GradientObject(target)
{
    public static readonly VbaType Described = VbaType.Of<RectangularGradientObject>("RectangularGradient", t =>
    {
        t.Get("ColorStops As ColorStops", o => new ColorStopsObject(o));
        t.Property("RectangleLeft As Double", o => o.Now.Left, (o, value) => o.Put(o.Now with { Left = Share(value) }));
        t.Property("RectangleRight As Double", o => o.Now.Right, (o, value) => o.Put(o.Now with { Right = Share(value) }));
        t.Property("RectangleTop As Double", o => o.Now.Top, (o, value) => o.Put(o.Now with { Top = Share(value) }));
        t.Property("RectangleBottom As Double", o => o.Now.Bottom, (o, value) => o.Put(o.Now with { Bottom = Share(value) }));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    static double Share(VbaValue value) => value.ToDouble() is >= 0 and <= 1 and var share ? share : throw ExcelErrors.Failed();
}

/// <summary>The colors of a gradient, by their positions.</summary>
sealed class ColorStopsObject(GradientObject gradient) : BookPart(gradient.Book)
{
    public static readonly VbaType Described = VbaType.Of<ColorStopsObject>("ColorStops", t =>
    {
        t.Collection("ColorStop", o => o.Gradient.Now.Stops.Count, (o, index) => ArgumentReading.Place(index, o.Gradient.Now.Stops.Count) is >= 0 and var at ? new ColorStopObject(o.Gradient, at) : throw ExcelErrors.OutOfRange());
        t.Method("Add(Position As Double) As ColorStop", (o, a) =>
        {
            var (now, position) = (o.Gradient.Now, a[0].ToDouble());
            if (!(position >= 0 && position <= 1))
                throw ExcelErrors.Failed();
            // Behind those at the same place; a new one is white.
            var at = now.Stops.Count(s => s.Position <= position);
            o.Gradient.Put(now with { Stops = [.. now.Stops.Take(at), new GradientStop(position, StyleColor.FromTheme(0)), .. now.Stops.Skip(at)] });
            return new ColorStopObject(o.Gradient, at);
        });
        t.Method("Clear", o => o.Gradient.Put(o.Gradient.Now with { Stops = [] }));
        t.Inherits(Shared);
    });

    GradientObject Gradient => gradient;

    public override VbaType Type => Described;

    public override VbaObject? Parent => gradient;
}

/// <summary>A color of a gradient and where it stands.</summary>
sealed class ColorStopObject(GradientObject gradient, int place) : BookPart(gradient.Book)
{
    public static readonly VbaType Described = VbaType.Of<ColorStopObject>("ColorStop", t =>
    {
        t.Property("Color", o => (double)(o.Gradient.Look.Number(o.Now.Color) ?? 0), (o, value) => o.Put(o.Now with { Color = LookTarget.ColorOf(value) }));
        t.Property("ThemeColor As Long", o => o.Now.Color is { Kind: ColorKind.Theme } color ? color.Index + 1 : 0, (o, value) => o.Put(o.Now with { Color = LookTarget.FromTheme(value) }));
        t.Property("TintAndShade", o => o.Now.Color.Tint, (o, value) => o.Put(o.Now with { Color = LookTarget.Shaded(o.Now.Color, value) }));
        t.Property("Position As Double", o => o.Now.Position, (o, value) => o.Put(o.Now with { Position = value.ToDouble() }));
        t.Method("Delete", o => o.Gradient.Put(o.Gradient.Now with { Stops = [.. o.Gradient.Now.Stops.Where((_, i) => i != o.place)] }));
        t.Inherits(Shared);
    });

    int place = place;

    GradientObject Gradient => gradient;

    GradientStop Now => gradient.Now.Stops is var stops && place < stops.Count ? stops[place] : throw ExcelErrors.Failed();

    /// <summary>Puts another stop in its place; the stops stay in the order of their positions (measured).</summary>
    void Put(GradientStop stop)
    {
        var now = gradient.Now;
        var others = now.Stops.Where((_, i) => i != place).ToArray();
        var at = now.Stops[place].Position == stop.Position ? place : others.Count(s => s.Position <= stop.Position);
        gradient.Put(now with { Stops = [.. others.Take(at), stop, .. others.Skip(at)] });
        place = at;
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => gradient;
}
