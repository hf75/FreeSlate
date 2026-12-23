using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Xlsx.Xls;

/// <summary>How a part is filled or lined, as DrawingML says it, with the colors it counts in; no markup for nothing.</summary>
readonly record struct ChartPaint(XElement? Markup, ColorContext Colors);

/// <summary>
/// What the parts of a chart look like that do not say so: one of the 48 styles of Excel 2007, made of the theme's colors,
/// fills and lines. A style has one of eight choices of colors (grays, the accents in turn, shades of one accent) and one of
/// six levels (flat, with white edges, two with the theme's richest fill, with dark edges on a gray plot area, on black).
/// </summary>
/// <remarks>
/// The numbers were measured before for the pictures of charts; in Excel's .xls files they are the colors of its records
/// (39 charts of 21 styles). A chart that does not repeat its style for Excel 2010 has black axes, unless its workbook
/// says which version wrote it.
/// </remarks>
sealed class ChartStyle
{
    /// <summary>The style of a chart that names none.</summary>
    public const int Usual = 2;

    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    readonly ColorContext colors;

    /// <summary>Which of the choices of colors, from 0, and which level.</summary>
    readonly int choice, level;

    /// <summary>Whether the chart says its style only for Excel 2007.</summary>
    readonly bool plain;

    /// <summary>The style's number, from 1.</summary>
    public int Number { get; }

    /// <param name="space">The root of the chart's markup.</param>
    /// <param name="dated">Whether the workbook says which version wrote it.</param>
    public ChartStyle(XElement space, ColorContext colors, bool dated)
    {
        this.colors = colors;
        // Excel 2010 and later write their own number, 100 higher, beside that for Excel 2007.
        var both = space.Elements().Where(e => e.Name.LocalName == "AlternateContent").SelectMany(e => e.Elements()).SelectMany(e => e.Elements()).Where(e => e.Name.LocalName == "style").ToList();
        var later = both.Exists(e => BookWriter.Whole(e, "val") > 100);
        var own = BookWriter.Child(space, "style") ?? both.Find(e => BookWriter.Whole(e, "val") <= 100);
        Number = BookWriter.Whole(own, "val") is >= 1 and <= 48 and var number ? number : Usual;
        plain = !later && !dated;
        (choice, level) = ((Number - 1) % 8, (Number - 1) / 8);
    }

    // ------------------------------------------------------------------------------------------------------------
    // Colors

    static XElement Scheme(string name, string? change = null, int value = 0) =>
        new(A + "schemeClr", new XAttribute("val", name), change == null ? null : new XElement(A + change, new XAttribute("val", value.ToString(CultureInfo.InvariantCulture))));

    static XElement Exact(RgbColor color, string? change = null, int value = 0)
    {
        static int Byte(double part) => (int)Math.Round(Math.Clamp(part, 0, 1) * 255, MidpointRounding.AwayFromZero);
        return new XElement(A + "srgbClr", new XAttribute("val", $"{Byte(color.R):X2}{Byte(color.G):X2}{Byte(color.B):X2}"),
            change == null ? null : new XElement(A + change, new XAttribute("val", value.ToString(CultureInfo.InvariantCulture))));
    }

    static XElement Flat(XElement color) => new(A + "solidFill", color);

    /// <summary>How much of the text's color each of the six grays has, in thousandths of a percent.</summary>
    static readonly int[] Grays = [88_000, 55_000, 78_000, 92_000, 70_000, 30_000];

    /// <summary>
    /// The color of a series, or of a point where each has its own. The grays and the accents go round after six; each round
    /// is shaded or tinted, from the first to the last, as far as it is from the middle one. A single accent has a round for each.
    /// </summary>
    /// <param name="index">Its number, from 0.</param>
    /// <param name="count">How many there are.</param>
    public RgbColor Color(int index, int count)
    {
        index = Math.Clamp(index, 0, 1_000_000);
        var color = choice switch
        {
            0 => Scheme("tx1", "tint", Grays[index % 6]),
            1 => Scheme($"accent{index % 6 + 1}"),
            _ => Scheme($"accent{choice - 1}"),
        };
        var (rounds, round) = choice >= 2 ? (Math.Max(1, count), index) : (Math.Max(0, count) / 6 + 1, index / 6);
        var away = round - (rounds - 1) / 2.0;
        if (away != 0)
        {
            // In whole percents, both of them on the darker side: 76 and 77 of the two rounds of seven to twelve series.
            const double Exact = 1e-9;
            var percent = Math.Clamp(1 - Math.Abs(away) * 1.4 / (rounds + 1), 0, 1) * 100;
            percent = away < 0 ? Math.Floor(percent + Exact) : Math.Ceiling(percent - Exact);
            color.Add(new XElement(A + (away < 0 ? "shade" : "tint"), new XAttribute("val", ((int)percent * 1000).ToString(CultureInfo.InvariantCulture))));
        }
        return ShapeLooks.ColorOf(color, colors);
    }

    // ------------------------------------------------------------------------------------------------------------
    // Parts

    ChartPaint Of(XElement? markup) => new(markup, colors);

    public ChartPaint None => new(null, colors);

    /// <summary>The theme's thinnest line in a color.</summary>
    ChartPaint Thin(XElement color) =>
        new(colors.Theme.LineStyle(1) ?? new XElement(A + "ln", new XAttribute("w", "9525"), Flat(Scheme("phClr"))), colors.WithPlaceholder(ShapeLooks.ColorOf(color, colors)));

    /// <summary>The fill of a bar, a slice, an area or a marker of a color: the theme's first or its richest.</summary>
    public ChartPaint Fill(RgbColor color) =>
        colors.Theme.FillStyle(level is 2 or 3 or 5 ? 3 : 1) is { } fill ? new(fill, colors.WithPlaceholder(color)) : Of(Flat(Exact(color)));

    /// <summary>The line around a bar, a slice or an area.</summary>
    public ChartPaint Edge(RgbColor color) => level switch
    {
        1 => Thin(Scheme("bg1")),
        4 => Thin(choice switch { 0 => plain ? Scheme("tx1") : Scheme("tx1", "tint", 92_000), 1 => Exact(color, "shade", 50_000), _ => Scheme($"accent{choice - 1}", "shade", 50_000) }),
        _ => None,
    };

    /// <summary>How wide the line of a series is that is drawn as one, in EMU.</summary>
    public double SeriesWidth => (level switch { 0 => 3, 3 => 7, _ => 5 }) * (BookWriter.Number(colors.Theme.LineStyle(1), "w") ?? 9525);

    /// <summary>The line of a series that is drawn as one.</summary>
    public ChartPaint SeriesLine(RgbColor color) =>
        Of(new XElement(A + "ln", new XAttribute("w", SeriesWidth.ToString("0", CultureInfo.InvariantCulture)), new XAttribute("cap", "rnd"), Flat(Exact(color)), new XElement(A + "round")));

    /// <summary>The line around a marker.</summary>
    public ChartPaint MarkerEdge(RgbColor color) => Thin(Exact(color));

    /// <summary>Axes, their marks and the lines of the grid at them.</summary>
    public ChartPaint AxisLine => Thin(plain ? Scheme("tx1") : Scheme("tx1", "tint", 75_000));

    /// <summary>The lines of the grid between those.</summary>
    public ChartPaint MinorLine => Thin(Scheme("tx1", "tint", 50_000));

    /// <summary>The lines from points to the axis or to each other, and the edges of the bars between them.</summary>
    public ChartPaint GroupLine => Thin(Scheme("tx1"));

    /// <summary>Error bars and trend lines.</summary>
    public ChartPaint HelpLine => Thin(Scheme("tx1"));

    public ChartPaint Area => Of(Flat(level == 5 ? Scheme("tx1") : Scheme("bg1")));

    public ChartPaint AreaLine => level == 5 ? None : Thin(Scheme("tx1", "tint", 75_000));

    /// <summary>The plot area, and the walls and the floor of one with depth, which stay clear where it would be white.</summary>
    public ChartPaint Plot(bool solid) => level switch
    {
        4 => Of(Flat(choice >= 2 ? plain ? Scheme($"accent{choice - 1}") : Scheme($"accent{choice - 1}", "tint", 20_000) : Scheme("tx1", "tint", 20_000))),
        5 => Of(Flat(Scheme("tx1", "tint", 95_000))),
        _ => solid ? None : Of(Flat(Scheme("bg1"))),
    };

    /// <summary>The line around the floor of a chart with depth.</summary>
    public ChartPaint FloorLine => level == 5 ? None : Thin(Scheme("tx1", "tint", 75_000));

    /// <summary>The bars between the first series and the last, where the last is higher or lower.</summary>
    public ChartPaint Change(bool up) => level == 5 ? Fill(ShapeLooks.ColorOf(up ? Scheme("bg1") : Scheme("tx1", "tint", 95_000), colors))
        : Of(Flat(up ? level == 4 ? Scheme("bg1") : Scheme("tx1", "tint", 5_000) : Scheme("tx1", "tint", 95_000)));

    public ChartPaint ChangeLine => level == 5 ? None : GroupLine;

    /// <summary>Whether series have a shadow: the theme's first effects at the level with white edges, its richest where the fill is, too.</summary>
    public bool HasShadows => level switch { 1 => 1, 2 => 2, 3 or 5 => 3, _ => 0 } is > 0 and var effects && effects <= colors.Theme.EffectStyles.Count
        && colors.Theme.EffectStyles[effects - 1].Elements().Any(e => e.Name.LocalName == "effectLst" && BookWriter.Child(e, "outerShdw") != null);

    /// <summary>The color of texts: white on black.</summary>
    public RgbColor Text => ShapeLooks.ColorOf(Scheme(level == 5 ? "bg1" : "tx1"), colors);
}
