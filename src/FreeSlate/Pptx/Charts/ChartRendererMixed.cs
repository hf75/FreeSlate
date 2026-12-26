using System.Text;
using FreeSlate.Html;
using FreeSlate.Text;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// Pies and nets among series of other kinds, and points without an axis of their own (measured in Excel on 60 charts of three sizes, with and without titles and legends, and in its
/// print: xlsx/print/k-mixed).
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>How far the names around a net stand beyond the labels of the axes beside it.</summary>
    const double NetGap = 6;

    /// <summary>Whether pies or nets share the plot area with other groups of series.</summary>
    bool Mixed => Classic && model.Groups.Count > 1 && model.Groups.Exists(IsRound);

    static bool IsRound(ChartGroup group) => group.IsPie || group.IsRadar;

    List<ChartGroup> Nets => [.. model.Groups.Where(g => g.IsRadar)];

    /// <summary>The room of a plot area that holds a pie beside others: on every side a sixteenth less of the chart's smaller side, what its title and its legend take not counted.</summary>
    static Box WithPies(Box outer)
    {
        var less = (Math.Min(outer.W, outer.H) + 2 * PlotGap) / 16;
        return new Box(outer.X + less, outer.Y + less, Math.Max(1, outer.W - 2 * less), Math.Max(1, outer.H - 2 * less));
    }

    static Box Square(Box room)
    {
        var size = Math.Max(1, Math.Min(room.W, room.H));
        return new Box(room.X + (room.W - size) / 2, room.Y + (room.H - size) / 2, size, size);
    }

    /// <summary>
    /// The square that pies and nets share with the axes of the others, in the middle of the room the labels of these leave; a net has its names outside of it, 6 pt beyond the labels. A pie with a
    /// second plot takes the whole room.
    /// </summary>
    /// <param name="inner">The plot area inside the labels of the axes.</param>
    /// <param name="outer">The room with them.</param>
    Box SharedPlot(Box inner, Box outer, List<AxisLayout> axes)
    {
        if (Nets.Count > 0)
            return NetSquare(NetRoom(inner, outer, axes));
        return model.Groups.Exists(g => g.IsPie && g.Type != "ofPieChart") ? Square(inner) : inner;
    }

    /// <summary>The room of a net with its names beside the labels of axes.</summary>
    static Box NetRoom(Box inner, Box outer, List<AxisLayout> axes)
    {
        var sides = axes.Where(a => a is { HasLabels: true, Inside: false }).Select(a => a.Side).ToHashSet();
        var (left, top) = (sides.Contains("l") ? inner.X + NetGap : outer.X, sides.Contains("t") ? inner.Y + NetGap : outer.Y);
        var (right, bottom) = (sides.Contains("r") ? inner.Right - NetGap : outer.Right, sides.Contains("b") ? inner.Bottom - NetGap : outer.Bottom);
        return new Box(left, top, Math.Max(1, right - left), Math.Max(1, bottom - top));
    }

    Box NetSquare(Box room)
    {
        var (names, style, numbers) = NetTexts(Nets);
        var radius = names.Count > 0 ? NetNames(names, style, room).Radius
            : Math.Max(1, Math.Min(room.W / 2, room.H / 2 - (numbers.HasLabels ? Math.Max(0, LineHeight(numbers.Style) / 2 - EdgeGap) : 0)));
        return new Box(room.X + room.W / 2 - radius, room.Y + room.H / 2 - radius, 2 * radius, 2 * radius);
    }

    /// <summary>The names around the nets, none where they are not shown, and the axis of their numbers.</summary>
    (List<string> Names, TextStyle Style, AxisLayout Numbers) NetTexts(List<ChartGroup> groups)
    {
        var categories = model.Axes.Find(a => !a.IsValue && groups[0].AxisIds.Contains(a.Id));
        var values = model.Axes.Find(a => a.IsValue && groups[0].AxisIds.Contains(a.Id)) ?? model.Axes[0];
        var all = groups.SelectMany(g => g.Series).ToList();
        var count = all.Count == 0 ? 0 : all.Max(s => Math.Max(s.Values.Count, s.Categories.Count));
        var names = categories is { Deleted: false, TickLabelPosition: not "none" } ? CategoryNames(categories, all.Find(s => s.Categories.Count > 0), count) : [];
        return (names, Style(categories?.TxPr, "categoryAxis"), new AxisLayout { Axis = values, Groups = groups, Style = Style(values.TxPr, "valueAxis") });
    }

    /// <summary>Pies and nets without other series beside them.</summary>
    string Rounds(Box outer)
    {
        var svg = new StringBuilder();
        var net = Nets is { Count: > 0 } nets ? Net(nets, outer) : null;
        var box = PlotLayout()?.Box ?? (net != null ? NetSquare(outer) : Square(outer));
        var first = true;
        foreach (var pie in model.Groups.Where(g => g.IsPie))
        {
            var drawn = Shadowed(() => Pie(pie, pie.Type == "ofPieChart" ? PlotBox(outer, square: false) : box));
            if (first && net != null)
                flatPlot = Square(outer) with { X = box.X, Y = box.Y };
            svg.Append(first ? Grounded(drawn, roundPlot ?? PlotBox(outer, square: false), over: false) : drawn);
            first = false;
        }
        return net == null ? svg.ToString() : (first ? net.Ground : "") + net.Lines + svg + net.Series(Nets) + net.Axis;
    }

    // --- Points on the axes of others ------------------------------------------------------------------------------------

    /// <summary>
    /// The categories that points stand on by the place of each, the first at 1, on an axis of dates by its day: those of the axis they share with columns, lines or areas, or of the one that shows where
    /// their own does not.
    /// </summary>
    static Dictionary<ChartGroup, AxisLayout> PointsOnNames(List<ChartGroup> groups, List<AxisLayout> axes)
    {
        var found = new Dictionary<ChartGroup, AxisLayout>();
        foreach (var group in groups.Where(g => g.IsScatter))
        {
            var own = axes.Find(a => a.Axis.IsValue && a.Axis.Horizontal && group.AxisIds.Contains(a.Axis.Id));
            if (own is not { Visible: true } && axes.Find(a => a is { Axis: { IsValue: false, Horizontal: true } } && (own != null || group.AxisIds.Contains(a.Axis.Id))) is { } names)
                found[group] = names;
        }
        return found;
    }

    /// <summary>How many categories follow the last so that the points on them have their places.</summary>
    static int AheadOfPoints(AxisLayout names, IEnumerable<ChartGroup> points)
    {
        if (names.Categories == 0 || names.Groups.Exists(g => g.DatePlace != null))
            return 0;
        var last = points.SelectMany(g => g.Series).SelectMany(s => s.XValues).OfType<double>().DefaultIfEmpty(0).Max();
        return (int)Math.Clamp(Math.Ceiling(last - (names.Between ? 0.5 : 0) - 1e-9) - names.Categories, 0, MostPeriods);
    }
}
