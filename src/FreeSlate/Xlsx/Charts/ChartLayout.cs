using System.Xml;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Metafiles;

namespace FreeSlate.Xlsx;

/// <summary>What a part of a chart is, from the ground up.</summary>
public enum ChartPartKind
{
    /// <summary>The ground of the whole chart, where nothing else lies.</summary>
    ChartArea,
    /// <summary>What the axes enclose; the square around a pie or a net.</summary>
    PlotArea,
    /// <summary>The walls of a chart in three dimensions.</summary>
    Walls,
    Floor,
    MinorGridlines,
    MajorGridlines,
    /// <summary>An axis: its line, its marks and its labels.</summary>
    Axis,
    /// <summary>The names around a net.</summary>
    RadarLabels,
    DataTable,
    ErrorBars,
    /// <summary>The lines between the bars of a stacked chart, or from a pie to its second plot.</summary>
    SeriesLines,
    /// <summary>A series, or one of its points.</summary>
    Series,
    UpBars,
    DownBars,
    DropLines,
    HighLowLines,
    Trendline,
    /// <summary>The lines from labels that were moved to their points.</summary>
    LeaderLines,
    /// <summary>The formula or the R² of a trend line.</summary>
    TrendlineLabel,
    DataLabel,
    /// <summary>The label of the unit an axis counts in.</summary>
    UnitLabel,
    AxisTitle,
    Title,
    Legend,
    /// <summary>A line of the legend, its key and its name.</summary>
    LegendEntry,
    LegendKey,
    /// <summary>A shape somebody drew in the chart.</summary>
    Shape,
    /// <summary>The button of a field, in the chart of a pivot table.</summary>
    FieldButton,
}

/// <summary>A part of a chart where it is drawn (see <see cref="ChartLayout"/>). Places and sizes are in points from the chart's corner.</summary>
public sealed class ChartPart
{
    readonly List<Figure> figures = [];
    (double Left, double Top, double Right, double Bottom)? box, lines;

    internal ChartPart(ChartPartKind kind) => Kind = kind;

    public ChartPartKind Kind { get; }

    /// <summary>The series the part is one of or belongs to: that of a point, a label, a trend line, error bars or an entry of the legend. Null for others.</summary>
    public ChartSeries? Series { get; internal init; }

    /// <summary>The place of that series among all of the chart, from 0; −1 for none.</summary>
    public int SeriesIndex { get; internal init; } = -1;

    /// <summary>The place of the point in its series, from 0, of an entry of the legend, too, that stands for a slice; −1 for the whole series, which is all that areas and surfaces have.</summary>
    public int Point { get; internal init; } = -1;

    /// <summary>The axis the part is or belongs to: its title, its gridlines, the label of its unit. Null for others.</summary>
    public ChartAxis? Axis { get; internal init; }

    /// <summary>Whether that axis is one of the second axes, and whether it counts values.</summary>
    internal bool OnSecondAxis { get; init; }

    internal int AxisSort { get; init; } = 1;

    /// <summary>The place of the group the lines or bars belong to among those of the chart (<see cref="Chart.Groups"/>), from 0; −1 for others.</summary>
    public int Group { get; internal init; } = -1;

    /// <summary>Which one of its kind it is, from 0: the entry of the legend among those shown, the trend line of its series, the shape of the chart; of error bars 1 for those along the x values. −1 for others.</summary>
    public int Index { get; internal init; } = -1;

    /// <summary>For which fields of a pivot table a button stands, whose place among these <see cref="Index"/> tells; none for other parts.</summary>
    public ChartFieldButtons Buttons { get; internal init; }

    /// <summary>Which of the trend lines of the chart an entry of the legend stands for; −1 for none.</summary>
    internal int Trend { get; init; } = -1;

    /// <summary>Of a slice the end, the middle and the beginning of its rim, half way in at the beginning, its tip, half way in at the end, and of a ring the inner edge from the beginning to the end; null for others.</summary>
    internal IReadOnlyList<(double X, double Y)>? Slice { get; set; }

    /// <summary>
    /// Where a point itself stands on a line, in a net or among others, whatever is drawn of it: of an area its place on the edge, of a solid body the middle of its box. Null for others.
    /// </summary>
    public (double X, double Y)? Spot => Kind == ChartPartKind.Series && Told is { } told ? ((told.Left + told.Right) / 2, Series?.Kind is >= ChartKind.Area and <= ChartKind.Area3DPercent ? told.Top : (told.Top + told.Bottom) / 2) : null;

    /// <summary>Whether it is a point of a line, which counts at its own place before the pieces that meet there. Those of ribbons are told as if the chart were flat, and lie elsewhere.</summary>
    internal bool IsPoint => Kind == ChartPartKind.Series && Told is { } told && told.Left == told.Right && told.Top == told.Bottom && Series?.Kind != ChartKind.Line3D;

    /// <summary>The same with the way of an area down to its foot, or the size of the body.</summary>
    internal (double Left, double Top, double Right, double Bottom)? Told { get; set; }

    public double Left => Box.Left;

    public double Top => Box.Top;

    public double Width => Box.Right - Box.Left;

    public double Height => Box.Bottom - Box.Top;

    /// <summary>What it fills; of what only has lines, where these run.</summary>
    (double Left, double Top, double Right, double Bottom) Box => box ?? lines ?? default;

    /// <summary>Whether a place lies in what the part fills, or no farther from its lines than <paramref name="reach"/> points.</summary>
    public bool Contains(double x, double y, double reach = 3)
    {
        // Most places of a chart are far from most of its parts.
        if (box is null && lines is null || x < around.Left - reach || x > around.Right + reach || y < around.Top - reach || y > around.Bottom + reach)
            return false;
        foreach (var figure in figures)
        {
            if (figure.Contains(x, y, reach))
                return true;
        }
        return false;
    }

    /// <summary>Whether it is a column, a bar or an area, which lie under the axes; lines lie over them.</summary>
    internal bool IsGround => Kind == ChartPartKind.Series && Series?.Kind is >= ChartKind.Column and <= ChartKind.Bar3DPercent or >= ChartKind.Area and <= ChartKind.Area3DPercent;

    /// <summary>What it needs of the chart: all its figures with half the width of their lines.</summary>
    (double Left, double Top, double Right, double Bottom) around;

    internal void Add(Figure figure)
    {
        if (figure.Points.Count == 0)
            return;
        var (left, top, right, bottom) = (figure.Points.Min(p => p.X), figure.Points.Min(p => p.Y), figure.Points.Max(p => p.X), figure.Points.Max(p => p.Y));
        if (figure.Within is { } within)
        {
            (left, top, right, bottom) = (Math.Max(left, within.Left), Math.Max(top, within.Top), Math.Min(right, within.Right), Math.Min(bottom, within.Bottom));
            // Nothing of it is seen.
            if (left > right || top > bottom)
                return;
        }
        var wide = figure.Wide / 2;
        around = figures.Count == 0 ? (left - wide, top - wide, right + wide, bottom + wide)
            : (Math.Min(around.Left, left - wide), Math.Min(around.Top, top - wide), Math.Max(around.Right, right + wide), Math.Max(around.Bottom, bottom + wide));
        figures.Add(figure);
        ref var all = ref figure.Filled ? ref box : ref lines;
        all = all is { } before ? (Math.Min(before.Left, left), Math.Min(before.Top, top), Math.Max(before.Right, right), Math.Max(before.Bottom, bottom)) : (left, top, right, bottom);
    }

    /// <summary>An outline of straight pieces, cut at a box.</summary>
    /// <param name="Starts">Where the figures it is made of begin among the points.</param>
    internal sealed record Figure(List<(double X, double Y)> Points, List<int> Starts, bool Filled, double Wide, (double Left, double Top, double Right, double Bottom)? Within)
    {
        public bool Contains(double x, double y, double reach)
        {
            if (Within is { } box && (x < box.Left - reach || x > box.Right + reach || y < box.Top - reach || y > box.Bottom + reach))
                return false;
            var (turns, near) = (0, Filled ? Wide / 2 : Math.Max(Wide / 2, reach));
            for (var f = 0; f < Starts.Count; f++)
            {
                var (from, to) = (Starts[f], f + 1 < Starts.Count ? Starts[f + 1] : Points.Count);
                for (var i = from; i < to; i++)
                {
                    var (a, b) = (Points[i], Points[i + 1 < to ? i + 1 : from]);
                    // How often the outline runs around the place.
                    if (Filled && a.Y <= y != b.Y <= y && (b.X - a.X) * (y - a.Y) / (b.Y - a.Y) + a.X > x)
                        turns += b.Y > a.Y ? 1 : -1;
                    if (near > 0 && (i + 1 < to || Filled) && Distance(x, y, a, b) <= near)
                        return true;
                }
            }
            return turns != 0;
        }

        static double Distance(double x, double y, (double X, double Y) a, (double X, double Y) b)
        {
            var (dx, dy) = (b.X - a.X, b.Y - a.Y);
            var along = dx * dx + dy * dy is > 0 and var square ? Math.Clamp(((x - a.X) * dx + (y - a.Y) * dy) / square, 0, 1) : 0;
            var (ox, oy) = (x - a.X - along * dx, y - a.Y - along * dy);
            return Math.Sqrt(ox * ox + oy * oy);
        }
    }
}

/// <summary>
/// The parts of a chart where they are drawn: which one lies at a place, for a program that lets its users point at them, and where each of them stands
/// (<see cref="Chart.Layout"/>). Places are counted in points from the chart's corner.
/// <code>
/// var part = chart.Layout.At(120, 80);
/// if (part is { Kind: ChartPartKind.Series, Point: >= 0 })
///     Console.WriteLine($"{part.Series!.Name}, point {part.Point + 1}");
/// </code>
/// </summary>
public sealed class ChartLayout
{
    const double PointsPerPixel = 0.75;

    readonly List<ChartPart> parts = [];
    readonly Dictionary<(ChartPartKind, int, int), ChartPart> known = [];
    readonly Dictionary<string, (double Left, double Top, double Right, double Bottom)> cuts = [];
    readonly Chart chart;
    readonly IReadOnlyList<ChartSeries> series;
    readonly List<(string Id, ChartAxis Axis, bool Second, int Sort)> axes = [];

    internal ChartLayout(Chart chart, string drawn, double width, double height)
    {
        this.chart = chart;
        (Width, Height) = (width, height);
        series = chart.Series;
        foreach (var (axis, second, sort) in new[] { (chart.CategoryAxis, false, 1), (chart.ValueAxis, false, 2), (chart.SeriesAxis, false, 3), (chart.SecondCategoryAxis, true, 1), (chart.SecondValueAxis, true, 2) })
        {
            if (axis != null)
                axes.Add((chart.Extended ? sort.ToString(System.Globalization.CultureInfo.InvariantCulture) : Charts.ChartXml.Val(axis.Element, "axId") ?? "", axis, second, sort));
        }
        using (var reader = XmlReader.Create(new StringReader($"<svg xmlns:xlink=\"http://www.w3.org/1999/xlink\">{drawn}</svg>"), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
        {
            var root = XElement.Load(reader);
            foreach (var cut in root.Descendants("clipPath"))
            {
                if (cut.Element("rect") is { } rect && (string?)cut.Attribute("id") is { } id && Number(rect, "x") is var x && Number(rect, "y") is var y)
                    cuts[id] = (x, y, x + Number(rect, "width"), y + Number(rect, "height"));
            }
            Read(root, Matrix.Scale(PointsPerPixel, PointsPerPixel), null, null);
        }
        for (var i = 0; i < chart.Shapes.Count; i++)
        {
            var (shape, part) = (chart.Shapes[i], new ChartPart(ChartPartKind.Shape) { Index = i });
            part.Add(new ChartPart.Figure([(shape.Left, shape.Top), (shape.Left + shape.Width, shape.Top), (shape.Left + shape.Width, shape.Top + shape.Height), (shape.Left, shape.Top + shape.Height)], [0], true, 0, null));
            parts.Add(part);
        }
    }

    /// <summary>The size of the chart in points.</summary>
    public double Width { get; }

    public double Height { get; }

    /// <summary>The parts of the chart that are drawn, in the order in which they are.</summary>
    public IReadOnlyList<ChartPart> Parts => parts;

    /// <summary>
    /// The part that lies at a place, as Excel chooses it: labels and titles before lines, these before columns and points, all of them before the areas they stand on. Null for a place out of the chart.
    /// The key of a legend's entry is told as the entry (<see cref="ChartPartKind.LegendEntry"/>); <see cref="Parts"/> has it by itself.
    /// </summary>
    /// <param name="x">Points from the left edge of the chart.</param>
    /// <param name="y">Points from its upper edge.</param>
    /// <param name="reach">How far from a line one still points at it, in points. Excel lets one miss it by four pixels.</param>
    public ChartPart? At(double x, double y, double reach = 3)
    {
        var (found, rank) = ((ChartPart?)null, -1.0);
        foreach (var part in parts)
        {
            if (part.Kind == ChartPartKind.LegendKey)
                continue;
            // Columns and areas lie between the gridlines and the axes (measured: at its foot a column belongs to the axis), and where two pieces of a line meet the point itself counts.
            var own = part.IsGround ? (int)ChartPartKind.Axis - 0.5 : (int)part.Kind;
            if (part.IsPoint && part.Spot is { } spot && Math.Abs(spot.X - x) <= reach && Math.Abs(spot.Y - y) <= reach)
                own += 0.5;
            else if (own < rank || !part.Contains(x, y, reach))
                continue;
            if (own >= rank)
                (found, rank) = (part, own);
        }
        return found;
    }

    /// <summary>The part of a kind: a point of a series, an entry of the legend, the title. Null where the chart draws none.</summary>
    /// <param name="series">The place of the series among all, from 0, where the kind belongs to one.</param>
    /// <param name="number">The place of the point in it, or which one of its kind it is, from 0.</param>
    public ChartPart? Find(ChartPartKind kind, int series = -1, int number = -1) =>
        parts.Find(p => p.Kind == kind && (series < 0 || p.SeriesIndex == series) && (number < 0 || (kind is ChartPartKind.Series or ChartPartKind.DataLabel ? p.Point : p.Index) == number));

    void Read(XElement element, Matrix at, (double Left, double Top, double Right, double Bottom)? within, ChartPart? part)
    {
        foreach (var child in element.Elements())
        {
            var name = child.Name.LocalName;
            if (name == "g")
            {
                var (inner, cut) = (at, within);
                if ((string?)child.Attribute("transform") is { } moved)
                    inner = Moved(moved).Then(at);
                if ((string?)child.Attribute("clip-path") is { Length: > 6 } path && cuts.TryGetValue(path[5..^1], out var box))
                {
                    var ((left, top), (right, bottom)) = (inner.Map((box.Left, box.Top)), inner.Map((box.Right, box.Bottom)));
                    cut = cut is { } before ? (Math.Max(before.Left, left), Math.Max(before.Top, top), Math.Min(before.Right, right), Math.Min(before.Bottom, bottom)) : (left, top, right, bottom);
                }
                Read(child, inner, cut, PartOf(child) ?? part);
                continue;
            }
            if (part == null || Outline(child, name, at) is not { Count: > 0 } pieces)
                continue;
            var sort = (string?)child.Attribute("class");
            if (sort is "spot" or "body")
            {
                var (one, other) = (pieces[0].First, pieces[sort == "spot" ? 1 : 2].First);
                part.Told = (Math.Min(one.X, other.X), Math.Min(one.Y, other.Y), Math.Max(one.X, other.X), Math.Max(one.Y, other.Y));
                continue;
            }
            if (sort == "slice")
            {
                part.Slice = [.. pieces.Select(p => p.First)];
                continue;
            }
            var isZone = sort == "zone";
            var closed = isZone ? pieces[^1].Kind == 'Z' : (string?)child.Attribute("fill") != "none" && name != "line";
            var wide = child.Attribute("stroke") is { Value: not "none" } ? Math.Max(Number(child, "stroke-width"), child.Attribute("stroke-width") == null ? 1 : 0) * Math.Sqrt(Math.Abs(at.A * at.D - at.B * at.C)) : 0;
            var (points, starts) = Straight(pieces);
            part.Add(new ChartPart.Figure(points, starts, closed, wide, within));
        }
    }

    /// <summary>The part a group of the drawing says it is.</summary>
    ChartPart? PartOf(XElement group)
    {
        ChartPartKind kind;
        int of, number;
        if (group.Attribute("data-part") is { } mark)
            (kind, of, number) = ((ChartPartKind)(int)mark, (int)group.Attribute("data-of")!, (int)group.Attribute("data-number")!);
        else if (group.Attribute("data-ser") is { } own)
            (kind, of, number) = (ChartPartKind.Series, (int)own, (int?)group.Attribute("data-pt") ?? -1);
        else
            return null;
        if (known.TryGetValue((kind, of, number), out var part))
            return part;
        var belongs = kind is ChartPartKind.Series or ChartPartKind.DataLabel or ChartPartKind.Trendline or ChartPartKind.TrendlineLabel or ChartPartKind.ErrorBars or ChartPartKind.LeaderLines or ChartPartKind.LegendEntry or ChartPartKind.LegendKey;
        var axis = kind is ChartPartKind.Axis or ChartPartKind.AxisTitle or ChartPartKind.UnitLabel or ChartPartKind.MajorGridlines or ChartPartKind.MinorGridlines
            ? axes.Find(a => a.Id == of.ToString(System.Globalization.CultureInfo.InvariantCulture)) : default;
        var pointed = kind is ChartPartKind.Series or ChartPartKind.DataLabel;
        part = new ChartPart(kind)
        {
            Series = belongs ? series.ElementAtOrDefault(of) : null,
            SeriesIndex = belongs ? of : -1,
            Point = pointed ? number : (int?)group.Attribute("data-point") ?? -1,
            Index = pointed ? -1 : number,
            Trend = (int?)group.Attribute("data-trend") ?? -1,
            Axis = axis.Axis,
            OnSecondAxis = axis.Second,
            AxisSort = axis.Sort,
            Group = belongs || axis.Axis != null || kind == ChartPartKind.FieldButton ? -1 : of,
            Buttons = kind == ChartPartKind.FieldButton ? of switch { 1 => ChartFieldButtons.Axis, 2 => ChartFieldButtons.Legend, 3 => ChartFieldButtons.Filters, _ => ChartFieldButtons.Values } : ChartFieldButtons.None,
        };
        parts.Add(known[(kind, of, number)] = part);
        return part;
    }

    static double Number(XElement element, string name) =>
        double.TryParse((string?)element.Attribute(name), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var number) ? number : 0;

    static List<PathData.Piece>? Outline(XElement shape, string name, Matrix at)
    {
        if ((string?)shape.Attribute("transform") is { } moved)
            at = Moved(moved).Then(at);
        double Said(string attribute) => Number(shape, attribute);
        switch (name)
        {
            case "path":
                return PathData.Read((string?)shape.Attribute("d") ?? "", at);
            case "rect" or "image":
                var (x, y, w, h) = (Said("x"), Said("y"), Said("width"), Said("height"));
                return [new('M', at.Map((x, y))), new('L', at.Map((x + w, y))), new('L', at.Map((x + w, y + h))), new('L', at.Map((x, y + h))), new('Z', default)];
            case "circle":
                return PathData.Ellipse(Said("cx"), Said("cy"), Said("r"), Said("r"), at);
            case "ellipse":
                return PathData.Ellipse(Said("cx"), Said("cy"), Said("rx"), Said("ry"), at);
            case "line":
                return [new('M', at.Map((Said("x1"), Said("y1")))), new('L', at.Map((Said("x2"), Said("y2"))))];
            case "polygon" or "polyline":
                return PathData.Read($"M{(string?)shape.Attribute("points")}{(name == "polygon" ? "Z" : "")}", at);
            default:
                return null;
        }
    }

    /// <summary>The points of an outline, its curves in eight straight pieces each.</summary>
    static (List<(double X, double Y)> Points, List<int> Starts) Straight(List<PathData.Piece> pieces)
    {
        var (points, starts) = (new List<(double X, double Y)>(), new List<int>());
        foreach (var piece in pieces)
        {
            switch (piece.Kind)
            {
                case 'M':
                    starts.Add(points.Count);
                    points.Add(piece.First);
                    break;
                case 'L':
                    points.Add(piece.First);
                    break;
                case 'C':
                    var from = points[^1];
                    for (var k = 1; k <= 8; k++)
                    {
                        var (t, u) = (k / 8.0, 1 - k / 8.0);
                        double On(double a, double b, double c, double d) => u * u * u * a + 3 * u * u * t * b + 3 * u * t * t * c + t * t * t * d;
                        points.Add((On(from.X, piece.First.X, piece.Second.X, piece.End.X), On(from.Y, piece.First.Y, piece.Second.Y, piece.End.Y)));
                    }
                    break;
                case 'Z' when starts.Count > 0:
                    points.Add(points[starts[^1]]);
                    break;
            }
        }
        return (points, starts);
    }

    /// <summary>The transforms of SVG the drawing uses: translate, rotate, scale and matrix, of which the last named is done first.</summary>
    static Matrix Moved(string transform)
    {
        var all = Matrix.Identity;
        foreach (var step in transform.Split(')', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var open = step.IndexOf('(');
            var n = step[(open + 1)..].Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(v => double.Parse(v, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
            all = (step[..open].Trim() switch
            {
                "translate" => Matrix.Translate(n[0], n.Length > 1 ? n[1] : 0),
                "scale" => Matrix.Scale(n[0], n.Length > 1 ? n[1] : n[0]),
                "rotate" when n.Length > 2 => Matrix.Translate(-n[1], -n[2]).Then(Matrix.Rotate(n[0])).Then(Matrix.Translate(n[1], n[2])),
                "rotate" => Matrix.Rotate(n[0]),
                "matrix" => new Matrix(n[0], n[1], n[2], n[3], n[4], n[5]),
                _ => Matrix.Identity,
            }).Then(all);
        }
        return all;
    }
}

public sealed partial class Chart
{
    ((int, int, int, int, int) Stamp, double Width, double Height, ChartLayout Layout)? laid;

    /// <summary>
    /// Where the parts of the chart are drawn, and which one lies at a place. It is kept until something of the workbook changes; ask for it anew then.
    /// </summary>
    public ChartLayout Layout
    {
        get
        {
            var (stamp, width, height) = (Sheet.Workbook.Stamp, Math.Max(1, Drawing.Width), Math.Max(1, Drawing.Height));
            if (laid is { } kept && kept.Stamp == stamp && kept.Width == width && kept.Height == height)
                return kept.Layout;
            var layout = Painting.SheetDrawings.Layout(this, width, height);
            laid = (stamp, width, height, layout);
            return layout;
        }
    }
}
