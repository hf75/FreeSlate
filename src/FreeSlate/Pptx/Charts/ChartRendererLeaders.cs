using System.Xml.Linq;
using FreeSlate.Drawing;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The lines from points to their labels where those were moved away by hand (catalog: chart.labels), as Excel, PowerPoint and Word
/// draw them alike (measured on 280 labels of all kinds of charts: xlsx/print/c-leaders).
/// </summary>
public sealed partial class ChartRenderer
{
    const double LeaderStroke = 4.5;        // the end of a line in the direction in which it comes to its label
    const double LeaderReach = 1.5;         // the lines of pies end so far from the letters
    const double LeaderAside = 1 * Pixel;   // and go by labels kept so far from the chart's sides
    const double LeaderAbove = 3 * Pixel;   // and from its top and bottom

    /// <summary>
    /// How the lines to the labels of a series look, null where it has none: pies say it in c:showLeaderLines, the others in an
    /// extension of Office 2013. Without a look of their own they have that of the chart's style part, else they are black.
    /// </summary>
    Outline? Leader(ChartGroup group, List<XElement> layers)
    {
        XElement? look;
        if (group.IsPie)
        {
            if (layers.FirstOrDefault(l => l.Name.LocalName == "dLbls") is not { } all || !model.Says(all, "showLeaderLines"))
                return null;
            look = layers.Select(l => l.Element(Ns.C + "leaderLines")).FirstOrDefault(e => e != null);
        }
        else
        {
            XElement? Said(string name) => layers.Select(l => l.Element(Ns.C + "extLst")?.Elements().Elements().FirstOrDefault(e => e.Name.LocalName == name)).FirstOrDefault(e => e != null);
            if (Said("showLeaderLines") is not { } shown || shown.Attribute("val")?.Value is "0" or "false")
                return null;
            look = Said("leaderLines");
        }
        var line = look?.Element(Ns.C + "spPr")?.Element(Ns.A + "ln") ?? chartStyle?.Element(Ns.Cs + "leaderLine")?.Element(Ns.Cs + "spPr")?.Element(Ns.A + "ln");
        return line != null
            ? OutlineReader.Merge([(line, colors)])
            : new Outline(9525, new SolidFill(colors.Resolve(Scheme("tx1"))), "solid", "flat", "round", 8, "sng");
    }

    /// <summary>
    /// The line from a point to its label, if that was moved and lies clear of the point's shape. It begins at the one of some places
    /// that is next to the label, and ends in a level stroke at the middle of the label's side, or right at the middle of its lower or
    /// upper edge where the stroke has no room beside the point.
    /// </summary>
    /// <param name="shape">The outline of the shape of the point, null for one without.</param>
    void LeaderTo(LabelSpec spec, Box label, IReadOnlyList<(double X, double Y)> from, IReadOnlyList<(double X, double Y)>? shape = null)
    {
        if (spec.Manual == null || spec.Leader is not { Visible: true } outline || shape != null && Touches(shape, label))
            return;
        var (x, y) = from.MinBy(p => Far(p.X - label.X, label.W) + Far(p.Y - label.Y, label.H));
        static double Far(double at, double length) => Math.Pow(Math.Max(0, Math.Max(-at, at - length)), 2);
        var (middle, level) = (label.X + label.W / 2, label.Y + label.H / 2);
        if (x < label.X - LeaderStroke)
            dataLabels.Append(Mark(ChartPartKind.LeaderLines, LeaderLine(outline, [(x, y), (label.X - LeaderStroke, level), (label.X, level)]), spec.Ser));
        else if (x > label.Right + LeaderStroke)
            dataLabels.Append(Mark(ChartPartKind.LeaderLines, LeaderLine(outline, [(x, y), (label.Right + LeaderStroke, level), (label.Right, level)]), spec.Ser));
        else if (y < label.Y - LeaderStroke || y > label.Bottom + LeaderStroke)
            dataLabels.Append(Mark(ChartPartKind.LeaderLines, LeaderLine(outline, [(x, y), (middle, y < label.Y ? label.Y : label.Bottom)]), spec.Ser));
    }

    /// <summary>
    /// The line from the middle of a slice's edge to the letters of its label: to the baseline of the line of them next to it, ending in
    /// a level stroke before the first or behind the last of them, or straight up or down to the letters above or below it. Where there
    /// is no room for the stroke it goes without. Labels at the edge of the chart are taken as if they kept a little off it. No line
    /// leads across the pie.
    /// </summary>
    string PieLeader(PieOutline pie, Outline outline, LabelSpec spec, LabelLines label, Box box, double x, double y)
    {
        box = box with { X = Kept(box.X, box.W, width, LeaderAside), Y = Kept(box.Y, box.H, height, LeaderAbove) };
        static double Kept(double at, double length, double whole, double off) => Math.Clamp(at, off, Math.Max(off, whole - off - length));
        var next = LinesIn(spec, label, box).MinBy(line => Math.Abs(line.Base - y));
        var points = new List<(double X, double Y)> { (x, y) };
        if (x >= next.Left && x <= next.Right)
        {
            var (end, stroke) = y < next.Base ? (next.Top, next.Top - LeaderStroke) : (next.Bottom, next.Bottom + LeaderStroke);
            if (y < next.Base ? stroke > y : stroke < y)
                points.Add((x, stroke));
            points.Add((x, end));
        }
        else
        {
            var (end, stroke) = x < next.Left ? (next.Left - LeaderReach, next.Left - LeaderReach - LeaderStroke) : (next.Right + LeaderReach, next.Right + LeaderReach + LeaderStroke);
            if (x < next.Left ? stroke > x : stroke < x)
                points.Add((stroke, next.Base));
            points.Add((end, next.Base));
        }
        return Clear(pie, new Box((x + points[1].X) / 2, (y + points[1].Y) / 2, 0, 0), 0) ? LeaderLine(outline, points) : "";
    }

    /// <summary>
    /// The lines of a label in its box: where the letters of each begin and end, its baseline, and how far up and down it reaches. The
    /// letters of a turned label count as one line in its middle.
    /// </summary>
    static List<(double Left, double Right, double Base, double Top, double Bottom)> LinesIn(LabelSpec spec, LabelLines label, Box box)
    {
        box = TextRoom(spec, label, box);
        var block = label.Block;
        var insets = block?.Insets ?? spec.Insets;
        var sized = spec.Given != null;
        if (spec.Turn != 0 || block?.Columns != null)
            return [(box.X + insets.L, box.Right - insets.R, box.Y + box.H / 2, box.Y + insets.T, box.Bottom - insets.B)];
        var lines = block != null
            ? block.Layout.Lines.Select(l => (Wide: l.Width, High: RichLineHeight(l), Rise: l.Runs.Select(r => BoxedAscent(r.Style)).DefaultIfEmpty(0).Max(), Side: block.SideOf(l))).ToList()
            : label.Lines.Select(l => (Wide: Width(l, spec.Style), High: BoxedLine(spec.Style), Rise: BoxedAscent(spec.Style), spec.Side)).ToList();
        var left = box.X + LabelKeyRoom(spec) + insets.L;
        var room = Math.Max(box.Right - insets.R - left, lines.Max(l => l.Wide));
        var top = box.Y + insets.T + (box.H - insets.T - insets.B - lines.Sum(l => l.High)) / 2;
        var result = new List<(double Left, double Right, double Base, double Top, double Bottom)>();
        foreach (var (wide, high, rise, side) in lines)
        {
            // In a box of a size of its own a line is as wide as that.
            var x = sized ? left : left + From(room, wide, side);
            result.Add((x, x + (sized ? room : wide), top + rise, top, top + high));
            top += high;
        }
        return result;
    }

    string LeaderLine(Outline outline, List<(double X, double Y)> points) =>
        $"<path d=\"{string.Concat(points.Select((p, i) => $"{(i == 0 ? 'M' : 'L')}{Px(p.X)} {Px(p.Y)}"))}\" fill=\"none\"{paint.Stroke(outline, 0, 0, defs)}/>";

    /// <summary>Whether a shape and a box share more than an edge.</summary>
    static bool Touches(IReadOnlyList<(double X, double Y)> shape, Box box)
    {
        var (x0, y0, x1, y1) = (box.X + 0.1, box.Y + 0.1, box.Right - 0.1, box.Bottom - 0.1);
        var (cx, cy, inside) = ((x0 + x1) / 2, (y0 + y1) / 2, false);
        for (var i = 0; i < shape.Count; i++)
        {
            var (a, b) = (shape[i], shape[(i + 1) % shape.Count]);
            if (a.Y > cy != b.Y > cy && cx < a.X + (cy - a.Y) / (b.Y - a.Y) * (b.X - a.X))
                inside = !inside;
            // The part of the edge between each two sides of the box.
            var (from, to) = (0.0, 1.0);
            foreach (var (at, way, least, most) in new[] { (a.X, b.X - a.X, x0, x1), (a.Y, b.Y - a.Y, y0, y1) })
            {
                if (Math.Abs(way) < 1e-9)
                {
                    if (at < least || at > most)
                        from = 2;
                    continue;
                }
                var (one, other) = ((least - at) / way, (most - at) / way);
                (from, to) = (Math.Max(from, Math.Min(one, other)), Math.Min(to, Math.Max(one, other)));
            }
            if (from <= to)
                return true;
        }
        return inside;
    }

    /// <summary>The outline of a part of a ring, or of a whole circle, by many points.</summary>
    static List<(double X, double Y)> RingPart(double cx, double cy, double outer, double inner, double start, double sweep)
    {
        var steps = Math.Max(2, (int)Math.Ceiling(sweep / 6));
        (double X, double Y) At(int i, double r) => (start + sweep * i / steps) * Math.PI / 180 is var a ? (cx + r * Math.Sin(a), cy - r * Math.Cos(a)) : default;
        var points = Enumerable.Range(0, steps + 1).Select(i => At(i, outer)).ToList();
        if (inner > 0)
            points.AddRange(Enumerable.Range(0, steps + 1).Reverse().Select(i => At(i, inner)));
        else if (sweep < 360)
            points.Add((cx, cy));
        return points;
    }

    /// <summary>The four corners of a box, and the middles of its sides.</summary>
    static (List<(double X, double Y)> Corners, List<(double X, double Y)> Middles) Frame(Box box)
    {
        var (x, y) = (box.X + box.W / 2, box.Y + box.H / 2);
        return ([(box.X, box.Y), (box.Right, box.Y), (box.Right, box.Bottom), (box.X, box.Bottom)], [(x, box.Y), (x, box.Bottom), (box.X, y), (box.Right, y)]);
    }
}
