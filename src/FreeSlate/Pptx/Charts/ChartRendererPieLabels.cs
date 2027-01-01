using FreeSlate.Drawing;
using FreeSlate.Text;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// Where the data labels of pies stand (catalog: chart.labels). The best fit was measured in Excel on 1,400 labels of slices of 8 to
/// 330 degrees in charts of 120 to 400 pt with letters of 7 to 24 pt (xlsx/print/c-pielabels), the other places on PowerPoint's
/// boxes of labels in pies turned by steps of 5 degrees (local/pieangles, local/piebestfit). The same rules hold on the page for the
/// slices of pies in space (xlsx/print/c-pielabels3d).
/// </summary>
public sealed partial class ChartRenderer
{
    const double PieOutsideGapX = 0.0509, PieOutsideGapY = 0.04;   // × r, outside labels off the edge
    const double PieOutsideTurn = 3.05;       // outside labels straddle the ray within atan(1 / 3.05) of the vertical
    const double PieInEndMargin = 0.037;      // × r, inEnd labels inside the edge
    const double Pixel = 0.75;                // widths of labels at their best fit are whole pixels of 1/96 inch
    const int PieFitTries = 4;                // the widths a label at its best fit is broken at
    const double PieFitStep = 0.18;           // each narrower than the one before by this share of the first
    const double PieFitMargin = 5 * Pixel;    // labels at their best fit from the edge of the slice
    const double PieBesideGap = 2.4;          // such labels beside the pie from its edge
    const double PieBesideFrame = 3.9;        // and from the edge of the chart
    const double PieBesideApart = 3;          // and from each other
    const double PieBesidePushed = 0.6;       // and from the pie where they were pushed
    const double PieBesideWay = 0.75;         // no farther than this share of the highest of them
    const double PieBesideAxis = 12;          // degrees off an axis up to which they hang by the middle of a side

    /// <summary>
    /// A slice as it lies on the page: its tip, the way from there to the middle of its rim, the place at half of its radius, the
    /// directions of its two sides, the angle of its middle and its sweep in degrees, and the outline of the pie.
    /// </summary>
    sealed record PieSlice((double X, double Y) Tip, (double X, double Y) Ray, (double X, double Y) Half, (double X, double Y) First, (double X, double Y) Last,
        double Middle, double Sweep, PieOutline Outline)
    {
        /// <summary>The ellipse the rim of a pie in space is on the page.</summary>
        public (double X, double Y, double Rx, double Ry)? Rim { get; init; }

        /// <summary>The tip and the way to the middle of the rim at the pie's lower edge.</summary>
        public required ((double X, double Y) Tip, (double X, double Y) Ray) Below { get; init; }

        /// <summary>What labels outside go by: the lower edge for slices at the front, their middle at least so many degrees before the tip.</summary>
        public ((double X, double Y) Tip, (double X, double Y) Ray) Edge(double angle) =>
            (Middle % 360 + 360) % 360 is var middle && middle >= 90 + angle && middle <= 270 - angle ? Below : (Tip, Ray);
    }

    /// <summary>The outline of a pie around its middle: the half of an ellipse above, that of another below, each with its own level.</summary>
    sealed record PieOutline(double X, double Y, (double Y, double Rx, double Ry) Upper, (double Y, double Rx, double Ry) Lower)
    {
        /// <summary>How far a box is from the middle of the half beside it, across and down, and the radii of that half with a gap.</summary>
        public (double Nx, double Ny, double Rx, double Ry) From(double x, double y, double w, double h)
        {
            var below = y > Y;
            var half = below ? Lower : Upper;
            return (Math.Abs(x - X) - w / 2, (below ? y - half.Y : half.Y - y) - h / 2, half.Rx + PieBesidePushed, half.Ry + PieBesidePushed);
        }
    }

    /// <summary>A slice of a flat pie.</summary>
    static PieSlice FlatSlice(double cx, double cy, double r, double start, double sweep)
    {
        (double X, double Y) Way(double angle, double length) => (length * Math.Sin(angle * Math.PI / 180), -length * Math.Cos(angle * Math.PI / 180));
        var (middle, half) = (start + sweep / 2, HalfSweep(sweep));
        var (ray, middleOfIt) = (Way(middle, r), Way(middle, r / 2));
        return new PieSlice((cx, cy), ray, (cx + middleOfIt.X, cy + middleOfIt.Y), Way(middle - half, 1), Way(middle + half, 1), middle, sweep,
            new PieOutline(cx, cy, (cy, r, r), (cy, r, r))) { Below = ((cx, cy), ray) };
    }

    /// <summary>Half of the angle a slice counts with where labels look for room in it: no more than half of the pie.</summary>
    static double HalfSweep(double sweep) => Math.Min(sweep, 179.9) / 2;

    /// <summary>
    /// Places a pie slice's data label. On the slice's middle ray: ctr at half the radius; inEnd where the ray leaves the label
    /// 3.7 % of the radius inside the edge. Outside (outEnd, moved labels before their offset) the label's inner edges keep 4 % of
    /// the radius vertically and 5.1 % horizontally off the edge's point, the label straddling the ray near the axes (horizontally
    /// within 18° of the vertical by (1 − 3.05 tan φ) / 2 of its width, vertically within 45° of the horizontal by (1 − cot φ) / 2
    /// of its height). Labels stay inside the chart; to a moved label clear of the pie leads a line (see <see cref="PieLeader"/>).
    /// For bestFit see <see cref="BestFit"/>.
    /// </summary>
    /// <param name="beside">Takes the labels that find no room in their slices, for <see cref="DrawBeside"/>.</param>
    void PieLabel(LabelSpec spec, ChartSeries series, int point, double value, double total, PieSlice slice, List<PieText> beside)
    {
        var label = LabelText(spec, series, point, value, total);
        var position = spec.Position ?? "bestFit";
        if (position == "bestFit" && spec.Manual == null)
        {
            var (text, fits) = BestFit(spec, label, LabelPieces(spec, series, point, value, total), slice);
            if (fits)
                Draw(text, text.X, text.Y);
            else
                beside.Add(text);
            return;
        }
        var (w, h) = LabelSize(spec, label);
        var ((cx, cy), ray) = position == "inEnd" ? (slice.Tip, slice.Ray) : slice.Edge(0);
        var r = Math.Max(1e-9, Math.Sqrt(ray.X * ray.X + ray.Y * ray.Y));
        var (ux, uy) = (ray.X / r, ray.Y / r);
        var (ax, ay) = (Math.Abs(ux), Math.Abs(uy));

        Box Around(double x, double y) => new(x - w / 2, y - h / 2, w, h);
        Box Outside()
        {
            var tan = ay < 1e-9 ? double.MaxValue : ax / ay;
            var shareX = Math.Max(-0.01, (1 - PieOutsideTurn * tan) / 2);
            var shareY = ax < 1e-9 ? 0 : Math.Max(0, (1 - ay / ax) / 2);
            var innerX = (1 + PieOutsideGapX) * r * ax - w * shareX;
            var innerY = (1 + PieOutsideGapY) * r * ay - h * shareY;
            return Around(cx + Math.Sign(ux) * (innerX + w / 2), cy + Math.Sign(uy) * (innerY + h / 2));
        }
        Box Inside()
        {
            var leave = Math.Min(ax > 1e-9 ? w / 2 / ax : double.MaxValue, ay > 1e-9 ? h / 2 / ay : double.MaxValue);
            var distance = r * (1 - PieInEndMargin) - leave;
            return Around(cx + ux * distance, cy + uy * distance);
        }
        var moved = Moved(spec, position switch
        {
            "ctr" => Around(slice.Half.X, slice.Half.Y),
            "inEnd" => Inside(),
            _ => Outside(),
        });
        moved = moved with { X = Math.Clamp(moved.X, 0, Math.Max(0, width - moved.W)), Y = Math.Clamp(moved.Y, 0, Math.Max(0, height - moved.H)) };
        var labelStart = dataLabels.Length;
        if (spec.Manual != null && spec.Leader is { Visible: true } leader && Clear(slice.Outline, moved))
            dataLabels.Append(Mark(ChartPartKind.LeaderLines, PieLeader(slice.Outline, leader, spec, label, moved, cx + ray.X, cy + ray.Y), spec.Ser));
        DrawLabel(spec, label, moved.X, moved.Y, labelStart, OnRim(slice));
    }

    /// <summary>The middle of a slice's outer edge, in space that of its upper face, where the tail of its label points.</summary>
    static (double X, double Y) OnRim(PieSlice slice) => (slice.Tip.X + slice.Ray.X, slice.Tip.Y + slice.Ray.Y);

    /// <summary>Whether a box keeps so far from a pie.</summary>
    static bool Clear(PieOutline outline, Box box, double apart = PieBesidePushed)
    {
        var (nx, ny, rx, ry) = outline.From(box.X + box.W / 2, box.Y + box.H / 2, box.W, box.H);
        return Math.Pow(Math.Max(0, nx) / (rx - PieBesidePushed + apart), 2) + Math.Pow(Math.Max(0, ny) / (ry - PieBesidePushed + apart), 2) > 1;
    }

    /// <summary>
    /// A label at its best fit in or beside a pie: its lines and the middle (X, Y) and the size of its text as it was reckoned,
    /// with the key of the legend but without insets. The lines are drawn from its upper left corner.
    /// </summary>
    /// <param name="Spec">The label.</param>
    /// <param name="Label">Its lines.</param>
    /// <param name="Pie">The outline of the pie.</param>
    /// <param name="W">The width of its text.</param>
    /// <param name="H">The height of its text.</param>
    /// <param name="X">The middle of its text.</param>
    /// <param name="Y">The middle of its text.</param>
    /// <param name="Tip">The middle of the slice's edge, where the tail of a callout points.</param>
    sealed record PieText(LabelSpec Spec, LabelLines Label, PieOutline Pie, double W, double H, double X, double Y, (double X, double Y) Tip);

    /// <summary>
    /// The best fit: the text broken at a fifth of the chart's width goes into the slice if it has room there (see <see cref="InSlice"/>),
    /// else the text broken at the next of four widths, each narrower by 18 % of the first; only the first may break a word. Its lines
    /// are then broken anew at that width less the label's insets, which may give more of them. A text without room hangs on a point
    /// 2.4 pt off the middle of the slice's edge: by the corner next to it, close to the axes by the middle of a side.
    /// </summary>
    (PieText Text, bool Fits) BestFit(LabelSpec spec, LabelLines label, List<string> pieces, PieSlice slice)
    {
        var (edges, line) = (spec.Insets.L + spec.Insets.R, BoxedLine(spec.Style));
        var key = spec.Key == null ? 0 : LabelKeyRoom(spec) + spec.Insets.L;
        var plain = spec.Turn == 0 && spec.Given == null && label.Block == null;
        var breaks = plain && !double.IsInfinity(spec.MaxWidth);
        var widest = breaks ? Math.Floor((spec.MaxWidth + edges) / Pixel + 1e-6) : 0;
        var tip = OnRim(slice);
        PieText? first = null;
        for (var n = 0; n < (breaks ? PieFitTries : 1); n++)
        {
            var drawn = label;
            List<Box> lines;
            if (breaks)
            {
                var room = Pixel * (widest - n * Math.Floor(PieFitStep * widest));
                var broken = WrapLabel(pieces, spec with { MaxWidth = room });
                if (n > 0 && (broken.Cut || pieces.Any(p => Width(p.TrimEnd(), spec.Style) > room)))
                    break;
                lines = [.. broken.Lines.Select((l, i) => (Wide: Width(l, spec.Style), i)).Select(l => new Box(-l.Wide / 2, (l.i - broken.Lines.Count / 2.0) * line, l.Wide, line))];
                drawn = WrapLabel(pieces, spec with { MaxWidth = Math.Max(1, room - edges) });
            }
            else
            {
                var (w, h) = LabelSize(spec, label);
                (w, h) = (w - LabelKeyRoom(spec) - edges, h - spec.Insets.T - spec.Insets.B);
                lines = [new Box(-w / 2, -h / 2, w, h)];
            }
            var (wide, high) = (lines.Max(l => l.W) + key, lines[^1].Bottom - lines[0].Y);
            // Of a label in the form of a shape the whole shape counts.
            if (spec.Form != null)
                (wide, high) = LabelSize(spec, drawn);
            if (key > 0 || spec.Form != null)
                lines = [new Box(-wide / 2, -high / 2, wide, high)];
            if (InSlice(lines, slice) is { } place)
                return (new PieText(spec, drawn, slice.Outline, wide, high, place.X, place.Y, tip), true);
            first ??= new PieText(spec, drawn, slice.Outline, wide, high, 0, 0, tip);
        }
        var ((cx, cy), ray) = slice.Edge(PieBesideAxis);
        var length = Math.Sqrt(ray.X * ray.X + ray.Y * ray.Y);
        var (ux, uy) = (ray.X / length, ray.Y / length);
        // The angle off an axis from which it hangs by its corner: closer for thin slices.
        var corner = 17 + 13 * Math.Clamp((slice.Sweep - 8) / 8, 0, 1);
        var turn = Math.Abs((slice.Middle % 180 + 180) % 180 - 90);
        double Corner(double angle) => 0.5 * Math.Clamp((angle - PieBesideAxis) / (corner - PieBesideAxis), 0, 1);
        var hung = first! with
        {
            X = cx + (length + PieBesideGap) * ux + Math.CopySign(first!.W * Corner(90 - turn), ux),
            Y = cy + (length + PieBesideGap) * uy + Math.CopySign(first.H * Corner(turn), uy),
        };
        return (InFrame(hung), false);
    }

    /// <summary>
    /// The middle of a text of so many lines in a slice, or null if it has no room there. The slice moves out along its middle with
    /// its tip until its sides touch the text; there is room if the text then lies within its arc, which ends 5 px inside the edge, and
    /// the text goes as far out as that. In space the text ends 5 px inside the ellipse of the rim, which does not move. Half of the
    /// pie counts of a slice that is larger. Only one corner of the text counts at the arc, which others may pass where lines are of
    /// different lengths: the one farthest from the middle of the pie when the text hangs outside on the middle of the slice's edge, up to
    /// 22 degrees off an axis by the middle of a side, from 35 degrees on by its corner (measured in PowerPoint at the angles where
    /// another corner takes over, for five texts and two sizes of pies).
    /// </summary>
    /// <param name="lines">The boxes of the lines around the middle of the text.</param>
    static (double X, double Y)? InSlice(List<Box> lines, PieSlice slice)
    {
        var corners = lines.SelectMany(l => new[] { (l.X, l.Y), (X: l.Right, l.Y), (l.X, Y: l.Bottom), (X: l.Right, Y: l.Bottom) }).ToList();
        // How far the corners reach over the sides through the slice's tip while their middle is there, and where it must be for them just to touch.
        var ((fx, fy), (lx, ly)) = ((-slice.First.Y, slice.First.X), (slice.Last.Y, -slice.Last.X));
        var (first, last) = (-corners.Min(c => c.X * fx + c.Y * fy), -corners.Min(c => c.X * lx + c.Y * ly));
        var turned = fx * ly - fy * lx;
        if (Math.Abs(turned) < 1e-9)
            return null;
        var (x, y) = ((first * ly - last * fy) / turned, (fx * last - lx * first) / turned);
        var length = Math.Max(1e-9, Math.Sqrt(slice.Ray.X * slice.Ray.X + slice.Ray.Y * slice.Ray.Y));
        double Hung(double off) => Math.Clamp((Math.Asin(Math.Min(1, Math.Abs(off) / length)) * 180 / Math.PI - 22) / 13, 0, 1);
        var (hungX, hungY) = (slice.Ray.X + Math.CopySign(corners.Max(c => c.X) * Hung(slice.Ray.X), slice.Ray.X), slice.Ray.Y + Math.CopySign(corners.Max(c => c.Y) * Hung(slice.Ray.Y), slice.Ray.Y));
        var far = corners.MaxBy(c => (hungX + c.X) * (hungX + c.X) + (hungY + c.Y) * (hungY + c.Y));
        // How far along its middle the tip goes.
        double tip;
        if (slice.Rim is { } rim)
        {
            var (rx, ry) = (Math.Max(1e-6, rim.Rx - PieFitMargin), Math.Max(1e-6, rim.Ry - PieFitMargin));
            var (vx, vy) = (slice.Ray.X / rx, slice.Ray.Y / ry);
            var (px, py) = ((slice.Tip.X + x + far.X - rim.X) / rx, (slice.Tip.Y + y + far.Y - rim.Y) / ry);
            var (square, along, left) = (vx * vx + vy * vy, px * vx + py * vy, 1 - px * px - py * py);
            tip = left < 0 ? -1 : (Math.Sqrt(along * along + square * left) - along) / square;
        }
        else
        {
            tip = 1 - (Math.Sqrt((x + far.X) * (x + far.X) + (y + far.Y) * (y + far.Y)) + PieFitMargin) / length;
        }
        return tip >= 0 ? (slice.Tip.X + x + tip * slice.Ray.X, slice.Tip.Y + y + tip * slice.Ray.Y) : null;
    }

    /// <summary>
    /// A text beside a pie held in the chart, 3.9 pt from its edges. One pushed into the pie by that slides along the edge until it is clear of it.
    /// </summary>
    PieText InFrame(PieText text)
    {
        double Across(double x) => Math.Min(Math.Max(x, PieBesideFrame + text.W / 2), width - PieBesideFrame - text.W / 2);
        double Down(double y) => Math.Min(Math.Max(y, PieBesideFrame + text.H / 2), height - PieBesideFrame - text.H / 2);
        var (x, y) = (Across(text.X), Down(text.Y));
        if (x == text.X && y == text.Y)
            return text;
        var (nx, ny, rx, ry) = text.Pie.From(x, y, text.W, text.H);
        if (Math.Pow(Math.Max(nx, 0) / rx, 2) + Math.Pow(Math.Max(ny, 0) / ry, 2) < 1)
        {
            if (y != text.Y && ny >= 0)
                x = Across(x + Math.CopySign(rx * Math.Sqrt(1 - ny * ny / ry / ry) - nx, x - text.Pie.X));
            else if (x != text.X && nx >= 0)
                y = Down(y + Math.CopySign(ry * Math.Sqrt(1 - nx * nx / rx / rx) - ny, y - text.Pie.Y));
        }
        return text with { X = x, Y = y };
    }

    /// <summary>A text moved by so much, off its pie again if that took it there, and held in the chart.</summary>
    PieText Pushed(PieText text, double dx, double dy)
    {
        var (x, y) = (text.X + dx, text.Y + dy);
        var (nx, ny, rx, ry) = text.Pie.From(x, y, text.W, text.H);
        (nx, ny) = (Math.Max(nx, 0), Math.Max(ny, 0));
        var share = Math.Sqrt(nx * nx / rx / rx + ny * ny / ry / ry);
        if (share < 1 && share > 1e-6)
            (x, y) = (x + Math.CopySign(nx / share - nx, x - text.Pie.X), y + Math.CopySign(ny / share - ny, y - text.Pie.Y));
        return InFrame(text with { X = x, Y = y });
    }

    /// <summary>
    /// Draws the labels beside a pie. Those that overlap move apart until there are 3 pt between them, both of them by the
    /// half along the shorter way; where that does not come to rest or leads them far away they stay.
    /// </summary>
    void DrawBeside(List<PieText> texts)
    {
        var places = texts.ToArray();
        var rest = false;
        for (var round = 0; round < 60 && !rest; round++)
        {
            rest = true;
            for (var i = 0; i < places.Length; i++)
            {
                for (var j = i + 1; j < places.Length; j++)
                {
                    var (dx, dy) = (places[j].X - places[i].X, places[j].Y - places[i].Y);
                    var overX = (places[i].W + places[j].W) / 2 + PieBesideApart - Math.Abs(dx);
                    var overY = (places[i].H + places[j].H) / 2 + PieBesideApart - Math.Abs(dy);
                    if (overX <= 0.05 || overY <= 0.05)
                        continue;
                    rest = false;
                    var (x, y) = overY <= overX ? (0.0, dy < 0 ? -overY / 2 : overY / 2) : (dx < 0 ? -overX / 2 : overX / 2, 0.0);
                    (places[i], places[j]) = (Pushed(places[i], -x, -y), Pushed(places[j], x, y));
                }
            }
        }
        var far = PieBesideWay * texts.Select(t => t.H).DefaultIfEmpty(0).Max();
        if (!rest || texts.Zip(places).Any(t => Math.Pow(t.First.X - t.Second.X, 2) + Math.Pow(t.First.Y - t.Second.Y, 2) > far * far))
            places = [.. texts];
        foreach (var text in places)
            Draw(text, text.X, text.Y);
    }

    void Draw(PieText text, double x, double y)
    {
        var (w, h) = LabelSize(text.Spec, text.Label);
        var box = text.Spec.Form != null ? new Box(x - w / 2, y - h / 2, w, h)
            : new Box(x - text.W / 2 - (text.Spec.Key == null ? text.Spec.Insets.L : 0), y - text.H / 2 - text.Spec.Insets.T, w, h);
        box = box.W <= width ? InChart(box) : box;
        DrawLabel(text.Spec, text.Label, box.X, box.Y, tip: text.Tip);
    }
}
