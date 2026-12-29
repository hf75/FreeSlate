using System.Text;
using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The labels of axes as LibreOffice sets them, whose charts come with OpenDocument files: 1 mm off the ends of the tick marks,
/// which are 1.5 mm long whatever the letters are, and as high as whole pixels make their font; a plot area that is placed by hand
/// stays where it is, whether there is room for the labels around it or not. Measured with LibreOffice 26.8 on 1,000 charts of
/// columns, bars, lines and points with letters of 6 to 18 pt, level and turned.
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>Whether the chart's labels stand so (see <see cref="ChartRemarks"/>).</summary>
    bool near;

    /// <summary>
    /// Whether the chart placed its plot area itself, whose place in the file is what came of it. Its axes of numbers were divided before the
    /// last of their labels took what it needs beyond them.
    /// </summary>
    bool itself;

    const double NearTick = 4.252, NearMinorTick = 3.175, NearGap = 2.835;

    /// <summary>The chart's box, and as much larger as the labels of such axes reach beyond it.</summary>
    Box reach = new(0, 0, 0, 0);

    /// <summary>Tells of a label of an axis: a box from one place to another along its line, so high, turned around a point in the middle of its height.</summary>
    void Reach(double x, double y, double from, double to, double high, double turn = 0)
    {
        if (!near)
            return;
        var (sin, cos) = Math.SinCos(turn * Math.PI / 180);
        foreach (var (u, v) in new[] { (from, -high / 2), (to, -high / 2), (from, high / 2), (to, high / 2) })
        {
            var (px, py) = (x + u * cos - v * sin, y + u * sin + v * cos);
            var (left, top, right, bottom) = (Math.Min(reach.X, px), Math.Min(reach.Y, py), Math.Max(reach.Right, px), Math.Max(reach.Bottom, py));
            reach = new Box(left, top, right - left, bottom - top);
        }
    }

    /// <summary>LibreOffice draws a chart whose labels reach beyond it so much smaller that they are within, across and down by themselves.</summary>
    void Shrink(StringBuilder svg)
    {
        if (reach.W < width + 0.05 && reach.H < height + 0.05)
            return;
        var (across, down) = (width / reach.W, height / reach.H);
        var ground = Area(model.ChartSpace.Element(Ns.C + "spPr"), new Box(0, 0, width, height), snap: false, model.Says(model.ChartSpace, "roundedCorners") ? CornerRadius : 0, lined: false);
        svg.Insert(0, ground + $"<g transform=\"matrix({Units.Css4(across)} 0 0 {Units.Css4(down)} {Px(-reach.X * across)} {Px(-reach.Y * down)})\">").Append("</g>");
    }

    /// <summary>How far the labels of an axis stand from it.</summary>
    double LabelGap(AxisLayout layout) =>
        !near ? layout.Axis.Horizontal ? NameGap(layout.Style) * AxisLabelOffset(layout) : NumberGap(layout.Style)
        : NearGap + (layout.Axis.MajorTickMark is "out" or "cross" ? NearTick : layout.Axis.MinorTickMark is "out" or "cross" ? NearMinorTick : 0);

    /// <summary>How much of a line of an axis's labels lies above its baseline.</summary>
    double Up(TextStyle style) => near ? Pixels(style.Font.Data.Ascent * Pixels(style.Size)) : Ascent(style);

    /// <summary>How much of it lies below that.</summary>
    double Down(TextStyle style) => near ? Pixels(style.Font.Data.Descent * Pixels(style.Size)) : Descent(style);

    /// <summary>From one line of an axis's label to the next.</summary>
    double Step(TextStyle style) => near ? Up(style) + Down(style) : LineStep(style);

    /// <summary>The baseline of a turned label whose middle line is at <paramref name="center"/>.</summary>
    double Middle(TextStyle style, double center) => center + (Up(style) - Down(style)) / 2;

    /// <summary>That of a level one beside a place at the height <paramref name="center"/>.</summary>
    double Beside(TextStyle style, double center) => near ? Middle(style, center) : CenteredBaseline(style, center);

    /// <summary>A length in whole pixels of the screen.</summary>
    static double Pixels(double points) => Math.Round(points / 0.75) * 0.75;

    /// <summary>How wide a label counts where room is looked for: with letters of whole pixels.</summary>
    static double Counted(string label, TextStyle style) => label.Split('\n').Max(line => Width(line, style)) * Math.Max(0.75, Pixels(style.Size)) / Math.Max(0.1, style.Size);

    /// <summary>
    /// Divides an axis of numbers into as many steps as its numbers have room, ten at most: beside the plot area the lines of letters, below or above it
    /// the wider one of the first two numbers there would be with ten steps. Neither error bars nor trend lines make it longer.
    /// </summary>
    /// <param name="axes">All axes of the chart.</param>
    void ScaleNear(AxisLayout layout, Box plot, List<AxisLayout> axes)
    {
        var (least, most) = (double.PositiveInfinity, double.NegativeInfinity);
        foreach (var group in layout.RangeGroups ?? layout.Groups)
        {
            foreach (var (from, to) in Ranges(group, layout.Axis, errors: false))
                (least, most) = (Math.Min(least, from), Math.Max(most, to));
        }
        var (level, style, line) = (layout.Axis.Horizontal, layout.Style, Math.Max(1, Step(layout.Style)));
        var (percent, across) = (layout.Groups.Count > 0 && layout.Groups.All(g => g.PercentStacked), level && layout.Groups.Count > 0 && layout.Groups.All(g => g.IsScatter));
        void Divide(double steps)
        {
            layout.Scale = AxisScaling.Near(least, most, layout.Axis, Math.Clamp((int)Math.Floor(steps), 1, 10), percent, across);
            TellNumbers(layout);
        }
        // What the numbers take of the axis: the wider one of its first two, or the height of a line, and something of both where they are turned.
        double Each(double turn)
        {
            var (sin, cos) = Math.SinCos(Math.Abs(turn) * Math.PI / 180);
            var wide = layout.Labels.Take(2).Select(label => Counted(label, style)).DefaultIfEmpty().Max() + 0.03;
            return Math.Max(1, level ? wide * cos + line * sin : turn == 0 ? line : wide * sin + line * cos);
        }
        // How far the last one reaches beyond the end of an axis so long, where it shows.
        double Beyond(double length, (double Turn, int Every) as_)
        {
            var (first, last) = (layout.Axis.Reversed, layout.Labels.Count - 1);
            if (last < 0 || !first && last % as_.Every != 0)
                return 0;
            var (sin, cos) = Math.SinCos(Math.Abs(as_.Turn) * Math.PI / 180);
            var wide = Counted(layout.Labels[first ? 0 : last], style);
            var beyond = level ? as_.Turn == 0 ? wide / 2 : line * sin / 2 + (as_.Turn > 0 ? wide * cos : 0)
                : Math.Abs(as_.Turn) == 90 ? 0 : line * cos / 2 + (as_.Turn > 0 ? wide * sin : 0);
            var intervals = Intervals(layout.Scale);
            return first ? beyond : Math.Max(0, beyond - Math.Max(0, intervals - last) * length / Math.Max(1, intervals));
        }
        var turned = HandTurn(layout) ?? 0;
        var length = level ? plot.W : plot.H;
        var others = axes.FindAll(a => a.Axis.Horizontal != level && a.HasLabels);
        var uncounted = !itself ? 0 : level ? others.Where(a => a.Side is "l" or "r").Sum(Uncounted) : others.Where(a => a.Side is "b" or "t").Sum(Unforeseen);
        void Settle(double beyond)
        {
            Divide(level || turned != 0 ? 10 : (length + uncounted + beyond) / line);
            if ((level || turned != 0) && layout.Scale.LogBase == null)
                Divide((length + uncounted + beyond) / Each(turned));
        }
        layout.Shorter = 0;
        Settle(0);
        if (itself && layout.HasLabels && !others.Exists(a => a.Side is "r" or "t"))
        {
            // What the last number has beyond the end tells how it stands, a chart keeping a fiftieth free around everything. The axis was
            // divided before room was made for that, and when it was settled which numbers show, the room was that of the ones before.
            var free = level ? width - plot.Right - width / 50 : plot.Y - height / 50;
            var ways = new List<double> { 0 };
            foreach (var turn in turned == 0 && level ? new[] { 0.0, -45 } : [turned])
            {
                Settle(ways[^1]);
                ways.Add(Beyond(length, (turn, 1)));
            }
            foreach (var beyond in ways.OrderBy(b => Math.Abs(b - free)).Append(ways.MinBy(b => Math.Abs(b - free))))
            {
                Settle(beyond);
                var before = Beyond(length + uncounted + beyond, Numbers(layout, length + uncounted + beyond));
                layout.Shorter = before - beyond;
                if (Math.Abs(Beyond(length, Numbers(layout, length - layout.Shorter)) - beyond) < 0.2)
                    break;
            }
        }
        Scales[layout.Axis.Id] = layout.Scale;
    }

    /// <summary>In how many parts the numbers divide an axis.</summary>
    static double Intervals(AxisScale scale) =>
        scale.LogBase is { } power ? Math.Log(scale.Max / scale.Min, power) / Math.Max(1, Math.Round(Math.Log(Math.Max(scale.MajorUnit, power), power))) : (scale.Max - scale.Min) / scale.MajorUnit;

    /// <summary>How the numbers of an axis so long are turned, and every which of them shows.</summary>
    (double Turn, int Every) Numbers(AxisLayout layout, double length)
    {
        var (level, style, turn) = (layout.Axis.Horizontal, layout.Style, HandTurn(layout) ?? 0);
        var each = length / Math.Max(1, Intervals(layout.Scale));
        if (level && turn == 0 && layout.Labels.Zip(layout.Labels.Skip(1)).Any(p => (Counted(p.First, style) + Counted(p.Second, style)) / 2 > each - 0.065))
            turn = -45;
        return (turn, level && turn == 0 || layout.Labels.Count == 0 ? 1 : Every(layout, layout.Labels, each, turn, across: true));
    }

    /// <summary>Every which of the labels of an axis has room where they are turned or stand one over the other.</summary>
    /// <param name="each">From one of them to the next.</param>
    /// <param name="across">Whether one ends where the next begins, which counts for numbers and where somebody turned the names.</param>
    int Every(AxisLayout layout, List<string> shown, double each, double turn, bool across)
    {
        // How much of the axis a line takes, and a label across it.
        var (sin, cos) = Math.SinCos(Math.Abs(turn) * Math.PI / 180);
        var (thick, along) = layout.Axis.Horizontal ? (sin, cos) : (cos, sin);
        var need = thick < 1e-6 ? double.PositiveInfinity : Step(layout.Style) * shown.Max(name => name.Count(c => c == '\n') + 1) / thick;
        if (along > 1e-6 && across)
            need = Math.Min(need, shown.Max(name => Counted(name, layout.Style)) / along);
        var step = 1;
        while (step < shown.Count && step * each < need + 0.06)
            step++;
        return step;
    }

    /// <summary>
    /// What the names below a plot area need more than was counted on at first: nobody knew then that they would have no room one beside the
    /// other and be turned, or broken into lines.
    /// </summary>
    double Unforeseen(AxisLayout below)
    {
        if (below.Axis.IsValue || below.Labels.Count == 0 || HandTurn(below) is { } hand && hand != 0)
            return 0;
        var (sin, cos) = Math.SinCos(Math.Abs(below.Rotation) * Math.PI / 180);
        var line = Step(below.Style);
        return below.Labels.Max(name => (name.Count(c => c == '\n') + 1) * line * cos + name.Split('\n').Max(part => Counted(part, below.Style)) * sin) - line;
    }

    /// <summary>
    /// What the labels beside a plot area need more than was counted on at first: the longest of them counts only where it is none of
    /// the last two, else the first two alone.
    /// </summary>
    double Uncounted(AxisLayout beside)
    {
        var wide = (beside.Axis.IsValue ? beside.Labels : beside.Names).ConvertAll(label => label.Split('\n').Max(line => Width(line, beside.Style)));
        return wide.Count > 2 && wide.IndexOf(wide.Max()) >= wide.Count - 2 ? wide.Max() - Math.Max(wide[0], wide[1]) : 0;
    }

    /// <summary>
    /// Sets the names or the numbers at an axis. Below or above the plot area they are level where none runs into the next one; else names are broken into lines
    /// where the chart lets them and no word is wider than nineteen twentieths of its category, or stand in two rows where it says so; else all are turned by 45°.
    /// Turned ones, and all beside the plot area, are shown as close as their lines have room, every second one, every third and so on. Names that are
    /// longer than the way to the edge of the chart are broken where they lead straight there and may be, or end in three dots.
    /// </summary>
    /// <param name="length">The length of the axis.</param>
    /// <param name="most">How far it is from the plot area to the edge of the chart.</param>
    void SetNear(AxisLayout layout, double length, double most)
    {
        var (style, numbers, level) = (layout.Style, layout.Axis.IsValue, layout.Axis.Horizontal);
        var names = numbers ? layout.Labels : layout.Names;
        if (names.Count == 0)
        {
            layout.Rotation = 0;
            return;
        }
        layout.Cut.Clear();
        var each = length / Math.Max(1, layout.Slots);
        var line = Step(style);
        var said = numbers ? [] : ChartRemarks.Read(layout.Axis.Element, "names")?.Split(' ') ?? [];
        var shown = names.ToList();
        var turn = HandTurn(layout) ?? 0;
        var step = 1;
        if (numbers)
            (turn, step) = Numbers(layout, length - layout.Shorter);
        else if (level && turn == 0 && !said.Contains("overlap"))
        {
            var wide = names.Select(name => Counted(name, style)).ToList();
            bool Fit(int apart) => !Enumerable.Range(0, Math.Max(0, wide.Count - apart)).Any(i => (wide[i] + wide[i + apart]) / 2 > apart * each - 0.065);
            // The ones of the lower row have an empty line above them.
            void Rows(bool odd) => shown = [.. names.Select((name, i) => i % 2 == 1 == odd ? "\n" + name : name)];
            if ((said.Contains("rows") || said.Contains("rows-odd")) && Fit(2))
                Rows(said.Contains("rows-odd"));
            else if (!Fit(1))
            {
                var limit = 0.95 * each * style.Size / Math.Max(0.75, Pixels(style.Size));
                if (said.Contains("break") && names.All(name => name.Split(' ', '\n').All(word => word.Length < 2 || Width(word, style) <= limit)))
                    shown = [.. names.Select(name => string.Join("\n", WrapWords(name, style, limit)))];
                else if (said.Contains("try-rows") && Fit(2))
                    Rows(odd: false);
                else
                    turn = -45;
            }
        }
        var (sin, cos) = Math.SinCos(turn * Math.PI / 180);
        // How much of the length of a name leads away from the axis, and of the height of its line.
        var (away, aside) = level ? (Math.Abs(sin), Math.Abs(cos)) : (Math.Abs(cos), Math.Abs(sin));
        if (away > 1e-6 && !numbers && most > 0)
        {
            // Names may be as long as the longest one would be without what of it reaches beyond the chart. The gap before the axis is
            // not counted: what has no room for it as well makes the chart smaller (see Shrink).
            var longest = names.Max(name => Counted(name, style));
            var limit = Math.Max(line, most + longest * (1 - away) - line * aside);
            if (longest > limit)
                shown = [.. names.Select(name => Counted(name, style) <= limit ? name
                    : away > 1 - 1e-6 && said.Contains("break") ? string.Join("\n", WrapWords(name, style, limit * style.Size / Math.Max(0.75, Pixels(style.Size)))) : Shortened(name, style, limit))];
        }
        if (!numbers && (!level || turn != 0))
            step = Every(layout, shown, each, turn, across: HandTurn(layout) is { } hand && hand != 0);
        layout.Rotation = turn;
        if (!numbers)
            layout.NameStep = step;
        layout.Labels = step == 1 ? shown : [.. shown.Select((name, i) => i % step == 0 ? name : "")];
        layout.MaxLabelWidth = layout.Labels.Max(name => name.Split('\n').Max(part => Width(part, style)));
    }

    /// <summary>
    /// The beginning of a name with three dots in place of its rest: as many letters as the limit is of its length, less three for the dots, and less where
    /// these are narrower than those; three letters alone where there is room for six.
    /// </summary>
    static string Shortened(string name, TextStyle style, double limit)
    {
        var letters = (int)Math.Floor(name.Length * limit / Math.Max(1e-6, Counted(name, style)));
        if (letters <= 6)
            return Beginning(3);
        for (letters -= 3; letters > 1 && Counted(Beginning(letters) + "...", style) > limit + 0.6; letters--) ;
        return Beginning(letters) + "...";

        // No half of a letter that takes two signs.
        string Beginning(int length) => name[..(length < name.Length && length > 0 && char.IsHighSurrogate(name[length - 1]) ? length - 1 : Math.Min(length, name.Length))];
    }
}
