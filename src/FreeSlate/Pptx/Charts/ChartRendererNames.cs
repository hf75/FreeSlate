using System.Globalization;
using FreeSlate.Html;
using FreeSlate.Text;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The names of the categories at an axis: broken into lines, turned, left out and cut short as in Excel, PowerPoint and Word
/// (measured in Excel on 700 charts of 6 to 100 categories with names of one to sixty letters, of one word and of several, 7 to
/// 18 pt high, below columns and beside bars; xlsx/print/c-longnames shows some of them).
/// </summary>
public sealed partial class ChartRenderer
{
    const string Ellipsis = "\u2026";

    /// <summary>
    /// How far names may reach from the axis, their gap not counted: half of the plot area's outer box less what the numbers at
    /// both ends of the value axis need beyond it: half of each number's width beside bars, half a line less 6 pt twice above
    /// and below (measured on 72 charts with names a third of a point longer from one to the next, letters of 8, 10 and 14 pt, two
    /// heights, columns and bars: the longest that stay whole within 0.3 pt).
    /// </summary>
    double NamesRoom(AxisLayout layout, IEnumerable<AxisLayout> axes, Box outer)
    {
        var value = axes.FirstOrDefault(a => a.Axis.Id == layout.Axis.CrossAxisId && a.Axis.IsValue && a.HasLabels && a.Labels.Count > 0);
        return layout.Axis.Horizontal
            ? outer.H / 2 - (value == null ? 0 : Math.Max(0, LineHeight(value.Style) / 2 - 6))
            : outer.W / 2 - (value == null ? 0 : (Width(value.Labels[0], value.Style) + Width(value.Labels[^1], value.Style)) / 4);
    }

    /// <summary>Whether the names at an axis stand by these rules: those of categories, neither dates nor names of several levels.</summary>
    bool NamesAt(AxisLayout layout) => Classic && !layout.Axis.IsValue && layout.Dates == null && layout.Levels.Count == 0 && layout.Names.Count > 0;

    /// <summary>
    /// Finds how the names stand. Below columns they are flat if the widest word fits its category, broken at the spaces; else they
    /// are turned by 45° if they fit beside each other (see <see cref="TurnedNeed"/>), else by 90°; else the same is tried with every second name, every
    /// third and so on, the first always among them, which share the whole axis evenly (measured in Excel's object model on 1,200
    /// axes of 3 to 200 names); where not even a line has room they are flat (charts less than 45 pt wide). Beside bars they are flat, as many of them as lines fit the axis. What reaches too far is cut and ends
    /// in an ellipsis: whole words, or letters of a name of one word. The chart may say the turn or how many names are left out.
    /// </summary>
    /// <param name="length">The length of the axis before the names take room at its ends.</param>
    /// <param name="most">How far the names may reach from the axis without their gap.</param>
    /// <param name="below">Whether they stand below or above the axis, not beside it; null where its direction says it.</param>
    /// <param name="whole">Whether level names that have the height of a single line are neither broken nor cut though they run into each other, as around a plot area placed by hand.</param>
    void FitNames(AxisLayout layout, double length, double most, bool? below = null, bool whole = false)
    {
        var (style, line, across) = (layout.Style, LineHeight(layout.Style), below ?? layout.Axis.Horizontal);
        // The room of a name if only every second, every third … is shown.
        double Room(int every) => length / Math.Ceiling(Math.Max(1, layout.Slots) / (double)every);
        var given = ChartModel.Number(layout.Axis.Element, "tickLblSkip") is >= 1 and { } every ? (int?)every : null;
        var hand = HandTurn(layout);
        var word = layout.Names.Max(name => Word(name, style));
        // The share of a name's width that leads away from the axis, and that along it.
        (double Away, double Along) Shares(double turn)
        {
            var (sin, cos) = (Math.Abs(Math.Sin(turn * Math.PI / 180)), Math.Abs(Math.Cos(turn * Math.PI / 180)));
            return across ? (sin, cos) : (cos, sin);
        }
        // Beside bars lines may stand a little closer than they are high (measured with 6 to 100 bars: every seventh of 50 names on 8.9 lines).
        double Need(double turn)
        {
            var (away, along) = Shares(turn);
            return away < 1e-6 ? 1.002 * word : along < 1e-6 && !across ? 0.996 * line : TurnedNeed(layout.Names, style, away, along, most);
        }

        double[] turns = hand is { } own ? [own] : across ? [0, -45, -90] : [0];
        var needs = Array.ConvertAll(turns, Need);
        var step = given ?? 1;
        while (given == null && step < layout.Slots && !needs.Any(need => need <= Room(step)))
            step++;
        var room = Room(step);
        layout.Rotation = turns[Math.Max(0, Array.FindIndex(needs, need => need <= room))];
        ShowNames(layout, step, room, most, across, whole);
    }

    /// <summary>Shows every so manieth name as it is turned, broken into lines and cut where it reaches too far.</summary>
    /// <param name="room">How much of the axis a name shown has.</param>
    /// <param name="most">How far the names may reach from the axis without their gap.</param>
    /// <param name="across">Whether they stand below or above the axis, not beside it.</param>
    void ShowNames(AxisLayout layout, int step, double room, double most, bool across, bool whole = false)
    {
        var style = layout.Style;
        layout.NameStep = step;
        var (sin, cos) = (Math.Abs(Math.Sin(layout.Rotation * Math.PI / 180)), Math.Abs(Math.Cos(layout.Rotation * Math.PI / 180)));
        // The share of a name's width that leads away from the axis, and that along it.
        var (reach, beside) = across ? (sin, cos) : (cos, sin);
        var (limit, lines) = reach < 1e-6 ? (whole && LabelRows(style, most) <= 1 ? double.PositiveInfinity : room, LabelRows(style, most))
            : beside < 1e-6 ? (most, LabelRows(style, room))
            : ((most - LineHeight(style) * beside) / reach, 1);
        layout.Cut.Clear();
        layout.Labels = layout.Names.Select((name, i) =>
        {
            if (i % step != 0)
                return "";
            var (label, cut) = Broken(name, style, Math.Max(1, limit), (int)Math.Max(1, lines));
            if (cut)
                layout.Cut.Add(i);
            return label;
        }).ToList();
        layout.MaxLabelWidth = Enumerable.Range(0, layout.Labels.Count).Max(i => LabelWidth(layout, i));
    }

    /// <summary>
    /// How much of the axis turned names need: a line's height where they run past each other, or less if they are so short that they
    /// end before the next begins. They count as they are cut, without the ellipsis, so that long names below a low chart are slanted
    /// that would be upright below a higher one; where not even a line has room they cannot be slanted (measured on 72 charts 39 to 108 pt
    /// high: xlsx/print/c-longnames).
    /// </summary>
    /// <param name="names">The names.</param>
    /// <param name="style">Their letters.</param>
    /// <param name="away">The share of a name's width that leads away from the axis.</param>
    /// <param name="along">The share of it along the axis.</param>
    /// <param name="most">How far they may reach from the axis.</param>
    double TurnedNeed(IEnumerable<string> names, TextStyle style, double away, double along, double most)
    {
        var line = LineHeight(style);
        if (along < 1e-6)
            return line;
        var reach = (most - line * along) / away;
        if (reach <= 0)
            return double.PositiveInfinity;
        double Shown(string name) => Broken(name, style, Math.Max(1, reach), 1) is var (label, cut) ? Width(cut ? label[..^1] : label, style) : 0;
        return Math.Min(line / away, names.Max(Shown) * along + line * away);
    }

    /// <summary>
    /// A name in at most so many lines: broken at its spaces, a word wider than a line between its letters. The last line of a name
    /// with more ends in an ellipsis, after as many words as fit with it, or letters where not even one does.
    /// </summary>
    (string Label, bool Cut) Broken(string name, TextStyle style, double limit, int most)
    {
        // How much of a text stands in a line: all of it, whole words, or the letters of the first.
        int Fitting(string rest, string end)
        {
            bool Fits(int length) => Width(rest[..length] + end, style) <= limit;
            if (Fits(rest.Length))
                return rest.Length;
            var words = 0;
            for (var space = rest.IndexOf(' '); space > 0 && Fits(space); space = rest.IndexOf(' ', space + 1))
                words = space;
            if (words > 0)
                return words;
            var word = rest.IndexOf(' ') is > 0 and { } first ? first : rest.Length;
            var letters = 0;
            for (var next = 0; next < word && (letters == 0 || Fits(next)); next += StringInfo.GetNextTextElementLength(rest, next))
                letters = next;
            return letters > 0 ? letters : Math.Min(word, StringInfo.GetNextTextElementLength(rest));
        }

        var lines = new List<(string Text, string From)>();
        foreach (var paragraph in name.Split('\n'))
        {
            var rest = paragraph.Trim(' ');
            do
            {
                var length = rest.Length == 0 ? 0 : Fitting(rest, "");
                lines.Add((rest[..length], rest));
                rest = rest[length..].TrimStart(' ');
            }
            while (rest.Length > 0);
        }
        if (lines.Count <= most)
            return (string.Join("\n", lines.Select(l => l.Text)), false);
        var last = lines[most - 1].From;
        return (string.Join("\n", lines.Take(most - 1).Select(l => l.Text).Append((last.Length == 0 ? "" : last[..Fitting(last, Ellipsis)].TrimEnd(' ')) + Ellipsis)), true);
    }

    /// <summary>
    /// The width of a label's widest line. The ellipsis of a name cut short does not count: it hangs over, towards the
    /// axis (measured: the plot stands as close to "nnnniii…" as to "nnnniii").
    /// </summary>
    double LabelWidth(AxisLayout layout, int i)
    {
        var lines = layout.Labels[i].Split('\n');
        return lines.Select((line, k) => Width(Classic && k == lines.Length - 1 && layout.Cut.Contains(i) ? line[..^1] : line, layout.Style)).Max();
    }

    /// <summary>
    /// A turned name beside or above the plot area: its end that is nearer to the axis stands there, in the middle of its category; an
    /// upright one beside it stands in the middle of its category itself (measured on names turned by hand beside bars).
    /// </summary>
    /// <param name="gap">How far the names stand from the axis.</param>
    string TurnedName(AxisLayout layout, int i, TextStyle style, double place, double edge, double gap)
    {
        var lines = layout.Labels[i].Split('\n');
        var line = Step(style);
        var angle = layout.Rotation * Math.PI / 180;
        var block = (near ? lines.Length * line : LabelHeight(style, lines.Length)) / 2;
        var above = layout.Axis.Horizontal;
        var away = gap + block * Math.Abs(above ? Math.Cos(angle) : Math.Sin(angle));
        // Names on the left end at the axis, those on the right begin there; above the plot area rising ones begin there.
        var ends = layout.Side == "l" || above && layout.Rotation > 0;
        var (x, y) = above ? (place, edge - away) : (edge + (ends ? -away : away), place);
        var widest = LabelWidth(layout, i);
        // LibreOffice hangs upright ones from the middle of their category.
        var start = !above && Math.Abs(Math.Cos(angle)) < 1e-6 ? near ? angle < 0 ? -widest : 0 : -widest / 2 : ends ? -widest : 0;
        Reach(x, y, start, start + widest, lines.Length * line, layout.Rotation);
        return $"<g transform=\"translate({Px(x)} {Px(y)}) rotate({Units.Css(layout.Rotation)})\">" + string.Concat(lines.Select((words, k) =>
        {
            var width = Width(k == lines.Length - 1 && layout.Cut.Contains(i) ? words[..^1] : words, style);
            return Written(words, style, start + (widest - width) / 2, Middle(style, 0) + (k - (lines.Length - 1) / 2.0) * line);
        })) + "</g>";
    }

    /// <summary>
    /// The plot area with room for the first and the last name shown where they reach beyond their categories: half of the width of level
    /// names below columns, of the height of those beside bars, a turned name's width along the axis at the end it leads to and a
    /// line's at the other, whatever side of the plot area they stand on. Where the categories run backwards, turned ones need as much
    /// more as their categories are wide, instead of as much less. Upright names below columns take no room, and of dates beside bars
    /// only slanted ones do (measured in Excel on 130 axes with names and dates at all angles, within 0.2 pt: xlsx/print/c-longnames).
    /// </summary>
    /// <param name="outer">The room of the plot area with the titles of its axes and the labels of their units: names may reach under them.</param>
    /// <param name="plot">The plot area without that room.</param>
    Box NamesInside(AxisLayout layout, Box outer, Box plot)
    {
        if (NamesReach(layout, outer.W + NamesBeyond, outer.H + NamesBeyond) is not var (before, after))
            return plot;
        if (layout.Axis.Horizontal)
        {
            var (left, right) = (Math.Max(plot.X, outer.X + before), Math.Min(plot.Right, outer.Right - after));
            return plot with { X = left, W = Math.Max(1, right - left) };
        }
        var (top, bottom) = (Math.Max(plot.Y, outer.Y + after), Math.Min(plot.Bottom, outer.Bottom - before));
        return plot with { Y = top, H = Math.Max(1, bottom - top) };
    }

    /// <summary>
    /// How far the first name shown at an axis and the last one reach beyond its beginning (at the left or below) and its end, less than nothing where they end
    /// before; null where names take no room there (see <see cref="NamesInside"/>).
    /// </summary>
    /// <param name="wide">The width that the categories count.</param>
    /// <param name="high">The height that they do.</param>
    (double Before, double After)? NamesReach(AxisLayout layout, double wide, double high)
    {
        var shown = Enumerable.Range(0, Math.Max(0, layout.Labels.Count - layout.Ahead)).Where(i => layout.Dates == null ? i % (layout.NameStep ?? 1) == 0 : layout.Labels[i].Length > 0).ToList();
        if (shown.Count == 0)
            return null;
        var (across, dates, turn) = (layout.Axis.Horizontal, layout.Dates != null, layout.Rotation * Math.PI / 180);
        var (level, upright) = (Math.Abs(Math.Sin(turn)) < 1e-6, Math.Abs(Math.Cos(turn)) < 1e-6);
        if (across ? upright : dates && (upright || level))
            return null;
        // Half a category. Excel takes the width for the height beside bars with level and upright names (measured: with 12 to 100 bars
        // the top lies half a line less 59.5 pt / n below that of the box in charts 129 pt wide, 124 pt / n in those of 258 pt), and
        // counts only the level dates that are shown (measured on 1,100 axes).
        var half = !layout.Between ? 0
            : (across || upright || level ? wide : high) / (2 * (level && dates ? shown.Count : Math.Max(1, layout.Slots)));
        if (layout.Axis.Reversed && !level && !upright)
            half = -half;
        var (first, last) = layout.Axis.Reversed ? (shown[^1], shown[0]) : (shown[0], shown[^1]);
        var share = Math.Abs(across ? Math.Cos(turn) : Math.Sin(turn));
        double High(int i) => LabelHeight(layout.Style, layout.Labels[i].Count(c => c == '\n') + 1);
        // How far the names at the left or at the bottom and those at the other end reach from the middle of their categories.
        var (before, after) = level
            ? across ? (LabelWidth(layout, first) / 2, LabelWidth(layout, last) / 2) : (High(first) / 2, High(last) / 2)
            : layout.Rotation < 0 ? (LabelWidth(layout, first) * share, LineHeight(layout.Style) * share)
            : (LineHeight(layout.Style) * share, LabelWidth(layout, last) * share);
        return (before - half, after - half);
    }

    /// <summary>How much more than the outer box of the plot area the categories count there (see <see cref="NamesInside"/>).</summary>
    const double NamesBeyond = 11.8;
}
