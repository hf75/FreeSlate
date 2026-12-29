using System.Text;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Text;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The texts of a chart that stand in boxes of their own: its title, those of its axes, and the labels of units, trend lines and
/// points. How large a box may grow, how it is turned and what becomes of a text that is too long for it is the same in all three
/// programs (measured with texts of a hundred words: xlsx/print/c-titles and c-turnedtexts, printed by Excel, PowerPoint and Word).
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>The largest box of a title: so much of the chart's width and of its height.</summary>
    const double TitleWide = 0.8, TitleHigh = 0.5;

    /// <summary>What the title of an axis may take of the chart across it; along it, it may take as much as the chart's title across.</summary>
    const double AxisTitleHigh = 0.2;

    /// <summary>What the label of a point may take of the chart's width and of its height.</summary>
    const double LabelMaxShare = 0.2, LabelMaxHeight = 0.5;

    /// <summary>Room between two titles of axes or labels of their units on one side.</summary>
    const double UnitGap = 6;

    /// <summary>How far before the end of its trend line a label ends.</summary>
    const double TrendLabelGap = 6;

    /// <summary>A text in its box.</summary>
    sealed class TextBlock
    {
        public required LaidOutText Layout { get; init; }

        /// <summary>The look of its first letters.</summary>
        public required TextStyle Style { get; init; }

        /// <summary>The room around the text.</summary>
        public (double L, double T, double R, double B) Insets { get; init; } = (TitlePaddingX, TitlePaddingY, TitlePaddingX, TitlePaddingY);

        /// <summary>By how many degrees the box is turned clockwise.</summary>
        public double Turn { get; init; }

        /// <summary>The columns of a text whose letters stand upright one below the other, else null.</summary>
        public IReadOnlyList<TextRenderer.StackedColumn>? Columns { get; init; }

        /// <summary>To which side each paragraph is aligned (a:pPr algn), null where it does not say it: they stand in the middle.</summary>
        public IReadOnlyList<string?> Sides { get; init; } = [];

        /// <summary>The size somebody gave the box, else null.</summary>
        public (double W, double H)? Given { get; init; }

        /// <summary>How wide the lines are together as the box counts them.</summary>
        public double Width => Extent([.. Layout.Lines.Select((line, i) => (line.Width, Over(line), SideOf(line)))]);

        public double Height => Layout.Lines.Count == 0 ? BoxedLine(Style) : Layout.Lines.Sum(RichLineHeight);

        /// <summary>The box before it is turned.</summary>
        public (double W, double H) Box => Given
            ?? (Columns is { } columns ? (columns.Sum(c => c.Wide) + Insets.T + Insets.B, Extent([.. columns.Select(c => (c.High + c.Over, c.Over, (string?)null))]) + Insets.L + Insets.R)
                : (Width + Insets.L + Insets.R, Height + Insets.T + Insets.B));

        /// <summary>The upright box around the turned one, which finds its place and takes room.</summary>
        public (double W, double H) Bounds => Around(Box, Turn);

        /// <summary>To which side the paragraph of a line is aligned.</summary>
        public string? SideOf(LaidOutLine line) => Sides.ElementAtOrDefault(line.Paragraph);

        /// <summary>How wide the ellipsis at the end of a line is.</summary>
        static double Over(LaidOutLine line) => line.Runs.LastOrDefault() is { Ellipsis: true } end ? end.Width : 0;
    }

    /// <summary>Where a line begins in so much room.</summary>
    static double From(double room, double line, string? side) => side switch { "l" or "just" => 0, "r" => room - line, _ => (room - line) / 2 };

    /// <summary>
    /// How wide lines are together, from where the first of them begins to where the last ends. The ellipsis of a line cut short
    /// takes part when they are placed below each other, but does not count at its end: it hangs over (measured on the frames of
    /// texts too long for their boxes: xlsx/print/c-longtexts).
    /// </summary>
    static double Extent(IReadOnlyList<(double Wide, double Over, string? Side)> lines)
    {
        if (lines.Count == 0)
            return 0;
        var most = lines.Max(l => l.Wide);
        return lines.Max(l => From(most, l.Wide, l.Side) + l.Wide - l.Over);
    }

    /// <summary>A line of a text as tall as its largest run, one without any letters as tall as the letters it would have.</summary>
    static double RichLineHeight(LaidOutLine line) => line.Runs.Count > 0 ? line.Runs.Max(r => BoxedLine(r.Style)) : line.Blank is { } blank ? BoxedLine(blank) : 0;

    /// <summary>How a text is turned: by so many degrees clockwise (a:bodyPr rot and vert), or its letters stacked.</summary>
    static (double Turn, bool Stacked) Turned(XElement? body, double otherwise)
    {
        var vert = body.Str("vert");
        var turn = body.Long("rot") is { } rot and not -60000000 ? rot / 60000.0 : vert is null or "horz" ? otherwise : 0;
        return vert switch
        {
            "wordArtVert" or "wordArtVertRtl" => (turn, true),
            "vert" or "eaVert" or "mongolianVert" => (Quarters(turn + 90), false),
            "vert270" => (Quarters(turn - 90), false),
            _ => (Quarters(turn), false),
        };
        static double Quarters(double turn) => turn > 180 ? turn - 360 : turn <= -180 ? turn + 360 : turn;
    }

    /// <summary>The size of the upright box around one turned by so many degrees.</summary>
    static (double W, double H) Around((double W, double H) box, double turn)
    {
        if (turn % 180 == 0)
            return box;
        if (turn % 90 == 0)
            return (box.H, box.W);
        var (sin, cos) = (Math.Abs(Math.Sin(turn * Math.PI / 180)), Math.Abs(Math.Cos(turn * Math.PI / 180)));
        return (box.W * cos + box.H * sin, box.W * sin + box.H * cos);
    }

    /// <summary>
    /// The largest box that fits, turned, into so much room: the one with the largest area (measured with long texts turned by
    /// twelve angles in titles, titles of axes and labels).
    /// </summary>
    static (double W, double H) Within(double wide, double high, double turn)
    {
        if (turn % 90 == 0)
            return turn % 180 == 0 ? (wide, high) : (high, wide);
        var (sin, cos) = (Math.Abs(Math.Sin(turn * Math.PI / 180)), Math.Abs(Math.Cos(turn * Math.PI / 180)));
        // The one that divides the width evenly between its sides, or the height, unless it is too high or too wide; else the one that touches all four sides.
        var both = sin / cos + cos / sin;
        if (wide / 2 * both <= high)
            return (wide / 2 / cos, wide / 2 / sin);
        if (high / 2 * both <= wide)
            return (high / 2 / sin, high / 2 / cos);
        return ((wide * cos - high * sin) / (cos * cos - sin * sin), (high * cos - wide * sin) / (cos * cos - sin * sin));
    }

    /// <summary>
    /// A text in its box: broken at the width that the room leaves it, turned as it is, and cut at the height unless it may run over
    /// (a:bodyPr wrap, vertOverflow).
    /// </summary>
    /// <param name="lay">Lays the text out at a width, or in one line.</param>
    TextBlock Boxed(XElement? body, double otherwise, double wide, double high, IReadOnlyList<string?> sides, Func<double, bool, (LaidOutText Layout, TextStyle Style)> lay,
        (double L, double T, double R, double B)? insets = null, (double W, double H)? given = null)
    {
        var around = insets ?? (TitlePaddingX, TitlePaddingY, TitlePaddingX, TitlePaddingY);
        var (turn, stacked) = Turned(body, otherwise);
        if (stacked)
        {
            var (flat, look) = lay(1e6, false);
            var (across, along) = given is { } own ? own : Within(wide, high, turn);
            var backwards = body.Str("vert") == "wordArtVertRtl";
            var columns = Kept(TextRenderer.Stacked(flat, Math.Max(0, along - around.L - around.R), rightToLeft: false), across - around.T - around.B, along - around.L - around.R);
            if (backwards)
                columns.Reverse();
            return new TextBlock { Layout = flat, Style = look, Insets = around, Turn = turn, Columns = columns, Given = given };
        }
        var most = given ?? Within(wide, high, turn);
        var room = Math.Max(1, most.W - around.L - around.R);
        var (layout, style) = lay(room, body.Str("wrap") != "none");
        if (body.Str("vertOverflow") is var over and not "overflow")
            layout = Kept(layout, room, most.H - around.T - around.B, over != "clip");
        return new TextBlock { Layout = layout, Style = style, Insets = around, Turn = turn, Sides = sides, Given = given };
    }

    /// <summary>To which sides the paragraphs of a text are aligned.</summary>
    static List<string?> SidesOf(XElement? rich) => rich?.Elements(Ns.A + "p").Select(p => p.Element(Ns.A + "pPr").Str("algn")).ToList() ?? [];

    /// <summary>The lines that fit into a height, one at least. Where there are more, the last of them ends in an ellipsis.</summary>
    static LaidOutText Kept(LaidOutText layout, double wide, double high, bool ellipsis)
    {
        var (kept, used) = (0, 0.0);
        while (kept < layout.Lines.Count && (used += RichLineHeight(layout.Lines[kept])) <= high + 0.01 || kept == 0)
            kept++;
        if (kept >= layout.Lines.Count)
            return layout;
        var cut = new LaidOutText { Height = layout.Height };
        cut.Lines.AddRange(layout.Lines.Take(kept));
        if (ellipsis)
            cut.Lines[^1] = CutShort(cut.Lines[^1], wide);
        return cut;
    }

    /// <summary>The columns of a stacked text that fit into a width, one at least; where there are more, the last of them ends in an ellipsis.</summary>
    static List<TextRenderer.StackedColumn> Kept(List<TextRenderer.StackedColumn> columns, double wide, double high)
    {
        var (kept, used) = (0, 0.0);
        while (kept < columns.Count && (used += columns[kept].Wide) <= wide + 0.01 || kept == 0)
            kept++;
        if (kept >= columns.Count || columns[kept - 1].Letters is not [.., var end] letters)
            return columns;
        var over = Width(Ellipsis, end.Style);
        bool Fits(int count) => letters[count - 1].To + over <= high + 0.01;
        var words = Enumerable.Range(1, letters.Count).Where(i => letters[i - 1].Letter != " " && (i == letters.Count || letters[i].Letter == " ")).ToList();
        var until = words.LastOrDefault(Fits);
        for (var i = letters.Count; until == 0; i--)
            until = i == 1 || Fits(i) ? i : 0;
        var cut = columns.GetRange(0, kept);
        cut[^1] = cut[^1] with { Letters = letters.Take(until).ToList(), High = letters[until - 1].To, Over = over };
        return cut;
    }

    /// <summary>
    /// A line that ends in an ellipsis after as much of its text as fits with it: up to the last place where it could break, or
    /// between its letters where it cannot break at all.
    /// </summary>
    static LaidOutLine CutShort(LaidOutLine line, double wide)
    {
        var shift = Aligned(line);
        var all = string.Concat(line.Runs.Select(r => r.Text));
        List<PlacedRun> Until(int end)
        {
            var (runs, start) = (new List<PlacedRun>(), 0);
            foreach (var run in line.Runs)
            {
                if (start >= end)
                    break;
                var part = run.Text[..Math.Min(run.Text.Length, end - start)];
                start += run.Text.Length;
                runs.Add(run with { Text = part, X = run.X - shift, Width = part.Length == run.Text.Length ? run.Width : Width(part, run.Style) });
            }
            var last = runs.LastOrDefault();
            var style = last?.Style ?? line.Runs.FirstOrDefault()?.Style ?? line.Blank;
            if (style != null)
                runs.Add(new PlacedRun(Ellipsis, style, last == null ? line.Start : last.X + last.Width, Width(Ellipsis, style)) { Start = -1, Ellipsis = true });
            return runs;
        }
        bool Fits(List<PlacedRun> runs) => runs.Count == 0 || runs[^1].X + runs[^1].Width - line.Start <= wide + 0.01;

        var places = Places(all);
        var words = places.Select(Until).LastOrDefault(Fits);
        if (words == null)
        {
            var first = places.Count > 0 ? places[0] : 0;
            for (var letters = first; words == null && letters > 1; letters--)
                words = Until(letters) is var some && Fits(some) ? some : null;
            words ??= Until(Math.Min(1, first));
        }
        var end = words.LastOrDefault();
        var cut = new LaidOutLine
        {
            Paragraph = line.Paragraph, ParagraphText = line.ParagraphText, Baseline = line.Baseline, Ascent = line.Ascent, Descent = line.Descent, SingleDescent = line.SingleDescent,
            Width = end == null ? 0 : end.X + end.Width - line.Start, Align = "l", Start = line.Start, Origin = line.Start, Blank = line.Blank,
        };
        cut.Runs.AddRange(words);
        return cut;
    }

    /// <summary>A line of one look that ends in an ellipsis in the same way.</summary>
    static string CutShort(string line, TextStyle style, double wide)
    {
        bool Fits(int end) => Width(line[..end].TrimEnd(' ') + Ellipsis, style) <= wide + 0.01;
        var places = Places(line);
        var end = places.LastOrDefault(Fits);
        for (var letters = places.Count > 0 ? places[0] : 0; end == 0 && letters > 0; letters--)
            end = letters == 1 || Fits(letters) ? letters : 0;
        return line[..end].TrimEnd(' ') + Ellipsis;
    }

    /// <summary>After how many letters a line could break, its end included. It could after any hyphen, the sign of a number too (measured: "-10,00" is cut to "-…").</summary>
    static List<int> Places(string line)
    {
        var breaks = LineBreaker.Opportunities(line);
        return Enumerable.Range(1, line.Length).Where(i => i == line.Length || breaks[i - 1] || line[i - 1] == '-').Select(i => line[..i].TrimEnd(' ').Length).Where(i => i > 0).Distinct().ToList();
    }

    /// <summary>Lines of one look as a text laid out.</summary>
    static LaidOutText Lines(IReadOnlyList<string> lines, TextStyle style)
    {
        var layout = new LaidOutText { Height = lines.Count * BoxedLine(style) };
        for (var i = 0; i < lines.Count; i++)
        {
            var line = new LaidOutLine { Paragraph = i, Width = Width(lines[i], style), Blank = style };
            if (lines[i].Length > 0)
                line.Runs.Add(new PlacedRun(lines[i], style, 0, line.Width));
            layout.Lines.Add(line);
        }
        return layout;
    }

    /// <summary>A text in its box with the look of the box, the middle of which lies at a point.</summary>
    string Draw(TextBlock block, double x, double y, XElement? look)
    {
        var (w, h) = block.Box;
        if (block.Turn == 0)
            return Draw(block, new Box(x - w / 2, y - h / 2, w, h), look);
        return $"<g transform=\"translate({Px(x)} {Px(y)}) rotate({Units.Css(block.Turn)})\">{Draw(block, new Box(-w / 2, -h / 2, w, h), look)}</g>";
    }

    /// <summary>A text in a box that is not turned any more, over the look of the box.</summary>
    string Draw(TextBlock block, Box box, XElement? look)
    {
        var svg = new StringBuilder(Area(look, box, snap: false));
        var insets = block.Insets;
        if (block.Columns is { } columns)
        {
            var left = box.X + (box.W - columns.Sum(c => c.Wide)) / 2;
            var high = Math.Max(box.H - insets.L - insets.R, columns.Max(c => c.High + c.Over));
            foreach (var column in columns)
            {
                var top = box.Y + insets.L + From(high, column.High + column.Over, null);
                foreach (var (letter, style, baseline, _) in column.Letters)
                    svg.Append(Written(letter, style, left + (column.Wide - Width(letter, style)) / 2, top + baseline));
                if (column.Over > 0)
                {
                    // The ellipsis lies along the column.
                    var style = column.Letters[^1].Style;
                    svg.Append($"<g transform=\"translate({Px(left + column.Wide / 2 - (Ascent(style) - Descent(style)) / 2)} {Px(top + column.High)}) rotate(90)\">{Written(Ellipsis, style, 0, 0)}</g>");
                }
                left += column.Wide;
            }
            return svg.ToString();
        }
        // The lines stand in the middle of a box that is higher than they are.
        var y = box.Y + insets.T + (box.H - insets.T - insets.B - block.Height) / 2;
        var room = Math.Max(box.W - insets.L - insets.R, block.Layout.Lines.Select(l => l.Width).DefaultIfEmpty(0).Max());
        foreach (var line in block.Layout.Lines)
        {
            var x = box.X + insets.L + From(room, line.Width, block.SideOf(line));
            svg.Append(text.EmitLine(line, x - Aligned(line), y + (line.Runs.Count > 0 ? line.Runs.Max(r => BoxedAscent(r.Style)) : 0)));
            y += RichLineHeight(line);
        }
        return svg.ToString();
    }

    // ---------------------------------------------------------------- own texts

    /// <summary>A text of one paragraph and one run.</summary>
    static XElement Words(string value) => new(Ns.C + "rich", new XElement(Ns.A + "p", new XElement(Ns.A + "r", new XElement(Ns.A + "t", value))));

    /// <summary>What a text in a drawing has where nothing says more.</summary>
    static readonly XElement BareText = new(Ns.A + "defRPr", new XAttribute("sz", "1800"), new XAttribute("b", "0"),
        new XElement(Ns.A + "solidFill", Scheme("tx1")), new XElement(Ns.A + "latin", new XAttribute("typeface", "Arial")));

    /// <summary>
    /// A title, the title of an axis or the label of a unit or a trend line with a text of its own. What its first paragraph says
    /// (a:pPr/a:defRPr) holds for all of it, in the place of the element's c:txPr and over the looks of the chart; where it says
    /// nothing, the text begins with what any drawing has, Arial in 18 pt, regular and in tx1, and only then the other paragraphs
    /// say something of their own (measured in all three programs: xlsx/print/c-titles, docx/local/csr-title,
    /// pptx/local/legacy-column).
    /// </summary>
    (LaidOutText Layout, TextStyle Style) OwnText(XElement rich, XElement? txPr, Func<XElement?, List<XElement?>> under, double maxWidth, bool wrap = true)
    {
        var first = DefRPr(rich);
        var layers = ex != null ? under(DefRPr(txPr)) : first != null ? under(first) : [BareText];
        var layout = text.ChartRich(rich, layers, maxWidth, wrap, paragraphs: ex != null || first == null);
        return (layout, layout.Lines.SelectMany(l => l.Runs).FirstOrDefault()?.Style ?? text.ChartStyle(layers));
    }

    /// <summary>The text of such an element in its box: its own, or the words that stand for it.</summary>
    TextBlock OwnBlock(XElement? rich, string words, XElement? txPr, Func<XElement?, List<XElement?>> under, double otherwise, double wide, double high)
    {
        var body = (rich ?? txPr)?.Element(Ns.A + "bodyPr");
        return Boxed(body, otherwise, wide, high, SidesOf(rich ?? txPr), (room, wrap) => rich != null ? OwnText(rich, txPr, under, room, wrap)
            : (text.ChartRich(Words(words), under(DefRPr(txPr)), room, wrap), text.ChartStyle(under(DefRPr(txPr)))));
    }

    // ---------------------------------------------------------------- trend lines

    /// <summary>
    /// The label of a trend line, its equation or the words somebody put there, no larger than the plot area: its box ends 6 pt
    /// before the line does, at that height, but begins at least so far below the top of the plot area and ends above its
    /// bottom; it stays in the chart also where it was moved (measured with the frames of labels at the ends of the plot area
    /// and of long ones).
    /// </summary>
    /// <param name="corner">Where its own upper left corner stands; null for its usual place.</param>
    (string Markup, Box Box) TrendLabel(XElement? label, XElement words, (double X, double Y) end, Box plot, (double X, double Y)? corner = null)
    {
        var (rich, txPr) = (label?.Element(Ns.C + "tx")?.Element(Ns.C + "rich"), label?.Element(Ns.C + "txPr"));
        List<XElement?> Under(XElement? own) => Layers(own, "trendlineLabel", new XElement(Ns.A + "defRPr", new XAttribute("sz", "1000")));
        var sides = rich != null ? SidesOf(rich) : [.. words.Elements().Select(_ => SidesOf(txPr).FirstOrDefault())];
        var block = Boxed((rich ?? txPr)?.Element(Ns.A + "bodyPr"), 0, plot.W, plot.H, sides, (room, wrap) => rich != null ? OwnText(rich, txPr, Under, room, wrap)
            : (text.ChartRich(words, Under(DefRPr(txPr)), room, wrap), text.ChartStyle(Under(DefRPr(txPr)))));
        var (w, h) = block.Bounds;
        var box = InChart(Shifted(label, corner is { } at ? new Box(at.X, at.Y, w, h) : new Box(end.X - TrendLabelGap - w, Math.Max(plot.Y + TrendLabelGap, Math.Min(end.Y - h / 2, plot.Bottom - h)), w, h)));
        return (Draw(block, box.X + w / 2, box.Y + h / 2, label?.Element(Ns.C + "spPr")), box);
    }

    // ---------------------------------------------------------------- units

    /// <summary>
    /// The line the labels of an axis hang from on each side: the edge of the plot area, what lies beyond it, or the axis itself
    /// for labels inside the plot area.
    /// </summary>
    (double Left, double Right, double Top, double Bottom) LabelEdges(AxisLayout layout, List<AxisLayout> axes, Box plot)
    {
        if (!layout.Inside || axes.Find(a => a.Axis.Id == layout.Axis.CrossAxisId) is not { } cross)
            return (plot.X - layout.Beyond, plot.Right + layout.Beyond, plot.Y - layout.Beyond, plot.Bottom + layout.Beyond);
        var place = cross.Axis.IsValue ? cross.Map(CrossValue(cross, layout.Axis)) : CategoryCrossing(cross, layout.Axis);
        return (place, place, place, place);
    }

    /// <summary>
    /// The label of the unit an axis counts in (c:dispUnitsLbl): turned upwards beside an upright axis, bold like the titles of
    /// axes unless it says more, beyond the axis's own labels.
    /// </summary>
    TextBlock? UnitBlock(ChartAxis axis, double wide, double high)
    {
        if (!axis.IsValue || axis.Element.Element(Ns.C + "dispUnits")?.Element(Ns.C + "dispUnitsLbl") is not { } label)
            return null;
        var (rich, txPr) = (label.Element(Ns.C + "tx")?.Element(Ns.C + "rich"), label.Element(Ns.C + "txPr"));
        if (rich?.Descendants(Ns.A + "t").Any(t => t.Value.Length > 0) != true)
            rich = null;
        var words = rich != null ? "" : DisplayUnitText(axis);
        if (rich == null && words.Length == 0)
            return null;
        return OwnBlock(rich, words, txPr, UnitLayers, axis.Horizontal ? 0 : -90, wide, high);
    }

    List<XElement?> UnitLayers(XElement? own) => Layers(own, "axisTitle", LegacyText("title", 10));

    /// <summary>
    /// The label of an axis's unit beyond its labels, at the end of the plot area where they are highest: at the top beside it, at
    /// the right above or below it. Somebody may have moved it (c:layout).
    /// </summary>
    /// <param name="edge">Where the labels of the axis begin, from the plot area outwards.</param>
    string UnitLabelMarkup(AxisLayout layout, double edge, Box plot)
    {
        if (layout.Unit is not { } unit)
            return "";
        var (w, h) = unit.Bounds;
        var away = !layout.HasLabels ? 0 : (near ? LabelGap(layout) : layout.Axis.Horizontal ? NameGap(layout.Style) : NumberGap(layout.Style)) + LabelExtent(layout) + LabelColumnGap;
        var box = layout.Side switch
        {
            "l" => new Box(edge - away - w, plot.Y, w, h),
            "r" => new Box(edge + away, plot.Y, w, h),
            "t" => new Box(plot.Right - w, edge - away - h, w, h),
            _ => new Box(plot.Right - w, edge + away, w, h),
        };
        var label = layout.Axis.Element.Element(Ns.C + "dispUnits")?.Element(Ns.C + "dispUnitsLbl");
        box = Shifted(label, box);
        return Mark(ChartPartKind.UnitLabel, Draw(unit, box.X + w / 2, box.Y + h / 2, label?.Element(Ns.C + "spPr")), box, layout.Axis.Id);
    }

    /// <summary>A box moved by hand (c:layout/c:manualLayout: by fractions of the chart, or to a place in it), back into the chart where it would leave it.</summary>
    Box Shifted(XElement? element, Box box)
    {
        if (element?.Element(Ns.C + "layout")?.Element(Ns.C + "manualLayout") is not { } manual)
            return box;
        if (ChartModel.Number(manual, "x") is { } x)
            box = box with { X = (ChartModel.Val(manual, "xMode") == "edge" ? 0 : box.X) + x * width };
        if (ChartModel.Number(manual, "y") is { } y)
            box = box with { Y = (ChartModel.Val(manual, "yMode") == "edge" ? 0 : box.Y) + y * height };
        return InChart(box);
    }

    /// <summary>A box moved back into the chart as far as it left it.</summary>
    Box InChart(Box box) => box with { X = Math.Max(0, Math.Min(box.X, width - box.W)), Y = Math.Max(0, Math.Min(box.Y, height - box.H)) };
}
