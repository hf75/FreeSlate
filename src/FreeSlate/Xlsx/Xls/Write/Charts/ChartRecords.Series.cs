using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Series: where they come from and what they look like, point by point; and the lines that belong to one of them.
    sealed partial class ChartRecords
    {
        /// <summary>A number or a text of a series, as the chart remembers it.</summary>
        readonly record struct Remembered(int At, string Text, double? Number);

        /// <summary>A series of the file: one of the chart's, or an error bar or a trend line, which are series of their own there.</summary>
        sealed class Serie(XElement markup, Group group, Serie? parent = null)
        {
            /// <summary>The series, or the line that belongs to one.</summary>
            public readonly XElement Markup = markup;

            public readonly Group Group = group;

            /// <summary>The series the line belongs to; null for a series itself.</summary>
            public readonly Serie? Parent = parent;

            /// <summary>The number by which it finds its color, and its place among the series.</summary>
            public readonly int Index = parent?.Index ?? Count(markup, "idx", 0, 100_000) ?? 0, Order = parent?.Order ?? Count(markup, "order", 0, 100_000) ?? 0;

            /// <summary>Its place in the file, from 0.</summary>
            public int Position;

            /// <summary>Which error bars it is: 1 and 2 to the right and to the left, 3 and 4 up and down; 0 for a trend line.</summary>
            public int Bar;

            public List<Remembered> Categories = [], Values = [], Sizes = [];

            /// <summary>How many points it has.</summary>
            public int Points;

            /// <summary>Whether its categories are texts, and whether they are in groups with names of their own.</summary>
            public bool HasTexts, HasLevels;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Data

        /// <summary>What refers to cells or holds what was typed, in a part of a series.</summary>
        static XElement? SourceOf(XElement? part) => part?.Elements().FirstOrDefault(e => e.Name.LocalName is "strRef" or "numRef" or "multiLvlStrRef" or "strLit" or "numLit" or "v");

        static XElement? CacheIn(XElement? source) => source == null ? null : source.Name.LocalName.EndsWith("Ref", StringComparison.Ordinal) ? source.Elements().FirstOrDefault(e => e.Name.LocalName.EndsWith("Cache", StringComparison.Ordinal)) : source;

        /// <summary>The points a reference remembers or that were typed. Those of several levels are the innermost with the ones around where these begin.</summary>
        static (List<Remembered> Points, int Count) PointsOf(XElement? source)
        {
            const int Most = 32_000;
            var cache = CacheIn(source);
            var count = Math.Min(Count(cache, "ptCount", 0) ?? 0, Most);
            var points = new SortedDictionary<int, Remembered>();
            var levels = Children(cache, "lvl").ToList();
            foreach (var level in levels.Count > 0 ? levels : cache != null ? [cache] : [])
            {
                foreach (var point in Children(level, "pt"))
                {
                    if (BookWriter.Whole(point, "idx", 0, Most - 1) is not { } at || at >= count)
                        continue;
                    var text = Child(point, "v")?.Value ?? "";
                    if (points.TryGetValue(at, out var inner))
                        points[at] = new Remembered(at, inner.Text + "\n" + text, null);
                    else
                        points[at] = new Remembered(at, text, double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) ? number : null);
                }
            }
            return ([.. points.Values], count);
        }

        List<Remembered> CacheOf(XElement? source) => PointsOf(source).Points;

        /// <summary>Reads what a series remembers and counts its points.</summary>
        void Remember(Serie one)
        {
            var points = one.Group.Rank == 3;
            var categories = SourceOf(Child(one.Markup, points ? "xVal" : "cat"));
            var values = SourceOf(Child(one.Markup, points ? "yVal" : "val"));
            (one.Values, var count) = PointsOf(values);
            (one.Categories, var named) = PointsOf(categories);
            one.Points = count > 0 ? count : named;
            one.HasTexts = categories?.Name.LocalName is "strRef" or "strLit" or "multiLvlStrRef";
            one.HasLevels = !points && categories?.Name.LocalName == "multiLvlStrRef";
            one.Categories.RemoveAll(c => c.At >= one.Points);
            if (one.Group.Kind == "bubble")
                one.Sizes = CacheOf(SourceOf(Child(one.Markup, "bubbleSize")));
        }

        /// <summary>The tokens of what a part refers to. A chart is in no cell, so none of its references is relative.</summary>
        FormulaTokens? FormulaOf(XElement? source)
        {
            if (owner.ObjectFormula(Child(source, "f")?.Value.Trim(), sheet) is not { } formula)
                return null;
            const int Kind = 0x1F, Relative = 0xC0;
            var tokens = formula.Parsed;
            for (var i = 0; i < tokens.Length;)
            {
                switch (tokens[i] & Kind)
                {
                    // One cell of a sheet, and an area.
                    case 0x1A when i + 7 <= tokens.Length:
                        tokens[i + 6] &= unchecked((byte)~Relative);
                        i += 7;
                        break;
                    case 0x1B when i + 11 <= tokens.Length:
                        tokens[i + 8] &= unchecked((byte)~Relative);
                        tokens[i + 10] &= unchecked((byte)~Relative);
                        i += 11;
                        break;
                    // The length of a list of areas; what joins them and stands around them.
                    case 0x09:
                        i += 3;
                        break;
                    case 0x0F or 0x10 or 0x11 or 0x15 when tokens[i] < 0x20:
                        i++;
                        break;
                    default:
                        return formula;
                }
            }
            return formula;
        }

        /// <summary>Where a part of a series comes from: cells, what was typed, or nothing.</summary>
        void SourceRecord(int what, XElement? source)
        {
            var format = Child(CacheIn(source), "formatCode")?.Value is { Length: > 0 and <= 255 } code && code != "General" ? owner.styles.NumberFormat(code) : 0;
            if (source != null && source.Name.LocalName.EndsWith("Ref", StringComparison.Ordinal) && FormulaOf(source) is { } formula)
                From(what, FromCells, formula, format);
            else
                From(what, source != null || what is not CategorySource ? Typed : Found, null, format);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Records

        void SeriesOf(Serie one)
        {
            const int Numbers = 1, Texts = 3, Block = 0xC;
            if (one.Parent != null)
            {
                BesideOf(one);
                return;
            }
            var isScatter = one.Group.Rank == 3;
            output.Begin(Series).U16(one.HasTexts ? Texts : Numbers).U16(Numbers).U16(one.Points).U16(one.Points).U16(Numbers).U16(one.Sizes.Count > 0 ? one.Points : 0).End();
            Nest(() =>
            {
                var name = SourceOf(Child(one.Markup, "tx"));
                if (name == null)
                    From(NameSource, Typed);
                else
                {
                    var linked = name.Name.LocalName == "strRef" ? FormulaOf(name) : null;
                    From(NameSource, linked != null ? FromCells : Typed, linked);
                    if ((name.Name.LocalName == "v" ? name.Value : string.Join(" ", CacheOf(name).Select(p => p.Text))) is { Length: > 0 } shown)
                        Shown(shown);
                }
                SourceRecord(ValueSource, SourceOf(Child(one.Markup, isScatter ? "yVal" : "val")));
                SourceRecord(CategorySource, SourceOf(Child(one.Markup, isScatter ? "xVal" : "cat")));
                SourceRecord(SizeSource, SourceOf(Child(one.Markup, "bubbleSize")));
                LooksOf(one, -1, null);
                // A point that says nothing but its number is as the others are.
                var own = Children(one.Markup, "dPt").Where(p => Count(p, "idx", 0, 32_000) != null && p.Elements().Skip(1).Any()).DistinctBy(p => Count(p, "idx")).ToDictionary(p => Count(p, "idx")!.Value);
                var varied = one.Group.Varies && (one.Group.IsPie || plotted.Count == 1);
                // The rest of a pie that stands beside it is a point, too.
                var points = one.Points + (one.Group.Kind == "ofPie" ? 1 : 0);
                foreach (var at in varied ? Enumerable.Range(0, points).Union(own.Keys).Order() : own.Keys.Order())
                    LooksOf(one, at, own.GetValueOrDefault(at), varied ? points : 0);
                if (one.Group.Kind == "surface" && one.Group.Series[0] == one)
                    BandsOf(one);
                output.Record(SeriesToGroup, one.Group.Order);
                Entries(one);
            }, Block, 0, one.Position);
        }

        /// <summary>The entries of the legend that a series has in it, where they are left out or look otherwise.</summary>
        void Entries(Serie one)
        {
            const int WholeSeries = 0xFFFF, Deleted = 1, Formatted = 2, Block = 0xA;
            var varied = one.Group.Varies && (one.Group.IsPie || plotted.Count == 1);
            foreach (var entry in Children(Child(chart, "legend"), "legendEntry"))
            {
                if (Count(entry, "idx", 0, 32_000) is not { } at)
                    continue;
                // The points of a series with colors of their own have an entry each.
                var number = varied && one.Position == 0 ? at : one.Position == EntryAt(at) ? WholeSeries : -1;
                if (number < 0)
                    continue;
                var gone = Says(entry, "delete");
                var look = Child(entry, "txPr");
                if (!gone && look == null)
                    continue;
                output.Begin(LegendException).U16(number).U16(gone ? Deleted : Formatted).End();
                if (gone)
                    continue;
                var font = FontOf(look, FontOf(Child(Child(chart, "legend"), "txPr"), Usual.Font).Font);
                Nest(() =>
                {
                    Letters(font, new Standing(IsAutomatic | IsMade));
                    Nest(() =>
                    {
                        At(2, 2);
                        output.Record(TextFont, font.Number);
                        From(NameSource, Typed);
                    });
                    TextStream(look, font, new Standing(0, 0, 0));
                }, Block);
            }
        }

        /// <summary>The place in the file of the series an entry of the legend belongs to: first the series, then their trend lines.</summary>
        int EntryAt(int entry)
        {
            if (entry < plotted.Count)
                return entry;
            var trends = series.FindAll(s => s is { Parent: not null, Bar: 0 });
            return entry - plotted.Count < trends.Count ? trends[entry - plotted.Count].Position : -1;
        }

        /// <summary>The form of the bars of a chart with depth ([MS-XLS] 2.4.45 Chart3DBarShape): how round they are, and where they end in a point.</summary>
        static int ShapeOf(XElement markup) => Said(markup, "shape") switch
        {
            "cylinder" => 0x0001, "cone" => 0x0101, "coneToMax" => 0x0201, "pyramid" => 0x0100, "pyramidToMax" => 0x0200, _ => 0,
        };

        /// <summary>What a series or one of its points looks like in the older records.</summary>
        /// <param name="Form">Whether its line is smooth, its bubbles are spheres and it has a shadow.</param>
        readonly record struct Looks(OldLine Line, OldArea Area, ChartFill? Fill, Symbol Symbol, int Form)
        {
            public const int Smooth = 1, Spheres = 2, Shadow = 4;
        }

        /// <summary>What a series or a point says of itself and what it takes from the chart's style.</summary>
        /// <param name="own">What the point says; null for the series.</param>
        /// <param name="shapes">Its fill and its line, those of the series where the point has none.</param>
        /// <param name="color">Its color in the style.</param>
        Looks LookOf(Serie one, XElement? own, XElement? shapes, RgbColor color)
        {
            const int Inverts = 2, FirstOfFills = 24, Fills = 8, IsAutomatic = 1;
            var group = one.Group;
            var form = (group.Kind is "line" or "scatter" or "stock" && Says(one.Markup, "smooth", Unsaid) ? Looks.Smooth : 0)
                | (group.Kind == "bubble" && (Says(own, "bubble3D") || Says(one.Markup, "bubble3D")) ? Looks.Spheres : 0)
                | (IsShadowed(shapes) || !SaysEffects(shapes) && style.HasShadows || own == null && PointsShadowed(one) ? Looks.Shadow : 0);
            if (group.IsLine)
            {
                var stroke = LineOf(shapes, style.SeriesLine(color));
                var width = Number(Child(shapes, "ln"), "w") ?? style.SeriesWidth;
                var symbol = SymbolOf(one, own, color, width);
                // A point that differs from the others in having no marker, or none with a fill beside the palette.
                var others = own != null ? SymbolOf(one, null, color, width) : symbol;
                var alone = symbol.Kind == 0 && others.Kind != 0 || others.Fill != null;
                return new Looks(stroke, symbol.Fill != null ? OldArea.Marked : alone ? OldArea.Automatic with { Pattern = 1 } : OldArea.Automatic, symbol.Fill, symbol, form);
            }
            if (group.Kind == "surface" && Says(group.Markup, "wireframe"))
            {
                var fill = FirstOfFills + one.Index % Fills;
                return new Looks(LineOf(shapes, style.MarkerEdge(color)), Solid(fill, WhiteIndex, IsAutomatic), null, default, form);
            }
            var said = shapes == null ? StylePart(group.Solid ? "dataPoint3D" : "dataPoint") : null;
            var edge = Child(Child(said, "spPr"), "ln") is { } usual ? new ChartPaint(usual, colors) : style.Edge(color);
            var inside = BookWriter.Whole(Child(said, "fillRef"), "idx", 1, 3) is { } level && colors.Theme.FillStyle(level) is { } rich ? new ChartPaint(rich, colors.WithPlaceholder(color)) : style.Fill(color);
            var (area, gel) = AreaOf(shapes, inside, false, group.Kind is "bar" or "bubble" && Says(own ?? one.Markup, "invertIfNegative", Unsaid) ? Inverts : 0);
            return new Looks(LineOf(shapes, edge), area, gel, default, form);
        }

        /// <summary>The color of a series: the rounds of colors are as many as its highest number needs.</summary>
        RgbColor ColorFor(Serie one) => style.Color(one.Index, Math.Max(plotted.Count, plotted.Max(s => s.Index) + 1));

        static bool SaysEffects(XElement? shapes) => Child(shapes, "effectLst") != null || Child(shapes, "effectDag") != null;

        static bool IsShadowed(XElement? shapes) => Child(Child(shapes, "effectLst"), "outerShdw") != null;

        /// <summary>The looks of a series or of one of its points.</summary>
        /// <param name="point">The point's number; negative for the series.</param>
        /// <param name="own">What the point says of itself.</param>
        /// <param name="varied">How many points have colors of their own; 0 where they have that of the series.</param>
        void LooksOf(Serie one, int point, XElement? own, int varied = 0)
        {
            const int Block = 0xE, WholeSeries = 0xFFFF;
            var group = one.Group;
            var isPoint = point >= 0;
            output.Begin(DataFormat).U16(isPoint ? point : WholeSeries).U16(one.Position).U16(one.Index).U16(0).End();
            var shapes = Child(own, "spPr") ?? Child(one.Markup, "spPr");
            var looks = LookOf(one, own, shapes, varied > 0 ? style.Color(point, varied) : ColorFor(one));
            Nest(() =>
            {
                output.Record(BarShape, group is { Kind: "bar", Solid: true } ? ShapeOf(Child(own, "shape") != null ? own! : Child(one.Markup, "shape") != null ? one.Markup : group.Markup) : 0);
                looks.Line.Write(output);
                looks.Area.Write(output);
                output.Record(PieFormat, group.IsPie ? Count(own, "explosion", 0, 400) ?? Count(one.Markup, "explosion", 0, 400) ?? 0 : 0);
                if (looks.Form != 0)
                    output.Record(SeriesFormat, looks.Form);
                if (looks.Fill != null)
                    Write(looks.Fill);
                Lies(looks.Fill, group.IsLine ? null : Child(own ?? one.Markup, "pictureOptions"));
                MarkerOf(group, looks.Symbol);
                if (!isPoint && ShownBy(LabelsOf(one), group) is > 0 and var shown)
                    output.Record(AttachedLabel, shown);
                LookStream(0, shapes ?? (isPoint && group.Kind != "surface" ? new XElement(A + "spPr") : null), looks.Line, looks.Area, looks.Fill);
                if (group.IsLine)
                    MarkerLooks(looks);
                else if (group.Kind is "bubble" or "line")
                    Settings(MarkerSettings, s => s.Choice(SymbolName, FormNames[0]));
            }, Block, one.Position, isPoint ? point : WholeSeries);
        }

        const int MarkerSettings = 0x13, SymbolName = 0x22;

        /// <summary>What the later versions know of a marker: its own markup and which form it has, which can be one they find.</summary>
        /// <param name="beside">Whether it is that of a line that belongs to the series, whose area is not its marker's.</param>
        void MarkerLooks(in Looks looks, bool beside = false)
        {
            if (looks.Symbol.Name == 0)
                return;
            if (looks.Symbol.Kind != 0 || looks.Area.Pattern != 0)
                LookStream(1, looks.Symbol.Own, null, looks.Area, looks.Fill, beside ? looks.Symbol : null);
            var name = looks.Symbol.Name;
            Settings(MarkerSettings, s => s.Choice(SymbolName, name));
        }

        /// <summary>The marker of a line's points; what has none says so in one of two ways.</summary>
        void MarkerOf(Group group, in Symbol symbol)
        {
            if (group.IsLine)
            {
                symbol.Write(output);
                return;
            }
            var none = group.Kind is "bubble" or "radar" or "line";
            output.Begin(MarkerFormat).I32(0).I32(0).U16(none ? 0 : 2).U16(none ? 0 : 1).U16(Ink).U16(Ink).I32(60).End();
        }

        /// <summary>
        /// The bands of a surface, which are the points of its first series there: those that have looks of their own, else as
        /// many as its value axis has steps.
        /// </summary>
        void BandsOf(Serie one)
        {
            const int Most = 256, StepsFlat = 6, StepsSolid = 10;
            var own = Children(Child(one.Group.Markup, "bandFmts"), "bandFmt").Where(b => Count(b, "idx", 0, Most) != null).DistinctBy(b => Count(b, "idx")).ToDictionary(b => Count(b, "idx")!.Value);
            var count = own.Count > 0 ? own.Keys.Max() + 1 : 0;
            if (count == 0)
            {
                var axis = axes.Find(a => a.Groups.Contains(one.Group))?.Across;
                var values = plotted.SelectMany(s => s.Values).Select(v => v.Number ?? 0).DefaultIfEmpty(0).ToList();
                var (least, most) = (Amount(Child(axis, "scaling"), "min") ?? Math.Min(0, values.Min()), Amount(Child(axis, "scaling"), "max") ?? values.Max());
                var step = Amount(axis, "majorUnit") is > 0 and var said ? said : FreeSlate.Pptx.Charts.AxisScaling.NiceUnit(Math.Max(most - least, 1e-9), one.Group.Solid && Child(chart, "title") == null ? StepsSolid : StepsFlat);
                count = (int)Math.Clamp(Math.Ceiling(most / step - 1e-9) - Math.Floor(least / step + 1e-9), 1, Most);
            }
            for (var i = 0; i < count; i++)
                LooksOf(one, i, own.GetValueOrDefault(i), count);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Markers

        /// <summary>The marker of a point on a line.</summary>
        /// <param name="Kind">Its form, by the numbers of [MS-XLS] 2.4.169 MarkerFormat.</param>
        /// <param name="Name">The form as later versions name it, which can be one they find.</param>
        readonly record struct Symbol(int Kind, int Name, double Size, int Edge, uint EdgeColor, int Inside, uint InsideColor, int Marks, ChartFill? Fill, XElement? Own)
        {
            public void Write(BiffWriter output) =>
                output.Begin(MarkerFormat).U32(Turned(EdgeColor)).U32(Turned(InsideColor)).U16(Kind).U16(Marks).U16(Edge).U16(Inside).I32((int)Math.Round(Size * 20)).End();
        }

        /// <summary>The forms in the order series take them that name none, by their numbers in the file.</summary>
        static readonly int[] InTurn = [2, 1, 3, 4, 5, 8, 9, 6, 7];

        /// <summary>The names later versions have for the forms, by the numbers of the file.</summary>
        static readonly int[] FormNames = [0x23, 0x25, 0x24, 0x26, 0x27, 0x28, 0x29, 0x2A, 0x2B, 0x2C];

        /// <param name="width">How wide the line is, in EMU.</param>
        Symbol SymbolOf(Serie one, XElement? point, RgbColor color, double width)
        {
            const int NoInside = 0x10, NoEdge = 0x20, Automatic = 0x2D, Pictured = 0x75, UsualEdge = 32, UsualEdges = 8, UsualSize = 5, StockSize = 3;
            var marker = Child(point, "marker") ?? Child(one.Markup, "marker");
            var said = Said(marker, "symbol");
            var hidden = one.Group.Kind == "line" && !Says(one.Group.Markup, "marker", Unsaid);
            var kind = said switch
            {
                "none" => 0, "square" => 1, "diamond" => 2, "triangle" => 3, "x" => 4, "star" => 5, "dot" => 6, "dash" => 7, "circle" => 8, "plus" => 9,
                _ => marker == null && hidden ? 0 : InTurn[one.Index % InTurn.Length],
            };
            if (kind == 0)
            {
                var usual = UsualEdge + one.Index % UsualEdges;
                return new Symbol(0, FormNames[0], one.Group.Kind == "stock" ? StockSize : UsualSize, usual, owner.styles.Shown(usual), usual, owner.styles.Shown(usual), 0, null, Child(marker, "spPr") ?? Child(Child(one.Markup, "marker"), "spPr"));
            }
            var own = Child(marker, "spPr");
            var size = Count(marker, "size", 2, 72) ?? (said == "picture" ? UsualSize : Math.Floor(2 * width / 12_700 + 3));
            var edge = LineOf(own, style.MarkerEdge(color));
            var (inside, fill) = AreaOf(own, style.Fill(color), false);
            return new Symbol(kind, said is null or "auto" && Child(marker, "size") == null ? Automatic : said == "picture" ? Pictured : FormNames[kind], size,
                edge.Shown ? edge.Index : Ink, edge.Shown ? edge.Color : 0, inside.Fore, inside.ForeColor, (inside.Pattern == 0 ? NoInside : 0) | (edge.Shown ? 0 : NoEdge), fill, own);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Lines that belong to a series

        /// <summary>The error bars or the trend lines of a series, each a series of the file.</summary>
        IEnumerable<Serie> Beside(Serie one, string kind)
        {
            const int Most = 16, Curve = 94;
            foreach (var markup in Children(one.Markup, kind).Take(Most))
            {
                if (kind == "trendline")
                {
                    var type = Said(markup, "trendlineType");
                    yield return new Serie(markup, one.Group, one) { Points = type switch { null or "linear" => 2, "movingAvg" => one.Points, _ => Curve } };
                    continue;
                }
                var across = Said(markup, "errDir") == "x";
                var which = Said(markup, "errBarType");
                foreach (var plus in (bool[])[true, false])
                {
                    if (which == (plus ? "minus" : "plus"))
                        continue;
                    var own = Said(markup, "errValType") == "cust" ? PointsOf(SourceOf(Child(markup, plus ? "plus" : "minus"))) : ([], one.Points);
                    yield return new Serie(markup, one.Group, one) { Bar = (across ? 1 : 3) + (plus ? 0 : 1), Points = own.Count, Values = own.Points };
                }
            }
        }

        void BesideOf(Serie one)
        {
            const int Numbers = 1, Block = 0xC, FormatBlock = 0xE, WholeSeries = 0xFFFF;
            var parent = one.Parent!;
            output.Begin(Series).U16(Numbers).U16(Numbers).U16(one.Points).U16(one.Points).U16(Numbers).U16(0).End();
            Nest(() =>
            {
                From(NameSource, Typed);
                if (one.Bar == 0 && Child(one.Markup, "name") is { } name)
                    Shown(name.Value);
                var custom = one.Bar > 0 && Said(one.Markup, "errValType") == "cust" ? SourceOf(Child(one.Markup, one.Bar % 2 == 1 ? "plus" : "minus")) : null;
                if (FormulaOf(custom) is { } formula)
                    From(ValueSource, FromCells, formula);
                else
                    From(ValueSource, Typed);
                From(CategorySource, Typed);
                From(SizeSource, Typed);
                output.Begin(DataFormat).U16(WholeSeries).U16(one.Position).U16(one.Index).U16(0).End();
                Nest(() =>
                {
                    var own = Child(one.Markup, "spPr");
                    var line = LineOf(own, style.HelpLine);
                    output.Record(BarShape, 0);
                    line.Write(output);
                    if (one.Bar == 0)
                    {
                        OldArea.Automatic.Write(output);
                        output.Record(PieFormat, 0);
                        output.Begin(MarkerFormat).I32(0).I32(0).U16(0).U16(0).U16(Ink).U16(Ink).I32(parent.Group.IsLine ? 100 : 60).End();
                        LookStream(0, own, line);
                        return;
                    }
                    // Error bars keep what their series looks like beside their line.
                    var looks = LookOf(parent, null, Child(parent.Markup, "spPr"), ColorFor(parent));
                    var area = looks.Area with { Marks = looks.Area.Marks & ~1 };
                    area.Write(output);
                    output.Record(PieFormat, 0);
                    if (looks.Form != 0)
                        output.Record(SeriesFormat, looks.Form);
                    MarkerOf(parent.Group, looks.Symbol);
                    // So do they its labels, as these say them: the size of bubbles is not taken for a value here.
                    if (Says(LabelsOf(parent), "showBubbleSize") && !Says(LabelsOf(parent), "showVal"))
                        output.Record(AttachedLabel, 0x20);
                    LookStream(0, own, line, area);
                    MarkerLooks(looks with { Area = area, Fill = null }, beside: true);
                }, FormatBlock, one.Position, WholeSeries);
                output.Record(SeriesParent, parent.Position + 1);
                if (one.Bar == 0)
                    TrendOf(one.Markup);
                else
                    BarOf(one);
                Entries(one);
            }, Block, 0, one.Position);
        }

        /// <summary>What a trend line follows ([MS-XLS] 2.4.253 SerAuxTrend).</summary>
        void TrendOf(XElement markup)
        {
            const int Polynomial = 0, Exponential = 1, Logarithmic = 2, Power = 3, Moving = 4;
            var type = Said(markup, "trendlineType");
            var kind = type switch { "exp" => Exponential, "log" => Logarithmic, "power" => Power, "movingAvg" => Moving, _ => Polynomial };
            var order = type switch { "poly" => Math.Clamp(Count(markup, "order") ?? 2, 2, 6), "movingAvg" => Math.Clamp(Count(markup, "period") ?? 2, 2, 255), "exp" or "log" or "power" => 2, _ => 1 };
            // An average that moves has neither a formula nor an error.
            var shows = kind != Moving;
            output.Begin(Trend).U8(kind).U8(order);
            if (Amount(markup, "intercept") is { } intercept)
                output.F64(intercept);
            else
                output.U32(0xFFFF_FFFF).U32(0xFFFF_0100);
            output.U8(shows && Says(markup, "dispEq", Unsaid) ? 1 : 0).U8(shows && Says(markup, "dispRSqr", Unsaid) ? 1 : 0).F64(Math.Max(0, Amount(markup, "forward") ?? 0)).F64(Math.Max(0, Amount(markup, "backward") ?? 0)).End();
        }

        /// <summary>How long the error bars are ([MS-XLS] 2.4.252 SerAuxErrBar).</summary>
        void BarOf(Serie one)
        {
            const int Percentage = 1, Fixed = 2, Deviation = 3, Custom = 4, Error = 5;
            var kind = Said(one.Markup, "errValType") switch { "percentage" => Percentage, "stdDev" => Deviation, "cust" => Custom, "stdErr" => Error, _ => Fixed };
            output.Begin(ErrorBar).U8(one.Bar).U8(kind).U8(Says(one.Markup, "noEndCap") ? 0 : 1).U8(1).F64(Amount(one.Markup, "val") ?? (kind == Custom ? 1 : 0)).U16(kind == Custom ? one.Points : 1).End();
        }

        // ------------------------------------------------------------------------------------------------------------
        // Cells

        /// <summary>What the series remember of their cells, as a sheet with a column for each: names, values, sizes.</summary>
        void Cells()
        {
            // The points of trend lines are nowhere, and a pie shows the first of its series alone: the others are there without being counted.
            var points = series.Where(s => s.Parent == null || s.Bar != 0).Select(s => s.Points).DefaultIfEmpty(0).Max();
            bool Shows(Serie one) => one.Group.Kind != "pie" || one.Group.Series.IndexOf(one.Parent ?? one) <= 0;
            output.Begin(Rt.Dimensions).I32(0).I32(points).U16(0).U16(series.Count(Shows)).U16(0).End();
            foreach (var which in (int[])[CategorySource, ValueSource, SizeSource])
            {
                output.Record(CellsOf, which);
                var columns = series.ConvertAll(s => which == CategorySource ? s.Categories : which == ValueSource ? s.Values : s.Sizes);
                var counts = series.ConvertAll(s => s.Parent == null && SourceOf(which == CategorySource ? Child(s.Markup, "cat") ?? Child(s.Markup, "xVal") : which == ValueSource ? Child(s.Markup, "val") ?? Child(s.Markup, "yVal") : Child(s.Markup, "bubbleSize"))
                    is { } source && source.Name.LocalName.EndsWith("Ref", StringComparison.Ordinal) ? s.Points : 0);
                var next = new int[columns.Count];
                for (var row = 0; row < points; row++)
                {
                    for (var column = 0; column < columns.Count; column++)
                    {
                        if (next[column] >= columns[column].Count || columns[column][next[column]] is var cell && cell.At != row)
                        {
                            // A cell that is empty says so.
                            if (row < counts[column])
                                output.Begin(Rt.Blank).U16(row).U16(column).U16(0).End();
                            continue;
                        }
                        next[column]++;
                        if (cell.Number is { } number && !(which == CategorySource && series[column].HasTexts))
                            output.Begin(Rt.Number).U16(row).U16(column).U16(0).F64(number).End();
                        else if (CellErrors.TryParse(cell.Text, out var error))
                            output.Begin(Rt.BoolErr).U16(row).U16(column).U16(0).U8(LinkTable.BoolErr(error)).U8(1).End();
                        else if (which == CategorySource)
                            output.Begin(Rt.Label).U16(row).U16(column).U16(0).Text(SheetRecords.Cut(cell.Text, 255)).End();
                    }
                }
            }
        }
    }
}
