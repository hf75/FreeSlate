using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // The kinds of a chart: each with its settings, and the first with the legend.
    sealed partial class ChartRecords
    {
        /// <summary>A kind of chart on one pair of axes, with the series drawn so.</summary>
        sealed class Group(XElement markup, string kind, int side)
        {
            /// <summary>The markup its settings are taken from; other elements of the same kind and axes add their series.</summary>
            public readonly XElement Markup = markup;

            /// <summary>The kind: the name of its element without "Chart" and without the depth.</summary>
            public readonly string Kind = kind.Replace("3D", "", StringComparison.Ordinal);

            public readonly bool Solid = kind.EndsWith("3D", StringComparison.Ordinal);

            /// <summary>Whether it is on the first pair of axes (0) or the second (1).</summary>
            public readonly int Side = side;

            /// <summary>Its number among the kinds of the chart, by which series name it.</summary>
            public int Order;

            public readonly List<Serie> Series = [];

            /// <summary>Which of the kinds comes first where a chart has several (measured: areas, bars, lines, points).</summary>
            public int Rank => Kind switch { "bar" => 1, "line" or "stock" => 2, "scatter" or "bubble" => 3, _ => 0 };

            /// <summary>Whether a series is a line with markers and not something filled.</summary>
            public bool IsLine => !Solid && (Kind is "line" or "stock" or "scatter" || Kind == "radar" && Said(Markup, "radarStyle") != "filled");

            public bool IsPie => Kind is "pie" or "doughnut" or "ofPie";

            /// <summary>Whether the points of a single series have colors of their own.</summary>
            public bool Varies;
        }

        /// <summary>A pair of axes, with a third for the depth, and the kinds on it.</summary>
        sealed class Pair
        {
            public XElement? Along, Across, Deep;
            public readonly List<Group> Groups = [];
        }

        readonly List<Pair> axes = [];

        /// <summary>The series in the order of the file, without the lines that belong to one of them.</summary>
        readonly List<Serie> plotted = [];

        /// <summary>All series of the file: the plotted ones, then error bars, then trend lines.</summary>
        readonly List<Serie> series = [];

        IEnumerable<Group> Groups => axes.SelectMany(a => a.Groups).OrderBy(g => g.Order);

        void Arrange()
        {
            var named = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (var axis in plot?.Elements().Where(e => e.Name.LocalName is "catAx" or "dateAx" or "valAx" or "serAx") ?? [])
                named.TryAdd(Said(axis, "axId") ?? "", axis);
            // The first pair of axes is that of the first axis, whichever kind of chart comes first.
            var lead = named.Count > 0 ? Said(plot!.Elements().First(e => e.Name.LocalName is "catAx" or "dateAx" or "valAx" or "serAx"), "axId") : null;
            HashSet<string>? first = plot?.Elements().Where(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal))
                .Select(e => Children(e, "axId").Select(a => BookWriter.Text(a, "val") ?? "").Where(named.ContainsKey).ToHashSet()).Where(i => i.Count > 0).OrderByDescending(i => i.Contains(lead ?? "")).FirstOrDefault();
            List<Group> groups = [];
            var pairs = new[] { new Pair(), new Pair() };
            const int Most = 255;
            foreach (var markup in plot?.Elements().Where(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal)) ?? [])
            {
                var ids = Children(markup, "axId").Select(a => BookWriter.Text(a, "val") ?? "").Where(named.ContainsKey).ToList();
                // What has no axes stands with the first pair, unless that is taken by what has some.
                var side = ids.Count > 0 ? first!.Overlaps(ids) ? 0 : 1 : first != null ? 1 : 0;
                var kind = markup.Name.LocalName[..^"Chart".Length];
                var group = groups.Find(g => g.Kind == kind.Replace("3D", "", StringComparison.Ordinal) && g.Side == side);
                if (group == null)
                {
                    groups.Add(group = new Group(markup, kind, side));
                    group.Varies = Says(markup, "varyColors", Unsaid && group.Kind is not ("stock" or "surface"));
                    pairs[side].Groups.Add(group);
                    AxesFor(pairs[side], group, ids.ConvertAll(i => named[i]));
                }
                group.Series.AddRange(Children(markup, "ser").Take(Most).Select(s => new Serie(s, group)));
            }
            if (groups.Count == 0)
            {
                groups.Add(new Group(new XElement("barChart"), "bar", 0));
                pairs[0].Groups.Add(groups[0]);
            }
            foreach (var group in groups.OrderBy(g => g.Rank).ThenBy(g => g.Side))
                group.Order = groups.Count(g => (g.Rank, g.Side).CompareTo((group.Rank, group.Side)) < 0 || (g.Rank, g.Side) == (group.Rank, group.Side) && groups.IndexOf(g) < groups.IndexOf(group));
            // A second pair alone is the first.
            axes.Add(pairs[0]);
            if (pairs[1].Groups.Count > 0)
                axes.Add(pairs[1]);
            foreach (var pair in axes)
                pair.Groups.Sort((a, b) => a.Order.CompareTo(b.Order));
            plotted.AddRange(groups.SelectMany(g => g.Series).OrderBy(s => s.Order).Take(Most));
            foreach (var one in plotted)
                Remember(one);
            series.AddRange(plotted);
            foreach (var kind in (string[])["errBars", "trendline"])
            {
                foreach (var one in plotted)
                    series.AddRange(Beside(one, kind));
            }
            if (series.Count > Most)
                series.RemoveRange(Most, series.Count - Most);
            for (var i = 0; i < series.Count; i++)
                series[i].Position = i;
        }

        /// <summary>The axes of a kind by what they are: categories or the horizontal one of points, values, and the one in the depth.</summary>
        static void AxesFor(Pair pair, Group group, List<XElement> found)
        {
            pair.Along ??= found.Find(a => a.Name.LocalName is "catAx" or "dateAx");
            pair.Deep ??= found.Find(a => a.Name.LocalName == "serAx");
            var values = found.Where(a => a.Name.LocalName == "valAx").ToList();
            if (group.Rank == 3 && values.Count > 1)
            {
                var lying = values.FindIndex(a => Said(a, "axPos") is "b" or "t");
                if (lying < 0)
                    lying = 0;
                pair.Along ??= values[lying];
                pair.Across ??= values[lying == 0 ? 1 : 0];
            }
            else if (group.Rank == 3 && values.Count == 1)
            {
                // Points on an axis of categories have none that Excel knows.
                var none = new XElement(values[0].Name, new XElement(values[0].Name.Namespace + "delete", new XAttribute("val", "1")));
                (pair.Along, pair.Across) = (none, values[0]);
            }
            else
                pair.Across ??= values.FirstOrDefault();
        }

        // ------------------------------------------------------------------------------------------------------------
        // Records

        void GroupOf(Group group)
        {
            const int Varies = 1;
            output.Begin(ChartFormat).Zeros(16).U16(group.Varies ? Varies : 0).U16(group.Order).End();
            Nest(() =>
            {
                Kind(group);
                output.Begin(ChartLink).Zeros(8).U16(0xF).End();
                if (group.Order > 0)
                {
                    // The numbers the series of the kind have, as Excel counts them.
                    var before = Groups.First().Series.Count;
                    output.Begin(SeriesList).U16(plotted.Count);
                    for (var i = 0; i < plotted.Count; i++)
                        output.U16(before + i);
                    output.End();
                }
                var view = group.Solid || group.Kind == "surface" ? ViewOf(group) : null;
                if (group.Order == 0 && Child(chart, "legend") is { } legend)
                    LegendOf(legend);
                var looks = new List<(int Context, XElement? Own, OldLine Line)>();
                if (Child(group.Markup, "upDownBars") is { } bars)
                    Changes(bars);
                void LineFor(int which, string name, int context)
                {
                    if (Child(group.Markup, name) is not { } element)
                        return;
                    var line = LineOf(Child(element, "spPr"), style.GroupLine);
                    output.Record(ChartLine, which);
                    line.Write(output);
                    looks.Add((context, Child(element, "spPr"), line));
                }
                LineFor(0, "dropLines", 0);
                LineFor(1, "hiLowLines", 1);
                LineFor(2, "serLines", 3);
                if (Leads(group) is { } leader)
                {
                    var line = LineOf(Child(leader, "spPr"), style.GroupLine);
                    output.Record(ChartLine, 3);
                    line.Write(output);
                    looks.Add((2, Child(leader, "spPr"), line));
                }
                if (group.Kind == "area" || group.Kind == "radar" && !group.IsLine)
                    output.BeginFuture(LabelContents).U16(2).U16(0).End();
                NewSeries(group);
                foreach (var (context, own, line) in looks.OrderBy(l => l.Context))
                    LookStream(context, own, line);
                if (view != null)
                    Settings(0x37, view);
            }, 5, 0, group.Order);
        }

        /// <summary>The lines from the labels of a pie to its slices, where they are shown.</summary>
        XElement? Leads(Group group)
        {
            if (!group.IsPie || !Leading(group))
                return null;
            return group.Series.Select(s => Child(s.Markup, "dLbls")).Append(Child(group.Markup, "dLbls")).Select(l => Child(l, "leaderLines")).FirstOrDefault(l => l != null);
        }

        /// <summary>Whether they are: the labels of a series say so, or those of the kind, which have to show something.</summary>
        bool Leading(Group group) => group.Series.Exists(s => Says(Child(s.Markup, "dLbls"), "showLeaderLines")) || Child(group.Markup, "dLbls") is { } labels && Says(labels, "showLeaderLines") && Shows(labels, group) != 0;

        void Kind(Group group)
        {
            const int Stacked = 1, Percent = 2, Shadow = 4;
            var markup = group.Markup;
            var grouping = Said(markup, "grouping");
            var stacking = grouping switch { "stacked" => Stacked, "percentStacked" => Stacked | Percent, _ => 0 };
            var shadow = Shadowed(group) ? Shadow : 0;
            switch (group.Kind)
            {
                case "bar":
                {
                    var overlap = Math.Clamp(Count(markup, "overlap", -100, 100) ?? (group.Solid && stacking != 0 ? 100 : 0), -100, 100);
                    output.Begin(Bar).U16(-overlap).U16(Math.Clamp(Count(markup, "gapWidth") ?? 150, 0, 500));
                    output.U16((Said(markup, "barDir") == "bar" ? 1 : 0) | stacking << 1 | shadow << 1).End();
                    break;
                }
                case "line" or "stock":
                    output.Record(Line, stacking | shadow);
                    break;
                case "area":
                    output.Record(Area, stacking | shadow);
                    break;
                case "pie" or "doughnut":
                {
                    var angle = group.Solid ? Count(Child(chart, "view3D"), "rotY", 0, 360) ?? 0 : Count(markup, "firstSliceAng", 0, 360) ?? 0;
                    var hole = group.Kind == "doughnut" ? Math.Clamp(Count(markup, "holeSize") ?? 10, 10, 90) : 0;
                    output.Begin(Pie).U16(angle).U16(hole).U16((shadow != 0 ? 1 : 0) | (Leading(group) ? 2 : 0)).End();
                    break;
                }
                case "ofPie":
                    SecondPieOf(markup, shadow);
                    break;
                case "scatter" or "bubble":
                {
                    const int Bubbles = 1, Negative = 2, ByArea = 1, ByWidth = 2;
                    var bubbles = group.Kind == "bubble";
                    output.Begin(Scatter).U16(bubbles ? Math.Clamp(Count(markup, "bubbleScale") ?? 100, 0, 300) : 100).U16(bubbles && Said(markup, "sizeRepresents") == "w" ? ByWidth : ByArea);
                    output.U16((bubbles ? Bubbles : 0) | (bubbles && Says(markup, "showNegBubbles") ? Negative : 0) | shadow).End();
                    break;
                }
                case "radar":
                {
                    var along = axes[group.Side].Along;
                    var named = along != null && !Says(along, "delete") && Said(along, "tickLblPos") != "none";
                    output.Begin(group.IsLine ? Radar : RadarArea).U16((named ? 1 : 0) | shadow >> 1).U16(0).End();
                    break;
                }
                default:
                    output.Record(Surface, Says(markup, "wireframe") ? 2 : 3);
                    break;
            }
        }

        /// <summary>Whether the series have a shadow, their own, one of their points or that of the chart's style.</summary>
        bool Shadowed(Group group) => group.Series.Exists(s => Child(Child(s.Markup, "spPr"), "effectLst") is { } own ? Child(own, "outerShdw") != null || PointsShadowed(s) : style.HasShadows || PointsShadowed(s));

        static bool PointsShadowed(Serie one) => one.Group.IsPie && Children(one.Markup, "dPt").Any(p => IsShadowed(Child(p, "spPr")));

        void SecondPieOf(XElement markup, int shadow)
        {
            const int Position = 0, Value = 1, Percentage = 2, Custom = 3;
            var split = Said(markup, "splitType");
            var kind = split switch { "val" => Value, "percent" => Percentage, "cust" => Custom, _ => Position };
            var finds = split is null or "auto";
            // Where Excel finds out itself how many points stand there, the record says none.
            var at = finds ? 0 : Amount(markup, "splitPos") ?? 0;
            int As(int what) => kind == what ? (int)Math.Clamp(at, short.MinValue, short.MaxValue) : 0;
            output.Begin(SecondPie).U8(Said(markup, "ofPieType") == "bar" ? 2 : 1).U8(finds ? 1 : 0).U16(kind).U16(As(Position)).U16(As(Percentage));
            output.U16(Math.Clamp(Count(markup, "secondPieSize") ?? 75, 5, 200)).U16(Math.Clamp(Count(markup, "gapWidth") ?? 100, 0, 500)).F64(kind == Value ? at : 0).U16(shadow != 0 ? 1 : 0).End();
            if (kind != Custom)
                return;
            // The points of the second pie, one bit for each.
            var points = Children(Child(markup, "custSplit"), "secondPiePt").Select(p => BookWriter.Whole(p, "val", 0, 32_000) ?? 0).ToHashSet();
            var count = plotted.Count > 0 ? plotted[0].Points : 0;
            output.Begin(SecondPiePoints).U16(count + 1);
            for (var from = 0; from <= count; from += 8)
                output.U8(Enumerable.Range(0, 8).Sum(bit => points.Contains(from + bit) ? 1 << bit : 0));
            output.End();
        }

        // ------------------------------------------------------------------------------------------------------------
        // Depth

        /// <summary>How a chart with depth is seen ([MS-XLS] 2.4.44 Chart3d); gives what the later versions add to it.</summary>
        Action<ChartSettings> ViewOf(Group group)
        {
            const int Perspective = 1, Clustered = 2, FindsHeight = 4, NotPie = 0x10;
            const int RightAngles = 0x50, HeightShare = 0x65, Distance = 0x4D;
            var view = Child(chart, "view3D");
            var pie = group.IsPie;
            var lying = group.Kind == "bar" && Said(group.Markup, "barDir") == "bar";
            // A surface as a map is one with depth, seen from above.
            var above = view == null && !group.Solid;
            var straight = view != null && Says(view, "rAngAx");
            var own = Count(view, "hPercent", 5, 500);
            var clustered = group.Kind == "bar" && Said(group.Markup, "grouping") is null or "clustered";
            var deep = group.Kind == "surface" || Said(group.Markup, "grouping") == "standard";
            var elevation = above ? 90 : Count(view, "rotX", -90, 90) ?? (view == null || pie ? 15 : 0);
            var turn = pie || above ? 0 : Count(view, "rotY", 0, 360) ?? (view == null ? 20 : 0);
            var marks = pie ? 0 : NotPie | (straight ? 0 : (lying ? 0 : Perspective) | (own == null ? FindsHeight : 0)) | (clustered ? Clustered : 0);
            // Excel's own numbers come from the place the chart finds; about these for a chart of the usual size.
            var height_ = own ?? (pie ? 100 : (int)Math.Round(Math.Clamp(lying ? 92 * width / Math.Max(1, height) : (deep ? 80 : 110) * height / Math.Max(1, width), 5, 500)));
            var distance = above ? 0 : Count(view, "perspective", 0, 240) ?? 30;
            output.Begin(DepthView).U16(turn).U16(elevation).U16(distance).U16(height_).U16(Math.Clamp(Count(view, "depthPercent") ?? 100, 20, 2000)).U16(Math.Clamp(Count(group.Markup, "gapDepth") ?? 150, 0, 500)).U16(marks).End();
            return s =>
            {
                if (lying)
                    s.Mark(RightAngles, !straight);
                if (own == null && !pie)
                    s.Number(HeightShare, height_);
                if (pie && distance == 0)
                    s.Whole(Distance, 0);
            };
        }

        /// <summary>What the later versions say of walls: how thick they are.</summary>
        void Walls(ChartSettings settings)
        {
            const int Back = 0x35, Floor = 0x36, Side = 0x59, Thick = 0x5A, SideLooks = 0x1E;
            if (!Groups.Any(g => g.Solid || g.Kind == "surface"))
                return;
            if (Count(Child(chart, "backWall"), "thickness", 0, 1000) is > 0 and var back)
                settings.Whole(Back, back);
            if (Count(Child(chart, "floor"), "thickness", 0, 1000) is > 0 and var floor)
                settings.Whole(Floor, floor);
            // The older record knows one look for both walls.
            settings.Start(Side).Whole(Thick, Count(Child(chart, "sideWall"), "thickness", 0, 1000) ?? 0);
            if (Child(Child(chart, "sideWall"), "spPr") is { } looks)
                settings.Package(SideLooks, ChartPackage.Of(Markup(looks, "spPr")));
            settings.End(Side);
        }

        // ------------------------------------------------------------------------------------------------------------
        // Bars between lines, new series

        /// <summary>The bars between the first and the last line: those up, and those down.</summary>
        void Changes(XElement bars)
        {
            var gap = Math.Clamp(Count(bars, "gapWidth") ?? 150, 0, 500);
            for (var i = 0; i < 2; i++)
            {
                var own = Child(Child(bars, i == 0 ? "upBars" : "downBars"), "spPr");
                output.Record(DropBar, gap);
                var line = LineOf(own, style.ChangeLine);
                var (area, fill) = AreaOf(own, style.Change(i == 0), false);
                Nest(() =>
                {
                    line.Write(output);
                    area.Write(output);
                    if (fill != null)
                        Write(fill);
                    LookStream(0, own, line, area, fill);
                }, 0xF, 0, i);
            }
        }

        /// <summary>
        /// What a series added later would look like, where that is not what a new chart of the kind has: lines of stocks and
        /// smooth ones, bars that are no boxes, slices apart from each other.
        /// </summary>
        void NewSeries(Group group)
        {
            const int Unsaid = 0xFFFD, Automatic = 1, HasDefaults = 8;
            var smooth = group.Kind == "scatter" && Said(group.Markup, "scatterStyle") is "smoothMarker" or "smooth";
            var shape = group is { Kind: "bar", Solid: true } ? ShapeOf(group.Markup) : 0;
            var apart = group.IsPie && group.Series.Count > 0 ? Count(group.Series[0].Markup, "explosion", 0, 400) ?? 0 : 0;
            var area = group.Kind == "radar" && !group.IsLine;
            var stock = group.Kind == "stock";
            var ribbon = group is { Kind: "line", Solid: true };
            if (!smooth && shape == 0 && apart == 0 && !area && !stock && !ribbon)
                return;
            output.Begin(DataFormat).U16(0).U16(0).U16(Unsaid).U16(0).End();
            Nest(() =>
            {
                output.Record(BarShape, shape);
                (smooth || stock ? OldLine.None with { Marks = stock ? HasDefaults : HasDefaults | Automatic } : new OldLine(Ink, 0, 0, -1, HasDefaults | Automatic)).Write(output);
                OldArea.Automatic.Write(output);
                output.Record(PieFormat, apart);
                if (smooth)
                    output.Record(SeriesFormat, 1);
                var none = area || stock || ribbon;
                output.Begin(MarkerFormat).I32(0).I32(0).U16(none ? 0 : 2).U16(none ? 0 : Automatic).U16(Ink).U16(Ink).I32(smooth ? 100 : 60).End();
            });
        }

        // ------------------------------------------------------------------------------------------------------------
        // Legend and table

        /// <summary>The place of a legend, by the numbers of [MS-XLS] 2.4.152 Legend.</summary>
        static int SideOf(XElement legend) => Said(legend, "legendPos") switch { "b" => 0, "tr" => 1, "t" => 2, "l" => 4, _ => 3 };

        void LegendOf(XElement legend)
        {
            const int Block = 9, Settled = 0xF, OverlayName = 0x2F, SettingsParent = 0xF, Unset = 7;
            var side = SideOf(legend);
            var place = LayoutOf(legend);
            var moved = place is { ModeX: 2, ModeY: 2 };
            var standing = side is 1 or 3 or 4 ? 0x10 : 0;
            var (x, y) = moved ? (Share(place.X), Share(place.Y)) : (0, 0);
            var (w, h) = moved && place is { ModeWidth: > 0, ModeHeight: > 0 } ? (Share(place.Width), Share(place.Height)) : (0, 0);
            output.Begin(Legend).I32(x).I32(y).I32(w).I32(h).U8(moved ? Unset : side).U8(1).U16((moved ? 2 : Settled) | standing).End();
            var look = Child(legend, "txPr");
            var font = FontOf(look, Usual.Font);
            Nest(() =>
            {
                const int FromCorner = 5, InPoints = 1, Parent = 2;
                // Without a size a legend is as large as its entries.
                At(FromCorner, moved && w > 0 ? InPoints : Parent, x, y, (int)Math.Round(place.Width * width * (moved ? 1 : 0)), (int)Math.Round(place.Height * height * (moved ? 1 : 0)));
                TextIn(font, new Standing(IsAutomatic | IsMade));
                FrameOf(Child(legend, "spPr"), style.None, style.None, moved ? w > 0 ? 0 : FindsSize : FindsSize | FindsPlace, 0);
                var sum = x ^ y ^ (moved && w > 0 ? Pixels(place.Width * width) ^ Pixels(place.Height * height) : moved ? 1 : 1);
                Later(LabelLayout).I32(sum).U16(side << 1);
                // Its size is said by its other corner.
                Modes(moved && w > 0 ? place with { ModeWidth = 2, ModeHeight = 2, Width = place.X + place.Width, Height = place.Y + place.Height } : place);
                TextStream(look, font, new Standing(0, 0, 0), always: true);
                Settings(SettingsParent, s => s.Mark(OverlayName, Says(legend, "overlay")));
            }, Block, 1);
        }

        static int Pixels(double points) => (int)Math.Round(Math.Round(points) * 96 / 72);

        /// <summary>A text within another element: how what it holds is written.</summary>
        void TextIn(in ChartFont font, in Standing standing)
        {
            var number = font.Number;
            Letters(font, standing);
            Nest(() =>
            {
                At(2, 2);
                output.Record(TextFont, number);
                From(NameSource, Typed);
            });
        }

        /// <summary>The table of the values under the plot area.</summary>
        void TableOf()
        {
            const int Rows = 1, Columns = 2, Outline = 4, Keys = 8, Block = 6, LegendBlock = 9, InTable = 0x3F, Unset = 7;
            if (Child(plot, "dTable") is not { } table)
                return;
            output.Record(DataTable, (Says(table, "showHorzBorder", true) ? Rows : 0) | (Says(table, "showVertBorder", true) ? Columns : 0) | (Says(table, "showOutline", true) ? Outline : 0) | (Says(table, "showKeys", true) ? Keys : 0));
            var look = Child(table, "txPr");
            var font = FontOf(look, Usual.Font);
            Nest(() =>
            {
                output.Begin(Legend).I32(0).I32(0).I32(0).I32(0).U8(Unset).U8(1).U16(InTable).End();
                Nest(() =>
                {
                    At(3, 2);
                    TextIn(font, new Standing(IsAutomatic | IsMade));
                    FrameOf(Child(table, "spPr"), style.AxisLine, style.None, FindsSize | FindsPlace, 0, bare: true);
                    TextStream(look, font, new Standing(0, 0, 0));
                }, LegendBlock);
            }, Block);
        }
    }
}
