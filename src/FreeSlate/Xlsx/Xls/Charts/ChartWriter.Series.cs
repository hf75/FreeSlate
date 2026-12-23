using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class ChartWriter
    {
        /// <summary>A series, or a trend line or the bars of an error, which the file keeps as series of their own that belong to another.</summary>
        sealed class Row(ChartNode node, int index)
        {
            public readonly ChartNode Node = node;

            /// <summary>Its place among the series of the file, which its values are kept under.</summary>
            public readonly int Index = index;

            /// <summary>The number its automatic looks go by, and its place among the series that are drawn.</summary>
            public int Number, Order;
            public ChartNode? Format;
            public readonly List<Row> Belonging = [];
        }

        /// <summary>The series drawn in one way: columns, lines, a pie.</summary>
        sealed class Group(ChartNode node, ChartNode holder, ChartNode kind)
        {
            public readonly ChartNode Node = node, Holder = holder, Kind = kind;

            /// <summary>What says how it stands in space, or null for a flat one.</summary>
            public ChartNode? Solid;
            public readonly List<Row> Series = [];
            public bool Second => Holder.U16(0) == 1;

            /// <summary>Its place in the order the groups are drawn in.</summary>
            public int Number => Node.U16(18);
        }

        static bool IsKind(int type) => type is ChartNode.Bar or ChartNode.Line or ChartNode.Pie or ChartNode.Area or ChartNode.Scatter or ChartNode.Radar or ChartNode.RadarArea or ChartNode.Surf or ChartNode.BopPop;

        readonly List<Group> groups = [];

        List<Group> Groups() => groups;

        /// <summary>Sorts the series into the groups they are drawn with.</summary>
        void Collect()
        {
            foreach (var parent in chart.All(ChartNode.AxisParent).Take(2))
            {
                foreach (var format in parent.All(ChartNode.ChartFormat))
                {
                    if (format.Nodes.Find(n => IsKind(n.Type)) is { } kind)
                        groups.Add(new Group(format, parent, kind) { Solid = format.First(ChartNode.Chart3d) });
                }
            }
            // Series name their group by its number, which is its place in the order of drawing, not in the file.
            var sorted = groups.OrderBy(g => g.Number).ToList();
            groups.Clear();
            groups.AddRange(sorted);
            var all = chart.All(ChartNode.Series).Select((n, i) => new Row(n, i)).ToList();
            foreach (var line in all)
            {
                line.Format = line.Node.All(ChartNode.DataFormat).FirstOrDefault(f => f.U16(0) == 0xFFFF);
                line.Number = line.Format?.U16(4) ?? line.Index;
            }
            var drawn = 0;
            foreach (var line in all)
            {
                if (line.Node.First(ChartNode.SerParent) is { } parent)
                {
                    if (parent.U16(0) is >= 1 and var of && of <= all.Count && all[of - 1] != line)
                        all[of - 1].Belonging.Add(line);
                }
                else
                {
                    line.Order = drawn++;
                    var number = line.Node.First(ChartNode.SerToCrt)?.U16(0) ?? 0;
                    if (groups.Count > 0)
                        (groups.Find(g => g.Number == number) ?? groups[Math.Min(number, groups.Count - 1)]).Series.Add(line);
                }
            }
        }

        // ------------------------------------------------------------------------------------------------------------
        // Groups

        static string Grouping(bool stacked, bool percent, string plain) => percent ? "percentStacked" : stacked ? "stacked" : plain;

        XElement GroupMarkup(Group group)
        {
            var kind = group.Kind;
            var solid = group.Solid;
            var varied = Value("varyColors", group.Node.Bit(16, 0));
            XElement result;
            var axes = true;
            switch (kind.Type)
            {
                case ChartNode.Bar:
                    result = new XElement(C + (solid != null ? "bar3DChart" : "barChart"), Value("barDir", kind.Bit(4, 0) ? "bar" : "col"),
                        Value("grouping", Grouping(kind.Bit(4, 1), kind.Bit(4, 2), solid != null && !solid.Bit(12, 1) ? "standard" : "clustered")), varied);
                    Fill(result, group);
                    result.Add(Value("gapWidth", Math.Clamp(kind.U16(2), 0, 500)));
                    if (solid != null)
                    {
                        if (solid.I16(10) != 150)
                            result.Add(Value("gapDepth", Math.Clamp(solid.I16(10), 0, 500)));
                        result.Add(Value("shape", Shape(group.Node.First(ChartNode.DataFormat)?.First(ChartNode.Chart3DBarShape)) ?? "box"));
                    }
                    else if (kind.I16(0) != 0)
                        result.Add(Value("overlap", Math.Clamp(-kind.I16(0), -100, 100)));
                    result.Add(GroupLine(group, 2, "serLines"));
                    break;
                case ChartNode.Line when IsStock(group):
                    result = new XElement(C + "stockChart");
                    Fill(result, group);
                    result.Add(GroupLine(group, 0, "dropLines"), GroupLine(group, 1, "hiLowLines"), Bars(group));
                    break;
                case ChartNode.Line:
                    result = new XElement(C + (solid != null ? "line3DChart" : "lineChart"), Value("grouping", Grouping(kind.Bit(0, 0), kind.Bit(0, 1), "standard")), varied);
                    Fill(result, group);
                    result.Add(GroupLine(group, 0, "dropLines"));
                    if (solid == null)
                    {
                        result.Add(GroupLine(group, 1, "hiLowLines"), Bars(group), !(Newer || Older) || chart.All(ChartNode.AxisParent).Sum(p => p.All(ChartNode.ChartFormat).Count()) > 1 || group.Series.Exists(s => s.Format?.First(ChartNode.MarkerFormat) is not { } m || m.Bit(10, 0) || m.U16(8) != 0) ? Value("marker", true) : null, Value("smooth", false));
                    }
                    else if (solid.I16(10) != 150)
                        result.Add(Value("gapDepth", Math.Clamp(solid.I16(10), 0, 500)));
                    break;
                case ChartNode.Area:
                    result = new XElement(C + (solid != null ? "area3DChart" : "areaChart"), Value("grouping", Grouping(kind.Bit(0, 0), kind.Bit(0, 1), "standard")), varied);
                    Fill(result, group);
                    result.Add(GroupLine(group, 0, "dropLines"));
                    if (solid != null && solid.I16(10) != 150)
                        result.Add(Value("gapDepth", Math.Clamp(solid.I16(10), 0, 500)));
                    break;
                case ChartNode.Pie:
                    var hole = kind.U16(2);
                    result = new XElement(C + (hole > 0 ? "doughnutChart" : solid != null ? "pie3DChart" : "pieChart"), varied);
                    Fill(result, group);
                    if (hole > 0 || solid == null)
                        result.Add(Value("firstSliceAng", Math.Clamp(kind.U16(0), 0, 360)));
                    if (hole > 0)
                        result.Add(Value("holeSize", Math.Clamp(hole, 10, 90)));
                    axes = false;
                    break;
                case ChartNode.BopPop:
                    result = OfPie(group, varied);
                    axes = false;
                    break;
                case ChartNode.Scatter when kind.Bit(4, 0):
                    result = new XElement(C + "bubbleChart", varied);
                    Fill(result, group);
                    result.Add(Value("bubbleScale", Math.Clamp(kind.U16(0), 0, 300)), Value("showNegBubbles", kind.Bit(4, 1)));
                    if (kind.U16(2) == 2)
                        result.Add(Value("sizeRepresents", "w"));
                    break;
                case ChartNode.Scatter:
                    // The points of such a chart never differ by themselves, whatever the file says (measured).
                    result = new XElement(C + "scatterChart", Value("scatterStyle", group.Node.First(ChartNode.DataFormat)?.First(ChartNode.SerFmt)?.Bit(0, 0) == true ? "smoothMarker" : "lineMarker"), Value("varyColors", false));
                    Fill(result, group);
                    break;
                case ChartNode.Radar or ChartNode.RadarArea:
                    result = new XElement(C + "radarChart", Value("radarStyle", kind.Type == ChartNode.RadarArea ? "filled" : "marker"), varied);
                    Fill(result, group);
                    break;
                default:
                    // Seen from straight above, a surface is a map of its heights.
                    var above = solid is { } view && view.I16(2) == 90 && view.I16(0) == 0 && view.Bit(12, 0) && view.I16(4) == 0;
                    result = new XElement(C + (above ? "surfaceChart" : "surface3DChart"), Value("wireframe", !kind.Bit(0, 0)));
                    foreach (var line in group.Series)
                        result.Add(SeriesMarkup(line, group));
                    // What the file keeps as the looks of single points are those of the bands of height (measured).
                    if (group.Series.Count > 0 && DataPoints(group.Series[0], group, false).Select((p, i) => new XElement(C + "bandFmt", Value("idx", i), p.Element(C + "spPr"))).ToList() is { Count: > 0 } bands)
                    {
                        // Those of a net of wires are not filled, which older files leave to be known (measured).
                        if (Older && !kind.Bit(0, 0))
                            bands.ForEach(b => b.Element(C + "spPr")?.Element(A + "solidFill")?.ReplaceWith(new XElement(A + "noFill")));
                        result.Add(new XElement(C + "bandFmts", bands));
                    }
                    break;
            }
            if (axes)
                result.Add(AxisNumbers(group).Select(n => Value("axId", n)));
            return result;
        }

        /// <summary>The series of a group and the labels all of them show.</summary>
        void Fill(XElement result, Group group)
        {
            foreach (var line in group.Series)
                result.Add(SeriesMarkup(line, group));
            result.Add(GroupLabels(group, result.Elements().Any(s => s.Element(C + "dLbls") != null)));
        }

        /// <summary>
        /// Whether a group shows prices: three lines that are not drawn themselves, for the highest, the lowest and the last one, or four
        /// with bars for the first and the last. The file has nothing more to say it (measured with the four kinds of such charts).
        /// </summary>
        static bool IsStock(Group group) => group.Solid == null && group.Node.All(ChartNode.CrtLine).Any(l => l.U16(0) == 1)
            && group.Series.Count == (group.Node.First(ChartNode.DropBar) != null ? 4 : 3) && group.Series.TrueForAll(s => s.Format?.First(ChartNode.LineFormat)?.U16(4) == 5);

        static string? Shape(ChartNode? shape) => shape == null ? null : (shape.U8(0), shape.U8(1)) switch
        {
            (1, 0) => "cylinder", (0, 1) => "pyramid", (1, 1) => "cone", (0, 2) => "pyramidToMax", (1, 2) => "coneToMax", _ => "box",
        };

        /// <summary>The lines a group draws between its points: down to the axis (0), from the highest to the lowest (1), between the bars of a stack (2), from slices to their labels (3).</summary>
        XElement? GroupLine(Group group, int kind, string name)
        {
            var line = group.Node.Behind(ChartNode.CrtLine, n => n.U16(0) == kind);
            if (line == null)
                return null;
            // Newer versions count them otherwise.
            var stream = Stream(group.Node, kind switch { 2 => 3, 3 => 2, _ => kind });
            return new XElement(C + name, Look(stream, line.Type == ChartNode.LineFormat ? line : null, null, null, Ground.Bar));
        }

        /// <summary>The bars between the first and the last series of a group of lines.</summary>
        XElement? Bars(Group group)
        {
            var bars = group.Node.All(ChartNode.DropBar).Take(2).ToList();
            if (bars.Count == 0)
                return null;
            var result = new XElement(C + "upDownBars", Value("gapWidth", Math.Clamp(bars[0].U16(0), 0, 500)));
            for (var i = 0; i < bars.Count; i++)
                result.Add(new XElement(C + (i == 0 ? "upBars" : "downBars"), Look(Stream(bars[i], 0), bars[i].First(ChartNode.LineFormat), bars[i].First(ChartNode.AreaFormat), bars[i].First(ChartNode.GelFrame), Ground.Bar)));
            return result;
        }

        XElement OfPie(Group group, XElement varied)
        {
            var kind = group.Kind;
            var result = new XElement(C + "ofPieChart", Value("ofPieType", kind.U8(0) == 2 ? "bar" : "pie"), varied);
            Fill(result, group);
            result.Add(Value("gapWidth", Math.Clamp(kind.I16(10), 0, 500)));
            if (kind.U8(1) == 0)
            {
                result.Add(Value("splitType", kind.U16(2) switch { 1 => "val", 2 => "percent", 3 => "cust", _ => "pos" }));
                switch (kind.U16(2))
                {
                    case 0:
                        result.Add(Value("splitPos", kind.I16(4)));
                        break;
                    case 1:
                        result.Add(Real("splitPos", double.IsFinite(kind.Real(12)) ? kind.Real(12) : 0));
                        break;
                    case 2:
                        result.Add(Value("splitPos", kind.I16(6)));
                        break;
                    default:
                        if (group.Node.First(ChartNode.BopPopCustom) is { } custom)
                        {
                            var points = new XElement(C + "custSplit");
                            for (var i = 0; i < Math.Min(custom.U16(0), (custom.Data.Length - 2) * 8); i++)
                            {
                                if ((custom.U8(2 + i / 8) >> i % 8 & 1) != 0)
                                    points.Add(Value("secondPiePt", i));
                            }
                            result.Add(points);
                        }
                        break;
                }
            }
            result.Add(Value("secondPieSize", Math.Clamp(kind.I16(8), 5, 200)));
            result.Add(GroupLine(group, 2, "serLines"));
            return result;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Series

        XElement SeriesMarkup(Row line, Group group)
        {
            var type = group.Kind.Type;
            var result = new XElement(C + "ser", Value("idx", line.Number), Value("order", line.Order), Name(line, "tx"));
            var bubbles = type == ChartNode.Scatter && group.Kind.Bit(4, 0);
            var across = type == ChartNode.Scatter;
            var marked = type == ChartNode.Line && group.Solid == null || type == ChartNode.Scatter && !bubbles || type == ChartNode.Radar;
            var format = line.Format ?? new ChartNode(ChartNode.DataFormat, [0xFF, 0xFF, 0, 0, 0, 0, 0, 0]);
            result.Add(DataLook(format, group, line, null));
            if (type == ChartNode.Bar || bubbles)
                result.Add(Value("invertIfNegative", format.First(ChartNode.AreaFormat)?.Bit(10, 1) ?? false));
            if (marked)
                result.Add(Marker(format, group, line));
            if (type is ChartNode.Pie or ChartNode.BopPop && format.First(ChartNode.PieFormat) is { } slices && slices.U16(0) > 0)
                result.Add(Value("explosion", Math.Min(slices.U16(0), 400)));
            if (type != ChartNode.Surf)
                result.Add(DataPoints(line, group, marked), Labels(line, group));
            if (type is not (ChartNode.Pie or ChartNode.BopPop or ChartNode.Radar or ChartNode.RadarArea or ChartNode.Surf))
            {
                result.Add(line.Belonging.Where(b => b.Node.First(ChartNode.SerAuxTrend) != null).Select(b => Trend(b)));
                result.Add(ErrorBars(line, group));
            }
            result.Add(Categories(line.Node, line.Index, across ? "xVal" : "cat", Across(line)));
            result.Add(Values(line.Node, line.Index, 1, across ? "yVal" : "val"));
            if (bubbles)
                result.Add(Values(line.Node, line.Index, 3, "bubbleSize"), Value("bubble3D", format.First(ChartNode.SerFmt)?.Bit(0, 1) ?? false));
            else if (type is ChartNode.Line or ChartNode.Scatter)
                result.Add(Value("smooth", group.Solid == null && ((format.First(ChartNode.SerFmt) ?? (Newer || Older && across ? null : group.Node.First(ChartNode.DataFormat)?.First(ChartNode.SerFmt)))?.Bit(0, 0) ?? false)));
            return result;
        }

        /// <summary>Whether the values of a series stand in a row.</summary>
        bool Across(Row line) => line.Node.All(ChartNode.Brai).FirstOrDefault(b => b.U8(0) == 1) is { } brai && Reference(brai) is { Known: true, Areas: [var (_, area), ..] } && area.Rows == 1 && area.Columns > 1;

        /// <summary>The name of a series: a cell's text or one of its own.</summary>
        XElement? Name(Row line, string element)
        {
            var brai = line.Node.All(ChartNode.Brai).FirstOrDefault(b => b.U8(0) == 0);
            if (brai != null && Reference(brai) is { } from)
                return new XElement(C + element, StringReference(from));
            return line.Node.First(ChartNode.SeriesText) is { } text && Characters(text) is { Length: > 0 } words ? new XElement(C + element, new XElement(C + "v", Printable(words))) : null;
        }

        XElement Trend(Row line)
        {
            var trend = line.Node.First(ChartNode.SerAuxTrend)!;
            var kind = trend.U8(0);
            var degree = trend.U8(1);
            var result = new XElement(C + "trendline");
            if (line.Node.First(ChartNode.SeriesText) is { } text && Characters(text) is { Length: > 0 } words)
                result.Add(new XElement(C + "name", Printable(words)));
            var format = line.Format;
            // One left to the program is as wide as its record says, not a hairline as others are (measured).
            var drawn = format?.First(ChartNode.LineFormat);
            if (drawn != null && drawn.Bit(8, 0))
                drawn = new ChartNode(ChartNode.LineFormat, [0, 0, 0, 0, 0, 0, (byte)drawn.U8(6), (byte)drawn.U8(7), 0, 0, 0, 0]);
            if (format != null)
                result.Add(Look(Stream(format, 0), drawn, null, null, Ground.Bar));
            result.Add(Value("trendlineType", kind switch { 1 => "exp", 2 => "log", 3 => "power", 4 => "movingAvg", _ => degree <= 1 ? "linear" : "poly" }));
            if (kind == 0 && degree > 1)
                result.Add(Value("order", Math.Min(degree, 6)));
            if (kind == 4)
                result.Add(Value("period", Math.Clamp(degree, 2, 255)));
            double forward = trend.Real(12), backward = trend.Real(20), crossing = trend.Real(2);
            if (forward > 0)
                result.Add(Real("forward", forward));
            if (backward > 0)
                result.Add(Real("backward", backward));
            if (double.IsFinite(crossing))
                result.Add(Real("intercept", crossing));
            result.Add(Value("dispRSqr", trend.U8(11) != 0), Value("dispEq", trend.U8(10) != 0));
            if (chart.All(ChartNode.Text).FirstOrDefault(t => t.First(ChartNode.ObjectLink) is { } link && link.U16(0) == 4 && link.U16(2) == line.Index) is { } said && !said.Bit(24, 6) && (trend.U8(10) | trend.U8(11)) != 0)
            {
                var rotation = Turn(said);
                result.Add(new XElement(C + "trendlineLbl", Layout(said), said.Bit(24, 4) ? null : Words(said, rotation),
                    new XElement(C + "numFmt", new XAttribute("formatCode", FormatCode(said.First(ChartNode.Brai)?.U16(4) ?? 0)), new XAttribute("sourceLinked", "0")), TextGround(said), TextLook(said, said, rotation)));
            }
            return result;
        }

        IEnumerable<XElement> ErrorBars(Row line, Group group)
        {
            var bars = line.Belonging.Where(b => b.Node.First(ChartNode.SerAuxErrBar) != null).ToList();
            foreach (var across in new[] { true, false })
            {
                var own = bars.Where(b => (b.Node.First(ChartNode.SerAuxErrBar)!.U8(0) is 1 or 2) == across).ToList();
                if (own.Count == 0)
                    continue;
                var plus = own.Find(b => b.Node.First(ChartNode.SerAuxErrBar)!.U8(0) is 1 or 3);
                var minus = own.Find(b => b.Node.First(ChartNode.SerAuxErrBar)!.U8(0) is 2 or 4);
                var some = plus ?? minus!;
                var record = some.Node.First(ChartNode.SerAuxErrBar)!;
                var result = new XElement(C + "errBars");
                if (group.Kind.Type is ChartNode.Scatter or ChartNode.Line)
                    result.Add(Value("errDir", across ? "x" : "y"));
                result.Add(Value("errBarType", plus != null && minus != null ? "both" : plus != null ? "plus" : "minus"));
                result.Add(Value("errValType", record.U8(1) switch { 1 => "percentage", 2 => "fixedVal", 3 => "stdDev", 4 => "cust", _ => "stdErr" }));
                result.Add(Value("noEndCap", record.U8(2) == 0));
                if (record.U8(1) == 4)
                {
                    // Excel says no format for what stands beside the points.
                    if (plus != null)
                        result.Add(General(Values(plus.Node, plus.Index, 1, "plus")));
                    if (minus != null)
                        result.Add(General(Values(minus.Node, minus.Index, 1, "minus")));
                }
                else if (record.U8(1) != 5)
                    result.Add(Real("val", double.IsFinite(record.Real(4)) ? record.Real(4) : 0));
                // Beside lines Excel goes by the older record, as the sum over its markup does not come out (measured).
                if (some.Format is { } format)
                    result.Add(Look(group.Kind.Type is ChartNode.Line or ChartNode.Scatter ? null : Stream(format, 0), format.First(ChartNode.LineFormat), null, null, Ground.Bar));
                yield return result;
            }
        }

        static XElement? General(XElement? values)
        {
            if (values?.Descendants(C + "formatCode").FirstOrDefault() is { } format)
                format.Value = "General";
            return values;
        }

        // ------------------------------------------------------------------------------------------------------------
        // The looks of series and points

        /// <summary>The look of a series or of one of its points; null where the program decides it.</summary>
        XElement? DataLook(ChartNode format, Group group, Row line, int? point)
        {
            var stream = Stream(format, 0);
            var type = group.Kind.Type;
            var lines = type == ChartNode.Line && group.Solid == null || type == ChartNode.Radar || type == ChartNode.Scatter && !group.Kind.Bit(4, 0);
            if (stream != null)
            {
                var given = Renamed(stream, "spPr");
                // Where some slices stand in a second pie, each of them says itself how it is filled (measured).
                if (type == ChartNode.BopPop && point == null)
                    given?.Element(A + "solidFill")?.Remove();
                return given;
            }
            // What a series does not say itself the group says for all of its series.
            var all = group.Node.First(ChartNode.DataFormat);
            var border = format.First(ChartNode.LineFormat) ?? all?.First(ChartNode.LineFormat);
            var area = format.First(ChartNode.AreaFormat) ?? all?.First(ChartNode.AreaFormat);
            var result = new XElement(C + "spPr");
            if (!lines)
                result.Add(area == null || area.Bit(10, 0) ? Solid(PaletteColor(24 + (point ?? line.Number) % 40)) : Fill(area, format.First(ChartNode.GelFrame) ?? (format.First(ChartNode.AreaFormat) == null ? all?.First(ChartNode.GelFrame) : null), Ground.Series));
            // What a series leaves to the program is a line of one point, black around areas, else in the color of its number.
            result.Add(border == null || border.Bit(8, 0) ? new XElement(A + "ln", new XAttribute("w", "12700"), Solid(lines ? PaletteColor(32 + line.Number % 32) : 0), new XElement(A + "prstDash", new XAttribute("val", "solid")))
                : Line(border, lines ? Ground.Points : Ground.Series));
            // Of what was a pie with a second one before it was saved for Excel 5.0 the slices alone say how they are filled (measured).
            if (Older && type == ChartNode.Pie && point == null && group.Node.First(ChartNode.CrtLine) != null)
                result.Element(A + "solidFill")?.Remove();
            // The bands of an older surface do not shine (measured).
            if (Older && type == ChartNode.Surf)
                result.Add(new XElement(A + "sp3d", new XAttribute("prstMaterial", "flat")));
            return result;
        }

        static readonly string[] symbols = ["none", "square", "diamond", "triangle", "x", "star", "dot", "dash", "circle", "plus"];

        /// <summary>The symbols the series of a chart have in turn where nobody chose one.</summary>
        static readonly string[] turns = ["diamond", "square", "triangle", "x", "star", "circle", "plus", "dot", "dash"];

        XElement? Marker(ChartNode format, Group group, Row line)
        {
            var marker = format.First(ChartNode.MarkerFormat) ?? group.Node.First(ChartNode.DataFormat)?.First(ChartNode.MarkerFormat);
            var result = new XElement(C + "marker");
            if (Newer)
            {
                // Newer versions say the symbol by a number of its own, from none (0x23) to one the program chooses (0x2D), which
                // then has no size either.
                if (ChartExtras.Of(format).Number(ChartExtras.Symbol) is >= 0x23 and < 0x2D and var symbol)
                {
                    result.Add(Value("symbol", symbol == 0x23 ? "none" : symbol switch { 0x24 => "diamond", 0x25 => "square", 0x26 => "triangle", 0x27 => "x", 0x28 => "star", 0x29 => "dot", 0x2A => "dash", 0x2B => "circle", _ => "plus" }));
                    if (symbol != 0x23 && marker != null)
                        result.Add(MarkerSize(marker));
                }
                result.Add(Stream(format, 1) is { } stream ? Renamed(stream, "spPr") : null);
                return result.HasElements ? result : null;
            }
            // Where nobody chose one, the symbol goes by the number of the series, five points large and in the color of the line (measured).
            if (marker == null || marker.Bit(10, 0))
            {
                var color = PaletteColor(32 + line.Number % 32);
                var open = line.Number % 9 is 3 or 4 or 6;
                result.Add(Value("symbol", turns[line.Number % 9]), marker != null && format.First(ChartNode.MarkerFormat) == marker ? MarkerSize(marker) : Value("size", 5),
                    new XElement(C + "spPr", open ? new XElement(A + "noFill") : Solid(color), new XElement(A + "ln", Solid(color), new XElement(A + "prstDash", new XAttribute("val", "solid")))));
                return result;
            }
            result.Add(Value("symbol", symbols[Math.Min(marker.U16(8), 9)]));
            if (marker.U16(8) != 0)
            {
                result.Add(MarkerSize(marker));
                result.Add(new XElement(C + "spPr", marker.Bit(10, 4) ? new XElement(A + "noFill") : Solid(Rgb(marker, 4)),
                    new XElement(A + "ln", marker.Bit(10, 5) ? new XElement(A + "noFill") : new object[] { Solid(Rgb(marker, 0)), new XElement(A + "prstDash", new XAttribute("val", "solid")) })));
            }
            return result;
        }

        static XElement MarkerSize(ChartNode marker) => Value("size", marker.Data.Length < 20 ? 5 : Math.Clamp((marker.I32(16) + 10) / 20, 2, 72));

        IEnumerable<XElement> DataPoints(Row line, Group group, bool marked)
        {
            var formats = line.Node.All(ChartNode.DataFormat).Where(f => f.U16(0) < 32000).GroupBy(f => f.U16(0)).ToDictionary(f => f.Key, f => f.First());
            // The points of a chart of one series that all look otherwise: older files leave that to the program, which says it (measured with pies).
            var varied = !Newer && !marked && group.Node.Bit(16, 0) && group.Series.Count == 1 && group.Kind.Type is ChartNode.Pie or ChartNode.BopPop or ChartNode.Bar;
            if (varied)
            {
                var brai = line.Node.All(ChartNode.Brai).FirstOrDefault(b => b.U8(0) == 1);
                var count = brai != null && Reference(brai) is { } from && Points(from) is { } points ? points.Count : line.Node.U16(6);
                for (var i = 0; i < Math.Min(count, 4000); i++)
                    formats.TryAdd(i, new ChartNode(ChartNode.DataFormat, [(byte)i, (byte)(i >> 8), 0, 0, 0, 0, 0, 0]));
            }
            var whole = line.Format ?? new ChartNode(ChartNode.DataFormat, [0xFF, 0xFF, 0, 0, 0, 0, 0, 0]);
            var usual = DataLook(whole, group, line, null);
            var apart = whole.First(ChartNode.PieFormat)?.U16(0) ?? 0;
            foreach (var (point, format) in formats.OrderBy(f => f.Key))
            {
                var result = new XElement(C + "dPt", Value("idx", point));
                if (group.Kind.Type == ChartNode.Bar || group.Kind.Type == ChartNode.Scatter && group.Kind.Bit(4, 0))
                    result.Add(Value("invertIfNegative", format.First(ChartNode.AreaFormat)?.Bit(10, 1) ?? false));
                if (marked)
                    result.Add(Marker(format, group, line));
                result.Add(Value("bubble3D", format.First(ChartNode.SerFmt)?.Bit(0, 1) ?? false));
                if (group.Kind.Type is ChartNode.Pie or ChartNode.BopPop && format.First(ChartNode.PieFormat) is { } slice && slice.U16(0) != apart)
                    result.Add(Value("explosion", Math.Min(slice.U16(0), 400)));
                // One that looks as all of the series do says nothing, but for the bands of a surface and the slices of two pies (measured).
                if (DataLook(format, group, line, point) is { HasElements: true } look && (group.Kind.Type is ChartNode.Surf or ChartNode.BopPop || !XNode.DeepEquals(look, usual)))
                    result.Add(look);
                yield return result;
            }
        }
    }
}
