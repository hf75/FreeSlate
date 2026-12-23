using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class ChartWriter
    {
        /// <summary>The numbers the axes of a group have in the part.</summary>
        static IEnumerable<int> AxisNumbers(Group group)
        {
            var first = group.Second ? 4 : 1;
            yield return first;
            yield return first + 1;
            // An axis into the depth is one the file has, or none, which has the number 0.
            if ((group.Solid != null || group.Kind.Type == ChartNode.Surf) && group.Holder.All(ChartNode.Axis).Any(a => a.U16(0) == 2))
                yield return first + 2;
            else if (group.Solid != null)
                yield return 0;
        }

        /// <summary>
        /// Whether an axis is one nobody sees: it has a line that is not drawn, and does not say that it is shown nevertheless (measured:
        /// its marks and labels are gone too, whatever the file says of them).
        /// </summary>
        static bool Deleted(ChartNode? axis) => axis == null || axis.Behind(ChartNode.AxisLine, n => n.U16(0) == 0) is { Type: ChartNode.LineFormat } line && line.U16(4) == 5 && !line.Bit(8, 2);

        IEnumerable<XElement> Axes(ChartNode parent, List<Group> own, bool second)
        {
            var group = own[0];
            if (group.Kind.Type is ChartNode.Pie or ChartNode.BopPop)
                yield break;
            var numbers = AxisNumbers(group).ToList();
            var axes = parent.All(ChartNode.Axis).ToList();
            var category = axes.Find(a => a.U16(0) == 0);
            var value = axes.Find(a => a.U16(0) == 1);
            var series = axes.Find(a => a.U16(0) == 2);
            var turned = group.Kind.Type == ChartNode.Bar && group.Kind.Bit(4, 0);
            if (group.Kind.Type == ChartNode.Scatter)
            {
                yield return ValueAxis(parent, category, value, numbers[0], numbers[1], "b", 3, second, group);
                yield return ValueAxis(parent, value, category, numbers[1], numbers[0], "l", 2, second, group);
            }
            else
            {
                yield return CategoryAxis(parent, category, value, numbers[0], numbers[1], turned ? "l" : "b", group, second);
                yield return ValueAxis(parent, value, category, numbers[1], numbers[0], turned ? "b" : "l", 2, second, group);
                if (numbers.Count > 2 && numbers[2] != 0)
                    yield return SeriesAxis(parent, series, numbers[2], numbers[1], group);
            }
        }

        /// <summary>The side an axis stands at: at the other end where the axis it crosses is met at its largest value.</summary>
        static string Side(string usual, ChartNode? other)
        {
            var far = other?.First(ChartNode.ValueRange) is { } values ? values.Bit(40, 7) != values.Bit(40, 6) : other?.First(ChartNode.CatSerRange) is { } range && range.Bit(6, 1) != range.Bit(6, 2);
            return !far ? usual : usual switch { "b" => "t", "l" => "r", _ => usual };
        }

        XElement AxisHead(string name, int number, ChartNode? axis, ChartNode? other, string side)
        {
            var result = new XElement(C + name, Value("axId", number));
            var scaling = new XElement(C + "scaling");
            var newer = axis == null ? ChartExtras.None : ChartExtras.Of(axis);
            if (axis?.First(ChartNode.ValueRange) is { } range)
            {
                var logarithmic = range.Bit(40, 5);
                double Of(double value) => logarithmic ? Math.Pow(10, value) : value;
                if (logarithmic)
                    scaling.Add(Real("logBase", newer.Real(ChartExtras.LogBase) is { } given and >= 2 and <= 1000 ? given : 10));
                scaling.Add(Value("orientation", range.Bit(40, 6) ? "maxMin" : "minMax"));
                if (!range.Bit(40, 1) && double.IsFinite(Of(range.Real(8))))
                    scaling.Add(Real("max", Of(range.Real(8))));
                if (!range.Bit(40, 0) && double.IsFinite(Of(range.Real(0))))
                    scaling.Add(Real("min", Of(range.Real(0))));
            }
            else
            {
                var categories = axis?.First(ChartNode.CatSerRange);
                scaling.Add(Value("orientation", categories != null && categories.Bit(6, 2) ? "maxMin" : "minMax"));
                if (name == "dateAx" && axis?.First(ChartNode.AxcExt) is { } dates)
                {
                    if (!dates.Bit(16, 1))
                        scaling.Add(Value("max", dates.U16(2)));
                    if (!dates.Bit(16, 0))
                        scaling.Add(Value("min", dates.U16(0)));
                }
            }
            result.Add(scaling, Value("delete", Deleted(axis)), Value("axPos", Side(side, other)));
            return result;
        }

        /// <summary>The lines of a grid behind the chart.</summary>
        XElement? Grid(ChartNode axis, int kind, string name)
        {
            if (axis.Behind(ChartNode.AxisLine, n => n.U16(0) == kind) is not { } line)
                return null;
            return new XElement(C + name, Look(Stream(axis, kind), line.Type == ChartNode.LineFormat ? line : null, null, null, Ground.Bar));
        }

        static readonly string[] marks = ["none", "in", "out", "cross"];
        static readonly string[] labels = ["none", "low", "high", "nextTo"];

        /// <summary>What every kind of axis says after its place: grids, title, format, marks, labels, looks.</summary>
        /// <param name="group">The group the axis belongs to.</param>
        void AxisBody(XElement result, ChartNode parent, ChartNode? axis, int title, ChartNode? source, Group group, string side = "b")
        {
            if (axis != null)
            {
                result.Add(Grid(axis, 1, "majorGridlines"), Grid(axis, 2, "minorGridlines"), Title(parent, title, side is "l" or "r" ? 90 : 0));
                // The spokes of a net are said even where there are none (measured).
                if (result.Element(C + "majorGridlines") == null && group.Kind.Type is ChartNode.Radar or ChartNode.RadarArea && axis.U16(0) == 0)
                    result.Element(C + "axPos")!.AddAfterSelf(new XElement(C + "majorGridlines", new XElement(C + "spPr", new XElement(A + "ln", new XAttribute("w", "12700"), new XElement(A + "noFill")))));
            }
            var format = axis?.First(ChartNode.IFmt);
            if (axis == null || Deleted(axis))
            {
                // Categories that are texts have no format where they are not seen, but at the second axis (measured).
                if (format != null || source != null && Reference(source) is { } hidden && (group.Second || Points(hidden) is { Count: > 0 } values && !values.Exists(p => p.Kind == ValueKind.Text)))
                    result.Add(AxisNumberFormat(format, source, group, title));
                result.Add(Value("majorTickMark", "out"), Value("minorTickMark", "none"), Value("tickLblPos", "nextTo"));
                return;
            }
            result.Add(AxisNumberFormat(format, source, group, title));
            // The spokes of a net are neither marked nor drawn (measured).
            if (group.Kind.Type is ChartNode.Radar or ChartNode.RadarArea && axis.U16(0) == 0)
            {
                result.Add(Value("majorTickMark", "out"), Value("minorTickMark", "none"), Value("tickLblPos", "nextTo"), AxisText(axis, axis.First(ChartNode.Tick) ?? unmarked));
                return;
            }
            // An axis without a record of its marks has them across its line (measured).
            var tick = axis.First(ChartNode.Tick) ?? unmarked;
            result.Add(Value("majorTickMark", marks[tick.U8(0) & 3]), Value("minorTickMark", marks[tick.U8(1) & 3]), Value("tickLblPos", labels[tick.U8(2) & 3]));
            var line = axis.Behind(ChartNode.AxisLine, n => n.U16(0) == 0);
            result.Add(Look(Stream(axis, 0), line?.Type == ChartNode.LineFormat ? line : thin, null, null, Ground.Bar));
            result.Add(AxisText(axis, tick));
        }

        static readonly ChartNode unmarked = new(ChartNode.Tick, [3, 0, 3, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 3, 0, 0x4D, 0, 0, 0]);

        /// <summary>How the labels of an axis look.</summary>
        XElement? AxisText(ChartNode axis, ChartNode tick)
        {
            // The axis across a chart of points is one of values, which its record does not say: the sum over its look is then made otherwise
            // than Excel looks for, so that it goes by the older records (measured).
            if (TextStream(axis, tick, axis.First(ChartNode.FontX), axis.U16(0) == 1 ? (0, 0) : (2, 0)) is { } given)
                return Renamed(given, "txPr");
            // An axis of an older file that shows no labels has no font for them either (measured).
            if (Older && axis.First(ChartNode.FontX) == null)
                return null;
            return Texts(Body(Turned(tick)), Letters(axis.First(ChartNode.FontX)?.U16(0) ?? FontOf(new ChartNode(0, [])), tick.Bit(24, 0) ? null : Rgb(tick, 4)));
        }

        /// <summary>The number format of an axis: its own, else that of what it shows, which is a percentage where the parts of a whole stand on each other.</summary>
        XElement AxisNumberFormat(ChartNode? format, ChartNode? source, Group group, int title)
        {
            var shares = title == 2 && group.Kind.Type switch { ChartNode.Bar => group.Kind.Bit(4, 2), ChartNode.Line or ChartNode.Area => group.Kind.Bit(0, 1), _ => false };
            return new XElement(C + "numFmt", new XAttribute("formatCode", format == null && shares ? "0%" : FormatCode(format?.U16(0) ?? AxisFormat(source))), new XAttribute("sourceLinked", format == null ? "1" : "0"));
        }

        /// <summary>The number format an axis takes from the values it shows: that of the first one.</summary>
        int AxisFormat(ChartNode? source) => source != null && Reference(source) is { } from && Points(from) is { Count: > 0 } points ? points[0].Format : 0;

        /// <summary>Where an axis crosses the other one.</summary>
        static XElement Crossing(ChartNode? other)
        {
            if (other?.First(ChartNode.ValueRange) is { } range)
            {
                if (range.Bit(40, 7))
                    return Value("crosses", "max");
                if (range.Bit(40, 4) || !double.IsFinite(range.Real(32)))
                    return Value("crosses", "autoZero");
                return Real("crossesAt", range.Bit(40, 5) ? Math.Pow(10, range.Real(32)) : range.Real(32));
            }
            if (other?.First(ChartNode.CatSerRange) is { } categories)
            {
                if (categories.Bit(6, 1))
                    return Value("crosses", "max");
                return categories.U16(0) <= 1 ? Value("crosses", "autoZero") : Value("crossesAt", categories.U16(0));
            }
            return Value("crosses", "autoZero");
        }

        static ChartNode? FirstBrai(Group group, int kind) => group.Series.Count == 0 ? null : group.Series[0].Node.All(ChartNode.Brai).FirstOrDefault(b => b.U8(0) == kind);

        XElement ValueAxis(ChartNode parent, ChartNode? axis, ChartNode? other, int number, int crossed, string side, int title, bool second, Group group)
        {
            var result = AxisHead("valAx", number, axis, other, side);
            AxisBody(result, parent, axis, title, FirstBrai(group, title == 3 ? 2 : 1), group, side);
            result.Add(Value("crossAx", crossed), Crossing(other));
            result.Add(Value("crossBetween", other?.First(ChartNode.CatSerRange) is { } range && range.Bit(6, 0) ? "between" : "midCat"));
            if (axis?.First(ChartNode.ValueRange) is { } values)
            {
                double Of(double value) => values.Bit(40, 5) ? Math.Pow(10, value) : value;
                if (!values.Bit(40, 2) && Of(values.Real(16)) is > 0 and < double.PositiveInfinity and var major)
                    result.Add(Real("majorUnit", major));
                if (!values.Bit(40, 3) && Of(values.Real(24)) is > 0 and < double.PositiveInfinity and var minor)
                    result.Add(Real("minorUnit", minor));
            }
            if (axis != null)
                result.Add(Units(parent, axis));
            return result;
        }

        static readonly string[] scales = ["", "hundreds", "thousands", "tenThousands", "hundredThousands", "millions", "tenMillions", "hundredMillions", "billions", "trillions"];

        /// <summary>The unit the numbers of an axis are shown in: thousands, millions.</summary>
        XElement? Units(ChartNode parent, ChartNode axis)
        {
            if (axis.First(ChartNode.YMult) is not { } unit)
                return null;
            var kind = unit.U16(4);
            var result = new XElement(C + "dispUnits");
            if (kind is > 0 and < 10)
                result.Add(Value("builtInUnit", scales[kind]));
            else if (kind == 0xFFFF && unit.Real(6) is > 0 and < double.PositiveInfinity and var own)
                result.Add(Real("custUnit", own));
            else
                return null;
            if (Label(axis, 12) is { } text && !text.Bit(24, 6))
                result.Add(new XElement(C + "dispUnitsLbl", Words(text, Turned(text)), Layout(text) ?? new XElement(C + "layout"), TextGround(text), TextLook(text, text, Turned(text))));
            return result;
        }

        static readonly string[] times = ["days", "months", "years"];

        XElement CategoryAxis(ChartNode parent, ChartNode? axis, ChartNode? other, int number, int crossed, string side, Group group, bool second)
        {
            var dates = axis?.First(ChartNode.AxcExt);
            var source = FirstBrai(group, 2);
            // Where the kind of axis is left to the program, the categories tell it: days, or anything else.
            var byDate = dates != null && !Deleted(axis) && dates.Bit(16, 4) && (!dates.Bit(16, 7) || Days(source));
            var result = AxisHead(byDate ? "dateAx" : "catAx", number, axis, other, side);
            AxisBody(result, parent, axis, 3, source, group, side);
            result.Add(Value("crossAx", crossed), Crossing(other), Value("auto", !Older && group.Kind.Type is not (ChartNode.Radar or ChartNode.RadarArea) && (dates == null || dates.Bit(16, 7))));
            var labels = axis?.First(ChartNode.CatLab);
            var range = axis?.First(ChartNode.CatSerRange);
            var newer = axis == null ? ChartExtras.None : ChartExtras.Of(axis);
            if (!byDate)
                result.Add(Value("lblAlgn", labels?.U16(6) switch { 1 => "l", 3 => "r", _ => "ctr" }));
            result.Add(Value("lblOffset", Math.Clamp(labels?.U16(4) ?? 100, 0, 1000)));
            // What a newer version keeps beside the records is what it chose itself, so the records' numbers are not meant (measured).
            if (byDate)
            {
                result.Add(Value("baseTimeUnit", newer.Number(ChartExtras.BaseUnit) switch { 0x60 => "days", 0x61 => "months", 0x62 => "years", _ => times[Math.Min(dates!.U16(12), 2)] }));
                if (newer.Real(ChartExtras.MajorUnit) == null && dates!.U16(4) > 0)
                    result.Add(Value("majorUnit", dates.U16(4)), Value("majorTimeUnit", times[Math.Min(dates.U16(6), 2)]));
                if (newer.Real(ChartExtras.MinorUnit) == null && dates!.U16(8) > 0)
                    result.Add(Value("minorUnit", dates.U16(8)), Value("minorTimeUnit", times[Math.Min(dates.U16(10), 2)]));
                return result;
            }
            // Every category with a label is how the records say that the program chooses: Excel then writes how many fit (measured: 1, 5, 14).
            if (newer.Number(ChartExtras.LabelSkip) == null && range?.U16(2) is > 1 and var skip)
                result.Add(Value("tickLblSkip", skip));
            var net = group.Kind.Type is ChartNode.Radar or ChartNode.RadarArea;
            if (newer.Number(ChartExtras.MarkSkip) == null && !Deleted(axis) && !(Older && net) && range?.U16(4) is > 0 and var mark)
                result.Add(Value("tickMarkSkip", mark));
            // A chart in space that is not seen from straight ahead shows one row of names; older files leave that to be known (measured).
            result.Add(Value("noMultiLvlLbl", newer.Flag(ChartExtras.OneLevel) ?? (Older && group.Solid is { } solid && solid.Bit(12, 0))));
            return result;
        }

        /// <summary>Whether categories are days: numbers in the format of a date.</summary>
        bool Days(ChartNode? categories) => categories != null && Reference(categories) is { } from && Points(from) is { Count: > 0 } points && points.Find(p => p.Kind != ValueKind.Empty) is { Kind: ValueKind.Number } first
            && FreeSlate.Xlsx.Formats.NumberFormat.Parse(FormatCode(first.Format)).IsDateTime;

        XElement SeriesAxis(ChartNode parent, ChartNode? axis, int number, int crossed, Group group)
        {
            var result = AxisHead("serAx", number, axis, null, "b");
            AxisBody(result, parent, axis, 7, null, group);
            result.Add(Value("crossAx", crossed), Value("crosses", "autoZero"));
            if (axis?.First(ChartNode.CatSerRange) is { } range)
            {
                if (range.U16(2) > 0)
                    result.Add(Value("tickLblSkip", range.U16(2)));
                if (range.U16(4) > 0)
                    result.Add(Value("tickMarkSkip", range.U16(4)));
            }
            return result;
        }
    }
}
