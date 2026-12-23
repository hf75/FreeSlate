using System.Xml.Linq;
using FreeSlate.Xlsx.Formats;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    // Axes: their scales, their labels, their lines, and behind them the walls and the plot area.
    sealed partial class ChartRecords
    {
        /// <summary>What an axis is: that of the categories, of the values, in the depth, or the lying one of a chart of points.</summary>
        const int AlongAxis = 0, AcrossAxis = 1, DeepAxis = 2, LyingAxis = 3;

        /// <summary>A pair of axes with the kinds of charts on it.</summary>
        void AxesOf(int side)
        {
            const int Block = 0, AlongTitle = 3, AcrossTitle = 2, DeepTitle = 7, TitleContext = 4;
            var pair = axes[side];
            output.Begin(AxisParent).U16(side).Zeros(16).End();
            Nest(() =>
            {
                var place = side == 0 ? LayoutOf(plot) : default;
                if (place is { ModeX: 2, ModeY: 2 })
                {
                    var (left, below) = place.Inner ? (LabelWidth, LabelHeight) : (0, 0);
                    At(2, 2, Share(place.X) - left, Share(place.Y), Share(place.Width) + left, Share(place.Height) + below);
                }
                else
                    At(2, 2);
                var points = pair.Along?.Name.LocalName == "valAx";
                var turned = Said(pair.Along, "axPos") is "l" or "r";
                if (pair is { Along: { } along, Across: { } across })
                {
                    if (points)
                        ValueAxis(along, across, LyingAxis, side, pair);
                    else
                        CategoryAxis(along, across, side, pair);
                    ValueAxis(across, along, AcrossAxis, side, pair);
                }
                if (pair.Deep is { } deep)
                    SeriesAxis(deep);
                if (Child(pair.Along, "title") is { } first && !Says(pair.Along, "delete"))
                    Title(first, new Owned(AlongTitle, TitleContext, points ? LyingAxis : AlongAxis), turned ? 90 : 0);
                if (Child(pair.Across, "title") is { } second && !Says(pair.Across, "delete"))
                    Title(second, new Owned(AcrossTitle, TitleContext, AcrossAxis), turned ? 0 : 90);
                if (Child(pair.Deep, "title") is { } third && !Says(pair.Deep, "delete"))
                    Title(third, new Owned(DeepTitle, TitleContext, DeepAxis), 0);
                if (side == 0)
                    PlotAreaOf(pair);
                foreach (var group in pair.Groups)
                    GroupOf(group);
            }, Block, 0, side);
        }

        /// <summary>About as much as the labels of the axes take, in parts of the chart: for versions that place the plot area with them.</summary>
        int LabelWidth => (int)(Usual.Font.Size * 3 / Math.Max(1, width) * Whole);

        int LabelHeight => (int)(Usual.Font.Size * 2 / Math.Max(1, height) * Whole);

        /// <summary>
        /// The plot area, where something of it is to be seen: charts of slices have none, those with depth walls instead.
        /// </summary>
        void PlotAreaOf(Pair pair)
        {
            const int Context = 1;
            if (pair.Along == null || pair.Groups.Exists(g => g.Solid || g.Kind == "surface"))
                return;
            var own = Child(plot, "spPr");
            var line = LineOf(own, style.None);
            var usual = style.Plot(false);
            var (area, _) = AreaOf(own, usual, true);
            if (!line.Shown && area.Pattern == 0)
                return;
            output.Record(PlotArea);
            FrameOf(own, style.None, usual, FindsSize | FindsPlace, Context, Child(plot, "pictureOptions"));
        }

        // ------------------------------------------------------------------------------------------------------------
        // Scales

        /// <summary>Where another axis crosses this one: a number, or whether it is at the end.</summary>
        static (double? At, bool AtEnd) CrossedAt(XElement other) => (Amount(other, "crossesAt"), Said(other, "crosses") == "max");

        static bool Backwards(XElement axis) => Said(Child(axis, "scaling"), "orientation") == "maxMin";

        void AxisRecord(int kind) => output.Begin(Axis).U16(kind == LyingAxis ? 0 : kind).Zeros(16).End();

        /// <summary>The names of the settings of an axis that came later, and what they belong to.</summary>
        const int ValueSettings = 1, CategorySettings = 4;

        void CategoryAxis(XElement axis, XElement other, int side, Pair pair)
        {
            const int Between = 1, AtTheEnd = 2, Reversed = 4;
            const int FindsLeast = 1, FindsMost = 2, FindsMajor = 4, FindsMinor = 8, OfDates = 0x10, FindsBase = 0x20, FindsCross = 0x40, FindsDates = 0x80;
            const int NoLevels = 0x2E, LabelStep = 0x51, MarkStep = 0x52, Major = 0x53, Minor = 0x54, BaseUnit = 0x5F, MajorUnit = 0x6A, MinorUnit = 0x6B, Days = 0x60;
            // An axis that finds out itself what its categories are has dates where all of them are, and none where one is not.
            var made = axis.Name.LocalName == "dateAx";
            var dates = Says(axis, "auto", Unsaid) && pair.Groups.Exists(g => g.Series.Count > 0) ? pair.Groups.TrueForAll(g => g.Series.TrueForAll(HasDates)) : made;
            var (at, atEnd) = CrossedAt(other);
            var count = plotted.Count > 0 ? plotted.Max(s => s.Points) : 0;
            var room = Said(axis, "axPos") is "l" or "r" ? height : width;
            // Labels that would lie on each other are left out; each needs the height of its letters, as they can be turned.
            const double LineHeight = 1.2, PlotShare = 0.8;
            var automatic = Math.Max(1, (int)Math.Ceiling(count * Usual.Font.Size * LineHeight / Math.Max(1, room * PlotShare)));
            var (labels, marks) = (Count(axis, "tickLblSkip", 1, 31_999), Count(axis, "tickMarkSkip", 1, 31_999));
            // Names in groups stand between the marks, whatever the axis says.
            // and those of a surface never do.
            var between = !pair.Groups.Exists(g => g.Kind == "surface") && (Said(other, "crossBetween") != "midCat" || pair.Groups.Exists(g => !g.Solid && g.Series.Exists(s => s.HasLevels)));
            static int Unit(string? name) => name switch { "months" => 1, "years" => 2, _ => 0 };
            AxisRecord(AlongAxis);
            Nest(() =>
            {
                output.Begin(CategoryRange).U16((int)Math.Clamp(at ?? 1, 0, 31_999)).U16(labels ?? (dates ? 1 : automatic)).U16(marks ?? 1);
                output.U16((between ? Between : 0) | (atEnd ? AtTheEnd : 0) | (Backwards(axis) ? Reversed : 0)).End();
                var scale = Child(axis, "scaling");
                var (least, most) = (Amount(scale, "min"), Amount(scale, "max"));
                var (major, minor) = (dates ? Amount(axis, "majorUnit") : null, dates ? Amount(axis, "minorUnit") : null);
                // Days, months or years, whichever the axis finds by the dates it shows where nothing is said.
                var shown = dates ? pair.Groups.SelectMany(g => g.Series).SelectMany(s => s.Categories).Select(c => c.Number).OfType<double>().ToList() : [];
                var (first, last) = shown.Count > 0 ? (shown.Min(), shown.Max()) : (0, 0);
                var smallest = dates ? Said(axis, "baseTimeUnit") is { } own ? Unit(own) : Least(shown) : 0;
                var wide = Math.Max(smallest, last - first > 3 * 366 ? 2 : last - first > 31 ? 1 : 0);
                int Of(string name) => Said(axis, name) is { } own ? Unit(own) : wide;
                // Whether the steps are found stands in the later settings here: the marks for it make fixed ones of them.
                var finds = (least == null ? FindsLeast : 0) | (most == null ? FindsMost : 0) | (dates ? 0 : FindsMajor | FindsMinor | FindsBase)
                    | (dates || made ? OfDates : 0) | (at == null ? FindsCross : 0) | (Says(axis, "auto", Unsaid) ? FindsDates : 0);
                // Dates are counted in the smallest unit: days, or months or years since 1900. The other axis stands at the first.
                int Date(double serial) => (int)Math.Clamp(smallest switch { 1 => MonthsTo(serial), 2 => MonthsTo(serial) / 12, _ => serial }, 0, ushort.MaxValue);
                output.Begin(DateRange).U16(dates ? Date(least ?? first) : 0).U16(dates ? Date(most ?? last) : 0).U16((int)Math.Clamp(major ?? 1, 1, ushort.MaxValue)).U16(dates ? Of("majorTimeUnit") : 0)
                    .U16((int)Math.Clamp(minor ?? 1, 1, ushort.MaxValue)).U16(dates ? Of("minorTimeUnit") : 0);
                output.U16(smallest).U16(dates ? Date(at ?? least ?? first) : (int)Math.Clamp(at ?? 0, 0, ushort.MaxValue)).U16(finds).End();
                // How far the labels are from the axis, in percent of the usual, and how those of several levels are aligned.
                var align = Said(axis, "lblAlgn") switch { "l" => 1, "r" => 3, _ => 2 };
                OpenBlocks();
                if (!dates)
                    output.Begin(LabelPlaces).U16(LabelPlaces).U16(0).U16(Math.Clamp(Count(axis, "lblOffset") ?? 100, 0, 1000)).U16(align).U16(2).U16(0).End();
                AxisLooks(axis, AlongAxis, side, pair, () =>
                {
                    if (dates)
                    {
                        // What the axis found, which newer versions find again.
                        var (unitSaid, majorSaid, minorSaid) = (Said(axis, "baseTimeUnit") != null, Said(axis, "majorTimeUnit") != null, Said(axis, "minorTimeUnit") != null);
                        if (major == null || minor == null || !unitSaid || !majorSaid || !minorSaid)
                        {
                            Settings(CategorySettings, s =>
                            {
                                if (major == null)
                                    s.Number(Major, 1);
                                if (minor == null)
                                    s.Number(Minor, 1);
                                if (!unitSaid)
                                    s.Choice(BaseUnit, Days + smallest);
                                if (!majorSaid)
                                    s.Choice(MajorUnit, Days + wide);
                                if (!minorSaid)
                                    s.Choice(MinorUnit, Days + wide);
                            });
                        }
                        return;
                    }
                    Settings(CategorySettings, s => s.Mark(NoLevels, Says(axis, "noMultiLvlLbl", Unsaid)));
                    if (labels == null || marks == null)
                    {
                        // The steps that stand in the older record because it has no word for finding them.
                        Settings(CategorySettings, s =>
                        {
                            if (labels == null)
                                s.Whole(LabelStep, automatic);
                            if (marks == null)
                                s.Whole(MarkStep, 1);
                        });
                    }
                }, dates);
            }, CategorySettings, 0, AlongAxis);
        }

        /// <summary>Whether a series has days or times for categories.</summary>
        bool HasDates(Serie one) => !one.HasTexts && one.Group.Rank != 3 && one.Categories.Count > 0
            && Child(CacheIn(SourceOf(Child(one.Markup, "cat"))), "formatCode")?.Value is { Length: > 0 } code && NumberFormat.Parse(code).IsDateTime;

        /// <summary>The unit in which no two dates are one: 0 days, 1 months, 2 years.</summary>
        static int Least(List<double> dates)
        {
            var days = dates.Select(d => Math.Truncate(d)).Distinct().ToList();
            var months = days.Select(MonthsTo).Distinct().Count();
            return days.Count < 2 || months < days.Count ? 0 : days.Select(d => Math.Truncate(MonthsTo(d) / 12)).Distinct().Count() < days.Count ? 1 : 2;
        }

        /// <summary>The months from January 1900 to a day.</summary>
        static double MonthsTo(double serial)
        {
            var date = new DateTime(1899, 12, 30).AddDays(Math.Clamp(serial, 0, 2_958_465));
            return (date.Year - 1900) * 12 + date.Month - 1;
        }

        void SeriesAxis(XElement axis)
        {
            const int LabelStep = 0x51, MarkStep = 0x52, Reversed = 4;
            var (labels, marks) = (Count(axis, "tickLblSkip", 1, 31_999), Count(axis, "tickMarkSkip", 1, 31_999));
            AxisRecord(DeepAxis);
            Nest(() =>
            {
                output.Begin(CategoryRange).U16(0).U16(labels ?? 1).U16(marks ?? 1).U16(Backwards(axis) ? Reversed : 0).End();
                AxisLooks(axis, DeepAxis, 0, null, () =>
                {
                    if (labels == null || marks == null)
                    {
                        Settings(CategorySettings, s =>
                        {
                            if (labels == null)
                                s.Whole(LabelStep, 1);
                            if (marks == null)
                                s.Whole(MarkStep, 1);
                        });
                    }
                });
            }, CategorySettings, 0, DeepAxis);
        }

        void ValueAxis(XElement axis, XElement other, int kind, int side, Pair pair)
        {
            const int FindsLeast = 1, FindsMost = 2, FindsMajor = 4, FindsMinor = 8, FindsCross = 0x10, Logarithmic = 0x20, Reversed = 0x40, AtTheEnd = 0x80, Always = 0x100;
            const int LogBase = 0x00, LogMost = 0x55, LogLeast = 0x56;
            var scale = Child(axis, "scaling");
            var log = Amount(scale, "logBase") is >= 2 and <= 1000 and { } root ? root : 0;
            var (least, most) = (Amount(scale, "min"), Amount(scale, "max"));
            var (major, minor) = (Amount(axis, "majorUnit"), Amount(axis, "minorUnit"));
            var (at, atEnd) = CrossedAt(other);
            // A logarithmic scale is in powers of ten; the numbers themselves stand in the later settings.
            double Power(double? value, bool up) => value is not > 0 ? 0 : up ? Math.Ceiling(Math.Log10(value.Value) - 1e-9) : Math.Floor(Math.Log10(value.Value) + 1e-9);
            var logarithmic = log != 0;
            AxisRecord(kind);
            Nest(() =>
            {
                output.Begin(ValueRange).F64(logarithmic ? Power(least, false) : least ?? 0).F64(logarithmic ? Power(most, true) : most ?? 0);
                output.F64(logarithmic ? Power(major, true) : major ?? 0).F64(logarithmic ? Power(minor, true) : minor ?? 0).F64(logarithmic ? Power(at, false) : at ?? 0);
                output.U16((least == null ? FindsLeast : 0) | (most == null ? FindsMost : 0) | (major == null ? FindsMajor : 0) | (minor == null ? FindsMinor : 0) | (at == null ? FindsCross : 0)
                    | (logarithmic ? Logarithmic : 0) | (Backwards(axis) ? Reversed : 0) | (atEnd ? AtTheEnd : 0) | Always).End();
                if (Child(axis, "dispUnits") is { } units)
                    UnitsOf(units);
                AxisLooks(axis, kind, side, pair, () =>
                {
                    if (!logarithmic || log == 10 && most == null && least is null or 1)
                        return;
                    Settings(ValueSettings, s =>
                    {
                        if (most is { } m)
                            s.Number(LogMost, m);
                        if (least is { } l and not 1)
                            s.Number(LogLeast, l);
                        if (log != 10)
                            s.Number(LogBase, log);
                    });
                });
            }, CategorySettings, 0, kind);
        }

        /// <summary>
        /// Values counted in thousands or millions ([MS-XLS] 2.4.357 YMult), with the word that says so. Older versions know
        /// neither; the records of the word are wrapped, so that they step over them.
        /// </summary>
        void UnitsOf(XElement units)
        {
            const int Object = 0x10, Shown = 2, Set = 1, UnitLink = 0xC, Custom = -1, Smallest = 8;
            var own = Amount(units, "custUnit");
            var label = Child(units, "dispUnitsLbl");
            var kind = Said(units, "builtInUnit") switch
            {
                "hundreds" => 1, "thousands" => 2, "tenThousands" => 3, "hundredThousands" => 4, "millions" => 5, "tenMillions" => 6, "hundredMillions" => 7, "billions" => 8, "trillions" => 9, _ => 0,
            };
            double[] powers = [1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e12];
            OpenBlocks();
            output.Begin(DisplayUnits).U16(DisplayUnits).U16(0).U16(own != null ? Custom : kind).F64(own ?? powers[kind]).U16(Set | Shown).End();
            output.Begin(StartObject).U16(StartObject).U16(0).U16(Object).Zeros(6).End();
            // The records are made as any text's and wrapped then, all but those that are of later versions themselves.
            var (outside, inside) = (output, new BiffWriter());
            output = inside;
            within = true;
            if (label != null)
            {
                var (rich, look, text, runs, first) = UnitText(label);
                var turn = Turned(Child(rich ?? look, "bodyPr"), 90);
                Written(label, new Owned(UnitLink, 0), first, new Standing(rich != null ? ShowsCategory : IsAutomatic, 2, 2, turn, UsualPlace), LayoutOf(label), text, runs, rich, null, look, default, false);
            }
            else
                // Units nobody names have a label that was taken away: a file without it is damaged to Excel.
                Gone(new Owned(UnitLink, 0), DeletedLabel);
            within = false;
            output = outside;
            var records = inside.Written;
            for (var i = 0; i + 4 <= records.Length;)
            {
                var type = records[i] | records[i + 1] << 8;
                var length = 4 + (records[i + 2] | records[i + 3] << 8);
                if (type is >= 0x0800 and < 0x0900)
                    output.Append(records.Slice(i, length));
                else
                    output.Begin(Wrapper).U16(Wrapper).U16(0).Bytes(records.Slice(i, length)).Zeros(Math.Max(0, Smallest - length)).End();
                i += length;
            }
            output.Begin(EndObject).U16(EndObject).U16(0).U16(Object).Zeros(6).End();
        }

        /// <summary>The word for the units of an axis, bold where it does not say otherwise.</summary>
        (XElement? Rich, XElement? Look, string Text, List<(int At, int Font)> Runs, ChartFont First) UnitText(XElement label)
        {
            var rich = Child(Child(label, "tx"), "rich");
            var look = Child(label, "txPr");
            var usual = Usual.Font with { Bold = true };
            var (text, runs, first) = rich != null ? Read(rich, usual) : ("", [], FontOf(look, usual));
            return (rich, look, text, runs, first);
        }

        /// <summary>
        /// The fonts of the texts that older versions step over: these leave out of a file what they find no use for, so the
        /// fonts stand at the beginning of the chart once more ([MS-XLS] 2.4.129 FrtFontList).
        /// </summary>
        void UnitFonts()
        {
            const int Object = 0x11, Units = 9;
            var numbers = new SortedSet<int>();
            foreach (var label in axes.SelectMany(a => (XElement?[])[a.Along, a.Across]).Select(a => Child(Child(a, "dispUnits"), "dispUnitsLbl")).OfType<XElement>())
            {
                var (_, _, _, runs, first) = UnitText(label);
                numbers.Add(first.Number);
                numbers.UnionWith(runs.Select(r => r.Font));
            }
            if (numbers.Count == 0)
                return;
            output.Begin(FontList).U16(FontList).U16(0).U8(Units).U8(0).U16(numbers.Count);
            foreach (var number in numbers)
                output.U16(0).U16(number);
            output.End();
            output.Begin(StartObject).U16(StartObject).U16(0).U16(Object).U16(0).U16(Units).U16(0).End();
            foreach (var number in numbers)
            {
                var font = owner.styles.FontData(number);
                output.Begin(Wrapper).U16(Wrapper).U16(0).U16(Rt.Font).U16(font.Length).Bytes(font).End();
            }
            output.Begin(EndObject).U16(EndObject).U16(0).U16(Object).Zeros(6).End();
        }

        // ------------------------------------------------------------------------------------------------------------
        // Looks

        /// <summary>An axis from its number format to its later settings.</summary>
        /// <param name="dates">Whether its labels are dates.</param>
        void AxisLooks(XElement axis, int kind, int side, Pair? pair, Action settings, bool dates = false)
        {
            const int AxisMarks = 4, Line = 0, Major = 1, Minor = 2, Wall = 3;
            var gone = Says(axis, "delete");
            // Looks without a word are none, for the later versions, too.
            var own = Child(axis, "spPr") is { HasElements: true } said ? said : null;
            var look = Child(axis, "txPr");
            if (Child(axis, "numFmt") is { } format && (!Flag(format, "sourceLinked") || dates) && BookWriter.Text(format, "formatCode") is { Length: > 0 } code)
                output.Record(NumberCode, owner.styles.NumberFormat(code));
            else if (kind == AlongAxis && Child(axis, "numFmt") == null && pair != null && pair.Groups.Exists(g => g.Series.Exists(s => s.HasTexts)))
                output.Record(NumberCode, 0);
            var font = FontOf(look, Usual.Font);
            var turn = TickOf(axis, look, font, gone, kind == AlongAxis && pair != null && pair.Groups.Exists(g => g.Kind == "radar"), kind is AcrossAxis or LyingAxis || dates);
            if (!gone)
                output.Record(TextFont, font.Number);
            var looks = new List<(int Context, XElement? Own, OldLine Line, OldArea? Area, ChartFill? Fill)>();
            var line = gone ? OldLine.None : LineOf(own, style.AxisLine, AxisMarks);
            void Put(int which, XElement? markup, OldLine drawn)
            {
                output.Record(AxisLine, which);
                drawn.Write(output);
                looks.Add((which, markup, drawn, null, null));
            }
            Put(Line, own, line);
            foreach (var (which, name) in ((int, string)[])[(Major, "majorGridlines"), (Minor, "minorGridlines")])
            {
                if (Child(axis, name) is not { } grid)
                    continue;
                var markup = Child(grid, "spPr");
                // Lines nobody can see, as other programs write them, only stand in the markup.
                if (FillIn(Child(markup, "ln")) is { Name.LocalName: "solidFill" } fill && ShapeLooks.ColorIn(fill, colors) is { A: <= 0 })
                    looks.Add((which, markup, OldLine.None, null, null));
                else
                    Put(which, markup, LineOf(markup, which == Major ? style.AxisLine : style.MinorLine));
            }
            // The walls stand with the axis of the categories, the floor with that of the values.
            if (side == 0 && pair != null && kind is AlongAxis or AcrossAxis && pair.Groups.Exists(g => g.Solid || g.Kind == "surface"))
            {
                var walls = kind == AlongAxis;
                var wall = walls ? Child(chart, "backWall") ?? Child(chart, "sideWall") : Child(chart, "floor");
                var markup = Child(wall, "spPr");
                var edge = LineOf(markup, walls ? style.None : style.FloorLine);
                var (area, fill) = AreaOf(markup, style.Plot(true), false);
                output.Record(AxisLine, Wall);
                edge.Write(output);
                area.Write(output);
                if (fill != null)
                    Write(fill);
                Lies(fill, Child(wall, "pictureOptions"));
                looks.Insert(0, (Wall, markup, edge, area, fill));
            }
            // An axis in the depth has no markup.
            if (kind != DeepAxis && (!gone || looks.Count > 1))
            {
                foreach (var (context, markup, drawn, area, fill) in looks)
                {
                    if (context != Line || !gone && !HasNoLooks(markup))
                        LookStream(context, markup, drawn, area, fill);
                }
            }
            if (!gone && kind != DeepAxis)
                TextStream(look, font, turn);
            settings();
        }

        /// <summary>The marks and the labels of an axis ([MS-XLS] 2.4.325 Tick); gives how the labels stand.</summary>
        /// <param name="round">Whether the axis goes round, whose labels another record hides.</param>
        /// <param name="marked">
        /// Whether the record itself says that the labels turn as they fit. That of an axis of names or of the depth never does:
        /// Excel takes such a one for labels that lie, whatever the markup says.
        /// </param>
        Standing TickOf(XElement axis, XElement? look, in ChartFont font, bool gone, bool round, bool marked)
        {
            const int FindsColor = 1, FindsGround = 2, FindsTurn = 0x20, Clear = 1;
            static int Mark(string? name) => name switch { "in" => 1, "out" => 2, "cross" => 3, _ => 0 };
            var labels = Said(axis, "tickLblPos") switch { _ when gone || round => 3, "none" => 0, "low" => 1, "high" => 2, _ => 3 };
            var place = Child(look, "bodyPr");
            var own = Number(place, "rot") is { } angle && Math.Abs(angle) <= 90 * 60_000 || BookWriter.Text(place, "vert") is not (null or "horz");
            var turn = own ? Turned(place, 0) : 0;
            var ink = owner.styles.FontShown(font.Number);
            var kind = turn switch { Standing.Stacked => 1, 90 => 2, 180 => 3, _ => 0 };
            output.Begin(Tick).U8(Mark(Said(axis, "majorTickMark") ?? (gone || !Unsaid ? "out" : "cross"))).U8(Mark(Said(axis, "minorTickMark") ?? (gone || !Unsaid ? "none" : "cross"))).U8(labels).U8(Clear).U32(Turned(owner.styles.Shown(ink))).Zeros(16);
            output.U16((gone ? FindsColor | FindsGround : 0) | kind << 2 | (gone || marked && !own ? FindsTurn : 0)).U16(ink).U16(turn).End();
            return new Standing(0, own ? 2 : 0, 0, turn);
        }
    }
}
