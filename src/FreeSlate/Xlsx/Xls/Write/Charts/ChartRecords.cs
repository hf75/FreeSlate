using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    /// <summary>
    /// The records of a chart ([MS-XLS] 2.1.7.20.1): a stream of its own behind the object that shows it, or in the place of
    /// a sheet's. Excel 97 to 2003 make the chart from the old records: its data, its kinds, and looks out of the palette's
    /// colors and a few lines and patterns. Behind what they say of a part stands, for the versions since 2007, the part's
    /// own markup with a sum over the old records of the same; those versions take the markup as long as the sum is right,
    /// and the old records once an older program has changed them. So the sums have to be those Excel finds.
    /// </summary>
    /// <remarks>Measured with some 600 charts that Excel 16 saved in both formats, 340 of them made to differ in one trait each.</remarks>
    sealed partial class ChartRecords
    {
        const ushort PrintSize = 0x0033,
            ChartInfo = 0x0850, Wrapper = 0x0851, StartBlock = 0x0852, EndBlock = 0x0853, StartObject = 0x0854, EndObject = 0x0855, LabelPlaces = 0x0856, DisplayUnits = 0x0857,
            LabelExtension = 0x086A, LabelContents = 0x086B, LabelLayout = 0x089D, Tokens = 0x089E, TokensGoOn = 0x089F, ShapeMarkup = 0x08A4, TextMarkup = 0x08A5, RichMarkup = 0x08A6, PlotLayout = 0x08A7,
            Units = 0x1001, Chart = 0x1002, Series = 0x1003, DataFormat = 0x1006, LineFormat = 0x1007, MarkerFormat = 0x1009, AreaFormat = 0x100A, PieFormat = 0x100B, AttachedLabel = 0x100C, SeriesText = 0x100D,
            ChartFormat = 0x1014, Legend = 0x1015, SeriesList = 0x1016, Bar = 0x1017, Line = 0x1018, Pie = 0x1019, Area = 0x101A, Scatter = 0x101B, ChartLine = 0x101C, Axis = 0x101D, Tick = 0x101E,
            ValueRange = 0x101F, CategoryRange = 0x1020, AxisLine = 0x1021, ChartLink = 0x1022, DefaultText = 0x1024, Text = 0x1025, TextFont = 0x1026, ObjectLink = 0x1027, Frame = 0x1032, Begin = 0x1033, End = 0x1034,
            PlotArea = 0x1035, DepthView = 0x103A, PictureFormat = 0x103C, DropBar = 0x103D, Radar = 0x103E, Surface = 0x103F, RadarArea = 0x1040, AxisParent = 0x1041, LegendException = 0x1043, SheetProperties = 0x1044,
            SeriesToGroup = 0x1045, AxesUsed = 0x1046, SeriesParent = 0x104A, Trend = 0x104B, NumberCode = 0x104E, Place = 0x104F, TextRuns = 0x1050, Source = 0x1051, ErrorBar = 0x105B, SeriesFormat = 0x105D,
            BarShape = 0x105F, SecondPie = 0x1061, DateRange = 0x1062, DataTable = 0x1063, PlotGrowth = 0x1064, CellsOf = 0x1065, FillFormat = 0x1066, SecondPiePoints = 0x1067, FontList = 0x085A;

        const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";
        static readonly XNamespace A = DrawingNamespace;

        /// <summary>One as places are counted: a chart is 4,000 wide and as many high.</summary>
        const int Whole = 4000;

        readonly BookWriter owner;

        /// <summary>The chart's part, and the root of its markup.</summary>
        readonly string part;
        readonly XElement space;
        readonly XElement? chart, plot;

        /// <summary>The place of the sheet whose formulas the chart's are.</summary>
        readonly int sheet;
        readonly bool alone;
        readonly int zoom;
        readonly ColorContext colors;
        readonly ChartStyle style;

        /// <summary>The chart's records; those of a label that belongs to a later record are written elsewhere first.</summary>
        BiffWriter output;

        /// <param name="part">The chart's part.</param>
        /// <param name="space">The root of its markup.</param>
        /// <param name="sheet">The place of the sheet whose formulas the chart's are.</param>
        /// <param name="output">Where the records go.</param>
        /// <param name="alone">Whether the chart is a sheet of its own.</param>
        /// <param name="zoom">How large that is shown, in percent.</param>
        public ChartRecords(BookWriter owner, string part, XElement space, int sheet, BiffWriter output, bool alone = false, int zoom = 100)
        {
            (this.owner, this.part, this.space, this.sheet, this.output, this.alone, this.zoom) = (owner, part, space, sheet, output, alone, zoom);
            chart = Child(space, "chart");
            plot = Child(chart, "plotArea");
            colors = ColorsOf();
            style = new ChartStyle(space, colors, owner.ProgramVersion != 0);
            // What a chart shows is what its cells say now, also where the file remembers something else or nothing of them.
            if ((uint)sheet < (uint)owner.book.Sheets.Count)
                ChartValues.Fill(space.Document ?? new XDocument(space), owner.book.Sheets[sheet], kinds: true);
            Arrange();
        }

        // ------------------------------------------------------------------------------------------------------------
        // The chart's markup

        /// <summary>The value of a child that holds nothing else; null for none.</summary>
        static string? Said(XElement? element, string name) => BookWriter.Text(Child(element, name), "val");

        /// <summary>A yes or no a child says; one without a value says yes.</summary>
        static bool Says(XElement? element, string name, bool usual = false) => Child(element, name) is { } child ? Flag(child, "val", true) : usual;

        static double? Amount(XElement? element, string name) => Number(Child(element, name), "val");

        static int? Count(XElement? element, string name, int least = 0, int most = int.MaxValue) => BookWriter.Whole(Child(element, name), "val", least, most);

        /// <summary>The colors the chart counts in: the workbook's, or those of a theme of its own and with names of its own.</summary>
        ColorContext ColorsOf()
        {
            var context = owner.Colors;
            var theme = owner.Related(part, "themeOverride") is { } name && owner.Markup(name) is { } root
                ? FreeSlate.Drawing.Theme.Load(new XDocument(new XElement(A + "theme", new XElement(A + "themeElements", root.Elements()))), name) : null;
            var map = Child(space, "clrMapOvr");
            if (theme == null && map == null)
                return context;
            var names = new Dictionary<string, string>(StringComparer.Ordinal) { ["bg1"] = "lt1", ["tx1"] = "dk1", ["bg2"] = "lt2", ["tx2"] = "dk2" };
            foreach (var accent in (string[])["accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"])
                names[accent] = accent;
            foreach (var pair in map?.Attributes().Where(a => !a.IsNamespaceDeclaration) ?? [])
                names[pair.Name.LocalName] = pair.Value;
            return new ColorContext(theme ?? context.Theme, names);
        }

        // ------------------------------------------------------------------------------------------------------------
        // The frame of records

        /// <summary>
        /// Elements that records of the later versions stand in, from the chart inwards. Each is named by a record before
        /// the first of them and ended before its own end, so that programs which do not know them can keep or drop them.
        /// </summary>
        readonly List<(int Kind, int Context, int First, int Second, bool Open)> blocks = [];

        /// <summary>Whether the records are those of a later object, which stands for the elements itself.</summary>
        bool within;

        void Nest(Action content)
        {
            output.Record(Begin);
            content();
            output.Record(End);
        }

        /// <summary>What belongs to the record before, between a begin and an end.</summary>
        /// <param name="kind">The element's kind, by which later records name it.</param>
        void Nest(Action content, int kind, int context = 0, int first = 0, int second = 0)
        {
            output.Record(Begin);
            blocks.Add((kind, context, first, second, false));
            content();
            if (blocks[^1].Open)
                output.Begin(EndBlock).U16(EndBlock).U16(0).U16(kind).Zeros(6).End();
            blocks.RemoveAt(blocks.Count - 1);
            output.Record(End);
        }

        /// <summary>Begins a record of the later versions within the elements that are open.</summary>
        BiffWriter Later(ushort type, ushort continues = Rt.ContinueFrt12)
        {
            OpenBlocks();
            return output.BeginFuture(type, continues);
        }

        void OpenBlocks()
        {
            for (var i = 0; i < blocks.Count && !within; i++)
            {
                if (blocks[i] is not { Open: false } block)
                    continue;
                output.Begin(StartBlock).U16(StartBlock).U16(0).U16(block.Kind).U16(block.Context).U16(block.First).U16(block.Second).End();
                blocks[i] = block with { Open = true };
            }
        }

        /// <summary>
        /// Settings that have no record of their own, as a chain of names and values ([MS-XLS] 2.4.68 CrtMlFrt).
        /// </summary>
        /// <param name="parent">The number of the element they belong to.</param>
        void Settings(int parent, Action<ChartSettings> write)
        {
            var settings = new ChartSettings(parent);
            write(settings);
            settings.Write(Later(Tokens, TokensGoOn));
        }

        // ------------------------------------------------------------------------------------------------------------
        // The chart

        /// <summary>The records from the chart to its cells.</summary>
        /// <param name="width">How wide the chart is, in points.</param>
        /// <param name="height">How high.</param>
        public void Write(double width, double height)
        {
            static int Fixed(double points) => (int)Math.Round(Math.Clamp(points, 0, 32_000) * 65_536);
            (this.width, this.height) = (width, height);
            output.Record(Units, 0);
            output.Begin(Chart).I32(0).I32(0).I32(Fixed(width)).I32(Fixed(height)).End();
            Nest(Body, 0xD);
            Cells();
        }

        double width, height;

        /// <summary>The settings of the whole chart that have no older record, which stand at the end of its stream.</summary>
        public void Last()
        {
            const int Space = 2, Language = 0x76, Number = 0x03, OwnTheme = 0x33, ColorNames = 0x34, MostTheme = 1 << 20;
            Settings(Space, s =>
            {
                // Excel names the language of the user there.
                s.Text(Language, Said(space, "lang") is { Length: > 0 and <= 84 } language ? language : "en-US");
                if (owner.Related(part, "themeOverride") is { } theme && owner.Bytes(theme) is { Length: <= MostTheme } markup)
                    s.Package(OwnTheme, ChartPackage.OfTheme(markup));
                if (Child(space, "clrMapOvr") is { } names)
                    s.Package(ColorNames, ChartPackage.Of(Markup(names, "clrMapOvr", "c", space.Name.NamespaceName)));
            });
            if (style.Number != ChartStyle.Usual)
                Settings(Space, s => s.Whole(Number, style.Number));
            Settings(Space, _ => { });
        }

        void Body()
        {
            const int Allocated = 1, OnlyVisible = 2, Unsized = 4, Placed = 0x18, Growth = 0x10000, Rounded = 2;
            UnitFonts();
            var divisor = (int)System.Numerics.BigInteger.GreatestCommonDivisor(zoom, 100);
            output.Begin(Rt.Scl).U16(zoom / divisor).U16(100 / divisor).End();
            output.Begin(PlotGrowth).I32(Growth).I32(Growth).End();
            FrameOf(Child(space, "spPr"), style.AreaLine, style.Area, Resizes, 2, marks: Says(space, "roundedCorners", Unsaid) ? Rounded : 0);
            foreach (var one in series)
                SeriesOf(one);
            // The plot area is not said to have a place where the user gave it none, so that every version finds its own. But where
            // shapes lie on the chart Excel finds their places only if it is, though without a rectangle it still is its own (measured).
            var placed = LayoutOf(plot) is { ModeX: 2, ModeY: 2 } || Child(space, "userShapes") != null;
            output.Begin(SheetProperties).U16(Allocated | (Says(chart, "plotVisOnly", owner.ProgramVersion is 0 or >= First) ? OnlyVisible : 0) | (alone ? Unsized : 0) | (placed ? Placed : 0)).U8(Blanks).U8(0).End();
            // What texts look like that do not say so: those at their usual size, and those that grow with the chart.
            var words = Child(space, "txPr");
            var font = FontOf(words, null);
            foreach (var (which, flags) in ((int, int)[])[(2, 0x30), (3, 0xB1)])
            {
                output.Record(DefaultText, which);
                Letters(font, new Standing(flags));
                Nest(() =>
                {
                    At(2, 2);
                    output.Record(TextFont, font.Number);
                    From(NameSource, Typed);
                    if (which == 2)
                        TextStream(words, font, new Standing(flags));
                }, 2, 2, 0xFFFF);
            }
            output.Record(AxesUsed, axes.Count);
            for (var i = 0; i < axes.Count; i++)
                AxesOf(i);
            PlotLayoutOf();
            TableOf();
            Titles();
            Labels();
            TextStream(words, font, new Standing(0, 0, 0));
            const int Parent = 5, LabelsBeyond = 0x5B, BlanksName = 0x66, AsGaps = 0x67, Spanned = 0x69;
            // Pies beside other kinds, which no version before 2007 has.
            const int Plot = 0x16, BesidePies = 0x5E;
            if (Groups.Count() > 1 && Groups.Any(g => g.IsPie))
                Settings(Plot, s => s.Mark(BesidePies, true));
            Settings(Parent, s =>
            {
                s.Mark(LabelsBeyond, Says(chart, "showDLblsOverMax", Unsaid));
                Walls(s);
                // What is stacked or a slice cannot leave out a value in the older record.
                if (Blanks != 1 && Groups.Count() == 1 && Groups.First() is { } only && (only.Kind == "area" || only.IsPie || only is { Kind: "line", Solid: false } && Said(only.Markup, "grouping") is "stacked" or "percentStacked"))
                    s.Choice(BlanksName, Blanks == 0 ? AsGaps : Spanned);
            });
        }

        /// <summary>What cells without a value are: 0 gaps, 1 zeros, 2 skipped. A chart that does not say it has zeros, one of Excel 2007 gaps.</summary>
        int Blanks => Said(chart, "dispBlanksAs") switch { "gap" => 0, "span" => 2, null => IsFirst ? 0 : 1, _ => 1 };

        /// <summary>The version of Excel 2007, for whose charts what is not said means otherwise in places than for those of later ones.</summary>
        const int First = 12;

        bool IsFirst => owner.ProgramVersion == First;

        /// <summary>
        /// What a series is where its markup leaves it open: whether its line is smooth, its points have colors of their own,
        /// its bars turn white below zero. All of it, but for the version of 2007 and what programs say they are before it.
        /// </summary>
        bool Unsaid => owner.ProgramVersion is 0 or > First;

        bool looked;
        XElement? styles;

        /// <summary>What the style that Excel 2013 and later keep beside a chart says of a part; null for none. It only counts for what the chart leaves open.</summary>
        XElement? StylePart(string name)
        {
            if (!looked)
                (looked, styles) = (true, !IsFirst && owner.Related(part, "chartStyle") is { } found ? owner.Markup(found) : null);
            return Child(styles, name);
        }

        /// <summary>Two corners of a part, by how they are counted.</summary>
        void At(int first, int second, int x = 0, int y = 0, int right = 0, int bottom = 0) =>
            output.Begin(Place).U16(first).U16(second).I32(x).I32(y).I32(right).I32(bottom).End();

        // ------------------------------------------------------------------------------------------------------------
        // Places the user chose

        /// <summary>A place in parts of the chart, and whether each is one from the chart's corner (2), one added to the usual (1), or none (0).</summary>
        readonly record struct Layout(bool Inner, int ModeX, int ModeY, int ModeWidth, int ModeHeight, double X, double Y, double Width, double Height);

        static Layout LayoutOf(XElement? element)
        {
            var manual = Child(Child(element, "layout"), "manualLayout");
            if (manual == null)
                return default;
            int Mode(string name, string value) => Child(manual, value) == null ? 0 : Said(manual, name) == "edge" ? 2 : 1;
            double Part(string name) => Math.Clamp(Amount(manual, name) ?? 0, -100, 100);
            return new Layout(Said(manual, "layoutTarget") == "inner", Mode("xMode", "x"), Mode("yMode", "y"), Mode("wMode", "w"), Mode("hMode", "h"), Part("x"), Part("y"), Part("w"), Part("h"));
        }

        static int Share(double part) => (int)Math.Round(part * Whole, MidpointRounding.AwayFromZero);

        /// <summary>The place of the plot area, for the versions that can have it with or without its axes' labels ([MS-XLS] 2.4.67 CrtLayout12A).</summary>
        void PlotLayoutOf()
        {
            var place = LayoutOf(plot);
            // The sum stands for the plot area having the place its axes' record says or finding one.
            Later(PlotLayout).U32(1).U16(place.Inner ? 1 : 0).U16(Share(place.X)).U16(Share(place.Y)).U16(Share(place.Width)).U16(Share(place.Height));
            Modes(place);
        }

        void Modes(in Layout place) => output.U16(place.ModeX).U16(place.ModeY).U16(place.ModeWidth).U16(place.ModeHeight)
            .F64(place.X).F64(place.Y).F64(place.Width).F64(place.Height).U16(0).End();
    }
}
