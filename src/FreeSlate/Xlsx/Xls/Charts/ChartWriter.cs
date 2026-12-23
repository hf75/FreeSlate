using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    /// <summary>
    /// Says the records of a chart in the markup of a package (ECMA-376 Part 1, 21.2). Files of Excel 2003 and older give
    /// the looks in records of their own; those of later versions give them once more as markup, which then counts, as in
    /// Excel. Where a rule was measured with charts of every kind that Excel saved in both older formats and opened again,
    /// it stands beside the code.
    /// </summary>
    /// <param name="sheet">The index of the sheet the chart stands on; its references name their sheets themselves.</param>
    sealed partial class ChartWriter(XlsxParts owner, XlsChart source, int sheet)
    {
        static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        internal static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        static readonly XNamespace C14 = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";

        readonly ChartNode root = ChartNode.Tree(source.Records);
        ChartNode chart = new(ChartNode.Chart, []);

        /// <summary>What the part of the chart refers to: the pictures of its fills.</summary>
        public readonly Relationships Related = new();

        /// <summary>Says the fills and shapes of Office Art that stand in the chart.</summary>
        ShapeMarkup Art => art ??= new ShapeMarkup(owner, sheet, "cdr", Related.Add);
        ShapeMarkup? art;

        /// <summary>The settings newer versions keep for the whole chart (CrtMlFrt).</summary>
        ChartExtras extras = ChartExtras.None;

        static string Text(double value) => value.ToString("R", CultureInfo.InvariantCulture);
        static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);

        static XElement Value(string name, string value) => new(C + name, new XAttribute("val", value));
        static XElement Value(string name, long value) => Value(name, Text(value));
        static XElement Value(string name, bool value) => Value(name, value ? "1" : "0");
        static XElement Real(string name, double value) => Value(name, Text(value));

        /// <summary>The chart as a part of the package; null for one without its first record.</summary>
        /// <param name="shapes">The relationship of the shapes that stand in the chart.</param>
        /// <param name="page">How the chart is printed.</param>
        public XElement? Write(string? shapes, XElement? page)
        {
            if (root.First(ChartNode.Chart) is not { } found)
                return null;
            chart = found;
            extras = ChartExtras.Of(chart);
            Collect();
            var style = (ChartExtras.Of(root).Number(ChartExtras.Style) ?? extras.Number(ChartExtras.Style)) is { } number and >= 1 and <= 48 ? number : 2;
            var space = new XElement(C + "chartSpace",
                new XAttribute(XNamespace.Xmlns + "c", C.NamespaceName), new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", OfficeRelationships),
                Value("date1904", owner.book.Date1904),
                Value("lang", "en-US"),
                Value("roundedCorners", source.Frame is { Length: >= 10 } outer && (outer[8] & 1) != 0),
                new XElement(Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Mc.NamespaceName),
                    new XElement(Mc + "Choice", new XAttribute("Requires", "c14"), new XAttribute(XNamespace.Xmlns + "c14", C14.NamespaceName), new XElement(C14 + "style", new XAttribute("val", Text(100 + style)))),
                    new XElement(Mc + "Fallback", Value("style", style))),
                Body(),
                (Outer() ?? chart.First(ChartNode.Frame)) is { } frame ? Frame(frame, Ground.Chart) : Nothing(12700),
                ChartText());
            if (page != null)
                space.Add(page);
            if (shapes != null)
                space.Add(new XElement(C + "userShapes", new XAttribute(XNamespace.Get(OfficeRelationships) + "id", shapes)));
            return space;
        }

        /// <summary>Whether a version since Excel 2007 wrote the chart: those say every look as markup too, and where all of its points stand.</summary>
        bool Newer => chart.First(ChartNode.CrtLayout12A) != null;

        /// <summary>Whether the chart is one of Excel 5.0 or 95, whose records say less.</summary>
        bool Older => owner.book.Version < XlsReader.Biff8;

        /// <summary>
        /// The frame an older sheet gives its chart as the records of a chart would say it; it counts, and what those say
        /// does not (measured with 294 charts).
        /// </summary>
        ChartNode? Outer()
        {
            if (source.Frame is not { Length: >= 10 } look)
                return null;
            byte[] Color(int index) => (index == 65 ? 0xFFFFFFu : PaletteColor(index)) is var color ? [(byte)(color >> 16), (byte)(color >> 8), (byte)color, 0] : [];
            var weight = (short)(Math.Min((int)look[6], 3) - 1);
            var frame = new ChartNode(ChartNode.Frame, [(byte)((look[8] & 2) != 0 ? 4 : 0), 0, 0, 0]);
            // A line left to the program is as those the record gives beside it say nevertheless (measured).
            frame.Nodes.Add(new ChartNode(ChartNode.LineFormat, [.. Color(look[4]), look[5] switch { <= 4 => look[5], 5 => 7, 6 => 6, 7 => 8, _ => 5 }, 0, (byte)weight, (byte)(weight >> 8), 0, 0]));
            frame.Nodes.Add(new ChartNode(ChartNode.AreaFormat, [.. Color(look[1]), .. Color(look[0]), look[2], 0, (byte)(look[3] & 1), 0]));
            return frame;
        }

        /// <summary>The settings of the whole chart, of the sheet's kind (ShtProps).</summary>
        ChartNode Settings => settings ??= chart.First(ChartNode.ShtProps) ?? new ChartNode(ChartNode.ShtProps, [2, 0, 0, 0]);
        ChartNode? settings;

        XElement Body()
        {
            var body = new XElement(C + "chart");
            var title = Title(chart, 1);
            if (title != null)
                body.Add(title);
            body.Add(Value("autoTitleDeleted", TitleDeleted));
            var groups = Groups();
            if (groups.Find(g => g.Solid != null) is { } solid)
                Space3D(body, solid);
            body.Add(PlotArea(groups));
            if (Legend() is { } legend)
                body.Add(legend);
            body.Add(Value("plotVisOnly", Settings.Bit(0, 1)));
            // The slices of an older pie have no gaps to leave, nor have older areas (measured).
            var gapless = !Newer && (groups.Exists(g => g.Kind.Type == ChartNode.Pie) || groups.Count > 0 && groups.TrueForAll(g => g.Kind.Type == ChartNode.Area));
            body.Add(Value("dispBlanksAs", Settings.U8(2) switch { 1 => "zero", 2 => "span", _ => gapless ? "zero" : "gap" }));
            body.Add(Value("showDLblsOverMax", extras.Flag(ChartExtras.LabelsOverMaximum) ?? false));
            return body;
        }

        /// <summary>Whether the title a chart of one series would show was taken away.</summary>
        bool TitleDeleted => Label(chart, 1) is { } title && title.Bit(24, 6);

        // ------------------------------------------------------------------------------------------------------------
        // The plot area

        XElement PlotArea(List<Group> groups)
        {
            var area = new XElement(C + "plotArea", PlotLayout());
            var axes = new List<XElement>();
            var drawn = new List<(int Number, XElement Markup)>();
            foreach (var axisGroup in chart.All(ChartNode.AxisParent).Take(2))
            {
                var second = axisGroup.U16(0) == 1;
                var own = groups.Where(g => g.Holder == axisGroup).ToList();
                if (own.Count == 0)
                    continue;
                axes.AddRange(Axes(axisGroup, own, second));
                drawn.AddRange(own.Select(g => (g.Number, GroupMarkup(g))));
            }
            area.Add(drawn.OrderBy(g => g.Number).Select(g => g.Markup));
            area.Add(axes);
            if (chart.First(ChartNode.Dat) is { } table)
                area.Add(DataTable(table));
            area.Add(chart.First(ChartNode.AxisParent) is { } first && first.First(ChartNode.PlotArea) != null && first.First(ChartNode.Frame) is { } frame ? Frame(frame, Ground.Plot) : Nothing(25400));
            return area;
        }

        XElement DataTable(ChartNode table)
        {
            var result = new XElement(C + "dTable", Value("showHorzBorder", table.Bit(0, 0)), Value("showVertBorder", table.Bit(0, 1)), Value("showOutline", table.Bit(0, 2)), Value("showKeys", table.Bit(0, 3)));
            var legend = table.First(ChartNode.Legend) ?? table;
            // Of its frame only the line is drawn; without one it has the usual line (measured).
            if (legend.First(ChartNode.Frame) is { } frame)
                result.Add(Frame(frame, Ground.Table) is { } look ? new XElement(look.Name, look.Elements().Where(e => e.Name == A + "ln" || Newer)) : null);
            else
                result.Add(new XElement(C + "spPr", Line(thin, Ground.Table)));
            if (legend.First(ChartNode.Text) is { } text)
                result.Add(TextLook(text, legend, null));
            return result;
        }

        // ------------------------------------------------------------------------------------------------------------
        // Three dimensions

        void Space3D(XElement body, Group group)
        {
            var solid = group.Solid!;
            var more = ChartExtras.Of(group.Node);
            var pie = group.Kind.Type == ChartNode.Pie;
            var view = new XElement(C + "view3D");
            int elevation = Math.Clamp(solid.I16(2), -90, 90), rotation = (solid.I16(0) % 360 + 360) % 360;
            view.Add(Value("rotX", elevation));
            // How high the box is for its width, which Excel says only where it does not choose it itself, but always for older files (measured).
            if (!pie && (Older || !solid.Bit(12, 2) && more.Real(ChartExtras.HeightPercent) == null))
                view.Add(Value("hPercent", Math.Clamp(solid.U16(6), 5, 500)));
            view.Add(Value("rotY", rotation));
            if (!pie)
                view.Add(Value("depthPercent", Math.Clamp(solid.U16(8), 20, 2000)));
            var perspective = solid.Bit(12, 0) || pie || more.Flag(ChartExtras.RightAnglesOff) == true;
            view.Add(Value("rAngAx", !perspective));
            // How far off it is looked at, but for the usual 30; a pie has none but where a newer version gave it one (measured).
            if (perspective && Math.Clamp(more.Number(ChartExtras.Perspective) ?? (pie ? 0 : solid.I16(4)), 0, 240) is not 30 and var distance)
                view.Add(Value("perspective", distance));
            body.Add(view);
            var parent = chart.First(ChartNode.AxisParent);
            var category = parent?.All(ChartNode.Axis).FirstOrDefault(a => a.U16(0) == 0);
            var value = parent?.All(ChartNode.Axis).FirstOrDefault(a => a.U16(0) == 1);
            // The walls hang on the axis of the categories, the floor on that of the values.
            body.Add(new XElement(C + "floor", Value("thickness", 0), Wall(value)));
            body.Add(new XElement(C + "sideWall", Value("thickness", 0), Wall(category)));
            body.Add(new XElement(C + "backWall", Value("thickness", 0), Wall(category)));
        }

        XElement? Wall(ChartNode? axis)
        {
            if (axis == null)
                return null;
            var at = axis.Nodes.FindIndex(n => n.Type == ChartNode.AxisLine && n.U16(0) == 3);
            if (at < 0)
                return null;
            var line = axis.Nodes.Skip(at + 1).FirstOrDefault(n => n.Type == ChartNode.LineFormat);
            var area = axis.Nodes.Skip(at + 1).FirstOrDefault(n => n.Type == ChartNode.AreaFormat);
            return Look(Stream(axis, 3), line, area, axis.First(ChartNode.GelFrame), Ground.Wall);
        }
    }
}
