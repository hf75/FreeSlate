using System.Text;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Text;
using ChartPartKind = FreeSlate.Xlsx.ChartPartKind;

namespace FreeSlate.Pptx.Charts;

/// <summary>
/// The axes of charts in space (catalog: chart.threeD): at which edges of the box their lines, marks, labels and titles stand, and
/// what room they leave to it. All three programs draw them alike (measured in Excel, PowerPoint and Word on 108 charts seen from
/// many sides: xlsx/print/c-solidaxes).
/// </summary>
public sealed partial class ChartRenderer
{
    /// <summary>The plot area of a chart in space without the room of the titles of its axes and the labels of their units: its own fill and frame lie around that.</summary>
    Box? solidGround;

    /// <summary>A line of the box, from its end at the origin on.</summary>
    readonly record struct SolidEdge((double X, double Y, double Z) From, (double X, double Y, double Z) To);

    /// <summary>
    /// The axes around the box of a chart in space. Sides are those of the box as it is seen from the front, "l" where the
    /// categories of columns begin; from behind that is on the right.
    /// </summary>
    sealed class SolidLayout
    {
        public required ChartGroup Group { get; init; }
        public required Frame3D Frame { get; init; }

        /// <summary>The axes in the order of the file.</summary>
        public required List<AxisLayout> Axes { get; init; }
        public required AxisLayout Category { get; init; }
        public required AxisLayout Value { get; init; }

        /// <summary>The axis of the series that stand behind each other, null where there is none.</summary>
        public AxisLayout? Series { get; init; }

        /// <summary>
        /// Whether the axis of the series stands at the edge of the box across from its usual one, above it on the other side: where it
        /// crosses the categories at their end, or at their beginning if they run backwards.
        /// </summary>
        public bool SeriesFar => Series != null && (Series.Axis.Crosses == "max") != Category.Axis.Reversed;

        /// <summary>How far thick walls reach past the box.</summary>
        public Slabs Slabs { get; set; }

        /// <summary>
        /// The viewer stands beyond the middle of the depth, as in perspective at turns between about 90° and 270°: the back wall is at
        /// the near end of the data and left is right.
        /// </summary>
        public bool Behind { get; set; }

        /// <summary>
        /// Where the labels along the level edges stand: under an edge (or over one above the box) within 34° of the horizontal, else beside it,
        /// away from the box; null before the box is placed.
        /// </summary>
        public (bool Under, bool Right)? LevelAt { get; set; }
        public (bool Under, bool Right)? SeriesAt { get; set; }

        /// <summary>How long the front edge would be on the screen if the names of the categories below it took no room; 0 where that is not known.</summary>
        public double NamesEdge { get; set; }

        /// <summary>How high the edge of the series is on the screen in a box whose labels take no room.</summary>
        public double SeriesRise { get; set; }

        /// <summary>Seen from below there is neither a floor nor an axis at its edge.</summary>
        public bool FromBelow => !Frame.Projection.Side.FromAbove;

        /// <summary>The axis along the floor and the one beside the box: categories and values, of bars the other way round.</summary>
        public AxisLayout Level => Frame.Columns ? Category : Value;
        public AxisLayout Upright => Frame.Columns ? Value : Category;

        public double Front => Behind ? Frame.Depth : 0;
        public double Back => Behind ? 0 : Frame.Depth;

        /// <summary>The far side of a thick back wall.</summary>
        public double BackOuter => Behind ? -Slabs.Behind : Frame.Depth + Slabs.Behind;

        /// <summary>The side of the chart on which the labels of an axis are seen; those of the axis of the series "l", "r", "t" or "b", too.</summary>
        public string SeenSide(AxisLayout layout)
        {
            if (layout == Series)
                return SeriesAt is { Under: true } ? SeriesHigh ? "t" : "b" : SeriesAt?.Right ?? !SeriesHigh ? "r" : "l";
            if (layout == Level)
                return LevelAt is { Under: false } beside ? beside.Right ? "r" : "l" : layout.Side;
            return Seen(layout.Side, Behind);
        }

        /// <summary>The side of the chart on which the title of an axis is seen: that of the axis, whatever side its labels stand on.</summary>
        public string TitleSide(AxisLayout layout) =>
            layout == Series || layout == Level && LevelAt is { Under: false } ? SeenSide(layout) : Seen(layout.Axis.TitleSide, Behind);

        /// <summary>Whether the names of the series stand at the edge above the box: that of the axis, or the other one if they are told to stand high.</summary>
        public bool SeriesHigh => SeriesFar != (Series?.Axis.TickLabelPosition == "high");

        /// <summary>
        /// The edge the labels of an axis hang from: beside the box, on the outer face of a thick wall, that of its two edges on that side
        /// that is farther out, the front one where both are; below it the front edge and above it the back one.
        /// </summary>
        public SolidEdge LabelEdge(AxisLayout layout) =>
            layout == Series ? SeriesEdge(SeriesHigh) : layout.Inside ? AxisEdge(layout) : Edge(layout.Side, outside: true);

        /// <summary>The edge that the title of an axis stands at, whatever side its labels are on.</summary>
        public SolidEdge TitleEdge(AxisLayout layout) => layout == Series ? SeriesEdge(SeriesHigh) : Edge(layout.Axis.TitleSide, outside: true);

        /// <summary>The room of the plot area without the titles of the axes and the labels of their units.</summary>
        public Box Ground { get; set; } = new(0, 0, 0, 0);

        /// <summary>The plot area that is placed by hand without its labels and has room for them where it stands.</summary>
        public Box? Inner { get; set; }

        /// <summary>
        /// The edge an axis itself stands at with its marks. The axis of the categories stands where it crosses the values, in the middle
        /// of the box in its front plane. The values of columns seen from behind keep their line on the left also at the other side, where their numbers stand.
        /// </summary>
        public SolidEdge AxisEdge(AxisLayout layout)
        {
            var (w, h) = (Frame.W, Frame.H);
            if (layout == Series)
                return SeriesEdge(SeriesFar);
            if (layout == Value)
                return Behind && Frame.Columns && layout.Axis.Position == "r" ? new((0, 0, Front), (0, h, Front)) : Edge(layout.Axis.Position, outside: false);
            var at = Crossing;
            if (at <= 1e-9 || at >= (Frame.Columns ? h : w) - 1e-9)
                return Edge(Frame.Columns ? at > h / 2 ? "t" : "b" : at > w / 2 ? "r" : "l", outside: true);
            var z = layout.Axis.Position == "t" ? Back : Front;
            return Frame.Columns ? new((0, at, z), (w, at, z)) : new((at, 0, z), (at, h, z));
        }

        /// <summary>Every how manieth of the names of the series is shown, from the first.</summary>
        public int SeriesStep { get; set; } = 1;

        /// <summary>Where the axis of the categories crosses the values.</summary>
        public double Crossing { get; set; }

        /// <summary>The line of the category axis is drawn a second time on the other side of the box.</summary>
        public SolidEdge Opposite(SolidEdge edge)
        {
            var z = Math.Abs(edge.From.Z - Front) < 1e-9 ? Back : Front;
            return new(edge.From with { Z = z }, edge.To with { Z = z });
        }

        /// <summary>The edge of the box where the axis of the series stands: along the floor on the side away from the side wall, or above the box on the other.</summary>
        SolidEdge SeriesEdge(bool high)
        {
            var (x, y) = (Frame.SideX == 0 != high ? Frame.W : 0, high ? Frame.H : 0);
            return new((x, y, 0), (x, y, Frame.Depth));
        }

        SolidEdge Edge(string side, bool outside)
        {
            var (w, h, wall) = (Frame.W, Frame.H, outside ? Slabs : default);
            if (side is "b" or "t")
            {
                var (y, across) = side == "b" ? (-wall.Below, Front) : (h, BackOuter);
                return new((0, y, across), (w, y, across));
            }
            var x = side == "l" ? -wall.Left : w + wall.Right;
            double Out(double z) => Frame.Projection.Map(x, h / 2, z).X * (side == "r" != Behind ? 1 : -1);
            var z = Out(BackOuter) > Out(Front) + 0.01 ? BackOuter : Front;
            return new((x, 0, z), (x, h, z));
        }
    }

    /// <summary>
    /// A 3D chart with axes (bars, areas, lines, surfaces). Bars are boxes: clustered and stacked bars stand in one row whose
    /// depth is depthPercent × (1 + gapDepth) bar widths, each bar depthPercent × its width deep and centered in it;
    /// standard charts (and areas and lines) give every series a row of depthPercent × the category width. The box is
    /// as tall as the plot area's height to width ratio times its width (times ⌊(categories + series) / 2⌋ category
    /// widths for standard charts, measured on 22 combinations); it is scaled to fit and centered.
    /// </summary>
    /// <param name="placed">The plot area with its labels, if it is placed by hand or moved into the chart.</param>
    string Axes3D(ChartGroup group, Box outer, View3D view, Box? placed)
    {
        var room = outer;
        var used = model.Axes.Where(a => group.AxisIds.Contains(a.Id)).ToList();
        var categoryAxis = used.Find(a => a.Kind is "catAx" or "dateAx");
        var valueAxis = used.Find(a => a.IsValue);
        if (categoryAxis == null || valueAxis == null || group.Series.Count == 0)
            return "";
        var series = group.Series;
        // Areas and lines without stacking put every series in its own row like standard bars.
        var rows = group.Grouping == "standard" || group.IsLine || group.IsSurface;
        var columns = !group.Horizontal;
        var seriesAxis = rows ? used.Find(a => a.Kind == "serAx") : null;
        var nCat = Math.Max(1, series.Max(s => Math.Max(s.Values.Count, s.Categories.Count)));
        var nSer = series.Count;
        var gap = group.GapWidth / 100;
        var gapDepth = (ChartModel.Number(group.Element, "gapDepth") ?? 150) / 100;
        var depth = view.DepthPercent / 100;

        var axes = used.Where(a => a == categoryAxis || a == valueAxis || a == seriesAxis).Select(axis => new AxisLayout
        {
            Axis = axis,
            Groups = [group],
            Style = Style(axis.TxPr, axis.IsValue ? "valueAxis" : axis == seriesAxis ? "seriesAxis" : "categoryAxis"),
        }).ToList();
        var category = axes.Find(a => a.Axis == categoryAxis)!;
        var value = axes.Find(a => a.Axis == valueAxis)!;
        var seriesLayout = axes.Find(a => a.Axis == seriesAxis);
        var named = series.FirstOrDefault(s => s.Categories.Count > 0);
        (category.Categories, category.Between) = (nCat, !group.IsSurface && (!group.IsArea || valueAxis.CrossBetween != "midCat"));
        category.Labels = category.Names = CategoryNames(categoryAxis, named, nCat);
        if (columns && LevelsOf(category, named) is { Count: > 0 } levels)
            (category.Levels, category.Between) = (levels, !group.IsSurface);
        TakeDates(category, named);
        category.MaxLabelWidth = category.Labels.Max(l => Width(l, category.Style));
        var categoryNames = category.Labels;
        if (seriesLayout != null)
        {
            (seriesLayout.Categories, seriesLayout.Between) = (nSer, !group.IsSurface);
            seriesLayout.Labels = seriesLayout.Names = series.Select(s => s.Name).ToList();
            seriesLayout.MaxLabelWidth = seriesLayout.Labels.Max(l => Width(l, seriesLayout.Style));
        }
        foreach (var layout in axes)
            (layout.Side, layout.Rotation) = (LabelSide(layout, axes), HandTurn(layout) ?? 0);

        // The box: category axis length 1 (width of columns, height of bars), values along the other side. Over dates it is as deep as
        // if the points stood side by side (measured in Excel on 3 to 16 points in 40 days: xlsx/print/c-dates).
        var c = 1.0 / nCat;
        var points = Math.Max(1, series.Max(s => s.Listed?.Values.Count ?? 0) is > 0 and var listed ? listed : nCat);
        // Over a data table the points stand in the middle of its columns, as on flat charts.
        var tabled = !categoryAxis.Deleted && model.PlotArea?.Element(Ns.C + "dTable") != null;
        category.Between |= tabled && !group.IsSurface;
        double BarWidth(double slot) => group.IsBar ? (group.Stacked || rows ? slot / (1 + gap) : slot / (nSer + gap)) : slot;
        // Stacked areas share one row as deep as a category (their slab 1 / (1 + gapDepth) of it).
        var rowDepth = rows || !group.IsBar ? depth / points : depth * (1 + gapDepth) * BarWidth(1.0 / points);
        Projection3D projection = view.RightAngleAxes
            ? new Oblique(Math.Sin(view.RotY * Math.PI / 180), Math.Sin(view.RotX * Math.PI / 180))
            : new PerspectiveBox(view);
        var frame = new Frame3D
        {
            Projection = projection, Columns = columns, Categories = nCat, CategoryWidth = c, RowDepth = rowDepth,
            Depth = rows ? nSer * rowDepth : rowDepth, Value = value, CategoryAxis = categoryAxis, Between = category.Between,
            SeriesCount = nSer, Rows = rows, SeriesOnTicks = group.IsSurface, SeriesReversed = seriesAxis?.Reversed == true,
        };
        var d = frame.Depth;
        var solid = new SolidLayout
        {
            Group = group, Frame = frame, Axes = axes, Category = category, Value = value, Series = seriesLayout,
            // The first pass guesses from the rotation, the others ask the camera.
            Behind = !view.RightAngleAxes && Math.Cos(view.RotY * Math.PI / 180) < 0,
        };

        // Thick walls (c:thickness, a percentage of the box's smaller side across the value axis, measured: 10 % of a
        // 0.82 high box reach 0.083 of its width) are slabs outside the box: the side wall beside it on the side the
        // viewer sees, the floor below it, the back wall behind it.
        double Thickness(string wall) => (ChartModel.Number(model.Chart.Element(Ns.C + wall), "thickness") ?? 0) / 100;
        // Bars lie on their side: the floor stands at the category axis on the left, the side wall lies below them,
        // each lit as the face it is (measured with docx/local/c3o-a, c3o-col: a green floor and a blue side wall,
        // left 0.64 and below 0.757 of their colors, for bars the floor's green on the left).
        var (sideWall, floorWall) = columns ? ("sideWall", "floor") : ("floor", "sideWall");
        var fromRight = Math.Sin(view.RotY * Math.PI / 180) >= 0;
        // A manual layout places the box's plot area itself (layoutTarget inner) or the area its labels share with it
        // (measured: an inner layout 7 pt from the left and top, where COM reports the automatic plot area, moves the
        // box 4 pt up and left, the automatic one lying 11 pt inside the chart on every side).
        var manual = placed == null ? ManualPlot() : null;
        solid.Inner = manual;

        // A data table below the box shows the category labels and takes its room below and left of the plot area as
        // on flat charts, its columns along the floor's front edge (powertools/CU008, CU013: 3D columns with a data
        // table with keys; docx/local/d3t-notitle: the same place without the value axis title). In perspective and under bars
        // it stands by itself (measured in all three programs: xlsx/print/c-datatables).
        var table = categoryAxis.Deleted ? null : BuildDataTable(category, TableRows(group).ToList(), !columns || !view.RightAngleAxes);
        var tied = table is { Apart: false };
        if (tied)
            table!.Hanging = true;
        // The titles take their room from the plot area on the sides where they are seen, and a table by itself below them.
        var untitled = placed is { } area ? Placed(area, axes, [], solid.TitleSide) : outer;
        var (titles, lettered) = (new List<(AxisLayout Axis, AxisTitle Title)>(), new HashSet<string>());
        var seats = "";
        void Seat()
        {
            var sides = string.Concat(axes.Select(solid.TitleSide));
            if (sides == seats)
                return;
            seats = sides;
            titles.Clear();
            lettered.Clear();
            outer = placed is { } area ? Placed(area, axes, titles, solid.TitleSide) : SeatTitles(axes, untitled, titles, lettered, solid.TitleSide);
            solid.Ground = outer;
            solidGround = placed ?? (manual == null ? outer : null);
            if (table is { Apart: true })
                outer = AboveTable(table, outer, untitled, lettered, ManualOuterPlot() == null ? placed : null);
        }
        Seat();
        var plot = outer;

        // The axis of the values is divided like one of a flat chart by how high (of bars how wide) the edge is that its numbers stand at, in a box
        // with the proportions of the chart without its title, its legend and 5 pt at its edges, fitted into the room that the titles of the axes
        // leave, whatever room names, numbers and a table take in the end (measured in Excel: 31 series of 221 heights of columns, areas and
        // surfaces in thirteen views, with titles and heights in percent, within 1 pt, and 45 widths of bars within 0.5 pt: xlsx/print/c-steps).
        // A plot area placed by hand gives the box its own proportions.
        var proportions = manual is { } own ? own.H / own.W : (untitled.H + 2 * EdgeGap) / (untitled.W + 2 * EdgeGap);
        var divide = manual ?? placed ?? outer;
        FitBox(divide with { H = divide.H + 0.4 }, proportions);
        var divided = solid.LabelEdge(value);
        var (first, last) = (At(divided.From), At(divided.To));
        ScaleValueAxis3D(value, Math.Abs(columns ? last.Y - first.Y : last.X - first.X), !group.IsSurface ? 1 : view.Contour ? 5 : 4);
        if (seriesLayout != null && solid.LabelEdge(seriesLayout) is var behind)
            solid.SeriesRise = Math.Abs(At(behind.To).Y - At(behind.From).Y);
        // The names in a table share a width of that box, too.
        var columnsWide = 0.0;
        if (tied)
        {
            FitBox(outer with { W = Math.Max(1, outer.W - 3.8), H = outer.H + 5.6 }, proportions);
            columnsWide = TableWidth(solid, table!);
        }
        // The bands of a surface are the steps of the value axis.
        if (group.IsSurface)
            surfaceAxis = value.Scale;
        if (!columns && category.HasLabels)
            FitNames3D(category, outer.H, NamesRoom(category, axes, outer));
        for (var pass = 0; pass < 4; pass++)
        {
            // The labels take their room from the plot area like on flat charts; the box fills the rest.
            Seat();
            foreach (var layout in axes)
                layout.Inside = pass > 0 && layout != seriesLayout && LabelsInside(layout, axes);
            if (tied)
                FitDataTable(table!, columnsWide, outer.H, outer.W - DataTableBleed * (1 + lettered.Count(side => side is "l" or "r")) - (value.HasLabels ? value.MaxLabelWidth : 0) + 0.55);
            plot = manual ?? (SolidPlot(solid, outer, untitled, lettered, table, placed) is var left ? left with { W = Math.Max(1, left.W), H = Math.Max(1, left.H) } : default);
            // The names below the box share its front edge as if they took no room themselves.
            if (columns && manual == null && category.HasLabels)
            {
                FitBox(plot with { H = Math.Max(1, outer.Bottom - plot.Y) }, proportions);
                solid.NamesEdge = Math.Abs(At((frame.W, 0, solid.Front)).X - At((0, 0, solid.Front)).X);
            }
            FitBox(plot, plot.H / Math.Max(1, plot.W));
            solid.Crossing = frame.ValuePos(CrossValue(value, categoryAxis));
            if (seriesLayout is { HasLabels: true })
                FitSeriesNames(solid, seriesLayout, outer);
            if (category.HasLabels)
                FitSolidNames(solid, categoryNames, outer);
        }
        if (manual is { } inner)
        {
            // Its labels take as much room around it as in a plot area placed with them, and the whole is moved into the chart where it reaches
            // beyond (measured in Excel: xlsx/print/c-placed).
            var open = inner with { H = inner.H + 10 * height };
            var within = Placed(open, axes, [], solid.TitleSide);
            var bare = SolidPlot(solid, table is { Apart: true } ? AboveTable(table, within, within, [], wide: inner.W) : within, within, [], table, open);
            var whole = new Box(2 * inner.X - bare.X, 2 * inner.Y - bare.Y, inner.W + open.W - bare.W, inner.H + open.H - bare.H);
            if (IntoChart(whole) is var held && held != whole)
                return Axes3D(group, room, view, held);
            solidGround = solid.Ground = whole;
            titles.Clear();
            within = Placed(whole, axes, titles, solid.TitleSide);
            if (table is { Apart: true })
                AboveTable(table, within, within, [], wide: inner.W);
        }
        projection.LineUnit = plot.W / Math.Max(1e-9, frame.W);
        TakeEverySecond(value, plot.W);
        flatPlot = plot;
        return DrawSolid(solid, table, titles, plot, svg =>
        {
            if (group.IsBar)
                svg.Append(BarSeries3D(group, frame, gap, gapDepth, BarWidth(c)));
            else if (group.IsArea)
                svg.Append(AreaSeries3D(group, frame, gapDepth));
            else if (group.IsLine)
                svg.Append(LineSeries3D(group, frame, gapDepth));
            else if (group.IsSurface)
                svg.Append(Mark(ChartPartKind.Series, SurfaceSeries3D(group, frame, view.Contour), 0));
        });

        (double X, double Y) At((double X, double Y, double Z) p) => projection.Map(p.X, p.Y, p.Z);

        // Fits the box into a room, as high for its width as told if its view says nothing about it.
        void FitBox(Box room, double ratio)
        {
            // The height of a view is that of the values, of bars their length (measured in Excel and PowerPoint).
            if (view.HeightPercent is { } hp)
                ratio = columns ? hp / 100 : 100 / hp;
            // Areas with their categories on the box's edges span n - 1 category widths of n: the box keeps the
            // height of n - 1 (measured on 3D stacked areas of 5 and 8 categories, on the ticks and between them).
            // Surfaces are ⌊(categories + series − 1) / 2⌋ category widths high (measured on 16 grids of 2 to 8
            // categories and 2 to 5 series, in perspective and with right-angle axes), areas in rows with their categories
            // on the edges, too (measured in Excel on 64 of two to nine series).
            // One category alone has a width all the same.
            var rowWidths = Math.Max(1, Math.Floor((points + nSer - (frame.Between ? 0 : 1)) / 2.0));
            if (columns)
                (frame.W, frame.H) = (1, rows ? ratio * rowWidths / points : frame.Between ? ratio : ratio * Math.Max(1, nCat - 1) * c);
            else
                (frame.W, frame.H) = (1 / Math.Max(1e-9, ratio), 1);
            var unit = Math.Min(frame.W, frame.H);
            var side = Thickness(sideWall) * unit;
            solid.Slabs = new Slabs(fromRight ? side : 0, fromRight ? 0 : side, solid.FromBelow ? 0 : Thickness(floorWall) * unit, 0, Thickness("backWall") * unit);
            projection.Fit(frame.W, frame.H, d, room, solid.Slabs);
            solid.Behind = !projection.NearerBelow(2, d / 2);
            // Labels stand under an edge within 34° of the horizontal, else beside it away from the box (measured: categories
            // under at 27° and 32°, beside at 36°; series under at 12°, beside at 41°).
            (bool, bool) Placement(SolidEdge edge)
            {
                var (a, b) = (At(edge.From), At(edge.To));
                return (Math.Abs(b.Y - a.Y) < Math.Tan(34 * Math.PI / 180) * Math.Abs(b.X - a.X), (a.X + b.X) / 2 > projection.Map(frame.W / 2, frame.H / 2, d / 2).X);
            }
            solid.LevelAt = view.RightAngleAxes ? null : Placement(solid.LabelEdge(solid.Level));
            if (seriesLayout != null)
                solid.SeriesAt = view.RightAngleAxes ? (false, Placement(solid.LabelEdge(seriesLayout)).Item2) : Placement(solid.LabelEdge(seriesLayout));
        }
    }

    /// <summary>
    /// The width the names in a data table under columns in space share, whatever that of the columns is in the end: 0.885 of the front edge of a box that
    /// fills the whole plot area, less the names of the series and somewhat more than half of the room of the numbers. Where next to nothing is left the names stay whole, 0
    /// (measured in Excel on 60 tables of two to twelve columns in charts 194 to 550 pt wide and 134 to 268 pt high, in eight views, with boxes of all depths, numbers of
    /// one to five digits and names of the series 19 to 70 pt wide, within 1.7 pt of their sum: xlsx/print/c-datatables).
    /// </summary>
    double TableWidth(SolidLayout solid, DataTableLayout table)
    {
        var (frame, value) = (solid.Frame, solid.Value);
        var edge = frame.Projection.Length((0, 0, solid.Front), (frame.W, 0, solid.Front));
        var room = 0.885 * (edge - table.NameWidth - 8.9 - (value.HasLabels ? 0.58 * (value.MaxLabelWidth + NumberGap(value.Style)) : 0)
            - (solid.Series is { HasLabels: true } names ? SeriesNames(solid, names) + 0.6 * names.Style.Size : 0));
        return room < LineHeight(table.Style) / 3 * frame.Categories ? 0 : room;
    }

    /// <summary>
    /// The plot area of a 3D chart inside its axis labels, as flat charts compute it (measured: the inner plot area
    /// of a 3D stacked area equals the flat chart's): value labels beside it, category labels below it, labels
    /// centered on the edges of charts whose categories sit on them (area and surface) within the outer edges, and
    /// the series axis's labels beside or below it. Labels along a floor edge that runs more up than across
    /// stand beside it and take their room on that side instead of below.
    /// </summary>
    /// <param name="outer">The room of the plot area without the titles of the axes, the labels of their units and a table by itself.</param>
    /// <param name="untitled">That room with them.</param>
    /// <param name="lettered">The sides on which such ones stand.</param>
    /// <param name="placed">The plot area with its labels as it is placed by hand (see <see cref="Placed"/>): where no labels stand the box reaches its edges.</param>
    /// <returns>That area, less than nothing wide or high where the labels need more room than there is.</returns>
    Box SolidPlot(SolidLayout solid, Box outer, Box untitled, HashSet<string> lettered, DataTableLayout? table, Box? placed)
    {
        var edge = placed ?? outer;
        double left = edge.X, top = edge.Y, right = edge.Right, bottom = edge.Bottom;
        var (edges, projection) = (new HashSet<string>(), solid.Frame.Projection);
        double Bleed(string side) => lettered.Contains(side) ? -TitlePaddingY : LabelBleed;
        void Keep(string side, double room)
        {
            edges.Add(side);
            switch (side)
            {
                case "l": left = Math.Max(left, outer.X + room); break;
                case "r": right = Math.Min(right, outer.Right - room); break;
                case "t": top = Math.Max(top, outer.Y + room); break;
                default: bottom = Math.Min(bottom, outer.Bottom - room); break;
            }
        }
        if (table is { Apart: false })
        {
            // As on flat charts, but for the gap before the name column (measured: xlsx/print/c-datatables).
            Keep("b", table.Height - (lettered.Contains("b") ? 0 : DataTableBleed));
            left = Math.Max(left, untitled.X + DataTableBleed + 0.25 + table.NameWidth);
        }
        else if (table != null && (solid.Frame is { Projection: Oblique } or { Columns: false } || solid.Category.Dates != null))
        {
            // Only columns over names in perspective stand over the names of the series, too (measured: xlsx/print/c-datatables).
            left = Math.Max(left, untitled.X + table.NameWidth);
        }

        foreach (var layout in solid.Axes.Where(a => a.Visible))
        {
            var side = solid.SeenSide(layout);
            if (!layout.HasLabels || layout.Labels.Count == 0)
            {
                // An axis of categories without labels keeps a third of their ascent from a title, as on flat charts.
                if (!layout.Axis.IsValue && !layout.InTable && (placed != null || lettered.Contains(side)))
                    Keep(side, Ascent(layout.Style) / 3 - (placed != null ? EdgeGap : 0));
                continue;
            }
            if (layout.Inside)
                continue;
            if (layout == solid.Series)
            {
                Keep(side, side is "t" or "b" ? LabelExtent(layout) + NameGap(layout.Style) - Bleed(side) : SeriesNames(solid, layout) + 0.6 * layout.Style.Size - Bleed(side));
                continue;
            }
            if (side is "l" or "r")
            {
                // Seen from behind the numbers on the right take no room (measured: the box reaches as far right as without them); names do.
                if (!(solid.Behind && layout == solid.Upright && layout.Axis.IsValue && side == "r"))
                    Keep(side, (layout == solid.Upright ? LabelExtent(layout) : layout.MaxLabelWidth) + NumberGap(layout.Style) - Bleed(side));
                continue;
            }
            Keep(side, LabelExtent(layout) + NameGap(layout.Style) * AxisLabelOffset(layout) - Bleed(side));
            // Labels on the floor's ends (a value axis of bars, categories on the edges) keep their outer halves in
            // the plot area (measured with docx/external/powertools/CU007-Chart-Cached-Data-07: Word's inner plot area
            // ends 6.85 pt, half of "350", inside the outer one).
            if (layout.NameStep != null)
            {
                var room = NamesInside(layout, untitled, new Box(left, top, Math.Max(1, right - left), Math.Max(1, bottom - top)));
                (left, right) = (Math.Max(left, room.X), Math.Min(right, room.Right));
            }
            else if (layout.Axis.IsValue)
            {
                var (beginning, end) = NumberReach(layout);
                (left, right) = (Math.Max(left, outer.X + beginning), Math.Min(right, outer.Right - end));
            }
            else if (!layout.Between && layout.Rotation == 0)
            {
                left = Math.Max(left, outer.X + Width(layout.Labels[0], layout.Style) / 2);
                right = Math.Min(right, outer.Right - Width(layout.Labels[^1], layout.Style) / 2);
            }
        }
        // Numbers beside the box may reach past the outer edge by 6 pt above and below it.
        if (solid.Upright is { HasLabels: true, Axis.IsValue: true } numbers)
        {
            var (beginning, end) = numbers.Labels.Count > 0 ? NumberReach(numbers) : (0, LineHeight(numbers.Style) / 2 - 6);
            if (!edges.Contains("t"))
                top = Math.Max(top, outer.Y + end);
            if (!edges.Contains("b"))
                bottom = Math.Min(bottom, outer.Bottom - beginning);
        }
        return new Box(left, top, right - left, bottom - top);
    }

    /// <summary>The width of the widest name of a series that is shown.</summary>
    double SeriesNames(SolidLayout solid, AxisLayout layout) => Enumerable.Range(0, layout.Labels.Count).Where(i => i % solid.SeriesStep == 0).Max(i => LabelWidth(layout, i));

    /// <summary>
    /// Value axis scale of a 3D chart: like flat charts but without headroom above the largest value (measured: 5 stays
    /// 5); a surface has room for four steps however low it is, one seen as a contour chart for five (measured in Excel: eight views of 221 heights).
    /// </summary>
    /// <param name="length">The length the axis is divided by (see <see cref="Axes3D"/>).</param>
    /// <param name="least">The steps there is always room for.</param>
    void ScaleValueAxis3D(AxisLayout layout, double length, int least)
    {
        double min = double.PositiveInfinity, max = double.NegativeInfinity;
        var percent = false;
        foreach (var group in layout.Groups)
        {
            percent |= group.PercentStacked;
            foreach (var (lo, hi) in Ranges(group, layout.Axis))
            {
                min = Math.Min(min, lo);
                max = Math.Max(max, hi);
            }
        }
        if (double.IsInfinity(min)) (min, max) = (0, 1);
        int MaxIntervals(double largest) => Math.Max(least, Intervals(layout, length, largest));
        layout.Scale = Scales[layout.Axis.Id] = AxisScaling.Compute(min, max, layout.Axis, MaxIntervals, percent, headroom: false);
        TellNumbers(layout);
    }

    /// <summary>
    /// Fits the names of the series to their edge: those under or over it are turned and left out by its width, a single one is level however wide it is.
    /// Beside it they may take half of the room without the titles, less 7.5 pt; longer ones are cut (measured in Excel on 24
    /// names 55 to 84 pt wide in letters of 10 and 14 pt, with and without titles, in both projections: xlsx/print/c-solidaxes).
    /// </summary>
    void FitSeriesNames(SolidLayout solid, AxisLayout layout, Box outer)
    {
        var (style, projection) = (layout.Style, solid.Frame.Projection);
        (layout.Labels, layout.NameStep, layout.Rotation) = (layout.Names, null, HandTurn(layout) ?? 0);
        layout.Cut.Clear();
        if (solid.SeriesAt is not { Under: true })
        {
            var most = solid.Inner is { } inner ? LabelRoom(inner, solid.SeenSide(layout), 0.6 * style.Size) : Math.Max(1, outer.W / 2 - 7.5);
            layout.Labels = layout.Names.Select((name, i) =>
            {
                var (label, cut) = Broken(name, style, most, 1);
                if (cut)
                    layout.Cut.Add(i);
                return label;
            }).ToList();
        }
        else if (layout.Names.Count > 1)
        {
            // An edge above the box counts as long as one halfway up (it is longer in perspective).
            var edge = solid.LabelEdge(layout);
            var y = edge.From.Y > 0 ? solid.Frame.H / 2 : edge.From.Y;
            var across = projection.Map(edge.To.X, y, edge.To.Z).X - projection.Map(edge.From.X, y, edge.From.Z).X;
            TurnSeriesNames(layout, Math.Abs(across), solid.Frame.Categories, solid.Inner is { } inner ? LabelRoom(inner, "b", NameGap(style)) : NamesRoom(layout, solid.Axes, outer));
        }
        layout.MaxLabelWidth = Enumerable.Range(0, layout.Labels.Count).Max(i => LabelWidth(layout, i));
        solid.SeriesStep = SeriesStep(solid, layout);
    }

    /// <summary>
    /// Turns and leaves out the names of several series under or over their edge: level if the widest word of those shown has 1.107 of its width,
    /// slanted with 1.107 of what lines at 45° need, those of every second or third series with hardly more than that, upright with 1.155
    /// of a line. Of as many series as categories or more only as many names as categories are asked to fit, upright ones
    /// with 0.965 of a line (measured in Excel on 87 charts of two to seven series over four and eight categories in five views, all but two of
    /// them as here: xlsx/print/c-solidaxes).
    /// </summary>
    /// <param name="length">How wide the edge is on the screen.</param>
    /// <param name="categories">The number of categories.</param>
    /// <param name="most">How far the names may reach from the edge without their gap.</param>
    void TurnSeriesNames(AxisLayout layout, double length, int categories, double most)
    {
        var (style, names, line) = (layout.Style, layout.Names, LineHeight(layout.Style));
        var asked = Math.Min(names.Count, categories);
        double Room(int every) => length / Math.Ceiling(asked / (double)every);
        bool Fits(double turn, int every)
        {
            var (sin, cos) = (Math.Abs(Math.Sin(turn * Math.PI / 180)), Math.Abs(Math.Cos(turn * Math.PI / 180)));
            var apart = every * length / asked;
            return sin < 1e-6 ? every >= names.Count || Room(every) >= 1.107 * names.Where((_, i) => i % every == 0).Max(name => Word(name, style))
                : cos < 1e-6 ? apart >= (names.Count < categories ? 1.155 : 0.965) * line
                : apart >= (every == 1 ? 1.107 : 1.008) * TurnedNeed(names, style, sin, cos, most);
        }

        double[] turns = HandTurn(layout) is { } own ? [own] : [0, -45, -90];
        var given = ChartModel.Number(layout.Axis.Element, "tickLblSkip") is >= 1 and { } every ? (int?)every : null;
        var step = given ?? 1;
        while (given == null && step < names.Count && !turns.Any(turn => Fits(turn, step)))
            step++;
        layout.Rotation = turns[Math.Max(0, Array.FindIndex(turns, turn => Fits(turn, step)))];
        ShowNames(layout, step, step >= names.Count ? double.PositiveInfinity : Room(step), most, across: true);
    }

    /// <summary>Breaks and turns the names of the categories by the edge they stand at.</summary>
    void FitSolidNames(SolidLayout solid, List<string> names, Box outer)
    {
        var (frame, category) = (solid.Frame, solid.Category);
        var room = solid.Inner is not { } inner ? NamesRoom(category, solid.Axes, outer)
            : LabelRoom(inner, solid.SeenSide(category), frame.Columns ? NameGap(category.Style) * AxisLabelOffset(category) : NumberGap(category.Style));
        if (!frame.Columns)
        {
            // In a plot area placed by hand without its labels level names get 0.917 of the edge (measured in Excel on 16 heights: xlsx/print/c-placed).
            if (category.NameStep != null || category.Dates != null)
                FitNames3D(category, (category.Dates != null ? 0.94 : solid.Inner != null ? 0.917 : 1) * frame.Projection.Length((0, 0, frame.Depth / 2), (0, frame.H, frame.Depth / 2)), room);
            return;
        }
        // Names get their categories' share of the floor edge's width on the screen, dates 0.94 of it, beside a steep one that of its height; names that
        // do not fit wrap at their spaces, and turn by 45° when a word alone does not fit (measured on clustered
        // columns 300 to 840 pt wide with names of one to three words, turned 20° and 300°: 0.93 to 1.0 fit all).
        var (from, to) = (frame.Projection.Map(0, 0, solid.Front), frame.Projection.Map(frame.W, 0, solid.Front));
        var share = category.Dates == null ? 1 : 0.94;
        var length = category.Dates == null && solid.NamesEdge > 0 ? solid.NamesEdge / 1.107
            : (category.Dates == null && solid.Inner != null ? 0.899 : share) * Math.Abs(to.X - from.X);
        (category.Labels, category.Names, category.MaxLabelWidth) = (names, names, names.Max(l => Width(l, category.Style)));
        if (solid.LevelAt is { Under: false }
            ? FitNames3D(category, share * Math.Abs(to.Y - from.Y), outer.W / 2, below: false)
            : FitNames3D(category, length, room))
            return;
        category.Rotation = Rotation(category, length);
        if (category.Levels.Count > 0)
        {
            FitLabels(category, length);
            return;
        }
        var slot = length / category.Categories;
        var wrapped = names.Select(l => WrapWords(l, category.Style, slot)).ToList();
        if (solid.LevelAt is { Under: false } || category.Rotation != -45 || HandTurn(category) != null
            || wrapped.Any(lines => lines.Any(line => Width(line, category.Style) > slot)))
            return;
        category.Labels = wrapped.Select(lines => string.Join("\n", lines)).ToList();
        category.MaxLabelWidth = wrapped.Max(lines => lines.Max(line => Width(line, category.Style)));
        category.Rotation = 0;
    }

    // ---------------------------------------------------------------- drawing

    /// <summary>
    /// Draws the walls, the gridlines and the axes of a chart in space around its bodies: from the back to the front the walls with their gridlines, the
    /// outline of the floor, the axis of the categories at the back of the box, the bodies, that axis again at the front with the others, and
    /// at last marks, labels and titles, which lie on the page and not in the scene.
    /// </summary>
    string DrawSolid(SolidLayout solid, DataTableLayout? table, List<(AxisLayout Axis, AxisTitle Title)> titles, Box plot, Action<StringBuilder> bodies)
    {
        var (frame, category, value, slabs) = (solid.Frame, solid.Category, solid.Value, solid.Slabs);
        var (projection, columns, w, h, d) = (frame.Projection, frame.Columns, frame.W, frame.H, frame.Depth);
        var svg = new StringBuilder();
        (double X, double Y) At((double X, double Y, double Z) p) => projection.Map(p.X, p.Y, p.Z);
        svg.Append(SolidWalls(solid));
        svg.Append(SolidGridlines(solid));

        // The axis of the categories lies along the back of the box, too, below or behind the bodies; at the floor its outline covers it. With an axis
        // of the series that one runs between both lines.
        var categoryEdge = solid.AxisEdge(category);
        // Seen from below nothing stands at the front edge below the box.
        bool Hidden(AxisLayout layout) => solid.FromBelow && layout == solid.Level && layout.Axis.Position == "b" && !(layout == category && solid.Crossing > 1e-9);
        var categoryLine = category.Visible && !Hidden(category) && AxisOutline(category.Axis) is { Visible: true } line ? line : null;
        var atFloor = columns ? solid.Crossing <= 1e-9 : Math.Abs(solid.Crossing - frame.SideX) < 1e-9;
        var seriesLine = solid.Series is { Visible: true } depth && AxisOutline(depth.Axis) is { Visible: true } own ? own : null;
        if (categoryLine != null && !atFloor)
        {
            svg.Append(Line(category, categoryLine, Farther(categoryEdge, solid.Opposite(categoryEdge)).Far));
            if (seriesLine != null)
                svg.Append(Line(solid.Series!, seriesLine, Across(frame.SideX)));
        }
        bodies(svg);
        if (categoryLine != null)
        {
            if (!atFloor && seriesLine != null)
                svg.Append(Line(solid.Series!, seriesLine, Across(frame.SideX == 0 ? w : 0)));
            svg.Append(Line(category, categoryLine, atFloor ? categoryEdge : Farther(categoryEdge, solid.Opposite(categoryEdge)).Near));
        }
        foreach (var layout in solid.Axes.Where(a => a != category && a.Visible && !Hidden(a)))
        {
            if (AxisOutline(layout.Axis) is { Visible: true } outline && !(layout == solid.Series && solid.FromBelow && !solid.SeriesFar))
                svg.Append(Line(layout, outline, solid.AxisEdge(layout)));
        }

        foreach (var layout in solid.Axes.Where(a => a.Visible && !Hidden(a) && !(a == solid.Series && solid.FromBelow && !solid.SeriesFar)))
            svg.Append(Mark(ChartPartKind.Axis, SolidMarks(solid, layout), layout.Axis.Id));
        foreach (var layout in solid.Axes.Where(a => a.HasLabels && !Hidden(a) && !(a == solid.Series && solid.FromBelow && !solid.SeriesHigh)))
        {
            Broke(layout);
            var (side, edge) = (solid.SeenSide(layout), solid.LabelEdge(layout));
            svg.Append(Mark(ChartPartKind.Axis, Lent(layout, side, () => layout == solid.Series ? SeriesLabels(solid, layout, side, edge) : SolidLabels(solid, layout, side, edge)), layout.Axis.Id));
        }

        if (table is { Apart: false })
        {
            var edge = solid.LabelEdge(category);
            (category.Start, category.End) = (At(edge.From).X, At(edge.To).X);
            if (category.Axis.Reversed)
                (category.Start, category.End) = (category.End, category.Start);
            var (left, right) = (Math.Min(category.Start, category.End), Math.Max(category.Start, category.End));
            svg.Append(Mark(ChartPartKind.DataTable, DrawDataTable(table, new Box(left, Math.Max(At(edge.From).Y, At(edge.To).Y) - 1, Math.Max(1, right - left), 1))));
        }
        else if (table != null)
            svg.Append(Mark(ChartPartKind.DataTable, DrawDataTable(table, plot)));
        foreach (var layout in solid.Axes.Where(a => a.Unit != null))
        {
            // The label of a unit stands at the end of the line where the numbers are highest.
            var edge = solid.LabelEdge(layout);
            var (a, b) = (At(edge.From), At(edge.To));
            var side = solid.SeenSide(layout);
            var over = new Box(Math.Min(a.X, b.X), Math.Min(a.Y, b.Y), Math.Abs(b.X - a.X), Math.Abs(b.Y - a.Y));
            svg.Append(Lent(layout, side, () => UnitLabelMarkup(layout, side switch { "l" => over.X, "r" => over.Right, "t" => over.Y, _ => over.Bottom }, over)));
        }
        foreach (var (layout, title) in titles)
        {
            title.Box = BesideAxis(solid, layout, title, table, plot) is var beside && PlotLayout() != null ? IntoChart(beside) : beside;
            svg.Append(DrawAxisTitle(layout, title));
        }
        return svg.ToString();

        string Line(AxisLayout layout, Outline outline, SolidEdge edge) => Mark(ChartPartKind.Axis, SceneLine(projection, outline, edge), layout.Axis.Id);

        // The helpers of flat charts ask an axis for its side, which here is the seen one.
        static string Lent(AxisLayout layout, string side, Func<string> draw)
        {
            var own = layout.Side;
            layout.Side = side;
            var drawn = draw();
            layout.Side = own;
            return drawn;
        }
        SolidEdge Across(double x) => columns ? new((x, solid.Crossing, 0), (x, solid.Crossing, d)) : new((solid.Crossing, x == 0 ? 0 : h, 0), (solid.Crossing, x == 0 ? 0 : h, d));
        (SolidEdge Far, SolidEdge Near) Farther(SolidEdge a, SolidEdge b) => Math.Abs(a.From.Z - solid.Front) < 1e-9 ? (b, a) : (a, b);
    }

    /// <summary>
    /// A line of the scene. Like the lines around bodies it is as wide as it says in a scene as wide as the plot area, and narrower with a smaller box,
    /// but at least a pixel of the picture that Office draws the scene as (measured in Excel: 0.75 pt lines 0.88 pt wide along boxes that fill the plot area,
    /// 0.36 pt in boxes of a third of its width).
    /// </summary>
    string SceneLine(Projection3D projection, Outline outline, params (double X, double Y, double Z)[] points)
    {
        var (first, last) = (points[0], points[^1]);
        var (from, to) = (projection.Map(first.X, first.Y, first.Z), projection.Map(last.X, last.Y, last.Z));
        var length = Math.Max(1e-9, Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y)));
        var width = outline.WidthEmu / Units.EmuPerPoint / projection.LineUnit
            * projection.Reach(((first.X + last.X) / 2, (first.Y + last.Y) / 2, (first.Z + last.Z) / 2), ((from.Y - to.Y) / length, (to.X - from.X) / length));
        var kept = points.Where((p, i) => i == 0 || p != points[i - 1]);
        return $"<path d=\"{string.Concat(kept.Select((p, i) => (i == 0 ? "M" : "L") + XY(projection.Map(p.X, p.Y, p.Z))))}\" fill=\"none\"{paint.Stroke(outline with { WidthEmu = (long)(Math.Max(0.36, width) * Units.EmuPerPoint) }, 0, 0, defs)}/>";
    }

    string SceneLine(Projection3D projection, Outline outline, SolidEdge edge) => SceneLine(projection, outline, edge.From, edge.To);

    /// <summary>
    /// The walls and the floor. The floor, of bars the wall their axis of categories stands on, has a line around it where it says nothing else,
    /// tinted like the axes of a numbered style, also where those are black (measured in all three programs: xlsx/print/c-floors).
    /// </summary>
    string SolidWalls(SolidLayout solid)
    {
        var (frame, slabs, group) = (solid.Frame, solid.Slabs, solid.Group);
        var (projection, columns, w, h, d, sideX) = (frame.Projection, frame.Columns, frame.W, frame.H, frame.Depth, frame.SideX);
        var svg = new StringBuilder();
        string Quad(params (double X, double Y, double Z)[] corners) =>
            string.Concat(corners.Select((p, i) => (i == 0 ? "M" : "L") + XY(projection.Map(p.X, p.Y, p.Z)))) + "Z";
        // The walls are lit like the faces of a box that looks at the viewer as they do (measured in Excel from twelve
        // sides). Surface charts light them for their inner normals, 0.4 + 0.75 n · (0.572, 0.586, −0.574), as the camera sees
        // them in perspective and as they are with right-angle axes (measured on walls seen from 13 sides).
        Shine WallLight((double X, double Y, double Z) inner, (double X, double Y, double Z) middle) =>
            group.IsSurface ? new Shine(Math.Min(1, SurfaceLight(projection.Seen(inner))), 0) : BodyLight(projection, middle, inner);
        var floor = model.Chart.Element(Ns.C + "floor");
        var edge = FloorLine(floor);
        // The slab of the floor reaches under the others.
        var (x0, x1, back0, back1) = (-slabs.Left, w + slabs.Right, Math.Min(solid.Front, solid.BackOuter), Math.Max(solid.Front, solid.BackOuter));

        void Level()
        {
            // Seen from below there is none.
            if (solid.FromBelow)
                return;
            var (wall, outline) = columns ? (floor, edge) : (model.Chart.Element(Ns.C + "sideWall"), null);
            (double, double, double)[] corners = [(0, 0, 0), (w, 0, 0), (w, 0, d), (0, 0, d)];
            svg.Append(Mark(columns ? ChartPartKind.Floor : ChartPartKind.Walls, ZonePath(Quad(corners)) + (slabs.Below > 0
                ? WallSlab(wall, projection, (x0, -slabs.Below, back0), (x1, 0, back1), outline)
                : Wall(wall, Quad(corners), WallLight((0, 1, 0), (w / 2, 0, d / 2)), outline == null ? null : Around(outline, corners)))));
        }
        void Upright()
        {
            var (wall, outline) = columns ? (model.Chart.Element(Ns.C + "sideWall"), null) : (floor, edge);
            (double, double, double)[] corners = [(sideX, 0, 0), (sideX, 0, d), (sideX, h, d), (sideX, h, 0)];
            svg.Append(Mark(columns ? ChartPartKind.Walls : ChartPartKind.Floor, ZonePath(Quad(corners)) + (slabs.Left + slabs.Right > 0
                ? WallSlab(wall, projection, (sideX == 0 ? -slabs.Left : w, 0, 0), (sideX == 0 ? 0 : w + slabs.Right, h, d), outline)
                : Wall(wall, Quad(corners), WallLight((sideX == 0 ? 1 : -1, 0, 0), (sideX, h / 2, d / 2)), outline == null ? null : Around(outline, corners)))));
        }
        string Around(Outline outline, (double X, double Y, double Z)[] corners) =>
            string.Concat(corners.Select((p, i) => SceneLine(projection, outline with { Cap = "rnd" }, p, corners[(i + 1) % corners.Length])));

        Level();
        var backWall = model.Chart.Element(Ns.C + "backWall");
        var behind = Quad((0, 0, solid.Back), (w, 0, solid.Back), (w, h, solid.Back), (0, h, solid.Back));
        svg.Append(Mark(ChartPartKind.Walls, ZonePath(behind) + (slabs.Behind > 0
            ? WallSlab(backWall, projection, (x0, 0, Math.Min(solid.Back, solid.BackOuter)), (x1, h, Math.Max(solid.Back, solid.BackOuter)))
            : Wall(backWall, behind, WallLight((0, 0, solid.Behind ? 1 : -1), (w / 2, h / 2, solid.Back))))));
        Upright();
        return svg.ToString();
    }

    /// <summary>The line around the floor: what it says over the automatic one.</summary>
    Outline? FloorLine(XElement? floor)
    {
        if (legacy == null)
            return null;
        var own = floor?.Element(Ns.C + "spPr")?.Element(Ns.A + "ln");
        var automatic = ThemeLine(Scheme("tx1", ("tint", 75000)));
        return OutlineReader.Merge(own != null ? [automatic, (own, colors)] : [automatic]) is { Visible: true } line ? line : null;
    }

    /// <summary>
    /// Gridlines on the back wall and on the wall or floor beside the axis; on thick walls they also cross
    /// the side wall's (or floor's) front face and the back wall's end (measured). Those of the series run up the side wall and across the floor.
    /// </summary>
    string SolidGridlines(SolidLayout solid)
    {
        var (frame, slabs) = (solid.Frame, solid.Slabs);
        var (projection, columns, w, h, sideX) = (frame.Projection, frame.Columns, frame.W, frame.H, frame.SideX);
        var (front, back, backOuter, farX) = (solid.Front, solid.Back, solid.BackOuter, sideX == 0 ? w : 0);
        var sideOuter = sideX == 0 ? -slabs.Left : w + slabs.Right;
        var svg = new StringBuilder();
        // At a height around the side wall, and at a place along the floor.
        string Around(Outline outline, double y) => SceneLine(projection, outline, (sideOuter, y, front), (sideX, y, front), (sideX, y, back), (farX, y, back), (farX, y, backOuter));
        string Along(Outline outline, double x) => solid.FromBelow
            ? SceneLine(projection, outline, (x, 0, back), (x, h, back), (x, h, backOuter))
            : SceneLine(projection, outline, (x, -slabs.Below, front), (x, 0, front), (x, 0, back), (x, h, back), (x, h, backOuter));
        foreach (var (element, minor) in new[] { (solid.Value.Axis.MinorGridlines, true), (solid.Value.Axis.MajorGridlines, false) })
        {
            if (element == null)
                continue;
            var outline = GridOutline(element);
            if (outline is not { Visible: true })
                continue;
            foreach (var t in minor ? solid.Value.Scale.MinorTicks() : solid.Value.Scale.Ticks())
                svg.Append(Mark(Lines(minor), columns ? Around(outline, frame.ValuePos(t)) : Along(outline, frame.ValuePos(t)), solid.Value.Axis.Id));
        }
        foreach (var (element, minor) in new[] { (solid.Category.Axis.MinorGridlines, true), (solid.Category.Axis.MajorGridlines, false) })
        {
            if (element == null)
                continue;
            var outline = GridOutline(element);
            if (outline is not { Visible: true })
                continue;
            foreach (var place in CategoryMarks(solid.Category, minor, lines: true))
                svg.Append(Mark(Lines(minor), columns ? Along(outline, CategoryMark(frame, place)) : Around(outline, CategoryMark(frame, place)), solid.Category.Axis.Id));
        }
        if (solid.Series is { } series)
        {
            foreach (var (element, minor) in new[] { (series.Axis.MinorGridlines, true), (series.Axis.MajorGridlines, false) })
            {
                if (element == null)
                    continue;
                var outline = GridOutline(element);
                if (outline is not { Visible: true })
                    continue;
                foreach (var place in CategoryMarks(series, minor, lines: true))
                {
                    var z = frame.SeriesMark(place);
                    svg.Append(Mark(Lines(minor), solid.FromBelow ? SceneLine(projection, outline, (sideX, h, z), (sideX, 0, z)) : SceneLine(projection, outline, (sideX, h, z), (sideX, 0, z), (farX, 0, z)), series.Axis.Id));
                }
            }
        }
        return svg.ToString();
    }

    /// <summary>Where a mark so many categories from the first on stands along the box.</summary>
    static double CategoryMark(Frame3D frame, double place) => frame.CategoryPos(frame.Between ? place * frame.CategoryWidth : frame.Categories > 1 ? place / (frame.Categories - 1) : 0);

    /// <summary>
    /// The tick marks of an axis. They lie level or upright on the page, as long as on a flat chart: beside the box away from it, below and above it
    /// up and down, and at the edge of the series towards their names (measured in all three programs with letters of 5 to 20 pt).
    /// </summary>
    string SolidMarks(SolidLayout solid, AxisLayout layout)
    {
        if (AxisOutline(layout.Axis) is not { Visible: true } outline)
            return "";
        var (frame, edge) = (solid.Frame, solid.AxisEdge(layout));
        var svg = new StringBuilder();
        var (x, y) = (0, 0);
        if (layout == solid.Series)
        {
            var side = solid.SeenSide(layout);
            (x, y) = side switch { "t" => (0, -1), "b" => (0, 1), "l" => (-1, 0), _ => (1, 0) };
        }
        else if (layout == solid.Upright)
            x = Seen(layout.Axis.Position, solid.Behind) == "r" ? 1 : -1;
        else
            y = layout.Axis.Position == "t" ? -1 : 1;
        foreach (var (mark, minor) in new[] { (layout.Axis.MajorTickMark, false), (layout.Axis.MinorTickMark, true) })
        {
            if (mark is not ("out" or "in" or "cross"))
                continue;
            var length = Tick(layout.Style, minor);
            var (from, to) = mark switch { "out" => (0.0, length), "in" => (-length, 0.0), _ => (-length, length) };
            var places = layout.Axis.IsValue ? (minor ? layout.Scale.MinorTicks() : layout.Scale.Ticks()).Select(frame.ValuePos)
                : CategoryMarks(layout, minor, lines: false).Select(place => layout == solid.Series ? frame.SeriesMark(place) : CategoryMark(frame, place));
            foreach (var place in places)
            {
                var at = OnEdge(solid, layout, edge, place);
                svg.Append(GridLine(outline, at.X + x * from, at.Y + y * from, at.X + x * to, at.Y + y * to));
            }
        }
        return svg.ToString();
    }

    /// <summary>A place on an axis on the chart.</summary>
    static (double X, double Y) OnEdge(SolidLayout solid, AxisLayout layout, SolidEdge edge, double place)
    {
        var (from, projection) = (edge.From, solid.Frame.Projection);
        return layout == solid.Series ? projection.Map(from.X, from.Y, place) : layout == solid.Level ? projection.Map(place, from.Y, from.Z) : projection.Map(from.X, place, from.Z);
    }

    /// <summary>
    /// The labels of the values or the categories at their edge. Along a floor edge steeper than 34° they stand beside it, away from the box (measured
    /// on columns turned 40° to 300°).
    /// </summary>
    string SolidLabels(SolidLayout solid, AxisLayout layout, string side, SolidEdge edge)
    {
        var frame = solid.Frame;
        var svg = new StringBuilder();
        var places = layout.Axis.IsValue ? layout.Scale.Ticks().Select(frame.ValuePos).ToList() : Enumerable.Range(0, layout.Categories).Select(frame.CategoryCenter).ToList();
        var slope = Slope(solid, edge);
        for (var i = 0; i < layout.Labels.Count && i < places.Count; i++)
        {
            if (layout.Labels[i].Length == 0)
                continue;
            var at = OnEdge(solid, layout, edge, places[i]);
            var style = layout.LabelColors.ElementAtOrDefault(i) is { } color ? layout.Style with { Color = color } : layout.Style;
            var offset = AxisLabelOffset(layout);
            svg.Append(side switch
            {
                "l" or "r" when layout.Rotation != 0 && layout == solid.Upright => TurnedName(layout, i, style, at.Y, at.X, LabelGap(layout)),
                "l" or "r" => SideName(layout, i, style, at, side == "r", layout == solid.Upright ? NumberGap(style) : SteepGap(solid, edge, style, at)),
                "t" when layout.Rotation != 0 => TurnedName(layout, i, style, at.X, at.Y, LabelGap(layout)),
                "t" => NameAbove(layout, i, style, at, offset, slope),
                _ => FloorLabel(layout, i, style, at, offset, slope),
            });
        }
        if (layout.Levels.Count > 0 && side == "b")
        {
            // The groups of the names in rows of their own beneath, without the lines of flat charts (measured in Excel: xlsx/print/k-pivots2).
            var (style, gap) = (layout.Style, NameGap(layout.Style));
            var row = gap * AxisLabelOffset(layout) + (layout.Rotation == 0 ? LabelHeight(style, layout.LabelLines) : layout.MaxLabelWidth);
            foreach (var level in layout.Levels)
            {
                row += gap;
                foreach (var (start, end, name) in level.Where(g => g.End <= places.Count))
                {
                    var at = OnEdge(solid, layout, edge, (places[start] + places[end - 1]) / 2);
                    svg.Append(Written(name, style, at.X - Width(name, style) / 2, at.Y + row + Ascent(style)));
                }
                row += LineHeight(style);
            }
        }
        return svg.ToString();
    }

    /// <summary>How far an edge falls or rises on the chart for each point it runs across.</summary>
    static double Slope(SolidLayout solid, SolidEdge edge)
    {
        var projection = solid.Frame.Projection;
        var (from, to) = (projection.Map(edge.From.X, edge.From.Y, edge.From.Z), projection.Map(edge.To.X, edge.To.Y, edge.To.Z));
        return Math.Abs(to.Y - from.Y) / Math.Max(1e-9, Math.Abs(to.X - from.X));
    }

    /// <summary>Every how manieth name of a series is shown at the edge as it stands: all of those under it or above it.</summary>
    int SeriesStep(SolidLayout solid, AxisLayout layout)
    {
        if (ChartModel.Number(layout.Axis.Element, "tickLblSkip") is >= 1 and var given)
            return (int)given;
        if (solid.SeenSide(layout) is "t" or "b")
            return layout.NameStep ?? 1;
        // As many are left out as gives each of the others 1.18 of a line of the edge in a box whose labels take no room, however long the
        // names are; of more series than categories only as many names as categories are asked to fit, with 1.14 of a line (measured on 550 surfaces, areas
        // and columns in depth of two to nine series and three to nine categories, all but 10 of them as here: of nine series in
        // five categories Excel shows all names where five would fit, one over the other).
        var (count, asked) = (layout.Labels.Count, Math.Min(layout.Labels.Count, solid.Frame.Categories));
        var each = (count > asked ? 1.14 : 1.18) * LineHeight(layout.Style);
        var step = 1;
        while (step < count && Math.Ceiling(asked / (double)step) * each > solid.SeriesRise)
            step++;
        return step;
    }

    /// <summary>The names of the series at their edge. Those beside it are moved away until the axis passes them.</summary>
    string SeriesLabels(SolidLayout solid, AxisLayout layout, string side, SolidEdge edge)
    {
        var (frame, projection) = (solid.Frame, solid.Frame.Projection);
        var (style, under) = (layout.Style, side is "t" or "b");
        (double X, double Y) Place(double z) => projection.Map(edge.From.X, edge.From.Y, z);
        var (from, to) = (Place(0), Place(frame.Depth));
        // How much of the edge's length it rises: none where the viewer looks along it, and names stand beside it as beside an upright one.
        var length = Math.Sqrt((to.X - from.X) * (to.X - from.X) + (to.Y - from.Y) * (to.Y - from.Y));
        var steep = length < 1e-6 ? 1 : Math.Abs(to.Y - from.Y) / length;
        var svg = new StringBuilder();
        for (var k = 0; k < layout.Labels.Count; k += solid.SeriesStep)
        {
            if (layout.Labels[k].Length == 0)
                continue;
            var at = Place(frame.SeriesPos(k));
            if (under)
            {
                svg.Append(side == "b" ? FloorLabel(layout, k, style, at, 1, Slope(solid, edge))
                    : layout.Rotation != 0 ? TurnedName(layout, k, style, at.X, at.Y, LabelGap(layout)) : NameAbove(layout, k, style, at, 1, Slope(solid, edge)));
                continue;
            }
            // A name beside the axis is moved away until the axis passes it half a line off everywhere up to half a line above and below the
            // name's middle (measured in Excel on 200 charts with names of 5 to 14 pt at edges that run 0 to 1.54 pt for each they rise, and less near their
            // far ends, in both projections, within 0.2 pt).
            var toRight = side == "r";
            double Reach((double X, double Y) end) =>
                Math.Max(0, toRight ? end.X - at.X : at.X - end.X) * Math.Min(1, LineStep(style) / 2 / Math.Max(1e-9, Math.Abs(end.Y - at.Y)));
            var labelGap = LineStep(style) / 2 * steep + Math.Max(Reach(from), Reach(to));
            var left = toRight ? at.X + labelGap : at.X - labelGap - LabelWidth(layout, k);
            svg.Append(Written(layout.Labels[k], style, left, MiddleBaseline(style, at.Y)));
        }
        return svg.ToString();
    }

    /// <summary>
    /// The place of an axis's title: in the middle of the line its labels stand at, as that is seen, beyond the outermost point of that line and the room of
    /// the labels, wherever they stand, and of the unit's label (measured in all three programs: xlsx/print/c-solidaxes).
    /// </summary>
    Box BesideAxis(SolidLayout solid, AxisLayout layout, AxisTitle title, DataTableLayout? table, Box plot)
    {
        var (projection, side, own) = (solid.Frame.Projection, solid.TitleSide(layout), layout.Axis);
        var edge = solid.TitleEdge(layout);
        var (a, b) = (projection.Map(edge.From.X, edge.From.Y, edge.From.Z), projection.Map(edge.To.X, edge.To.Y, edge.To.Z));
        var upright = side is "l" or "r";
        // Seen from behind the numbers on the right take no room (see SolidPlot), and the title lies over them.
        var room = SolidTitleGap + (layout.InTable || layout.Inside || solid.Behind && layout == solid.Upright && own.IsValue && side == "r" ? 0
            : layout.HasLabels && (layout == solid.Series || solid.SeenSide(layout) == side)
                ? layout == solid.Upright ? LabelExtent(layout) + NumberGap(layout.Style) + TitlePaddingY
                // Names of series stand half a line off; their title follows them, farther out with right angles (measured in all three programs).
                : upright ? layout == solid.Series ? SeriesNames(solid, layout) + LineStep(layout.Style) / 2 + TitlePaddingY + (projection is Oblique ? 1.65 : 0) : layout.MaxLabelWidth + NumberGap(layout.Style)
                : LabelExtent(layout) + NameGap(layout.Style) * AxisLabelOffset(layout) + TitlePaddingY
            : !own.IsValue ? Ascent(layout.Style) / 3 : 0);
        if (layout.Unit is { } unit)
            room += UnitGap + (upright ? unit.Bounds.W : unit.Bounds.H);
        // Beside a table the title keeps the room of the names of its series, too, but not by a plot area placed by hand, below one that of the table.
        if (table != null && side == "l" && solid.Inner == null)
            room = Math.Max(room, plot.X - solid.Ground.X);
        if (table != null && side == "b")
            room = table.Apart ? solid.Ground.Bottom - plot.Bottom : table.Height + TitlePaddingY;
        var (w, h) = title.Room;
        return side switch
        {
            "l" => title.Box with { X = Math.Min(a.X, b.X) - room - w, Y = (a.Y + b.Y - h) / 2 },
            "r" => title.Box with { X = Math.Max(a.X, b.X) + room, Y = (a.Y + b.Y - h) / 2 },
            "t" => title.Box with { X = (a.X + b.X - w) / 2, Y = Math.Min(a.Y, b.Y) - room - h },
            _ => title.Box with { X = (a.X + b.X - w) / 2, Y = Math.Max(a.Y, b.Y) + room },
        };
    }

    /// <summary>How much farther the title of an axis stands from it in space than it needs (measured on 60 titles beside, below and above boxes, within 0.3 pt).</summary>
    const double SolidTitleGap = 0.35;

    // ---------------------------------------------------------------- labels

    /// <summary>
    /// How far the name of a category stands beside a point on a steep floor edge: so far that the edge passes it, up to half a line above or below it or
    /// to its own end (measured in Excel on 16 names at edges of seven perspective views, within 0.4 pt).
    /// </summary>
    static double SteepGap(SolidLayout solid, SolidEdge edge, TextStyle style, (double X, double Y) at)
    {
        var projection = solid.Frame.Projection;
        var (from, to) = (projection.Map(edge.From.X, edge.From.Y, edge.From.Z), projection.Map(edge.To.X, edge.To.Y, edge.To.Z));
        // The end that lies farther out, on the side of the names.
        var end = Math.Abs(from.X - to.X) < 1e-9 || from.X < to.X == (solid.SeenSide(solid.Level) == "l") ? from : to;
        var lean = Math.Abs(to.X - from.X) / Math.Max(1e-9, Math.Abs(to.Y - from.Y));
        return 0.536 * style.Size + lean * (Math.Min(LineStep(style) / 2, Math.Abs(end.Y - at.Y)) - 0.203 * style.Size);
    }

    /// <summary>
    /// A label beside an edge: right-aligned before a point on it, on the right left-aligned after it,
    /// its lines centered on each other. The middle of their block lies at the point, without the rise of the labels of flat charts (measured in all three programs).
    /// </summary>
    /// <param name="gap">How far it stands from the point.</param>
    string SideName(AxisLayout layout, int i, TextStyle style, (double X, double Y) at, bool right, double gap)
    {
        var lines = layout.Labels[i].Split('\n');
        var block = LabelWidth(layout, i);
        var from = right ? at.X + gap : at.X - gap - block;
        return string.Concat(lines.Select((line, k) =>
        {
            var width = Width(Classic && k == lines.Length - 1 && layout.Cut.Contains(i) ? line[..^1] : line, style);
            return Written(line, style, from + (block - width) / 2, MiddleBaseline(style, at.Y + (k - (lines.Length - 1) / 2.0) * LineStep(style)));
        }));
    }

    /// <summary>A label centered over a point on the box's back edge, its lines on each other, without the rise of labels above a flat chart, too (see <see cref="FloorLabel"/>).</summary>
    string NameAbove(AxisLayout layout, int i, TextStyle style, (double X, double Y) at, double offset, double slope)
    {
        var lines = layout.Labels[i].Split('\n');
        var baseline = at.Y - NameGap(style) * offset - LabelWidth(layout, i) / 2 * slope - Descent(style) - (lines.Length - 1) * LineStep(style);
        return string.Concat(lines.Select((line, k) => Written(line, style, at.X - Width(line, style) / 2, baseline + k * LineStep(style))));
    }

    /// <summary>
    /// A label centered under a point on the floor's front edge, or turned with its end (rising) or start at it. Under a sloping edge a level one stands as
    /// much lower as keeps its corner as far from it. The marks of the axis do not push it away (measured
    /// in Excel on 1,178 names of 5 to 14 pt with marks and 250 without).
    /// </summary>
    /// <param name="slope">How far the edge falls for each point across.</param>
    string FloorLabel(AxisLayout layout, int i, TextStyle style, (double X, double Y) at, double offset, double slope)
    {
        var lines = layout.Labels[i].Split('\n');
        var w = LabelWidth(layout, i);
        var gap = NameGap(style) * offset + (layout.Rotation == 0 ? w / 2 * slope : 0);
        if (layout.Rotation == 0)
            // Wrapped labels stack their lines, each centered.
            return string.Concat(lines.Select((line, k) =>
                Written(line, style, at.X - Width(line, style) / 2, at.Y + gap + Ascent(style) + k * LineStep(style))));
        var angle = Math.Abs(layout.Rotation) * Math.PI / 180;
        var anchorY = at.Y + gap + LabelHeight(style, lines.Length) / 2 * Math.Cos(angle);
        return $"<g transform=\"translate({Px(at.X)} {Px(anchorY)}) rotate({Units.Css(layout.Rotation)})\">" + string.Concat(lines.Select((line, k) =>
            Written(line, style, (layout.Rotation < 0 ? -w : 0) + (lines.Length > 1 ? (w - Width(line, style)) / 2 : 0),
                MiddleBaseline(style, 0) + (k - (lines.Length - 1) / 2.0) * LineStep(style)))) + "</g>";
    }
}
