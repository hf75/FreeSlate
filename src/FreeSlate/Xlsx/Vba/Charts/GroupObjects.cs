using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>ChartGroups: the groups of series drawn alike.</summary>
sealed class ChartGroupsObject(ChartObject chart, Func<ChartKind, bool>? some = null) : SheetPart(chart.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<ChartGroupsObject>("ChartGroups", t =>
    {
        t.Collection<ChartGroupsObject>("ChartGroup", o => o.Places.Count, (o, index) => o.Find(index));
        t.Inherits(Shared);
    });

    List<int> Places => [.. chart.Chart.Groups.Select((g, i) => (g, i)).Where(p => some == null || some(p.g.Kind)).Select(p => p.i)];

    VbaValue Find(VbaValue index) => ArgumentReading.Place(index, Places.Count) is >= 0 and var place ? new ChartGroupObject(chart, Places[place]) : throw ExcelErrors.CannotGet("ChartGroups", "Chart");

    /// <summary>What a chart gives for "ChartGroups", "ChartGroups(1)" and "ColumnGroups(1)".</summary>
    public static VbaValue Of(ChartObject chart, VbaArguments a, Func<ChartKind, bool>? some = null) => new ChartGroupsObject(chart, some) is var all && a.Has(0) ? all.Find(a[0]) : all;

    public override VbaObject? Parent => chart;

    public override VbaType Type => Described;
}

/// <summary>ChartGroup: series drawn alike on the same axes, and what they share.</summary>
sealed class ChartGroupObject(ChartObject chart, int place) : ChartPiece(chart)
{
    public static readonly VbaType Described = VbaType.Of<ChartGroupObject>("ChartGroup", t =>
    {
        t.Get("Index As Long", o => o.Place + 1);
        t.Property("AxisGroup As XlAxisGroup", o => o.Group.OnSecondAxis ? 2 : 1, (o, value) =>
        {
            var second = value.ToInt32() switch { 1 => false, 2 => true, _ => throw ExcelErrors.CannotSet("AxisGroup", "ChartGroup") };
            foreach (var series in o.Group.Series.ToList())
                series.OnSecondAxis = second;
        });
        t.Method("SeriesCollection([Index]) As Object", (o, a) => SeriesSetObject.Of(o.Holder, a, false, o.Place));
        t.Method("CategoryCollection([Index]) As Object", (o, a) => CategoriesObject.Of(o, a, false));
        t.Method("FullCategoryCollection([Index]) As Object", (o, a) => CategoriesObject.Of(o, a, true));
        t.Property("Type As Long", o => TypeOf(o.Group.Kind), (o, value) => o.Chart.Kind = OfType(value.ToInt32()) ?? throw ExcelErrors.CannotSet("Type", "ChartGroup"));
        t.Property("SubType As Long", o => IsPercent(o.Group.Kind) ? 3 : IsStacked(o.Group.Kind) ? 2 : 1, (_, _) => throw ExcelErrors.CannotSet("SubType", "ChartGroup"));

        // Columns, pies, rings, bubbles.
        Counted("GapWidth", g => g.GapWidth, (g, v) => g.GapWidth = v, 0, 500);
        Counted("Overlap", g => g.Overlap, (g, v) => g.Overlap = v, -100, 100);
        Counted("FirstSliceAngle", g => g.FirstSliceAngle, (g, v) => g.FirstSliceAngle = v, 0, 360);
        Counted("DoughnutHoleSize", g => g.HoleSize, (g, v) => g.HoleSize = v, 10, 90);
        Counted("BubbleScale", g => g.BubbleScale, (g, v) => g.BubbleScale = v, 0, 300);
        Counted("SecondPlotSize", g => g.SecondPlotSize, (g, v) => g.SecondPlotSize = v, 5, 200);
        t.Property("VaryByCategories As Boolean", o => o.Group.VariesColors, (o, value) => o.Group.VariesColors = value.ToBoolean());
        t.Property("SizeRepresents As XlSizeRepresents", o => o.Group.SizesAreWidths ? 2 : 1, (o, value) => o.Group.SizesAreWidths = value.ToInt32() switch { 1 => false, 2 => true, _ => throw ExcelErrors.CannotSet("SizeRepresents", "ChartGroup") });
        t.Property("ShowNegativeBubbles As Boolean", o => o.Group.ShowsNegativeBubbles, (o, value) => o.Group.ShowsNegativeBubbles = value.ToBoolean());
        t.Property("SplitType As XlChartSplitType", o => ChartChoices.Splits.Of(o.Group.Split.Kind), (o, value) => o.Group.Split = value.ToInt32() switch
        {
            1 => new PieSplit(PieSplitKind.Position, o.Group.Split.Value),
            2 => new PieSplit(PieSplitKind.Value, o.Group.Split.Value),
            3 => new PieSplit(PieSplitKind.Percent, Math.Clamp(o.Group.Split.Value, 0, 100)),
            4 => new PieSplit(PieSplitKind.Chosen),
            _ => throw ExcelErrors.CannotSet("SplitType", "ChartGroup"),
        });
        t.Property("SplitValue", o => o.Group.Split.Value, (o, value) => o.Group.Split = new PieSplit(o.Group.Split.Kind is PieSplitKind.Automatic or PieSplitKind.Chosen ? PieSplitKind.Position : o.Group.Split.Kind, value.ToDouble()));
        t.Kept("Has3DShading As Boolean", false);

        // Lines and bars between the values.
        Parted("HasUpDownBars", g => g.UpDownBars, (g, on) => g.UpDownBars = on);
        Parted("HasHiLoLines", g => g.HighLowLines, (g, on) => g.HighLowLines = on);
        Parted("HasDropLines", g => g.DropLines, (g, on) => g.DropLines = on);
        Parted("HasSeriesLines", g => g.SeriesLines, (g, on) => g.SeriesLines = on);
        Piece("UpBars", g => g.UpDownBars, g => g.UpBarLook, g => g.UpDownBars = false);
        Piece("DownBars", g => g.UpDownBars, g => g.DownBarLook, g => g.UpDownBars = false);
        Piece("HiLoLines", g => g.HighLowLines, g => g.HighLowLineLook, g => g.HighLowLines = false);
        Piece("DropLines", g => g.DropLines, g => g.DropLineLook, g => g.DropLines = false);
        Piece("SeriesLines", g => g.SeriesLines, g => g.SeriesLineLook, g => g.SeriesLines = false);
        t.Property("HasRadarAxisLabels As Boolean", o => o.Radar.Labels != TickLabels.None, (o, value) => o.Radar.Labels = value.ToBoolean() ? TickLabels.NextTo : TickLabels.None);
        t.Get("RadarAxisLabels As TickLabels", o => o.Radar.Labels != TickLabels.None ? new TickLabelsObject(new AxisObject(o.Holder, AxisSort.Category, o.Group.OnSecondAxis)) : throw ExcelErrors.CannotGet("RadarAxisLabels", "ChartGroup"));
        t.Refused("BinsType, BinWidthValue, BinsCountValue, BinsOverflowEnabled, BinsOverflowValue, BinsUnderflowEnabled, BinsUnderflowValue", "settings of the newer kinds are kept but not changed here");
        t.Inherits(Shared);

        void Counted(string name, Func<ChartGroup, int?> read, Action<ChartGroup, int?> write, int least, int most) => t.Property(name + " As Long", o => read(o.Group) ?? throw ExcelErrors.CannotGet(name, "ChartGroup"), (o, value) =>
            write(o.Group, value.ToInt32() is var number && number >= least && number <= most ? number : throw ExcelErrors.CannotSet(name, "ChartGroup")));

        void Parted(string name, Func<ChartGroup, bool> read, Action<ChartGroup, bool> write) => t.Property(name + " As Boolean", o => read(o.Group), (o, value) => write(o.Group, value.ToBoolean()));

        void Piece(string name, Func<ChartGroup, bool> there, Func<ChartGroup, ShapeLook> look, Action<ChartGroup> remove) => t.Get($"{name} As {name}", o =>
            there(o.Group) ? new ChartLineObject(o, name, _ => look(o.Group), _ => remove(o.Group)) : throw ExcelErrors.CannotGet(name, "ChartGroup"));
    });

    int Place => place;

    public ChartGroup Group => Chart.Groups is var all && place < all.Count ? all[place] : throw ExcelErrors.Deleted();

    /// <summary>The axis of a net chart that has the names around it.</summary>
    ChartAxis Radar => Group.Kind is ChartKind.Radar or ChartKind.RadarMarkers or ChartKind.RadarFilled ? Chart.CategoryAxis ?? throw ExcelErrors.Failed() : throw ExcelErrors.CannotGet("HasRadarAxisLabels", "ChartGroup");

    public override object Identity => (Holder.Identity, place, nameof(ChartGroupObject));

    public override VbaType Type => Described;

    public static bool IsStacked(ChartKind kind) => kind is ChartKind.ColumnStacked or ChartKind.Column3DStacked or ChartKind.BarStacked or ChartKind.Bar3DStacked or ChartKind.LineStacked or ChartKind.LineMarkersStacked or ChartKind.AreaStacked or ChartKind.Area3DStacked;

    public static bool IsPercent(ChartKind kind) => kind is ChartKind.ColumnPercent or ChartKind.Column3DPercent or ChartKind.BarPercent or ChartKind.Bar3DPercent or ChartKind.LinePercent or ChartKind.LineMarkersPercent or ChartKind.AreaPercent or ChartKind.Area3DPercent;

    /// <summary>The old numbers of the sorts of charts, which name less than ChartType: xlColumn, xlLine, xlPie.</summary>
    public static int TypeOf(ChartKind kind) => kind switch
    {
        >= ChartKind.Column and <= ChartKind.ColumnPercent => 3,
        ChartKind.Column3D or ChartKind.Column3DStacked or ChartKind.Column3DPercent or ChartKind.Column3DDeep => -4100,
        ChartKind.Bar or ChartKind.BarStacked or ChartKind.BarPercent => 2,
        ChartKind.Bar3D or ChartKind.Bar3DStacked or ChartKind.Bar3DPercent => -4099,
        >= ChartKind.Line and <= ChartKind.LineMarkersPercent => 4,
        ChartKind.Line3D => -4101,
        ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent => 1,
        ChartKind.Area3D or ChartKind.Area3DStacked or ChartKind.Area3DPercent => -4098,
        ChartKind.Pie3D or ChartKind.Pie3DExploded => -4102,
        ChartKind.Doughnut or ChartKind.DoughnutExploded => -4120,
        ChartKind.Pie or ChartKind.PieExploded or ChartKind.PieOfPie or ChartKind.BarOfPie => 5,
        >= ChartKind.Scatter and <= ChartKind.Bubble3D => -4169,
        ChartKind.Radar or ChartKind.RadarMarkers or ChartKind.RadarFilled => -4151,
        ChartKind.Surface or ChartKind.SurfaceWireframe or ChartKind.Contour or ChartKind.ContourWireframe => -4103,
        _ => ChartChoices.Combination,
    };

    public static ChartKind? OfType(int type) => type switch
    {
        3 => ChartKind.Column, -4100 => ChartKind.Column3D, 2 => ChartKind.Bar, -4099 => ChartKind.Bar3D, 4 => ChartKind.Line, -4101 => ChartKind.Line3D, 1 => ChartKind.Area, -4098 => ChartKind.Area3D, 5 => ChartKind.Pie,
        -4102 => ChartKind.Pie3D, -4120 => ChartKind.Doughnut, -4169 => ChartKind.Scatter, -4151 => ChartKind.Radar, -4103 => ChartKind.Surface, _ => null,
    };
}

/// <summary>CategoryCollection: the categories a group of series shows.</summary>
sealed class CategoriesObject(ChartGroupObject group, bool full) : SheetPart(group.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<CategoriesObject>("CategoryCollection", t =>
    {
        t.Collection<CategoriesObject>("ChartCategory", o => o.Shown.Count, (o, index) => o.Find(index));
        t.Inherits(Shared);
    });

    internal IReadOnlyList<VbaValue> Names => group.Group.Series is [var first, ..] ? SeriesValues.Of(Sheet, first, SeriesPart.Categories) : [];

    /// <summary>The places of the categories, those that are filtered out only where all are asked for.</summary>
    List<int> Shown
    {
        get
        {
            var filtered = group.Chart.FilteredCategories;
            var count = Names.Count + filtered.Count;
            return [.. Enumerable.Range(0, count).Where(i => full || !filtered.Contains(i))];
        }
    }

    VbaValue Find(VbaValue index) => ArgumentReading.Place(index, Shown.Count, i => new CategoryObject(group, Shown[i]).Name) is >= 0 and var place ? new CategoryObject(group, Shown[place]) : throw ExcelErrors.CannotGet("CategoryCollection", "ChartGroup");

    public static VbaValue Of(ChartGroupObject group, VbaArguments a, bool full) => new CategoriesObject(group, full) is var all && a.Has(0) ? all.Find(a[0]) : all;

    public override VbaObject? Parent => group;

    public override VbaType Type => Described;
}

/// <summary>ChartCategory: a category of a chart, which can be filtered out.</summary>
sealed class CategoryObject(ChartGroupObject group, int index) : SheetPart(group.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<CategoryObject>("ChartCategory", t =>
    {
        t.Get("Name As String", o => o.Name);
        t.Property("IsFiltered As Boolean", o => o.Filtered, (o, value) => o.Filtered = value.ToBoolean());
        t.Inherits(Shared);
    });

    bool Filtered { get => group.Chart.FilteredCategories.Contains(index); set => group.Chart.FilterCategory(index, value); }

    /// <summary>The name; that of one filtered out is asked for by showing all the cells for a moment only in the engine's own words, so it is empty here.</summary>
    public string Name
    {
        get
        {
            var filtered = group.Chart.FilteredCategories;
            if (filtered.Contains(index))
                return "";
            var names = new CategoriesObject(group, false).Names;
            var place = index - filtered.Count(i => i < index);
            return place < names.Count ? names[place].ToText() : "";
        }
    }

    public override VbaObject? Parent => group;

    public override VbaType Type => Described;
}
