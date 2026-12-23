using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

// What a chart among cells and a chart sheet have alike.
partial class ChartObject
{
    static void DescribeChart(VbaTypeBuilder<ChartObject> t)
    {
        // The kind and the data.
        t.Property("ChartType As XlChartType", o => ChartChoices.NumberOf(o.Chart.Kind, o.Chart.Series.FirstOrDefault()?.Shape ?? ColumnShape.Box), (o, value) => o.Become(value, "ChartType"));
        t.Method("ApplyCustomType(ChartType As XlChartType, [TypeName])", (o, a) => o.Become(a[0], "ApplyCustomType"));
        t.Method("AutoFormat(Gallery As Long, [Format])", (o, a) => o.Chart.Kind = ChartGroupObject.OfType(a[0].ToInt32()) ?? ChartChoices.KindOf(a[0])?.Kind ?? throw ExcelErrors.MethodFailed("AutoFormat", "Chart"));
        t.Property("Type As Long", o => ChartGroupObject.TypeOf(o.Chart.Kind), (o, value) => o.Chart.Kind = ChartGroupObject.OfType(value.ToInt32()) ?? throw ExcelErrors.CannotSet("Type", "Chart"));
        t.Property("SubType As Long", o => ChartGroupObject.IsPercent(o.Chart.Kind) ? 3 : ChartGroupObject.IsStacked(o.Chart.Kind) ? 2 : 1, (_, _) => throw ExcelErrors.CannotSet("SubType", "Chart"));
        t.Method("SetSourceData(Source As Range, [PlotBy])", (o, a) => o.Chart.SetData(ChartReferences.Of(a.Object<RangeObject>(0)), ByRows(a, 1)));
        t.Property("PlotBy As XlRowCol", o => o.IsByRows ? 1 : 2, (o, value) =>
        {
            var rows = value.ToInt32() switch { 1 => true, 2 => false, _ => throw ExcelErrors.CannotSet("PlotBy", "Chart") };
            if (rows != o.IsByRows)
                o.Chart.SetData(o.DataOf() ?? throw ExcelErrors.CannotSet("PlotBy", "Chart"), rows);
        });
        t.Method("ChartWizard([Source], [Gallery], [Format], [PlotBy], [CategoryLabels], [SeriesLabels], [HasLegend], [Title], [CategoryTitle], [ValueTitle], [ExtraTitle])", (o, a) => o.Wizard(a));
        t.Method("SeriesCollection([Index]) As Object", (o, a) => SeriesSetObject.Of(o, a, false));
        t.Method("FullSeriesCollection([Index]) As Object", (o, a) => SeriesSetObject.Of(o, a, true));
        t.Property("PlotVisibleOnly As Boolean", o => !o.Chart.ShowsHiddenCells, (o, value) => o.Chart.ShowsHiddenCells = !value.ToBoolean());
        t.Property("DisplayBlanksAs As XlDisplayBlanksAs", o => ChartChoices.Blanks.Of(o.Chart.EmptyCells), (o, value) => o.Chart.EmptyCells = ChartChoices.Blanks.Get(value, "DisplayBlanksAs", "Chart"));
        t.Property("CategoryLabelLevel As XlCategoryLabelLevel", o => !o.Chart.ShowsCategoryNames ? -3 : o.Chart.CategoryNameLevel is { } level ? level : -1, (o, value) =>
        {
            var level = value.ToInt32();
            o.Chart.ShowsCategoryNames = level != -3;
            if (level != -3)
                o.Chart.CategoryNameLevel = level == -1 ? null : level >= 0 ? level : throw ExcelErrors.CannotSet("CategoryLabelLevel", "Chart");
        });
        t.Property("SeriesNameLevel As XlSeriesNameLevel", o => o.Chart.ShowsSeriesNames ? -1 : -3, (o, value) => o.Chart.ShowsSeriesNames = value.ToInt32() switch { -3 => false, -1 or 0 => true, _ => throw ExcelErrors.CannotSet("SeriesNameLevel", "Chart") });
        t.Method("Refresh", o => o.Chart.Refresh());

        // Its pieces.
        t.Property("HasTitle As Boolean", o => o.Chart.HasTitle, (o, value) =>
        {
            if (value.ToBoolean())
                o.Chart.MakeTitle();
            else
                o.Chart.Title = null;
        });
        t.Get("ChartTitle As ChartTitle", o => o.Chart.HasTitle ? new ChartTitleObject(o) : throw ExcelErrors.CannotGet("ChartTitle", "Chart"));
        t.Property("HasLegend As Boolean", o => o.Chart.Legend != null, (o, value) => o.Chart.Legend = value.ToBoolean() ? o.Chart.Legend ?? LegendPosition.Right : null);
        t.Get("Legend As Legend", o => o.Chart.Legend != null ? new LegendObject(o) : throw ExcelErrors.CannotGet("Legend", "Chart"));
        t.Property("HasDataTable As Boolean", o => o.Chart.DataTable != null, (o, value) => o.Chart.DataTable = value.ToBoolean() ? o.Chart.DataTable ?? new ChartTable() : null);
        t.Get("DataTable As DataTable", o => o.Chart.DataTable != null ? new DataTableObject(o) : throw ExcelErrors.CannotGet("DataTable", "Chart"));
        t.Property("HasAxis([Index1], [Index2])", (o, a) => a.Has(0) ? AxesObject.Of(o.Chart, (AxisSort)a[0].ToInt32(), a.Whole(1, 1) == 2) is { Visible: true } : throw ExcelErrors.CannotGet("HasAxis", "Chart"),
            (o, a, value) => ChartElements.ShowAxis(o.Chart, (AxisSort)a[0].ToInt32(), a.Whole(1, 1) == 2, value.ToBoolean()));
        t.Method("Axes([Type], [AxisGroup As XlAxisGroup = 1]) As Object", (o, a) => a.Has(0) ? AxesObject.Find(o, a[0].ToInt32(), a.Whole(1, 1)) : new AxesObject(o));
        t.Get("ChartArea As ChartArea", o => new ChartAreaObject(o));
        t.Get("PlotArea As PlotArea", o => new PlotAreaObject(o));
        Wall("Walls", "Walls", c => [c.SideWall, c.BackWall]);
        Wall("SideWall", "Walls", c => [c.SideWall]);
        Wall("BackWall", "Walls", c => [c.BackWall]);
        Wall("Floor", "Floor", c => [c.Floor]);
        t.Get("Corners As Corners", o => o.IsDeep ? new CornersObject(o) : throw ExcelErrors.CannotGet("Corners", "Chart"));
        t.Method("ChartGroups([Index]) As Object", (o, a) => ChartGroupsObject.Of(o, a));
        foreach (var (name, some) in new (string, Func<ChartKind, bool>)[]
        {
            ("Area", k => k is ChartKind.Area or ChartKind.AreaStacked or ChartKind.AreaPercent), ("Bar", k => k is ChartKind.Bar or ChartKind.BarStacked or ChartKind.BarPercent),
            ("Column", k => k is ChartKind.Column or ChartKind.ColumnStacked or ChartKind.ColumnPercent), ("Doughnut", k => k is ChartKind.Doughnut or ChartKind.DoughnutExploded),
            ("Line", k => k is >= ChartKind.Line and <= ChartKind.LineMarkersPercent), ("Pie", k => k is ChartKind.Pie or ChartKind.PieExploded or ChartKind.PieOfPie or ChartKind.BarOfPie),
            ("Radar", k => k is ChartKind.Radar or ChartKind.RadarMarkers or ChartKind.RadarFilled), ("XY", k => k is >= ChartKind.Scatter and <= ChartKind.Bubble3D),
        })
        {
            t.Method(name + "Groups([Index]) As Object", (o, a) => ChartGroupsObject.Of(o, a, some));
        }
        foreach (var (name, type) in new[] { ("Area3D", -4098), ("Bar3D", -4099), ("Column3D", -4100), ("Line3D", -4101), ("Pie3D", -4102), ("Surface", -4103) })
            t.Get(name + "Group As ChartGroup", o => o.Chart.Groups.ToList().FindIndex(g => ChartGroupObject.TypeOf(g.Kind) == type) is >= 0 and var place ? new ChartGroupObject(o, place) : throw ExcelErrors.CannotGet(name + "Group", "Chart"));

        // The view of charts in three dimensions.
        Turned("Elevation As Long", c => c.View.Elevation, (c, v) => c.View = (v, c.View.Around));
        Turned("Rotation", c => c.View.Around, (c, v) => c.View = (c.View.Elevation, (v % 360 + 360) % 360));
        Turned("Perspective As Long", c => c.Perspective, (c, v) => c.Perspective = v);
        Turned("DepthPercent As Long", c => c.DepthPercent, (c, v) => c.DepthPercent = v);
        Turned("HeightPercent As Long", c => c.HeightPercent ?? 100, (c, v) => c.HeightPercent = v);
        Turned("GapDepth As Long", c => c.Groups.FirstOrDefault()?.GapDepth ?? 150, (c, v) => c.Groups[0].GapDepth = v);
        t.Property("RightAngleAxes", o => o.Deep("RightAngleAxes").RightAngleAxes, (o, value) => o.Deep("RightAngleAxes").RightAngleAxes = value.ToBoolean());
        t.Property("AutoScaling As Boolean", o => o.Deep("AutoScaling").HeightPercent == null, (o, value) => o.Deep("AutoScaling").HeightPercent = value.ToBoolean() ? null : o.Chart.HeightPercent ?? 100);
        t.Property("BarShape As XlBarShape", o => ChartChoices.Shapes.Of(o.Deep("BarShape").Series.FirstOrDefault()?.Shape ?? ColumnShape.Box), (o, value) =>
        {
            var shape = ChartChoices.Shapes.Get(value, "BarShape", "Chart");
            foreach (var series in o.Deep("BarShape").Series)
                series.Shape = shape;
        });
        t.Kept("WallsAndGridlines2D As Boolean", false);

        // All at once.
        t.Method("SetElement(Element As MsoChartElementType)", (o, a) => ChartElements.Set(o, a[0].ToInt32()));
        t.Method("ApplyLayout(Layout As Long, [ChartType])", (o, a) => ChartElements.Lay(o, a[0].ToInt32()));
        t.Property("ChartStyle", o => o.Chart.StyleNumber, (o, value) => o.Chart.StyleNumber = value.ToInt32() is var number && number is >= 1 and <= 48 or >= 201 and <= 500 ? number : throw ExcelErrors.CannotSet("ChartStyle", "Chart"));
        t.Kept("ChartColor", 10);
        t.Method("ClearToMatchStyle", o =>
        {
            foreach (var piece in o.Pieces())
                piece.Call("ClearFormats");
        });
        t.Method("ClearToMatchColorStyle", _ => { });
        SeriesObject.DescribeLabels(t, _ => null, (o, labels) =>
        {
            foreach (var series in o.Chart.Series)
                series.Labels = labels;
        });
        t.Refused("ApplyChartTemplate, SaveChartTemplate, SetDefaultChart", "are for templates of charts, which are not done here");

        // Its place, and what it is drawn as.
        t.Method("Location(Where As XlChartLocation, [Name]) As Chart", async (o, a) => await o.MoveAsync(a));
        t.Method("Export(Filename As String, [FilterName], [Interactive]) As Boolean", async (o, a) =>
        {
            var path = a[0].ToText();
            var format = a.Has(1) ? a[1].ToText() : path[(path.LastIndexOf('.') + 1)..];
            var picture = await o.Excel.Host.DrawChart(o.Chart, format.ToUpperInvariant()) ?? throw ExcelErrors.NotDone($"Export to {format}: the program this runs in draws no pictures");
            o.Excel.WriteFile(path, picture);
            return true;
        });
        t.Method("CopyPicture([Appearance As XlPictureAppearance = 1], [Format As XlCopyPictureFormat = -4147], [Size As XlPictureAppearance = 2])", async (o, _) => await DrawingClips.CopyAsync(o.Excel, [o.Drawing], false));
        t.Refused("Paste", "takes a chart or cells from the clipboard");
        t.Refused("Shapes", "shapes drawn inside a chart are kept but not told");
        t.Method("ChartObjects([Index]) As Object", (_, a) => a.Has(0) ? throw ExcelErrors.MethodFailed("ChartObjects", "Chart") : throw ExcelErrors.NotDone("charts inside a chart"));
        foreach (var name in new[] { "Arcs", "Buttons", "CheckBoxes", "Drawings", "DrawingObjects", "DropDowns", "GroupBoxes", "GroupObjects", "Labels", "Lines", "ListBoxes", "OptionButtons", "Ovals", "Pictures", "Rectangles", "ScrollBars", "Spinners", "TextBoxes" })
            t.Refused(name, "shapes drawn inside a chart are kept but not told");
        t.Method("Deselect", o => o.Excel.SelectedObject = null);
        t.Refused("GetChartElement", "asks what lies at a place of the screen");
        t.Refused("SetProperty, GetProperty", "names settings by texts Excel does not tell");
        t.Refused("CreatePublisher, CopyChartBuild, Scripts, MailEnvelope", "is of times past");
        t.Get("HasHiddenContent As Boolean", _ => false);
        t.Method("DeleteHiddenContent", _ => { });

        // Buttons of charts of pivot tables, and what is kept for macros that ask again.
        foreach (var name in new[] { "ShowReportFilterFieldButtons", "ShowLegendFieldButtons", "ShowAxisFieldButtons", "ShowValueFieldButtons", "ShowAllFieldButtons", "HasPivotFields" })
            t.Kept(name + " As Boolean", true);
        t.Kept("ShowExpandCollapseEntireFieldButtons As Boolean", false);
        foreach (var name in new[] { "ProtectData", "ProtectFormatting", "ProtectGoalSeek", "ProtectSelection", "SizeWithWindow", "ShowWindow", "Dummy24", "Dummy25" })
            t.Kept(name + " As Boolean", false);
        t.Kept("ShowDataLabelsOverMaximum As Boolean", true);
        t.Kept("DisplayValueNotAvailableAsBlank As Boolean", true);
        t.Get("PivotLayout As PivotLayout", o => o.PivotLayoutOf());

        void Wall(string name, string type, Func<Chart, IReadOnlyList<ChartWall>> walls) => t.Get($"{name} As {type}", o => o.IsDeep ? new ChartWallObject(o, type, walls) : throw ExcelErrors.CannotGet(name, "Chart"));

        void Turned(string signature, Func<Chart, int> read, Action<Chart, int> write)
        {
            var name = signature.Split(' ')[0];
            t.Property(signature, o => read(o.Deep(name)), (o, value) => write(o.Deep(name), (int)Math.Round(value.ToDouble())));
        }
    }

    /// <summary>Whether the chart is one in three dimensions.</summary>
    bool IsDeep => Chart.Root.Descendants(Charts.ChartXml.C + "view3D").Any();

    Chart Deep(string member) => IsDeep ? Chart : throw ExcelErrors.CannotGet(member, "Chart");

    /// <summary>PlotBy of SetSourceData: by rows, by columns, or what the shape of the cells says.</summary>
    static bool? ByRows(VbaArguments a, int argument) => !a.Has(argument) ? null : a[argument].ToInt32() switch { 1 => true, 2 => false, _ => null };

    void Become(VbaValue number, string member)
    {
        var (kind, shape) = ChartChoices.KindOf(number) ?? throw (member == "ChartType" ? ExcelErrors.CannotSet(member, "Chart") : ExcelErrors.MethodFailed(member, "Chart"));
        Chart.Kind = kind;
        if (shape is not { } body)
            return;
        foreach (var series in Chart.Series)
            series.Shape = body;
    }

    /// <summary>Whether the series lie in rows of the sheet: the values of the first are in one row.</summary>
    bool IsByRows => Chart.Series is [{ Values: { } values }, ..] && AreaOf(values) is { Rows: 1, Columns: > 1 };

    static RangeRef? AreaOf(string reference) => RangeRef.TryParse(reference[(reference.LastIndexOf('!') + 1)..].TrimEnd(')'), out var area) ? area : null;

    /// <summary>The block of cells the series are of: values, names and categories; null where they lie on several sheets or in none.</summary>
    string? DataOf()
    {
        RangeRef? all = null;
        string? sheet = null;
        foreach (var series in Chart.Series)
        {
            foreach (var reference in new[] { series.Values, series.Categories, series.NameFormula?.TrimStart('=') })
            {
                if (reference == null)
                    continue;
                var end = reference.LastIndexOf('!');
                if (end < 0 || AreaOf(reference) is not { } area || sheet != null && sheet != reference[..end])
                    return null;
                sheet = reference[..end];
                all = all is not { } before ? area : new RangeRef(Math.Min(before.Row, area.Row), Math.Min(before.Column, area.Column), Math.Max(before.LastRow, area.LastRow), Math.Max(before.LastColumn, area.LastColumn));
            }
        }
        return all is { } block ? $"{sheet}!{block}" : null;
    }

    /// <summary>ChartWizard: many settings of a chart in one call, each of them only where it is given.</summary>
    void Wizard(VbaArguments a)
    {
        var chart = Chart;
        if (a.Has(0))
            chart.SetData(ChartReferences.Of(a.Object<RangeObject>(0)), ByRows(a, 3));
        if (a.Has(1))
            chart.Kind = ChartGroupObject.OfType(a[1].ToInt32()) ?? ChartChoices.KindOf(a[1])?.Kind ?? throw ExcelErrors.MethodFailed("ChartWizard", "Chart");
        if (a.Has(6))
            chart.Legend = a[6].ToBoolean() ? chart.Legend ?? LegendPosition.Right : null;
        if (a.Has(7))
            chart.Title = a[7].ToText() is { Length: > 0 } title ? title : null;
        if (a.Has(8) && chart.CategoryAxis is { } categories)
            categories.Title = a[8].ToText() is { Length: > 0 } title ? title : null;
        if (a.Has(9) && chart.ValueAxis is { } values)
            values.Title = a[9].ToText() is { Length: > 0 } title ? title : null;
        if (a.Has(10) && (chart.SeriesAxis ?? chart.SecondValueAxis) is { } third)
            third.Title = a[10].ToText() is { Length: > 0 } title ? title : null;
    }

    /// <summary>The pieces whose looks ClearToMatchStyle takes away.</summary>
    IEnumerable<VbaObject> Pieces()
    {
        yield return new ChartAreaObject(this);
        yield return new PlotAreaObject(this);
        foreach (var series in Chart.Series)
            yield return new SeriesObject(this, series);
    }

    /// <summary>Chart.Location: a sheet of its own (1), or an object on a sheet (2).</summary>
    async ValueTask<VbaValue> MoveAsync(VbaArguments a)
    {
        var (excel, chart) = (Excel, Chart);
        switch (a[0].ToInt32())
        {
            case 1:
                var sheet = chart.MoveToNewSheet(a.Has(1) ? a[1].ToText() : null);
                excel.SelectedObject = null;
                await excel.ActivateAsync(sheet);
                return excel.ObjectOf(sheet);
            case 2:
                var target = Book.Sheets.FirstOrDefault(s => string.Equals(s.Name, a.Has(1) ? a[1].ToText() : null, StringComparison.CurrentCultureIgnoreCase)) ?? throw ExcelErrors.MethodFailed("Location", "Chart");
                chart.MoveTo(target);
                excel.SelectedObject = null;
                var moved = new ChartObject(chart.Drawing);
                await excel.ActivateAsync(target);
                await moved.PickAsync();
                return moved;
            default:
                throw ExcelErrors.MethodFailed("Location", "Chart");
        }
    }

    VbaValue PivotLayoutOf()
    {
        VbaObject? layout = null;
        FindPivot(this, ref layout);
        return layout ?? VbaValue.Nothing;
    }

    /// <summary>The pivot table the chart shows, by whoever describes those.</summary>
    static partial void FindPivot(ChartObject chart, ref VbaObject? layout);
}
