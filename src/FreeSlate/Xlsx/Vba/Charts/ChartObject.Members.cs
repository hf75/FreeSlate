using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Charts.Looks;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

// What a chart among cells and a chart sheet have alike.
partial class ChartObject
{
    static void DescribeChart(VbaTypeBuilder<ChartObject> t)
    {
        // The kind and the data.
        t.Property("ChartType As XlChartType", o => o.Chart.Groups.Count > 1 && !Charts.ChartMarkup.IsStock(o.Chart.Kind) ? ChartChoices.Combination : o.Chart.Series is [var leading, ..] && leading.Kind == o.Chart.Kind ? new SeriesObject(o, leading).Number : ChartChoices.NumberOf(o.Chart.Kind, ColumnShape.Box), async (o, value) =>
        {
            var before = o.Chart.Kind;
            o.Become(value, "ChartType");
            if (o.Chart.Kind != before)
                await o.CalculatedAsync();
        });
        t.Method("ApplyCustomType(ChartType As XlChartType, [TypeName])", (o, a) =>
        {
            // The kinds a user made have names (xlUserDefined).
            if (a.Has(1) && a[1].ToText() is { Length: > 0 } name && a.Whole(0, 22) is 22 or 23)
                o.Take(o.Excel.ReadTemplate(a, name) ?? throw ExcelErrors.MethodFailed("ApplyCustomType", "Chart"));
            else
                o.Become(a[0], "ApplyCustomType");
        });
        t.Method("AutoFormat(Gallery As Long, [Format])", async (o, a) =>
        {
            var type = a[0].ToInt32();
            // Bars and columns alone have their formats here; of the others it is the type (measured).
            if (type is 2 or 3 or -4099)
            {
                var number = a.Whole(1, 1);
                if (type == -4099 && number == 6)
                    o.Chart.Kind = ChartKind.Bar3D;
                if (number < 1 || number > (type == -4099 ? 5 : 10))
                    throw ExcelErrors.MethodFailed("AutoFormat", "Chart");
                await ChartGalleries.FormatAsync(o, type, number);
            }
            else if (type == -4100)
                o.Chart.Kind = ChartKind.Column3DDeep;
            else
                o.Chart.Kind = ChartGroupObject.OfType(type) ?? ChartChoices.KindOf(a[0])?.Kind ?? throw ExcelErrors.MethodFailed("AutoFormat", "Chart");
        });
        t.Property("Type As Long", o => ChartGroupObject.TypeOf(o.Chart.Kind), (o, value) => o.Chart.Kind = ChartGroupObject.OfType(value.ToInt32()) ?? throw ExcelErrors.CannotSet("Type", "Chart"));
        t.Property("SubType As Long", o => ChartGroupObject.SubTypeOf(o.Chart.Kind), (_, _) => throw ExcelErrors.CannotSet("SubType", "Chart"));
        t.Method("SetSourceData(Source As Range, [PlotBy])", (o, a) => o.Show(a.Range(0), ByRows(a, 1)));
        t.Property("PlotBy As XlRowCol", o => !o.Chart.OfTable && o.IsByRows ? 1 : 2, (o, value) =>
        {
            var rows = value.ToInt32() switch { 1 => true, 2 => false, _ => throw ExcelErrors.CannotSet("PlotBy", "Chart") };
            // The columns of a pivot table are the series whatever is said: its fields change places (measured).
            if (o.Chart.OfTable)
            {
                if (rows)
                    o.Chart.PivotTable!.SwapAxes();
            }
            else if (rows != o.IsByRows)
                o.Chart.SetData(o.DataOf() ?? throw ExcelErrors.CannotSet("PlotBy", "Chart"), rows);
        });
        t.Method("ChartWizard([Source], [Gallery], [Format], [PlotBy], [CategoryLabels], [SeriesLabels], [HasLegend], [Title], [CategoryTitle], [ValueTitle], [ExtraTitle])", (o, a) => o.WizardAsync(a));
        t.Method("SeriesCollection([Index]) As Object", (o, a) => SeriesSetObject.Of(o, a, false));
        t.Method("FullSeriesCollection([Index]) As Object", (o, a) => SeriesSetObject.Of(o, a, true));
        t.Property("PlotVisibleOnly As Boolean", o => !o.Chart.ShowsHiddenCells, (o, value) => o.Chart.ShowsHiddenCells = !value.ToBoolean());
        t.Property("DisplayBlanksAs As XlDisplayBlanksAs", o => ChartChoices.Blanks.Of(o.Chart.EmptyCells), (o, value) => o.Chart.EmptyCells = ChartChoices.Blanks.TryGet(value, out var known) ? known : o.Chart.EmptyCells);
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
        t.Get("ChartTitle As ChartTitle", o => o.Chart.ShowsTitle ? new ChartTitleObject(o) : throw DrawingErrors.Bad());
        t.Property("HasLegend As Boolean", o => o.Chart.Legend != null, (o, value) => o.Chart.Legend = value.ToBoolean() ? o.Chart.Legend ?? LegendPosition.Right : null);
        t.Get("Legend As Legend", o => o.Chart.Legend != null ? new LegendObject(o) : throw ExcelErrors.CannotGet("Legend", "Chart"));
        // Pies and points take none, and say nothing of it (measured).
        t.Property("HasDataTable As Boolean", o => o.Chart.DataTable != null, (o, value) =>
        {
            if (ChartGroupObject.TypeOf(o.Chart.Kind) is not (5 or -4102 or -4120 or -4169 or -4151) && !Charts.ChartMarkup.IsScatter(o.Chart.Kind))
                o.Chart.DataTable = value.ToBoolean() ? o.Chart.DataTable ?? new ChartTable() : null;
        });
        t.Get("DataTable As DataTable", o => o.Chart.DataTable != null ? new DataTableObject(o) : throw ExcelErrors.CannotGet("DataTable", "Chart"));
        t.Property("HasAxis([Index1], [Index2])", (o, a) => a.Has(0) ? AxesObject.Has(o.Chart, (AxisSort)a[0].ToInt32(), a.Whole(1, 1) == 2) : throw ExcelErrors.CannotGet("HasAxis", "Chart"),
            (o, a, value) =>
            {
                // A chart without series on second axes gets none, and says nothing of it (measured).
                if (a.Whole(1, 1) != 2 || o.Chart.SecondValueAxis != null)
                    ChartElements.ShowAxis(o.Chart, (AxisSort)a[0].ToInt32(), a.Whole(1, 1) == 2, value.ToBoolean());
            });
        t.Method("Axes([Type], [AxisGroup As XlAxisGroup = 1]) As Object", (o, a) => a.Has(0) ? AxesObject.Find(o, a[0].ToInt32(), a.Whole(1, 1)) : new AxesObject(o));
        t.Get("ChartArea As ChartArea", o => new ChartAreaObject(o));
        t.Get("PlotArea As PlotArea", o => new PlotAreaObject(o));
        Wall("Walls", "Walls", c => [c.SideWall, c.BackWall]);
        Wall("SideWall", "Walls", c => [c.SideWall]);
        Wall("BackWall", "Walls", c => [c.BackWall]);
        Wall("Floor", "Floor", c => [c.Floor]);
        t.Get("Corners As Corners", o => new CornersObject(o));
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
        Turned("Elevation As Long", 15, c => c.View.Elevation, (c, v) => c.View = (v, c.View.Around));
        Turned("Rotation", 20, c => c.View.Around, (c, v) => c.View = (c.View.Elevation, v));
        // Right angles leave no perspective: it stays then, whatever is said (measured).
        Turned("Perspective As Long", 30, c => c.Perspective, (c, v) =>
        {
            if (!c.RightAngleAxes)
                c.Perspective = v;
        });
        Turned("DepthPercent As Long", 100, c => c.DepthPercent, (c, v) => c.DepthPercent = v);
        Turned("HeightPercent As Long", 100, c => c.HeightPercent ?? 100, (c, v) => c.HeightPercent = v);
        Turned("GapDepth As Long", 150, c => Settings.TryGetValue(c.Root, out var kept) && kept.TryGetValue("GapDepth", out var gap) ? gap.ToInt32() : c.Groups.FirstOrDefault()?.GapDepth ?? 150, (c, v) =>
        {
            // Round charts take none, whatever the number is, and of surfaces it is kept beside the file (measured).
            if (ChartGroupObject.TypeOf(c.Kind) == -4102)
                return;
            if (v is < 0 or > 500)
                throw ExcelErrors.CannotSet("GapDepth", "Chart");
            if (ChartGroupObject.TypeOf(c.Kind) == -4103)
                Settings.GetOrCreateValue(c.Root)["GapDepth"] = v;
            else
                c.Groups[0].GapDepth = v;
        });
        t.Property("RightAngleAxes", o => o.IsDeep && o.Chart.RightAngleAxes, (o, value) => o.Deep("RightAngleAxes").RightAngleAxes = value.ToBoolean());
        t.Property("AutoScaling As Boolean", o => !o.IsDeep || o.Chart.HeightPercent == null, (o, value) => o.Deep("AutoScaling").HeightPercent = value.ToBoolean() ? null : o.Chart.HeightPercent ?? 100);
        t.Property("BarShape As XlBarShape", o => ChartChoices.Shapes.Of(o.IsDeep && o.Chart.Series is [var first, ..] ? new SeriesObject(o, first).Body : ColumnShape.Box), (o, value) =>
        {
            var shape = AxisObject.Known(ChartChoices.Shapes, value);
            foreach (var series in o.Deep("BarShape").Series)
                new SeriesObject(o, series).Body = shape;
        });
        t.Kept("WallsAndGridlines2D As Boolean", false);

        // All at once.
        t.Method("SetElement(Element As MsoChartElementType)", (o, a) => ChartElements.Set(o, a[0].ToInt32()));
        t.Method("ApplyLayout(Layout As Long, [ChartType])", (o, a) => ChartElements.Lay(o, a[0].ToInt32()));
        t.Property("ChartStyle", o => o.Remembered.TryGetValue("ChartStyle", out var kept) ? kept : o.Chart.StyleNumber, (o, value) => Styled(o.Chart, value.ToInt32() is var number && number is >= 1 and <= 48 or >= 201 and <= 500 ? number : throw ExcelErrors.Invalid()));
        t.Property("ChartColor", o => o.Chart.ColorNumber, (o, value) => o.Chart.ColorScheme = value.ToInt32() is >= 1 and <= 26 and var number ? number : throw ExcelErrors.Invalid());
        t.Method("ClearToMatchStyle", o => o.Chart.ResetLooks());
        t.Method("ClearToMatchColorStyle", o => o.Chart.ResetColors());
        SeriesObject.DescribeLabels(t, o => o.Chart.Kind, _ => null, (o, labels) =>
        {
            foreach (var series in o.Chart.Series)
            {
                series.Labels = labels;
                // Lines lead from the labels to their slices, which those of a single series do not get (measured).
                if (labels != null && SeriesObject.HasShares(series.Kind))
                    series.LeaderLines = true;
            }
        }, whole: true);
        DescribeTemplates(t);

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
        t.Method("ChartObjects([Index]) As Object", (_, a) => a.Has(0) ? throw ExcelErrors.NoSuchMember() : throw ExcelErrors.NotDone("charts inside a chart"));

        // The shapes drawn in it, also under the names of old: it has no controls, and does not even know the name of the buttons (measured). What was copied comes in at its corner (decided so).
        t.Get("Shapes As Shapes", o => new ShapesObject(o.Canvas));
        foreach (var plural in OldObject.Kinds.Select(k => k.Plural).Where(k => k is not ("EditBoxes" or "Buttons")).Append("DrawingObjects"))
        {
            var isDrawn = plural is "Arcs" or "Drawings" or "DrawingObjects" or "GroupObjects" or "Lines" or "Ovals" or "Pictures" or "Rectangles" or "TextBoxes";
            t.Method(plural + "([Index]) As Object", (o, a) => isDrawn ? OldObjects.Of(o.Canvas, plural, a) : throw ExcelErrors.CannotGet(plural, "Chart"));
            t.Hide(plural);
        }
        // A sheet of its own knows buttons, embedded files and links, though none stand there; one on a sheet knows them not (measured).
        t.Method("OLEObjects([Index]) As Object", (o, a) => !o.IsSheet ? throw ExcelErrors.CannotGet("OLEObjects", "Chart") : a.Has(0) ? OleObjects.At(o.Canvas, a[0]) : new OleObjects(o.Canvas));
        t.Method("Buttons([Index]) As Object", (o, a) => !o.IsSheet ? throw ExcelErrors.CannotGet("Buttons", "Chart") : OldObjects.Of(o.Canvas, "Buttons", a));
        t.Hide("Buttons");
        t.Get("Hyperlinks As Hyperlinks", o => new HyperlinksObject(o.Canvas, null));
        t.Method("Paste([Type])", async (o, a) => await o.PasteAsync(a));
        // What is selected stays so, whatever the name says (measured).
        t.Method("Deselect", _ => { });
        t.Method("GetChartElement(x As Long, y As Long, ByRef ElementID As Long, ByRef Arg1 As Long, ByRef Arg2 As Long)", (o, a) =>
        {
            var (element, first, second) = o.ElementAt(a[0].ToInt32(), a[1].ToInt32());
            a.Set(2, element);
            a.Set(3, first);
            a.Set(4, second);
        });
        NewerSettings.DescribeProperties(t);
        t.Refused("CreatePublisher, CopyChartBuild, Scripts, MailEnvelope", "is of times past");
        t.Get("HasHiddenContent As Boolean", _ => false);
        t.Method("DeleteHiddenContent", _ => { });

        // Buttons of charts of pivot tables; what macros say of them for other charts is kept for those that ask again.
        foreach (var (name, button) in new[] { ("ShowReportFilterFieldButtons", ChartFieldButtons.Filters), ("ShowLegendFieldButtons", ChartFieldButtons.Legend), ("ShowAxisFieldButtons", ChartFieldButtons.Axis),
            ("ShowValueFieldButtons", ChartFieldButtons.Values), ("ShowExpandCollapseEntireFieldButtons", ChartFieldButtons.Opening) })
        {
            // The signs that open and close are kept in no file while no button shows, and told as before.
            t.Property(name + " As Boolean", o => o.Chart.PivotTable != null && (button != ChartFieldButtons.Opening || o.Chart.ShowsFieldButtons) ? o.Chart.FieldButtons.HasFlag(button)
                : o.Remembered.TryGetValue(name, out var said) ? said : button != ChartFieldButtons.Opening || o.Chart.PivotTable != null, (o, value) =>
            {
                if (o.Chart.PivotTable == null || button == ChartFieldButtons.Opening)
                    o.Remembered[name] = value.ToBoolean();
                if (o.Chart.PivotTable != null)
                    o.Chart.FieldButtons = value.ToBoolean() ? o.Chart.FieldButtons | button : o.Chart.FieldButtons & ~button;
            });
        }
        foreach (var name in new[] { "ShowAllFieldButtons", "HasPivotFields" })
        {
            t.Property(name + " As Boolean", o => o.Chart.PivotTable != null ? o.Chart.ShowsFieldButtons : o.Remembered.TryGetValue(name, out var said) ? said : name == "HasPivotFields" && !o.WasOfTable && o.Book.PivotTables.Count > 0, (o, value) =>
            {
                if (o.Chart.PivotTable == null)
                {
                    o.Remembered[name] = value.ToBoolean();
                    return;
                }
                o.Chart.ShowsFieldButtons = value.ToBoolean();
                if (value.ToBoolean() && o.Remembered.TryGetValue("ShowExpandCollapseEntireFieldButtons", out var signs) && !signs)
                    o.Chart.FieldButtons &= ~ChartFieldButtons.Opening;
            });
        }
        foreach (var name in new[] { "ProtectData", "ProtectFormatting", "ProtectGoalSeek", "ProtectSelection", "SizeWithWindow", "ShowWindow", "Dummy24", "Dummy25" })
            t.Kept(name + " As Boolean", false);
        t.Property("ShowDataLabelsOverMaximum As Boolean", o => o.Chart.LabelsBeyond, (o, value) => o.Chart.LabelsBeyond = value.ToBoolean());
        t.Kept("DisplayValueNotAvailableAsBlank As Boolean", true);
        t.Get("PivotLayout As PivotLayout", o => o.PivotLayoutOf());

        void Wall(string name, string type, Func<Chart, IReadOnlyList<ChartWall>> walls) => t.Get($"{name} As {type}", o => new ChartWallObject(o, type, name, walls));

        // A flat chart tells how it would stand (measured).
        void Turned(string signature, int flat, Func<Chart, int> read, Action<Chart, int> write)
        {
            var name = signature.Split(' ')[0];
            t.Property(signature, o => o.IsDeep ? read(o.Chart) : flat, (o, value) => write(o.Deep(name), (int)Math.Round(value.ToDouble())));
        }
    }

    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<System.Xml.Linq.XElement, Dictionary<string, VbaValue>> Settings = [];

    /// <summary>What was set of the chart that its file has no place for.</summary>
    Dictionary<string, VbaValue> Remembered => Settings.GetOrCreateValue(Chart.Root);

    /// <summary>Gives a chart a style by its number. A number that says nothing of looks, or one of 2007 for a chart of a newer kind, is kept beside the chart alone.</summary>
    internal static void Styled(Chart chart, int number)
    {
        if (chart.Extended ? LookTable.Has(number) : number <= 48 || LookTable.Has(number))
        {
            chart.Style = number;
            Settings.GetOrCreateValue(chart.Root).Remove("ChartStyle");
        }
        else
            Settings.GetOrCreateValue(chart.Root)["ChartStyle"] = number;
    }

    /// <summary>Whether the chart is one in three dimensions.</summary>
    internal bool IsDeep => Chart.Root.Descendants(Charts.ChartXml.C + "view3D").Any();

    Chart Deep(string member) => IsDeep ? Chart : throw ExcelErrors.CannotGet(member, "Chart");

    /// <summary>
    /// Has the chart show other cells. Where nothing says whether their rows or their columns are the series, the shape tells it of cells whose first is empty, between names above and beside the values; of others it
    /// stays as it was, where the series tell that (measured: B2:D3 are three series after a chart by columns).
    /// </summary>
    void Show(RangeObject cells, bool? byRows)
    {
        var data = ChartReferences.Of(cells);
        var table = Pivot.PivotCharts.At(Sheet, data);
        // A chart of a pivot table takes no other cells, and one of a kind that shows no pivot table none of those (measured).
        if (table == null && Chart.OfTable || table != null && !Pivot.ModelCharts.Shows(Chart.Kind))
            throw DrawingErrors.Failed();
        Chart.SetData(data, byRows ?? (table != null || cells.Sheet[cells.Areas[0].Row, cells.Areas[0].Column].Kind == ValueKind.Empty ? null : Lie));
    }

    /// <summary>Whether the chart keeps what it showed of a pivot table that is gone.</summary>
    bool WasOfTable => Chart.Root.Descendants(Charts.ChartXml.C + "ser").FirstOrDefault()?.Element(Charts.ChartXml.C + "cat")?.Element(Charts.ChartXml.C + "strLit") != null;

    /// <summary>PlotBy of SetSourceData: by rows, by columns, or what the shape of the cells says.</summary>
    static bool? ByRows(VbaArguments a, int argument) => !a.Has(argument) ? null : a[argument].ToInt32() switch { 1 => true, 2 => false, _ => null };

    void Become(VbaValue number, string member)
    {
        var (kind, shape) = ChartChoices.KindOf(number) ?? throw (member == "ChartType" ? DrawingErrors.Failed() : ExcelErrors.MethodFailed(member, "Chart"));
        if (Chart.PivotTable != null && !Pivot.ModelCharts.Shows(kind))
            throw Charts.ExtendedMarkup.Is(kind) ? ExcelErrors.Invalid() : DrawingErrors.Failed();
        try
        {
            Chart.Kind = kind;
        }
        catch (Exception e) when (e is InvalidOperationException or ArgumentException && Charts.ChartMarkup.IsStock(kind))
        {
            // Prices need as many series as they have parts, no more and no less.
            throw DrawingErrors.Unpriced(kind);
        }
        if (shape is not { } body)
            return;
        foreach (var series in Chart.Series)
            series.Shape = body;
    }

    /// <summary>Whether the values of the first series lie in one row of the sheet; null where they do not tell, as a single cell.</summary>
    bool? Lie => Chart.Series is [{ Values: { } values }, ..] && AreaOf(values) is { } area && (area.Rows == 1) != (area.Columns == 1) ? area.Rows == 1 : null;

    /// <summary>Whether the series lie in rows of the sheet. Those of one cell each stand beneath one another then, and a chart without series says so, too (measured).</summary>
    bool IsByRows => Lie ?? Chart.Series switch
    {
        [{ Values: { } first }, { Values: { } second }, ..] => AreaOf(first)?.Row != AreaOf(second)?.Row,
        [{ Values: null }, ..] => false,
        _ => true,
    };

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
    async ValueTask WizardAsync(VbaArguments a)
    {
        var chart = Chart;
        // A chart of a pivot table goes on showing it, and says nothing of other cells here (measured).
        if (a.Has(0) && !chart.OfTable)
            Show(a.Range(0), ByRows(a, 3));
        if (a.Has(1))
        {
            if (ChartGalleries.Has(a[1].ToInt32()))
            {
                isInStep = true;
                try
                {
                    await ChartGalleries.FormatAsync(this, a[1].ToInt32(), a.Whole(2, 1));
                }
                finally
                {
                    isInStep = false;
                }
            }
            else
                chart.Kind = ChartChoices.KindOf(a[1])?.Kind ?? throw ExcelErrors.MethodFailed("ChartWizard", "Chart");
        }
        if (a.Has(6))
            chart.Legend = a[6].ToBoolean() ? chart.Legend ?? LegendPosition.Right : null;
        // An empty text is as good as none: the title stays (measured).
        if (a.Has(7) && a[7].ToText() is { Length: > 0 } title)
            chart.Title = title;
        if (a.Has(8) && a[8].ToText() is { Length: > 0 } across && chart.CategoryAxis is { } categories)
            categories.Title = across;
        if (a.Has(9) && a[9].ToText() is { Length: > 0 } upward && chart.ValueAxis is { } values)
            values.Title = upward;
        if (a.Has(10) && a[10].ToText() is { Length: > 0 } extra && (chart.SeriesAxis ?? chart.SecondValueAxis) is { } third)
            third.Title = extra;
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
                throw ExcelErrors.Mismatch();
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
