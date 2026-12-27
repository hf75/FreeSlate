using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

// The commands of macro sheets for charts. The pieces of a chart are named by texts there: "S2P3", "Axis 1", "Text S1". What today's Excel refuses of the old commands is refused here (measured);
// those it falls over do what they are described to do.
sealed partial class MacroSheetRun
{
    /// <summary>The chart that is active: the sheet in front, or one among its cells of which something is selected.</summary>
    ChartObject? OpenChart => excel.Object.Call("ActiveChart").AsObject as ChartObject;

    ChartObject ActiveChart => OpenChart ?? throw ExcelErrors.Failed("No chart is active.");

    /// <summary>The piece that is selected; the chart's area where nothing else is.</summary>
    ChartPiece ChosenPiece => excel.Selection as ChartPiece ?? new ChartAreaObject(ActiveChart);

    /// <summary>Commands today's Excel has no more for charts: they are #VALUE!, and nothing changes (measured).</summary>
    static readonly HashSet<string> gone = new("DATA.LABEL CHART.TREND SERIES.AXES SERIES.ORDER SERIES.X SERIES.Y INSERT.TITLE FORMAT.TEXT CHART.ADD.DATA INSERTDATATABLE ALIGNMENT FORMAT.MOVE FORMAT.SIZE FORMAT.NUMBER EDIT.DELETE DELETE.FORMAT".Split(' '), StringComparer.Ordinal);

    /// <summary>The kinds FORMAT.MAIN, FORMAT.OVERLAY and FORMAT.CHART mean by their number for the type and that for the view of it.</summary>
    static readonly int[][] views = [[1, 76, 77], [57, 58, 59], [51, 52, 53], [4, 63, 64], [5], [-4169], [78, 79, -4098], [54, 55, 56, -4100], [-4101], [-4102], [-4151, 82], [60, 61, 62], [83, 84, 85, 86], [-4120]];

    /// <summary>A command for charts; null for what is none, or not while a chart is active.</summary>
    async ValueTask<VbaValue?> ChartCommandAsync(string name, Arguments a)
    {
        if (name.StartsWith("GALLERY.", StringComparison.Ordinal) && name != "GALLERY.CUSTOM")
        {
            await ChartGalleries.ChooseAsync(ActiveChart, name["GALLERY.".Length..], await a.Whole(0, 1));
            return true;
        }
        var isChart = OpenChart is { } open;
        // Where nothing of a chart sheet is selected yet, these commands begin with the whole chart (measured).
        if (isChart && excel.SelectedObject == null)
            excel.SelectedObject = new ChartAreaObject(OpenChart!);
        if (isChart && gone.Contains(name))
            throw ExcelErrors.Invalid();
        switch (name)
        {
            // ---- What is selected
            case "SELECT" when isChart:
                return await SelectPieceAsync(a);
            case "SELECT.CHART":
                await excel.SelectPieceAsync(new ChartAreaObject(ActiveChart));
                return true;
            case "SELECT.PLOT.AREA":
                await excel.SelectPieceAsync(new PlotAreaObject(ActiveChart));
                return true;

            // ---- The kind of the chart
            case "COMBINATION":
                if (!await ChartGalleries.CombineAsync(ActiveChart, await a.Whole(0, 1)))
                    throw ExcelErrors.Invalid();
                return true;
            case "CHART.WIZARD":
                return await WizardAsync(a);
            case "PREFERRED":
                {
                    var chart = ActiveChart;
                    if (excel.DefaultChart is { } template)
                        chart.Chart.Apply(template);
                    else
                        chart.Chart.Kind = excel.DefaultChartKind;
                    return true;
                }
            case "SET.PREFERRED":
                if (a.Has(0))
                    await Do(excel.Object, "SetDefaultChart", await a.Text(0));
                else
                    excel.DefaultChart = ActiveChart.Chart.ToTemplate();
                return true;
            case "GALLERY.CUSTOM":
                await Do(ActiveChart, "ApplyCustomType", 22, await a.Text(0));
                return true;
            case "ADD.CHART.AUTOFORMAT":
                await Do(excel.Object, "AddChartAutoFormat", ActiveChart, await a.Text(0), await a.Text(1));
                return true;
            case "DELETE.CHART.AUTOFORMAT":
                await Do(excel.Object, "DeleteChartAutoFormat", await a.Text(0));
                return true;
            case "ADD.OVERLAY":
                await ChartGalleries.OverlayAsync(ActiveChart, 65, true);
                await PutAt(ActiveChart, "HasAxis", true, 1, 2);
                await PutAt(ActiveChart, "HasAxis", false, 2, 2);
                return true;
            case "DELETE.OVERLAY":
                {
                    var chart = ActiveChart;
                    if (chart.Chart.Groups.Count < 2)
                        return true;
                    var kind = Part(chart, "SeriesCollection", 1).Call("ChartType");
                    foreach (var series in chart.Chart.Groups.Skip(1).SelectMany(g => g.Series).Select(s => s.Index + 1).ToList())
                    {
                        await Put(Part(chart, "SeriesCollection", series), "AxisGroup", 1);
                        await Put(Part(chart, "SeriesCollection", series), "ChartType", kind);
                    }
                    return true;
                }
            case "FORMAT.MAIN" or "FORMAT.OVERLAY":
                {
                    // type_num, view, overlap, gap_width, vary, drop, hilo, angle, then gap_depth, chart_depth or series_dist, series_num, up_down, series_line, labels, doughnut_size
                    var chart = ActiveChart;
                    var isMain = name == "FORMAT.MAIN";
                    if (!isMain && chart.Chart.Groups.Count < 2)
                        await ChartGalleries.OverlayAsync(chart, 65, false);
                    if (!isMain && a.Has(9) && await a.Whole(8, 1) == 2)
                    {
                        // series_num: the first series of the overlay.
                        var (from, main, over) = (await a.Whole(9), chart.Chart.Groups[0], chart.Chart.Groups[1]);
                        var (below, above) = (Part(chart, "SeriesCollection", main.Series[0].Index + 1).Call("ChartType"), Part(chart, "SeriesCollection", over.Series[0].Index + 1).Call("ChartType"));
                        for (var i = 1; i <= chart.Chart.Series.Count; i++)
                            await Put(Part(chart, "SeriesCollection", i), "ChartType", i < from ? below : above);
                    }
                    if (a.Has(0))
                        await BecomeAsync(chart, isMain ? 0 : 1, Viewed(await a.Whole(0), await a.Whole(1, 1)));
                    var group = Part(chart, "ChartGroups", isMain ? 1 : 2);
                    await GroupLookAsync(group, a, overlap: 2, gap: 3, vary: 4, drop: 5, hilo: 6, angle: 7, upDown: 10, lines: 11, labels: 12, hole: 13);
                    if (isMain && chart.IsDeep)
                        await PutEach(chart, a, 8, "GapDepth", "DepthPercent");
                    return true;
                }
            case "FORMAT.CHART":
                {
                    // layer_num, view, overlap, angle, gap_width, gap_depth, chart_depth, doughnut_size, axis_num, drop, hilo, up_down, series_line, labels, vary
                    var chart = ActiveChart;
                    var place = await a.Whole(0, 1);
                    if (place < 1 || place > chart.Chart.Groups.Count)
                        throw ExcelErrors.Invalid();
                    if (a.Has(1))
                    {
                        var known = Part(chart, "SeriesCollection", chart.Chart.Groups[place - 1].Series[0].Index + 1).Call("ChartType").ToInt32();
                        var type = Array.FindIndex(views, v => v.Contains(known)) is >= 0 and var at ? at : known switch { 65 or 66 or 67 => 3, 81 => 10, 69 => 4, 70 => 9, 80 => 13, >= 72 and <= 75 => 5, _ => throw ExcelErrors.Invalid() };
                        await BecomeAsync(chart, place - 1, Viewed(type + 1, await a.Whole(1)));
                    }
                    if (a.Has(8))
                        await Put(Part(chart, "ChartGroups", place), "AxisGroup", await a.Whole(8));
                    await GroupLookAsync(Part(chart, "ChartGroups", place), a, overlap: 2, gap: 4, vary: 14, drop: 9, hilo: 10, angle: 3, upDown: 11, lines: 12, labels: 13, hole: 7);
                    if (chart.IsDeep)
                        await PutEach(chart, a, 5, "GapDepth", "DepthPercent");
                    return true;
                }
            case "FORMAT.CHARTTYPE":
                {
                    // apply_to (1 the series selected, 2 a group, 3 the chart), group_num, dimension (2: three), type_num
                    var chart = ActiveChart;
                    var deep = await a.Whole(2, 1) == 2;
                    var kind = await a.Whole(3, 3) switch { 1 => deep ? 78 : 1, 2 => deep ? 60 : 57, 3 => deep ? 54 : 51, 4 => deep ? -4101 : 4, 5 => deep ? -4102 : 5, 6 => deep ? 83 : -4120, 7 => -4151, 8 => -4169, _ => throw ExcelErrors.Invalid() };
                    switch (await a.Whole(0, 3))
                    {
                        case 1:
                            await Put(ChosenPiece is SeriesObject series ? series : throw ExcelErrors.Invalid(), "ChartType", kind);
                            break;
                        case 2:
                            await BecomeAsync(chart, await a.Whole(1, 1) - 1, kind);
                            break;
                        default:
                            await Put(chart, "ChartType", kind);
                            break;
                    }
                    return true;
                }
            case "MAIN.CHART.TYPE":
                await BecomeAsync(ActiveChart, 0, Viewed(await a.Whole(0), 1));
                return true;
            case "MAIN.CHART" or "OVERLAY":
                {
                    // type_num, stack, 100, vary, overlap, drop, hilo, overlap%, cluster, angle
                    var (chart, place) = (ActiveChart, name == "MAIN.CHART" ? 0 : 1);
                    if (place >= chart.Chart.Groups.Count)
                        await ChartGalleries.OverlayAsync(chart, 65, false);
                    await BecomeAsync(chart, place, Viewed(await a.Whole(0), await a.Flag(2) ? 3 : await a.Flag(1) ? 2 : 1));
                    await GroupLookAsync(Part(chart, "ChartGroups", place + 1), a, overlap: 7, gap: 8, vary: 3, drop: 5, hilo: 6, angle: 9, upDown: -1, lines: -1, labels: -1, hole: -1);
                    return true;
                }

            // ---- What stands around the values
            case "LEGEND":
                {
                    var chart = ActiveChart;
                    var shows = a.Has(0) ? await a.Flag(0) : !chart.Call("HasLegend").ToBoolean();
                    var was = excel.Selection is LegendObject;
                    await Put(chart, "HasLegend", shows);
                    if (shows)
                        await excel.SelectPieceAsync(new LegendObject(chart));
                    else if (was)
                        await excel.SelectPieceAsync(new ChartAreaObject(chart));
                    return true;
                }
            case "FORMAT.LEGEND":
                {
                    var legend = ChosenPiece as LegendObject ?? throw ExcelErrors.Invalid();
                    await Put(legend, "Position", await a.Whole(0, 4) switch { 1 => -4107, 2 => 2, 3 => -4160, 4 => -4152, 5 => -4131, _ => throw ExcelErrors.Invalid() });
                    return true;
                }
            case "AXES":
                {
                    // 2-D: of the categories and the values, then those of the second axes; 3-D: categories, series, values.
                    var chart = ActiveChart;
                    (int Type, int Side)[] axes = chart.IsDeep ? [(1, 1), (3, 1), (2, 1)] : [(1, 1), (2, 1), (1, 2), (2, 2)];
                    for (var i = 0; i < axes.Length; i++)
                    {
                        if (a.Has(i) && (axes[i].Side == 1 || chart.Chart.Groups.Any(g => g.OnSecondAxis)))
                            await PutAt(chart, "HasAxis", await a.Flag(i), axes[i].Type, axes[i].Side);
                    }
                    return true;
                }
            case "GRIDLINES":
                {
                    // x_major, x_minor, y_major, y_minor, z_major, z_minor
                    var chart = ActiveChart;
                    int[] types = chart.IsDeep ? [1, 3, 2] : [1, 2];
                    for (var i = 0; i < types.Length; i++)
                    {
                        if (!a.Has(2 * i) && !a.Has(2 * i + 1) || !chart.Call("HasAxis", types[i], 1).ToBoolean())
                            continue;
                        var axis = Part(chart, "Axes", types[i], 1);
                        if (a.Has(2 * i))
                            await Put(axis, "HasMajorGridlines", await a.Flag(2 * i));
                        // Categories with names have none in between (measured).
                        if (a.Has(2 * i + 1) && (types[i] == 2 || types[i] == 1 && Charts.ChartMarkup.IsScatter(chart.Chart.Kind)))
                            await Put(axis, "HasMinorGridlines", await a.Flag(2 * i + 1));
                    }
                    return true;
                }
            case "ATTACH.TEXT":
                return await AttachAsync(a);
            case "VIEW.3D":
                {
                    // elevation, perspective, rotation, axes, height%, autoscale. The perspective counts double, and the height stays as it was (measured).
                    var chart = ActiveChart.IsDeep ? ActiveChart : throw ExcelErrors.Invalid();
                    if (a.Has(0) && await a.Number(0) is < -90 or > 90)
                        throw ExcelErrors.Invalid();
                    await PutEach(chart, a, 0, "Elevation", "", "Rotation", "RightAngleAxes", "", "AutoScaling");
                    if (a.Has(1) && !chart.Chart.RightAngleAxes)
                        await Put(chart, "Perspective", Math.Min(100, 2 * await a.Whole(1)));
                    return true;
                }
            case "OPTIONS.CHART":
                // Nothing of it is seen in today's Excel (measured).
                _ = ActiveChart;
                return true;

            // ---- Series
            case "EDIT.SERIES":
                return await EditSeriesAsync(a);
            case "ERRORBAR.X" or "ERRORBAR.Y":
                {
                    // include (1 both, 2 plus, 3 minus, 4 none), type (1 fixed, 2 percent, 3 deviations, 4 standard error, 5 values of one's own), amount, minus
                    var series = ChosenPiece as SeriesObject ?? throw ExcelErrors.Invalid();
                    if (!a.Has(0))
                        throw ExcelErrors.Invalid();
                    var include = await a.Whole(0);
                    if (include == 4)
                    {
                        if (series.Call("HasErrorBars").ToBoolean())
                            await Put(series, "HasErrorBars", false);
                        return true;
                    }
                    await Do(series, "ErrorBar", name == "ERRORBAR.Y" ? 1 : -4168, include, await a.Whole(1, 1) switch { 2 => 2, 3 => -4155, 4 => 4, 5 => -4114, _ => 1 }, a.Has(2) ? await a.At(2) : VbaValue.Missing, a.Has(3) ? await a.At(3) : VbaValue.Missing);
                    return true;
                }

            // ---- Looks of the piece that is selected
            case "SCALE":
                await ScaleAsync(ChosenPiece as AxisObject ?? throw ExcelErrors.Invalid(), a);
                return true;
            case "PATTERNS" when isChart:
                await PieceLookAsync(ChosenPiece, a);
                return true;
            case "FORMAT.FONT" when isChart:
                {
                    // color, backgd, apply, name_text, size_num, bold, italic, underline: neither the colors nor the line through the letters come to be (measured).
                    var font = Font(ChosenPiece);
                    if (a.Has(3))
                        await Put(font, "Name", await a.Text(3));
                    if (a.Has(4))
                        await Put(font, "Size", await a.Number(4));
                    await PutEach(font, a, 5, "Bold", "Italic");
                    if (a.Has(7))
                        await Put(font, "Underline", await a.Flag(7) ? 2 : -4142);
                    return true;
                }
            case "FONT.PROPERTIES" when isChart:
                // Nothing of it is seen (measured).
                return true;
            case "CLEAR" when isChart:
                return false;
            case "FORMULA" when isChart && !a.Has(1):
                {
                    // A title may show a cell, a series has its formula; texts are refused (measured).
                    var (text, piece) = (await a.Text(0), ChosenPiece);
                    if (piece is SeriesObject && text.StartsWith('=') && text.Contains('('))
                        await Put(piece, "FormulaR1C1", text);
                    else if (piece is ChartWords && text.StartsWith('=') && text.Contains('!') && !text.Contains('"'))
                        await Put(piece, "FormulaR1C1", text);
                    else
                        throw ExcelErrors.Invalid();
                    return true;
                }

            // ---- Where things are
            case "GET.CHART.ITEM":
                return await PlaceOfAsync(a);
            case "COPY.CHART":
                await Do(ActiveChart, "CopyPicture");
                return true;
            case "ADD.ARROW":
                {
                    var chart = ActiveChart;
                    var (width, height) = (chart.Chart.Drawing.Width, chart.Chart.Drawing.Height);
                    await Do(Part(chart, "Shapes"), "AddConnector", 1, width / 3, height / 3, width / 2, height / 2);
                    return true;
                }
            default:
                return null;
        }
    }

    static int Viewed(int type, int view) => type >= 1 && type <= views.Length && view >= 1 && view <= views[type - 1].Length ? views[type - 1][view - 1] : throw ExcelErrors.Invalid();

    static VbaObject Font(VbaObject piece)
    {
        try
        {
            return Part(piece, piece is AxisObject ? "TickLabels" : "Font") is var held && piece is AxisObject ? Part(held, "Font") : held;
        }
        catch (VbaException)
        {
            throw ExcelErrors.Invalid();
        }
    }

    /// <summary>The series of one group get another kind; all of them where the chart has but one.</summary>
    static async ValueTask BecomeAsync(ChartObject chart, int place, int kind)
    {
        var groups = chart.Chart.Groups;
        if (place < 0 || place >= groups.Count)
            throw ExcelErrors.Invalid();
        if (groups.Count == 1)
        {
            await Put(chart, "ChartType", kind);
            return;
        }
        foreach (var series in groups[place].Series.Select(s => s.Index + 1).ToList())
            await Put(Part(chart, "SeriesCollection", series), "ChartType", kind);
    }

    /// <summary>What the commands say of a group, by the places of their arguments; what its kind has not is left.</summary>
    static async ValueTask GroupLookAsync(VbaObject group, Arguments a, int overlap, int gap, int vary, int drop, int hilo, int angle, int upDown, int lines, int labels, int hole)
    {
        foreach (var (member, place) in new[]
        {
            ("Overlap", overlap), ("GapWidth", gap), ("VaryByCategories", vary), ("HasDropLines", drop), ("HasHiLoLines", hilo), ("FirstSliceAngle", angle), ("HasUpDownBars", upDown), ("HasSeriesLines", lines),
            ("HasRadarAxisLabels", labels), ("DoughnutHoleSize", hole),
        })
        {
            if (place < 0 || !a.Has(place))
                continue;
            var value = await a.Value(place);
            try
            {
                // Bars that lie one over the other have 100 here as there, bars apart a number below 0.
                await Put(group, member, value);
            }
            catch (VbaException)
            {
                // Not every kind has everything the command has arguments for.
            }
        }
    }

    // ---- Pieces by their names

    /// <summary>SELECT(item_text, single_point) in a chart. For a name nothing has, the chart's area is selected, and the command is an error (measured).</summary>
    async ValueTask<VbaValue?> SelectPieceAsync(Arguments a)
    {
        var chart = ActiveChart;
        if (!a.Has(0))
            return true;
        var what = await a.At(0);
        if (!what.IsText)
            return chart.IsSheet ? throw ExcelErrors.Invalid() : null;
        var text = what.ToText();
        if (Piece(chart, text, await a.Flag(1)) is { } piece)
        {
            await excel.SelectPieceAsync(piece);
            return true;
        }
        // From a chart among cells one goes on to other objects and to cells.
        if (!chart.IsSheet && text.Length > 0 && (CellsIn(text) != null || chart.Sheet.Drawings.Any(d => ShapeNames.Told(d).Equals(text, StringComparison.OrdinalIgnoreCase))))
            return null;
        await excel.SelectPieceAsync(Bare(text).StartsWith("legend", StringComparison.Ordinal) && Piece(chart, "Legend", false) is { } legend ? legend : new ChartAreaObject(chart));
        throw ExcelErrors.Invalid();
    }

    static string Bare(string text) => text.Replace(" ", "", StringComparison.Ordinal).ToLowerInvariant();

    /// <summary>A piece of a chart by its name; null where the chart has none of that name. Neither case nor blanks matter (measured).</summary>
    static ChartPiece? Piece(ChartObject chart, string text, bool isSingle)
    {
        var name = Bare(text);
        // The numbers in the name, one after the other: "s2p3".
        var letters = new string([.. name.Where(c => !char.IsAsciiDigit(c))]);
        var numbers = new List<int>();
        for (var i = 0; i < name.Length; i++)
        {
            if (!char.IsAsciiDigit(name[i]))
                continue;
            var from = i;
            while (i + 1 < name.Length && char.IsAsciiDigit(name[i + 1]))
                i++;
            if (!int.TryParse(name.AsSpan(from, i + 1 - from), NumberStyles.None, CultureInfo.InvariantCulture, out var number))
                return null;
            numbers.Add(number);
        }
        var first = numbers.Count > 0 ? numbers[0] : 0;
        var deep = chart.IsDeep;
        (int Type, int Side) AxisOf(int number) => number switch { 1 => (2, 1), 2 => (1, 1), 3 => deep ? (3, 1) : (2, 2), 4 => (1, 2), _ => (0, 0) };
        VbaObject? Axis(int number) => AxisOf(number) is (> 0, _) and var (type, side) && chart.Call("HasAxis", type, side).ToBoolean() ? Part(chart, "Axes", type, side) : null;
        VbaObject Series() => Part(chart, "SeriesCollection", first);
        VbaObject? Of(VbaObject? owner, string has, string member) => owner != null && owner.Call(has).ToBoolean() ? owner.Call(member).AsObject : null;
        VbaObject? Group(string has, string member) => first >= 1 && first <= chart.Chart.Groups.Count ? Of(Part(chart, "ChartGroups", first), has, member) : null;
        try
        {
            return (letters switch
            {
                "chart" or "corners" => new ChartAreaObject(chart),
                "plot" => new PlotAreaObject(chart),
                "walls" => deep ? Part(chart, "Walls") : new PlotAreaObject(chart),
                "floor" => Part(chart, "Floor"),
                "legend" => Of(chart, "HasLegend", "Legend"),
                "title" => Of(chart, "HasTitle", "ChartTitle"),
                "axis" => Axis(first),
                "textaxis" or "dispunitlabel" => Of(Axis(first), "HasTitle", "AxisTitle"),
                "gridline" => first is >= 1 and <= 6 ? Of(Axis(first switch { 1 or 2 => 1, 3 or 4 => 2, _ => 3 }), first % 2 == 1 ? "HasMajorGridlines" : "HasMinorGridlines", first % 2 == 1 ? "MajorGridlines" : "MinorGridlines") : null,
                "dropline" => Group("HasDropLines", "DropLines"),
                "hiloline" => Group("HasHiLoLines", "HiLoLines"),
                "seriesline" => Group("HasSeriesLines", "SeriesLines"),
                "upbar" => Group("HasUpDownBars", "UpBars"),
                "downbar" => Group("HasUpDownBars", "DownBars"),
                "s" => Series(),
                "sp" => isSingle ? Part(Series(), "Points", numbers[1]) : Part(Series(), "Points", numbers[1]) != null ? Series() : null,
                "st" => Part(Series(), "Trendlines", numbers[1]),
                "texts" => Of(Series(), "HasDataLabels", "DataLabels"),
                "textsp" => Of(Part(Series(), "Points", numbers[1]), "HasDataLabel", "DataLabel") is var label && isSingle || label == null ? label : Of(Series(), "HasDataLabels", "DataLabels") ?? label,
                _ => null,
            }) as ChartPiece;
        }
        catch (Exception e) when (e is VbaException or ArgumentException or InvalidOperationException)
        {
            return null;
        }
    }

    /// <summary>What a piece is called there, as SELECTION() gives it (measured, titles of axes with their odd name).</summary>
    static VbaValue Called(ChartPiece piece)
    {
        var (_, first, second) = piece.Picked ?? default;
        var axis = (second, first) switch { (2, 1) => 1, (1, 1) => 2, (3, _) => 3, (2, _) => 3, _ => 4 };
        return piece.Type.Name switch
        {
            "PlotArea" or "Walls" => "Plot",
            "Floor" => "Floor",
            "Legend" => "Legend",
            "ChartTitle" => "Title",
            "Axis" or "TickLabels" => $"Axis {axis}",
            "AxisTitle" => $"DispUnitLabel {axis}",
            "Gridlines" => $"Gridline {(second == 2 ? 1 : second == 1 ? 3 : 5) + (piece is ChartLineObject { IsMinor: true } ? 1 : 0)}",
            "DropLines" => $"Dropline {first}",
            "HiLoLines" => $"HiLoline {first}",
            "SeriesLines" => $"Seriesline {first}",
            "UpBars" => $"UpBar{first}",
            "DownBars" => $"DownBar{first}",
            "Series" => $"S{first}",
            "Point" => $"S{first}P{second}",
            "DataLabels" => $"Text S{first}",
            "DataLabel" => $"Text S{first}P{second}",
            "Trendline" => $"S{first}T{second}",
            "ErrorBars" => $"S{first}E1",
            _ => "Chart",
        };
    }

    /// <summary>GET.CHART.ITEM(x_y_index, point_index, item_text): where a point of a piece is, in points from the left edge of the chart (1) or up from its lower one (2).</summary>
    async ValueTask<VbaValue> PlaceOfAsync(Arguments a)
    {
        var chart = ActiveChart;
        var piece = a.Has(2) ? Piece(chart, await a.Text(2), true) ?? throw ExcelErrors.Invalid() : excel.Selection as ChartPiece ?? throw ExcelErrors.Invalid();
        if (!a.Has(1) && !a.Has(2) && piece is ChartAreaObject)
            throw ExcelErrors.Invalid();
        var (left, top, width, height) = (piece.Call("Left").ToDouble(), piece.Call("Top").ToDouble(), piece.Call("Width").ToDouble(), piece.Call("Height").ToDouble());
        // From the upper left corner around, a point in the middle of each side between the corners.
        var (x, y) = await a.Whole(1, 1) switch { 1 => (0.0, 0.0), 2 => (0.5, 0.0), 3 => (1.0, 0.0), 4 => (1.0, 0.5), 5 => (1.0, 1.0), 6 => (0.5, 1.0), 7 => (0.0, 1.0), 8 => (0.0, 0.5), _ => throw ExcelErrors.Invalid() };
        return VbaValue.Double(await a.Whole(0) switch { 1 => left + x * width, 2 => new ChartAreaObject(chart).Call("Height").ToDouble() - top - y * height, _ => throw ExcelErrors.Invalid() });
    }

    // ---- Texts, data and looks

    /// <summary>ATTACH.TEXT(attach_to_num, series_num, point_num): a title of the chart, of an axis, or the label of a point, which is selected then.</summary>
    async ValueTask<VbaValue> AttachAsync(Arguments a)
    {
        var chart = ActiveChart;
        var (number, deep) = (await a.Whole(0, 1), chart.IsDeep);
        if (number == 1)
        {
            if (!chart.Call("HasTitle").ToBoolean())
                await Put(chart, "HasTitle", true);
            await excel.SelectPieceAsync(new ChartTitleObject(chart));
            return true;
        }
        if (number == (deep ? 5 : 4))
        {
            if (!a.Has(1) || await a.Whole(1) is var series && (series < 1 || series > chart.Chart.Series.Count))
                throw ExcelErrors.Invalid();
            var point = (PointObject)Part(Part(chart, "SeriesCollection", series), "Points", await a.Whole(2, 1));
            if (!point.Call("HasDataLabel").ToBoolean())
            {
                // The series has labels then, of which the others are gone (measured).
                var all = point.Parent;
                if (all is SeriesObject owner && !owner.Call("HasDataLabels").ToBoolean())
                {
                    await Put(owner, "HasDataLabels", true);
                    var count = Part(owner, "Points").Call("Count").ToInt32();
                    for (var i = 1; i <= count; i++)
                    {
                        if (i != await a.Whole(2, 1))
                            await Put(Part(owner, "Points", i), "HasDataLabel", false);
                    }
                }
                else
                    await Put(point, "HasDataLabel", true);
            }
            await excel.SelectPieceAsync((ChartPiece)Part(point, "DataLabel"));
            return true;
        }
        var (type, side) = (number, deep) switch { (2, _) => (2, 1), (3, false) => (1, 1), (3, true) => (3, 1), (4, true) => (1, 1), (5, false) => (2, 2), (6, false) => (1, 2), _ => throw ExcelErrors.Invalid() };
        if (!chart.Call("HasAxis", type, side).ToBoolean())
            throw ExcelErrors.Invalid();
        var axis = Part(chart, "Axes", type, side);
        if (!axis.Call("HasTitle").ToBoolean())
            await Put(axis, "HasTitle", true);
        await excel.SelectPieceAsync((ChartPiece)Part(axis, "AxisTitle"));
        return true;
    }

    /// <summary>EDIT.SERIES(series_num, name_ref, x_ref, y_ref, z_ref, plot_order): parts of a series, or of a new one where no number is given or 0 (measured).</summary>
    async ValueTask<VbaValue> EditSeriesAsync(Arguments a)
    {
        var chart = ActiveChart;
        if (a.Count == 0)
            return true;
        var number = await a.Whole(0);
        if (number < 0 || number > chart.Chart.Series.Count)
            throw ExcelErrors.Invalid();
        var series = number == 0 ? (await Do(Part(chart, "SeriesCollection"), "NewSeries")).AsObject! : Part(chart, "SeriesCollection", number);
        if (a.Has(1))
        {
            var called = await a.At(1);
            await Put(series, "Name", called.AsObject is RangeObject cells ? "=" + Addressed(cells) : called.ToText());
        }
        if (a.Has(2))
            await Put(series, "XValues", await a.At(2));
        if (a.Has(3))
            await Put(series, "Values", await a.At(3));
        if (a.Has(4))
            await Put(series, "BubbleSizes", (await a.At(4)).AsObject is RangeObject sizes ? "=" + Addressed(sizes) : await a.At(4));
        if (a.Has(5))
            await Put(series, "PlotOrder", await a.Whole(5));
        return true;
    }

    string Addressed(RangeObject cells) => cells.Sheet.Workbook.Culture.SheetName(cells.Sheet.Name) + "!" + cells.Sheet.Address(cells.Area, true, true, ReferenceStyle.A1, culture: Letters);

    /// <summary>CHART.WIZARD(long, ref, gallery_num, type_num, plot_by, categories, ser_titles, legend, title, x_title, y_title, z_title), what ChartWizard does by other numbers.</summary>
    async ValueTask<VbaValue> WizardAsync(Arguments a)
    {
        var chart = ActiveChart;
        VbaValue source = a.Has(1) ? await a.At(1) : VbaValue.Missing, type = a.Has(2) ? ChartGalleries.TypeOf(await a.Whole(2)) : VbaValue.Missing;
        // Titles and categories: 1 says the first row or column holds them, 2 that it does not.
        VbaValue First(int given) => given == 2 ? 0 : 1;
        await Do(chart, "ChartWizard", source, type, a.Has(3) ? await a.Whole(3) : VbaValue.Missing, a.Has(4) ? await a.Whole(4) : VbaValue.Missing, a.Has(5) ? First(await a.Whole(5)) : VbaValue.Missing,
            a.Has(6) ? First(await a.Whole(6)) : VbaValue.Missing, a.Has(7) ? await a.Whole(7) != 2 : VbaValue.Missing, a.Has(8) ? await a.Text(8) : VbaValue.Missing, a.Has(9) ? await a.Text(9) : VbaValue.Missing,
            a.Has(10) ? await a.Text(10) : VbaValue.Missing, a.Has(11) ? await a.Text(11) : VbaValue.Missing);
        return true;
    }

    /// <summary>SCALE: for an axis of values min, max, major, minor, cross, logarithmic, reverse, max; for one of categories cross, labels, marks, between, max, reverse, and other orders in three dimensions.</summary>
    static async ValueTask ScaleAsync(AxisObject axis, Arguments a)
    {
        var (type, deep) = (axis.Call("Type").ToInt32(), axis.Holder.IsDeep);
        if (type == 2 || type == 1 && Charts.ChartMarkup.IsScatter(axis.Chart.Kind))
        {
            string[] scale = ["MinimumScale", "MaximumScale", "MajorUnit", "MinorUnit"];
            for (var i = 0; i < scale.Length; i++)
            {
                if (!a.Has(i))
                    continue;
                // TRUE leaves it to the chart.
                if ((await a.Value(i)).Kind == VbaKind.Boolean)
                    await Put(axis, scale[i] + "IsAuto", await a.Flag(i));
                else
                    await Put(axis, scale[i], await a.Number(i));
            }
            if (a.Has(4))
                await ((await a.Value(4)).Kind == VbaKind.Boolean ? Put(axis, "Crosses", -4105) : Put(axis, "CrossesAt", await a.Number(4)));
            if (a.Has(5))
                await Put(axis, "ScaleType", await a.Flag(5) ? -4133 : -4132);
            if (a.Has(6))
                await Put(axis, "ReversePlotOrder", await a.Flag(6));
            if (await a.Flag(7))
                await Put(axis, "Crosses", deep ? 4 : 2);
        }
        else if (type == 1 && !deep)
        {
            await PutEach(axis, a, 0, "CrossesAt", "TickLabelSpacing", "TickMarkSpacing", "AxisBetweenCategories", "", "ReversePlotOrder");
            if (await a.Flag(4))
                await Put(axis, "Crosses", 2);
        }
        else
            await PutEach(axis, a, 0, "TickLabelSpacing", "TickMarkSpacing", "ReversePlotOrder", type == 1 ? "AxisBetweenCategories" : "");
    }

    /// <summary>PATTERNS on a piece of a chart: its line, then what else its kind has: marks and labels of an axis, signs of a line of data, shadow and fill of areas.</summary>
    static async ValueTask PieceLookAsync(ChartPiece piece, Arguments a)
    {
        await LineAsync(Part(piece, "Border"), a);
        switch (piece)
        {
            case AxisObject:
                if (a.Has(4))
                    await Put(piece, "MajorTickMark", Mark(await a.Whole(4)));
                if (a.Has(5))
                    await Put(piece, "MinorTickMark", Mark(await a.Whole(5)));
                if (a.Has(6))
                    await Put(piece, "TickLabelPosition", await a.Whole(6) switch { 1 => -4142, 2 => -4134, 3 => -4127, _ => 4 });
                break;
            case ChartLineObject { Type.Name: not ("UpBars" or "DownBars") }:
                break;
            case SeriesObject or PointObject when Lined(piece):
                if (await a.Whole(4) == 2)
                    await Put(piece, "MarkerStyle", -4142);
                else if (a.Has(4) && await a.Whole(4) == 1)
                    await Put(piece, "MarkerStyle", -4105);
                else
                {
                    if (a.Has(5))
                        await Put(piece, "MarkerStyle", await a.Whole(5) switch { 1 => 1, 2 => 2, 3 => 3, 4 => -4168, 5 => 5, 6 => -4118, 7 => -4115, 8 => 8, 9 => 9, _ => throw ExcelErrors.Invalid() });
                    if (a.Has(6))
                        await Put(piece, "MarkerForegroundColorIndex", Color(await a.Whole(6)));
                    if (a.Has(7))
                        await Put(piece, "MarkerBackgroundColorIndex", Color(await a.Whole(7)));
                }
                break;
            default:
                if (a.Has(4) && piece is not (ChartWallObject or PlotAreaObject))
                    await Put(piece, "Shadow", await a.Flag(4));
                await FillAsync(piece, a, 5);
                break;
        }
    }

    static VbaValue Mark(int number) => number switch { 1 => -4142, 2 => 2, 3 => 3, 4 => 4, _ => throw ExcelErrors.Invalid() };

    /// <summary>Whether a series is a line with signs at its points.</summary>
    static bool Lined(ChartPiece piece) => (piece is PointObject ? piece.Parent! : piece).Call("ChartType").ToInt32() is 4 or 63 or 64 or 65 or 66 or 67 or 72 or 73 or 74 or 75 or 81 or 88 or 89 or -4151 or -4169;

    /// <summary>The first four arguments of PATTERNS for lines: automatic, style, color, weight.</summary>
    static async ValueTask LineAsync(VbaObject border, Arguments a)
    {
        var way = a.Has(0) ? await a.Whole(0) : a.Has(1) || a.Has(2) || a.Has(3) ? 0 : -1;
        if (way == 1)
            await Put(border, "LineStyle", -4105);
        else if (way == 2)
            await Put(border, "LineStyle", -4142);
        else if (way == 0)
        {
            if (a.Has(1))
                await Put(border, "LineStyle", await a.Whole(1) switch { 1 => 1, 2 => -4115, 3 => -4118, 4 => 4, 5 => 5, 6 => -4126, 7 => -4125, 8 => -4124, _ => -4142 });
            if (a.Has(3))
                await Put(border, "Weight", await a.Whole(3) switch { 1 => 1, 3 => -4138, 4 => 4, _ => 2 });
            if (a.Has(2))
                await Put(border, "ColorIndex", Color(await a.Whole(2)));
        }
    }

    /// <summary>The arguments of PATTERNS for areas: automatic, pattern, its color, that of the ground. A plain area has the first color (measured).</summary>
    static async ValueTask FillAsync(VbaObject piece, Arguments a, int first)
    {
        var way = a.Has(first) ? await a.Whole(first) : a.Has(first + 1) || a.Has(first + 2) || a.Has(first + 3) ? 0 : -1;
        if (way < 0)
            return;
        var interior = Part(piece, "Interior");
        if (way == 1)
            await Put(interior, "ColorIndex", -4105);
        else if (way == 2)
            await Put(interior, "ColorIndex", -4142);
        else
        {
            var pattern = await a.Whole(first + 1, 1);
            if (pattern <= 1)
            {
                await Put(interior, "Pattern", 1);
                if (a.Has(first + 2))
                    await Put(interior, "ColorIndex", Color(await a.Whole(first + 2)));
                return;
            }
            await Put(interior, "Pattern", PatternOf(pattern));
            if (a.Has(first + 2))
                await Put(interior, "ColorIndex", Color(await a.Whole(first + 2)));
            if (a.Has(first + 3))
                await Put(interior, "PatternColorIndex", Color(await a.Whole(first + 3)));
        }
    }

    /// <summary>The patterns of Excel 4 by their numbers.</summary>
    static int PatternOf(int number) => number switch { 2 => 9, 3 => -4126, 4 => -4124, 5 => -4128, 6 => -4166, 7 => -4121, 8 => -4162, >= 10 and <= 18 => number, _ => 1 };
}
