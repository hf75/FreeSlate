using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Make;

/// <summary>
/// The scripts about what charts keep of their cells and what they have beside their series: the lines between columns, tables,
/// walls, labels of cells, fills, sheets of their own. The words begin with chart-, those for the cells beneath a chart stand alone.
/// </summary>
sealed class ChartWords : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    static int Whole(string text) => int.Parse(text, Invariant);

    /// <summary>The names of patterns a file has, with the numbers a program knows them by (msoPattern…).</summary>
    static readonly Dictionary<string, int> Patterns = new()
    {
        ["pct5"] = 1, ["pct20"] = 3, ["pct50"] = 7, ["dkHorz"] = 13, ["dkVert"] = 14, ["dkUpDiag"] = 16, ["smCheck"] = 17, ["trellis"] = 18, ["ltHorz"] = 19, ["ltUpDiag"] = 22, ["smGrid"] = 23, ["wdUpDiag"] = 26, ["lgGrid"] = 34, ["horzBrick"] = 35,
        ["lgCheck"] = 36, ["zigZag"] = 38, ["plaid"] = 42, ["weave"] = 44, ["wave"] = 48,
    };

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "calculate":
                app.Calculate();
                return true;
            case "clear":
                sheet.Range[line[0]].ClearContents();
                return true;
        }
        if (!line.Op.StartsWith("chart-", StringComparison.Ordinal))
            return false;
        dynamic chart = line.Get("on") is { } own ? book.Charts[own] : sheet.ChartObjects(Whole(line.Get("chart") ?? "1")).Chart;
        dynamic Series(int word = 0) => chart.FullSeriesCollection(Whole(line[word]));
        dynamic Group() => chart.ChartGroups(Whole(line[0]));
        switch (line.Op)
        {
            // chart-table 1 h=0 v=1 outline=0 keys=0
            case "chart-table":
                chart.HasDataTable = line[0] == "1";
                if (line[0] == "1")
                {
                    dynamic table = chart.DataTable;
                    if (line.Flag("h") is { } h)
                        table.HasBorderHorizontal = h;
                    if (line.Flag("v") is { } v)
                        table.HasBorderVertical = v;
                    if (line.Flag("outline") is { } outline)
                        table.HasBorderOutline = outline;
                    if (line.Flag("keys") is { } keys)
                        table.ShowLegendKey = keys;
                }
                return true;
            // chart-lines 1 updown=1 up=#00FF00 down=#FF0000 between=100 highlow=1 drop=1 series=1 color=#0000FF width=2
            case "chart-lines":
                {
                    dynamic group = Group();
                    if (line.Flag("updown") is { } bars)
                        group.HasUpDownBars = bars;
                    if (line.Get("up") is { } up)
                        DrawingsExcel.Fill(group.UpBars.Format.Fill, up);
                    if (line.Get("down") is { } down)
                        DrawingsExcel.Fill(group.DownBars.Format.Fill, down);
                    if (line.Number_("between") is { } between)
                        group.GapWidth = (int)between;
                    foreach (var (key, has, its) in new[] { ("highlow", "HasHiLoLines", "HiLoLines"), ("drop", "HasDropLines", "DropLines"), ("series", "HasSeriesLines", "SeriesLines") })
                    {
                        if (line.Flag(key) is not { } shown)
                            continue;
                        ExcelSession.Set((object)group, has, shown);
                        if (shown && (line.Has("color") || line.Has("width")))
                            DrawingsExcel.Line(((dynamic)ExcelSession.Get((object)group, its)!).Format.Line, line.Get("color"), line.Number_("width"));
                    }
                    return true;
                }
            // chart-split 1 position|value|percent|custom 2 second=50 gap=40 points=1,3
            case "chart-split":
                {
                    dynamic group = Group();
                    if (line.Words.Count > 1)
                        group.SplitType = line[1] switch { "position" => 1, "value" => 2, "percent" => 3, _ => 4 };
                    if (line.Words.Count > 2)
                        group.SplitValue = double.Parse(line[2], Invariant);
                    if (line.Number_("second") is { } second)
                        group.SecondPlotSize = (int)second;
                    if (line.Number_("gap") is { } gap)
                        group.GapWidth = (int)gap;
                    foreach (var point in line.Get("points")?.Split(',') ?? [])
                        chart.FullSeriesCollection(1).Points(Whole(point)).SecondaryPlot = true;
                    return true;
                }
            case "chart-bubbles":
                {
                    dynamic group = Group();
                    if (line.Get("by") is { } by)
                        group.SizeRepresents = by == "width" ? 2 : 1;
                    if (line.Flag("negative") is { } negative)
                        group.ShowNegativeBubbles = negative;
                    if (line.Number_("scale") is { } scale)
                        group.BubbleScale = (int)scale;
                    return true;
                }
            // chart-view elevation=30 around=40 right=0 perspective=45 depth=200 height=60 between=100
            case "chart-view":
                if (line.Flag("right") is { } right)
                    chart.RightAngleAxes = right;
                if (line.Number_("elevation") is { } elevation)
                    chart.Elevation = (int)elevation;
                if (line.Number_("around") is { } around)
                    chart.Rotation = (int)around;
                if (line.Number_("perspective") is { } perspective)
                    chart.Perspective = (int)perspective;
                if (line.Number_("depth") is { } depth)
                    chart.DepthPercent = (int)depth;
                if (line.Flag("auto") is { } auto)
                    chart.AutoScaling = auto;
                if (line.Number_("height") is { } height)
                    chart.HeightPercent = (int)height;
                if (line.Number_("between") is { } apart)
                    chart.GapDepth = (int)apart;
                return true;
            // chart-wall floor|side|back|walls fill= line= width= thickness=
            case "chart-wall":
                {
                    dynamic wall = line[0] switch { "floor" => chart.Floor, "side" => chart.SideWall, "back" => chart.BackWall, _ => chart.Walls };
                    if (line.Get("fill") is { } fill)
                        DrawingsExcel.Fill(wall.Format.Fill, fill);
                    if (line.Has("line") || line.Has("width"))
                        DrawingsExcel.Line(wall.Format.Line, line.Get("line"), line.Number_("width"));
                    if (line.Number_("thickness") is { } thickness)
                        wall.Thickness = (int)thickness;
                    return true;
                }
            // chart-trend-look 1 1 color= width= dash=dash delete=1 name=
            case "chart-trend-look":
                {
                    dynamic trend = Series().Trendlines(Whole(line[1]));
                    if (line.Flag("delete") == true)
                    {
                        trend.Delete();
                        return true;
                    }
                    DrawingsExcel.Line(trend.Format.Line, line.Get("color"), line.Number_("width"));
                    if (line.Get("dash") is { } dash)
                        trend.Format.Line.DashStyle = Dash(dash);
                    if (line.Get("name") is { } name)
                        trend.Name = name;
                    return true;
                }
            // chart-errors-more 1 x fixed value=0.5 include=plus cap=0 | 1 y own plus=Sheet1!B2:B4 minus=... | 1 y none ; color= width=
            case "chart-errors-more":
                {
                    dynamic series = Series();
                    if (line[2] == "none")
                    {
                        // Both go at once.
                        series.HasErrorBars = false;
                        return true;
                    }
                    var given = new List<(string, object)>
                    {
                        ("Direction", line[1] == "x" ? -4168 : 1), ("Include", line.Get("include") switch { "plus" => 2, "minus" => 3, _ => 1 }), ("Type", line[2] switch { "fixed" => 1, "percent" => 2, "deviation" => -4155, "own" => -4114, _ => 4 }),
                    };
                    object Own(string key) => line.Get(key) is not { } cells ? "={0}" : cells.StartsWith('{') ? "=" + cells : "=" + Rows(cells);
                    if (line[2] == "own")
                    {
                        given.Add(("Amount", Own("plus")));
                        given.Add(("MinusValues", Own("minus")));
                    }
                    else
                        given.Add(("Amount", line.Number_("value") ?? 1));
                    ExcelSession.Call((object)series, "ErrorBar", [.. given]);
                    if (line.Flag("cap") is { } cap)
                        series.ErrorBars.EndStyle = cap ? 1 : 2;
                    if (line.Has("color") || line.Has("width"))
                        DrawingsExcel.Line(series.ErrorBars.Format.Line, line.Get("color"), line.Number_("width"));
                    return true;
                }
            // chart-labels 1 cells=D2:D5 value=0 leaders=1 color=
            case "chart-labels":
                {
                    dynamic series = Series();
                    if (!(bool)series.HasDataLabels)
                        series.HasDataLabels = true;
                    dynamic labels = series.DataLabels();
                    if (line.Get("cells") is { } cells)
                    {
                        if (cells == "none")
                            labels.ShowRange = false;
                        else
                        {
                            labels.Format.TextFrame2.TextRange.InsertChartField(7, "=" + cells);
                            labels.ShowRange = true;
                        }
                    }
                    if (line.Flag("value") is { } value)
                        labels.ShowValue = value;
                    if (line.Flag("leaders") is { } leaders)
                        series.HasLeaderLines = leaders;
                    if (line.Has("color") || line.Has("width"))
                        DrawingsExcel.Line(series.LeaderLines.Format.Line, line.Get("color"), line.Number_("width"));
                    if (line.Get("fill") is { } fill)
                        DrawingsExcel.Fill(labels.Format.Fill, fill);
                    return true;
                }
            // chart-label 1 2 text= position= shown=0 value= category= series= bold= color= fill=
            case "chart-label":
                {
                    dynamic point = Series().Points(Whole(line[1]));
                    if (line.Flag("shown") is { } shown)
                        point.HasDataLabel = shown;
                    if (line.Flag("shown") == false)
                        return true;
                    dynamic label = point.DataLabel;
                    if (line.Get("text") is { } text)
                        label.Text = text.Replace('\n', '\r');
                    if (line.Get("position") is { } position)
                        label.Position = DrawingsExcel.LabelPlaces[position];
                    if (line.Flag("value") is { } value)
                        label.ShowValue = value;
                    if (line.Flag("category") is { } category)
                        label.ShowCategoryName = category;
                    if (line.Flag("series") is { } name)
                        label.ShowSeriesName = name;
                    Letters(() => label.Format.TextFrame2.TextRange.Font, line);
                    if (line.Get("fill") is { } fill)
                        DrawingsExcel.Fill(label.Format.Fill, fill);
                    return true;
                }
            // chart-point 1 2 marker=square size=9 color= line= width= invert=
            case "chart-point":
                {
                    dynamic point = Series().Points(Whole(line[1]));
                    if (line.Get("marker") is { } marker)
                        point.MarkerStyle = DrawingsExcel.Symbols[marker];
                    if (line.Number_("size") is { } size)
                        point.MarkerSize = (int)size;
                    if (line.Get("color") is { } color)
                        DrawingsExcel.Fill(point.Format.Fill, color);
                    if (line.Has("line") || line.Has("width"))
                        DrawingsExcel.Line(point.Format.Line, line.Get("line"), line.Number_("width"));
                    if (line.Number_("explosion") is { } explosion)
                        point.Explosion = (int)explosion;
                    return true;
                }
            case "chart-filter":
                Series().IsFiltered = line[1] == "1";
                return true;
            case "chart-filter-category":
                chart.ChartGroups(1).FullCategoryCollection(Whole(line[0])).IsFiltered = line[1] == "1";
                return true;
            // chart-fill chart|plot|series:1|point:1:2|legend|title pattern= fore= back= | from= to= angle= | picture=1 layout=stack unit=2 | transparency=0.5
            case "chart-fill":
                {
                    var parts = line[0].Split(':');
                    dynamic target = parts[0] switch
                    {
                        "chart" => chart.ChartArea, "plot" => chart.PlotArea, "legend" => chart.Legend, "title" => chart.ChartTitle, "point" => chart.FullSeriesCollection(Whole(parts[1])).Points(Whole(parts[2])),
                        _ => chart.FullSeriesCollection(Whole(parts[1])),
                    };
                    dynamic fill = target.Format.Fill;
                    if (line.Get("pattern") is { } pattern)
                    {
                        fill.Visible = -1;
                        fill.Patterned(Patterns[pattern]);
                        if (line.Get("fore") is { } fore)
                            DrawingsExcel.Color(fill.ForeColor, fore);
                        if (line.Get("back") is { } back)
                            DrawingsExcel.Color(fill.BackColor, back);
                    }
                    if (line.Get("from") is { } from)
                    {
                        fill.Visible = -1;
                        fill.TwoColorGradient(1, 1);
                        fill.GradientAngle = line.Number_("angle") ?? 0;
                        fill.GradientStops[1].Color.RGB = MakeExcel.Bgr(from);
                        fill.GradientStops[2].Color.RGB = MakeExcel.Bgr(line.Get("to")!);
                    }
                    if (line.Has("picture"))
                    {
                        var file = Path.Combine(Path.GetTempPath(), $"FreeSlate-{Guid.NewGuid():N}.png");
                        File.WriteAllBytes(file, DrawingsExcel.Picture(24, 16, 96));
                        try
                        {
                            fill.UserPicture(file);
                            if (line.Get("layout") is { } layout)
                                target.PictureType = layout switch { "stack" => 2, "scale" => 3, _ => 1 };
                            if (line.Number_("unit") is { } unit)
                                target.PictureUnit2 = unit;
                        }
                        finally
                        {
                            File.Delete(file);
                        }
                    }
                    if (line.Number_("transparency") is { } transparency)
                        fill.Transparency = transparency;
                    return true;
                }
            case "chart-shape":
                Series().BarShape = line[1] switch { "pyramid" => 1, "pyramidToMax" => 2, "cylinder" => 3, "cone" => 4, "coneToMax" => 5, _ => 0 };
                return true;
            // chart-time x type=dates|categories|automatic base=months major=2:months minor=1:days
            case "chart-time":
                {
                    dynamic axis = chart.Axes(line[0] == "x" ? 1 : 2);
                    static int Unit(string name) => name switch { "days" => 0, "months" => 1, _ => 2 };
                    if (line.Get("type") is { } type)
                        axis.CategoryType = type switch { "dates" => 3, "categories" => 2, _ => -4105 };
                    if (line.Get("base") is { } unit)
                    {
                        if (unit == "auto")
                            axis.BaseUnitIsAuto = true;
                        else
                            axis.BaseUnit = Unit(unit);
                    }
                    foreach (var (key, amount, scale) in new[] { ("major", "MajorUnit", "MajorUnitScale"), ("minor", "MinorUnit", "MinorUnitScale") })
                    {
                        if (line.Get(key) is not { } given)
                            continue;
                        var cut = given.IndexOf(':');
                        ExcelSession.Set((object)axis, amount, double.Parse(given[..cut], Invariant));
                        ExcelSession.Set((object)axis, scale, Unit(given[(cut + 1)..]));
                    }
                    return true;
                }
            // chart-ticks x offset=200 align=left levels=0 rotation=45
            case "chart-ticks":
                {
                    dynamic labels = chart.Axes(line[0] == "x" ? 1 : 2).TickLabels;
                    if (line.Number_("offset") is { } offset)
                        labels.Offset = (int)offset;
                    if (line.Get("align") is { } align)
                        labels.Alignment = align switch { "left" => -4131, "right" => -4152, _ => -4108 };
                    if (line.Flag("levels") is { } levels)
                        labels.MultiLevel = levels;
                    if (line.Get("rotation") is { } rotation)
                        labels.Orientation = rotation switch { "stacked" => -4166, "up" => -4171, "down" => -4170, "none" => -4128, _ => Whole(rotation) };
                    return true;
                }
            // chart-letters title|legend|x|y|xtitle|ytitle|table|labels:1|chart|unit font= size= bold= italic= color= rotation=
            case "chart-letters":
                {
                    dynamic Its() => line[0] switch
                    {
                        "title" => chart.ChartTitle, "legend" => chart.Legend, "x" => chart.Axes(1).TickLabels, "y" => chart.Axes(2).TickLabels, "xtitle" => chart.Axes(1).AxisTitle, "ytitle" => chart.Axes(2).AxisTitle, "table" => chart.DataTable,
                        "unit" => chart.Axes(2).DisplayUnitLabel, "chart" => chart.ChartArea, var labels => chart.FullSeriesCollection(Whole(labels[(labels.IndexOf(':') + 1)..])).DataLabels(),
                    };
                    dynamic font = Its().Font;
                    if (line.Get("font") is { } face)
                        font.Name = face;
                    if (line.Number_("size") is { } size)
                        font.Size = size;
                    if (line.Flag("bold") is { } bold)
                        font.Bold = bold;
                    if (line.Flag("italic") is { } italic)
                        font.Italic = italic;
                    if (line.Get("color") is { } color)
                        font.Color = MakeExcel.Bgr(color);
                    if (line.Number_("rotation") is { } rotation)
                        Its().Orientation = (int)rotation;
                    return true;
                }
            // chart-entry 2 0 : takes an entry out of the legend.
            case "chart-entry":
                chart.Legend.LegendEntries(Whole(line[0])).Delete();
                return true;
            case "chart-corners":
                chart.ChartArea.RoundedCorners = line[0] == "1";
                return true;
            // chart-move sheet=Diagramm1 | chart-move to=Sheet2 on=Diagramm1
            case "chart-move":
                if (line.Get("sheet") is { } alone)
                    chart.Location(1, alone);
                else
                    chart.Location(2, line.Get("to"));
                return true;
            // chart-place plot|legend|title left= top= width= height= in points
            case "chart-place":
                {
                    dynamic piece = line[0] switch { "plot" or "inside" => chart.PlotArea, "legend" => chart.Legend, _ => chart.ChartTitle };
                    var inside = line[0] == "inside" ? "Inside" : "";
                    foreach (var (key, name) in new[] { ("left", "Left"), ("top", "Top"), ("width", "Width"), ("height", "Height") })
                    {
                        if (line.Number_(key) is { } at)
                            ExcelSession.Set((object)piece, inside + name, at);
                    }
                    return true;
                }
            // chart-order 2 1 : another series in front
            case "chart-gap-depth":
                chart.ChartGroups(1).GapDepth = Whole(line[0]);
                return true;
            default:
                return false;
        }
    }

    static int Dash(string name) => name switch { "roundDot" => 3, "squareDot" => 2, "dash" => 4, "dashDot" => 5, "longDash" => 7, "longDashDot" => 8, _ => 1 };

    static void Letters(Func<dynamic> font, MakeLine line)
    {
        if (line.Flag("bold") is { } bold)
            font().Bold = bold ? -1 : 0;
        if (line.Number_("size") is { } size)
            font().Size = size;
        if (line.Get("color") is { } color)
            DrawingsExcel.Color(font().Fill.ForeColor, color);
    }

    /// <summary>A range of cells in the notation of rows and columns, which Excel's error bars ask for: Sheet1!B2:B4 as Sheet1!R2C2:R4C2.</summary>
    static string Rows(string cells)
    {
        var cut = cells.LastIndexOf('!') + 1;
        var range = RangeRef.Parse(cells[cut..].Replace("$", "", StringComparison.Ordinal));
        return $"{cells[..cut]}R{range.Row + 1}C{range.Column + 1}:R{range.LastRow + 1}C{range.LastColumn + 1}";
    }

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "calculate":
                book.Recalculate();
                return true;
            case "clear":
                sheet.ClearCells(line[0], CellClear.Contents);
                return true;
            default:
                return false;
        }
    }
}
