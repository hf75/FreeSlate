using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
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
            // cells-name Rest "=OFFSET(…)" "=OFFSET(…)": a name with a formula of several arguments, which this Excel takes in the
            // notation of rows and columns alone; the other it reads as its own language's.
            case "cells-name":
                book.Names.Add(line[0], "=1");
                book.Names.Item(line[0]).RefersToR1C1 = line[2];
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
                    if (line.Get("cell") is { } cell)
                        label.Formula = "=" + cell;
                    // A cell's text among others: 6 is a field of a formula.
                    if (line.Get("field") is { } field)
                        label.Format.TextFrame2.TextRange.InsertChartField(6, "=" + field);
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
            // chart-style 205, chart-colors 14: the look and the colors by their numbers; chart-match style|colors takes back what was changed by hand.
            case "chart-style":
                chart.ChartStyle = Whole(line[0]);
                return true;
            case "chart-colors":
                chart.ChartColor = Whole(line[0]);
                return true;
            case "chart-match":
                if (line[0] == "colors")
                    chart.ClearToMatchColorStyle();
                else
                    chart.ClearToMatchStyle();
                return true;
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
                    // Before it was asked for a place, a chart in a hidden window has none.
                    _ = piece.Left;
                    // The size first: Excel refuses a place from which the piece would reach beyond the chart.
                    foreach (var (key, name) in new[] { ("width", "Width"), ("height", "Height"), ("left", "Left"), ("top", "Top") })
                    {
                        if (line.Number_(key) is { } at)
                            ExcelSession.Set((object)piece, inside + name, at);
                    }
                    return true;
                }
            // chart-names categories=none|all|N series=none|all|N: the level of the cells beside the values that names them
            case "chart-names":
                static int Level(string word) => word switch { "all" => -1, "none" => -3, _ => int.Parse(word, CultureInfo.InvariantCulture) };
                if (line.Get("categories") is { } categories)
                    chart.CategoryLabelLevel = Level(categories);
                if (line.Get("series") is { } named)
                    chart.SeriesNameLevel = Level(named);
                return true;
            case "chart-gap-depth":
                chart.GapDepth = Whole(line[0]);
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
        return $"{cells[..cut]}R{range.Row + 1}C{range.Column + 1}" + (range.IsSingleCell ? "" : $":R{range.LastRow + 1}C{range.LastColumn + 1}");
    }

    static double Parse(string text) => double.Parse(text, Invariant);

    static void Fill(ShapeLook look, string color)
    {
        if (color == "none")
            look.Filled = false;
        else
            look.Fill = MakeEngine.Color(color);
    }

    static void Line(ShapeLook look, MakeLine line, string color = "color")
    {
        if (line.Get(color) == "none")
            look.Lined = false;
        else if (line.Get(color) is { } given)
            look.LineColor = MakeEngine.Color(given);
        if (line.Number_("width") is { } wide)
            look.LineWidth = wide;
    }

    static MarkerSymbol Symbol(string name) => Enum.Parse<MarkerSymbol>(name, true);

    static DataLabelPosition Place(string name) => name switch
    {
        "center" => DataLabelPosition.Center, "insideEnd" => DataLabelPosition.InsideEnd, "insideBase" => DataLabelPosition.InsideBase, "outsideEnd" => DataLabelPosition.OutsideEnd,
        "above" => DataLabelPosition.Above, "below" => DataLabelPosition.Below, "left" => DataLabelPosition.Left, "right" => DataLabelPosition.Right, _ => DataLabelPosition.BestFit,
    };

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
            case "cells-name":
                book.Names.Set(line[0], line[1]);
                return true;
        }
        if (!line.Op.StartsWith("chart-", StringComparison.Ordinal))
            return false;
        // A chart alone on its sheet is the first of that.
        var chart = line.Get("on") is { } own ? book.Sheet(own)!.Charts.First() : sheet.Charts.ElementAtOrDefault(Whole(line.Get("chart") ?? "1") - 1) ?? throw new InvalidOperationException("There is no such chart.");
        ChartSeries Series(int word = 0) => chart.AllSeries[Whole(line[word]) - 1];
        ChartGroup Group() => chart.Groups[Whole(line[0]) - 1];
        switch (line.Op)
        {
            case "chart-table":
                {
                    chart.DataTable = line[0] == "1" ? new ChartTable { HorizontalLines = line.Flag("h") ?? true, VerticalLines = line.Flag("v") ?? true, Outline = line.Flag("outline") ?? true, LegendKeys = line.Flag("keys") ?? true } : null;
                    return true;
                }
            case "chart-lines":
                {
                    var group = Group();
                    if (line.Flag("updown") is { } bars)
                        group.UpDownBars = bars;
                    if (line.Get("up") is { } up)
                        Fill(group.UpBarLook, up);
                    if (line.Get("down") is { } down)
                        Fill(group.DownBarLook, down);
                    if (line.Number_("between") is { } between)
                        group.GapWidth = (int)between;
                    if (line.Flag("highlow") is { } high)
                    {
                        group.HighLowLines = high;
                        if (high)
                            Line(group.HighLowLineLook, line);
                    }
                    if (line.Flag("drop") is { } drop)
                    {
                        group.DropLines = drop;
                        if (drop)
                            Line(group.DropLineLook, line);
                    }
                    if (line.Flag("series") is { } joined)
                    {
                        group.SeriesLines = joined;
                        if (joined)
                            Line(group.SeriesLineLook, line);
                    }
                    return true;
                }
            case "chart-split":
                {
                    var group = Group();
                    if (line.Words.Count > 1)
                        group.Split = new PieSplit(line[1] switch { "position" => PieSplitKind.Position, "value" => PieSplitKind.Value, "percent" => PieSplitKind.Percent, _ => PieSplitKind.Chosen }, line.Words.Count > 2 ? Parse(line[2]) : 0);
                    if (line.Number_("second") is { } second)
                        group.SecondPlotSize = (int)second;
                    if (line.Number_("gap") is { } gap)
                        group.GapWidth = (int)gap;
                    foreach (var point in line.Get("points")?.Split(',') ?? [])
                        chart.Series[0].Point(Whole(point) - 1).InSecondPlot = true;
                    return true;
                }
            case "chart-bubbles":
                {
                    var group = Group();
                    if (line.Get("by") is { } by)
                        group.SizesAreWidths = by == "width";
                    if (line.Flag("negative") is { } negative)
                        group.ShowsNegativeBubbles = negative;
                    if (line.Number_("scale") is { } scale)
                        group.BubbleScale = (int)scale;
                    return true;
                }
            case "chart-view":
                if (line.Flag("right") is { } right)
                    chart.RightAngleAxes = right;
                if (line.Number_("elevation") is { } elevation)
                    chart.View = ((int)elevation, chart.View.Around);
                if (line.Number_("around") is { } around)
                    chart.View = (chart.View.Elevation, (int)around);
                if (line.Number_("perspective") is { } perspective)
                    chart.Perspective = (int)perspective;
                if (line.Number_("depth") is { } depth)
                    chart.DepthPercent = (int)depth;
                if (line.Flag("auto") == true)
                    chart.HeightPercent = null;
                if (line.Number_("height") is { } height)
                    chart.HeightPercent = (int)height;
                if (line.Number_("between") is { } apart)
                    chart.Groups[0].GapDepth = (int)apart;
                return true;
            case "chart-gap-depth":
                chart.Groups[0].GapDepth = Whole(line[0]);
                return true;
            case "chart-wall":
                foreach (var wall in line[0] switch { "floor" => new[] { chart.Floor }, "side" => [chart.SideWall], "back" => [chart.BackWall], _ => [chart.SideWall, chart.BackWall] })
                {
                    if (line.Get("fill") is { } fill)
                        Fill(wall.Look, fill);
                    Line(wall.Look, line, "line");
                    if (line.Number_("thickness") is { } thickness)
                        wall.Thickness = (int)thickness;
                }
                return true;
            case "chart-trend-look":
                {
                    var (series, index) = (Series(), Whole(line[1]) - 1);
                    if (line.Flag("delete") == true)
                    {
                        series.DeleteTrendline(index);
                        return true;
                    }
                    Line(series.TrendlineLook(index), line);
                    if (line.Get("dash") is { } dash)
                        series.TrendlineLook(index).LineDash = Enum.Parse<LineDash>(dash, true);
                    if (line.Get("name") is { } name)
                        series.SetTrendline(index, series.Trendlines[index] with { Name = name });
                    return true;
                }
            case "chart-errors-more":
                {
                    var (series, across) = (Series(), line[1] == "x");
                    void Give(ErrorBars? bars)
                    {
                        if (across)
                            series.HorizontalErrorBars = bars;
                        else
                            series.ErrorBars = bars;
                    }
                    if (line[2] == "none")
                    {
                        // Excel takes both away at once.
                        (series.ErrorBars, series.HorizontalErrorBars) = (null, null);
                        return true;
                    }
                    var amount = line[2] switch { "fixed" => ErrorAmount.Fixed, "percent" => ErrorAmount.Percent, "deviation" => ErrorAmount.StandardDeviation, "own" => ErrorAmount.Custom, _ => ErrorAmount.StandardError };
                    Give(new ErrorBars(amount, line.Number_("value") ?? 1)
                    {
                        Plus = line.Get("include") != "minus", Minus = line.Get("include") != "plus", Cap = line.Flag("cap") ?? true,
                        PlusValues = amount == ErrorAmount.Custom ? line.Get("plus") : null, MinusValues = amount == ErrorAmount.Custom ? line.Get("minus") : null,
                    });
                    Line(across ? series.HorizontalErrorBarLook : series.ErrorBarLook, line);
                    return true;
                }
            case "chart-labels":
                {
                    var series = Series();
                    // Excel's labels begin with the values.
                    series.Labels ??= new DataLabels { Value = true };
                    if (line.Get("cells") is { } cells)
                        series.LabelCells = cells == "none" ? null : cells;
                    if (line.Flag("value") is { } value)
                        series.Labels = (series.Labels ?? new DataLabels()) with { Value = value };
                    if (line.Flag("leaders") is { } leaders)
                        series.LeaderLines = leaders;
                    if (line.Has("color") || line.Has("width"))
                        Line(series.LeaderLineLook, line);
                    if (line.Get("fill") is { } fill)
                        Fill(series.LabelLook, fill);
                    return true;
                }
            case "chart-label":
                {
                    var point = Series().Point(Whole(line[1]) - 1);
                    if (line.Flag("shown") == false)
                    {
                        point.Label = null;
                        return true;
                    }
                    if (line.Flag("shown") == true)
                        point.Label ??= new DataLabels { Value = true };
                    if (line.Get("text") is { } text)
                        point.Caption = text;
                    if (line.Get("cell") is { } cell)
                        point.CaptionFormula = cell;
                    if (line.Get("field") is { } field)
                        point.AddField(LabelField.Cell, field);
                    if (line.Has("position") || line.Has("value") || line.Has("category") || line.Has("series"))
                    {
                        // A label asked for alone says only that in the newer kinds, in the others the value, too.
                        var said = point.Label ?? new DataLabels { Value = chart.Kind < ChartKind.Waterfall };
                        point.Label = said with
                        {
                            Position = line.Get("position") is { } position ? Place(position) : said.Position, Value = line.Flag("value") ?? said.Value, Category = line.Flag("category") ?? said.Category, Series = line.Flag("series") ?? said.Series,
                        };
                    }
                    Letters(point.LabelText, line);
                    if (line.Get("fill") is { } fill)
                        Fill(point.LabelLook, fill);
                    return true;
                }
            case "chart-point":
                {
                    var point = Series().Point(Whole(line[1]) - 1);
                    if (line.Get("marker") is { } marker)
                        point.Marker = Symbol(marker);
                    if (line.Number_("size") is { } size)
                        point.MarkerSize = (int)size;
                    if (line.Get("color") is { } color)
                        Fill(point.Look, color);
                    if (line.Has("line") || line.Has("width"))
                        Line(point.Look, line, "line");
                    if (line.Number_("explosion") is { } explosion)
                        point.Explosion = (int)explosion;
                    return true;
                }
            case "chart-style":
                chart.Style = Whole(line[0]);
                return true;
            case "chart-colors":
                chart.ColorScheme = Whole(line[0]);
                return true;
            case "chart-match":
                if (line[0] == "colors")
                    chart.ResetColors();
                else
                    chart.ResetLooks();
                return true;
            case "chart-filter":
                Series().Filtered = line[1] == "1";
                return true;
            case "chart-filter-category":
                chart.FilterCategory(Whole(line[0]) - 1, line[1] == "1");
                return true;
            case "chart-fill":
                {
                    var parts = line[0].Split(':');
                    var look = parts[0] switch
                    {
                        "chart" => chart.Look, "plot" => chart.PlotLook, "legend" => chart.LegendLook, "title" => chart.TitleLook, "point" => chart.AllSeries[Whole(parts[1]) - 1].Point(Whole(parts[2]) - 1).Look, _ => chart.AllSeries[Whole(parts[1]) - 1].Look,
                    };
                    if (line.Get("pattern") is { } pattern)
                        look.Pattern = new PatternFill(PatternNames[pattern], line.Get("fore") is { } fore ? MakeEngine.Color(fore) : null, line.Get("back") is { } back ? MakeEngine.Color(back) : null);
                    if (line.Get("from") is { } from)
                        look.Gradient = new GradientFill { Degree = line.Number_("angle") ?? 0, Stops = [new GradientStop(0, MakeEngine.Color(from)), new GradientStop(1, MakeEngine.Color(line.Get("to")!))] };
                    if (line.Has("picture"))
                        look.SetPicture(DrawingsExcel.Picture(24, 16, 96), line.Get("layout") switch { "stack" => PictureLayout.Stack, "scale" => PictureLayout.StackByUnit, _ => PictureLayout.Stretch }, line.Number_("unit") ?? 1);
                    if (line.Number_("transparency") is { } transparency)
                        look.Transparency = transparency;
                    return true;
                }
            case "chart-shape":
                Series().Shape = Enum.Parse<ColumnShape>(line[1].Replace("ToMax", "ToMaximum", StringComparison.Ordinal), true);
                return true;
            case "chart-time":
                {
                    var axis = (line[0] == "x" ? chart.CategoryAxis : chart.ValueAxis)!;
                    static AxisTimeUnit Unit(string name) => Enum.Parse<AxisTimeUnit>(name, true);
                    if (line.Get("type") is { } type)
                        axis.Kind = Enum.Parse<AxisKind>(type, true);
                    if (line.Get("base") is { } unit)
                        axis.BaseUnit = unit == "auto" ? null : Unit(unit);
                    if (line.Get("major") is { } major)
                        (axis.MajorUnit, axis.MajorTimeUnit) = (Parse(major[..major.IndexOf(':')]), Unit(major[(major.IndexOf(':') + 1)..]));
                    if (line.Get("minor") is { } minor)
                        (axis.MinorUnit, axis.MinorTimeUnit) = (Parse(minor[..minor.IndexOf(':')]), Unit(minor[(minor.IndexOf(':') + 1)..]));
                    return true;
                }
            case "chart-ticks":
                {
                    var axis = (line[0] == "x" ? chart.CategoryAxis : chart.ValueAxis)!;
                    if (line.Number_("offset") is { } offset)
                        axis.LabelOffset = (int)offset;
                    if (line.Get("align") is { } align)
                        axis.LabelAlignment = Enum.Parse<LabelAlignment>(align, true);
                    if (line.Flag("levels") is { } levels)
                        axis.ShowsLevels = levels;
                    if (line.Get("rotation") is { } rotation)
                    {
                        if (rotation == "stacked")
                            axis.Text.Stacked = true;
                        else
                            axis.Text.Rotation = rotation switch { "up" => 90, "down" => -90, "none" => 0, _ => Whole(rotation) };
                    }
                    return true;
                }
            case "chart-letters":
                Letters(line[0] switch
                {
                    "title" => chart.TitleText, "legend" => chart.LegendText, "x" => chart.CategoryAxis!.Text, "y" => chart.ValueAxis!.Text, "xtitle" => chart.CategoryAxis!.TitleText, "ytitle" => chart.ValueAxis!.TitleText, "table" => chart.DataTableText,
                    "unit" => chart.ValueAxis!.DisplayUnitText, "chart" => chart.Text, var labels => chart.AllSeries[Whole(labels[(labels.IndexOf(':') + 1)..]) - 1].LabelText,
                }, line);
                return true;
            case "chart-entry":
                chart.HiddenLegendEntries = [.. chart.HiddenLegendEntries, Whole(line[0]) - 1];
                return true;
            case "chart-corners":
                chart.RoundedCorners = line[0] == "1";
                return true;
            case "chart-move":
                if (line.Get("sheet") is { } alone)
                    chart.MoveToNewSheet(alone);
                else
                    chart.MoveTo(book.Sheet(line.Get("to")!)!);
                return true;
            case "chart-place":
                {
                    // Excel says places in points from a corner four points inside the chart's own.
                    var (wide, high) = (chart.Drawing.Width, chart.Drawing.Height);
                    var place = new ChartPlace(((line.Number_("left") ?? 0) + 4) / wide, ((line.Number_("top") ?? 0) + 4) / high, line.Number_("width") / wide, line.Number_("height") / high) { Inside = line[0] == "inside" };
                    if (line[0] == "legend")
                        chart.LegendPlace = place;
                    else if (line[0] == "title")
                        chart.TitlePlace = place;
                    else
                        chart.PlotPlace = place;
                    return true;
                }
            case "chart-names":
                if (line.Get("categories") is { } categories)
                {
                    if (categories == "none")
                        chart.ShowsCategoryNames = false;
                    else
                        chart.CategoryNameLevel = categories == "all" ? null : Whole(categories);
                }
                if (line.Get("series") is { } named)
                    chart.ShowsSeriesNames = named != "none";
                return true;
            default:
                return false;
        }
    }

    static readonly Dictionary<string, ShapePattern> PatternNames = new()
    {
        ["pct5"] = ShapePattern.Percent5, ["pct20"] = ShapePattern.Percent20, ["pct50"] = ShapePattern.Percent50, ["dkHorz"] = ShapePattern.DarkHorizontal, ["dkVert"] = ShapePattern.DarkVertical, ["dkUpDiag"] = ShapePattern.DarkDiagonalUp,
        ["smCheck"] = ShapePattern.SmallCheckerBoard, ["trellis"] = ShapePattern.Trellis, ["ltHorz"] = ShapePattern.LightHorizontal, ["ltUpDiag"] = ShapePattern.LightDiagonalUp, ["smGrid"] = ShapePattern.SmallGrid,
        ["wdUpDiag"] = ShapePattern.WideDiagonalUp, ["lgGrid"] = ShapePattern.LargeGrid, ["horzBrick"] = ShapePattern.HorizontalBrick, ["lgCheck"] = ShapePattern.LargeCheckerBoard, ["zigZag"] = ShapePattern.ZigZag,
        ["plaid"] = ShapePattern.Plaid, ["weave"] = ShapePattern.Weave, ["wave"] = ShapePattern.Wave,
    };

    static void Letters(ChartText text, MakeLine line)
    {
        if (line.Get("font") is { } font)
            text.FontName = font;
        if (line.Number_("size") is { } size)
            text.FontSize = size;
        if (line.Flag("bold") is { } bold)
            text.Bold = bold;
        if (line.Flag("italic") is { } italic)
            text.Italic = italic;
        if (line.Get("color") is { } color)
            text.Color = MakeEngine.Color(color);
        if (line.Number_("rotation") is { } rotation)
            text.Rotation = (int)rotation;
    }

    /// <summary>What the extensions of charts say of their cells and labels, for which the other facts have no room.</summary>
    static readonly HashSet<string> Kept =
    [
        "filteredSeriesTitle", "filteredCategoryTitle", "datalabelsRange", "fullRef", "levelRef", "formulaRef", "dlblFieldTable", "xForSave", "showDataLabelsRange", "showLeaderLines", "leaderLines",
        "filteredBarSeries", "filteredLineSeries", "filteredAreaSeries", "filteredPieSeries", "filteredScatterSeries", "filteredRadarSeries", "filteredBubbleSeries", "filteredSurfaceSeries",
    ];

    /// <summary>
    /// A line for each piece an extension of a chart says, with the series and the element it stands in. The first line says how
    /// many charts there are: answers from before these facts do not have it, and are compared without them.
    /// </summary>
    public override IEnumerable<string> Facts(ZipArchive file)
    {
        var parts = file.Entries.Where(e => e.FullName.StartsWith("xl/charts/chart", StringComparison.OrdinalIgnoreCase) && !e.FullName.StartsWith("xl/charts/chartEx", StringComparison.OrdinalIgnoreCase) && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            .OrderBy(e => e.FullName, StringComparer.Ordinal).ToList();
        if (parts.Count == 0)
            yield break;
        yield return $"kept in charts: {parts.Count}";
        foreach (var part in parts)
        {
            var root = MakeFacts.Xml(file, part.FullName)!;
            // Numbers given at random, and what the language of the program says.
            foreach (var number in root.Descendants().Where(e => e.Name.LocalName == "txfldGUID"))
                number.Value = "";
            foreach (var number in root.Descendants().Where(e => e.Name.LocalName == "uniqueId").ToList())
            {
                var (extension, list) = (number.Parent!, number.Parent!.Parent!);
                number.Remove();
                if (!extension.HasElements)
                    extension.Remove();
                if (!list.HasElements)
                    list.Remove();
            }
            foreach (var piece in root.Descendants().Where(e => Kept.Contains(e.Name.LocalName) && e.Parent!.Name.LocalName == "ext").ToList())
            {
                var holder = piece.Parent!.Parent!.Parent!;
                var where = string.Join(" ", holder.AncestorsAndSelf().Reverse().Where(e => e.Name.LocalName is "ser" or "dLbls" or "dLbl" or "cat" or "val" or "xVal" or "yVal" or "tx" or "bubbleSize" || e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal))
                    .Select(e => e.Name.LocalName + (e.Elements().FirstOrDefault(i => i.Name.LocalName == "idx") is { } idx ? " " + (string?)idx.Attribute("val") : "")));
                yield return $"kept {where}: {MakeFacts.Said(piece)}";
            }
        }
    }
}
