using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Make;

/// <summary>The engine's side of the lines of a script about charts, pictures and shapes, through the public interface.</summary>
static class DrawingsEngine
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    static double[] Numbers(string text) => [.. text.Split(',').Select(t => double.Parse(t, Invariant))];

    static int Whole(string text) => int.Parse(text, Invariant);

    /// <summary>Does a line about drawings; false for a line of another kind.</summary>
    public static bool Apply(Worksheet sheet, MakeLine line)
    {
        Chart Chart() => sheet.Charts.ElementAt(Whole(line.Get("chart") ?? "1") - 1);
        ChartSeries Series() => Chart().Series[Whole(line[0]) - 1];
        // The shapes of the sheet, or those that stand in a chart on it: there Excel counts places from four points inside its edges.
        var host = line.Get("in") is { } inside ? sheet.Charts.ElementAt(Whole(inside) - 1) : null;
        var inset = host != null ? 4 : 0;
        SheetDrawing Object(string? which = null) => (host?.Shapes ?? sheet.Drawings)[Whole(which ?? line[0]) - 1];
        bool? Rows() => line.Get("by") switch { "rows" => true, "columns" => false, _ => null };
        switch (line.Op)
        {
            case "data":
                {
                    var first = CellRef.Parse(line[0]);
                    for (var r = 1; r < line.Words.Count; r++)
                    {
                        var cells = line[r].Split('|');
                        for (var c = 0; c < cells.Length; c++)
                        {
                            if (cells[c].Length > 0)
                                sheet.SetValue(first.Row + r - 1, first.Column + c, double.TryParse(cells[c], NumberStyles.Float, Invariant, out var number) ? (CellValue)number : cells[c]);
                        }
                    }
                    break;
                }
            case "chart":
                {
                    var made = sheet.AddChart(Enum.Parse<ChartKind>(line[0]), line[1], line.Get("at") ?? "F2:M17", Rows());
                    if (line.Get("name") is { } name)
                        made.Drawing.Name = name;
                    break;
                }
            case "chart-title":
                {
                    var chart = Chart();
                    if (line[0].StartsWith('='))
                        chart.TitleFormula = line[0];
                    else
                        chart.Title = line[0] == "none" ? null : line[0];
                    if (line.Flag("overlay") is { } overlay)
                        chart.TitleOverlay = overlay;
                    break;
                }
            case "chart-legend":
                {
                    var chart = Chart();
                    chart.Legend = line[0] switch
                    {
                        "none" => null, "bottom" => LegendPosition.Bottom, "top" => LegendPosition.Top, "left" => LegendPosition.Left, "corner" => LegendPosition.TopRight, _ => LegendPosition.Right,
                    };
                    if (line.Flag("overlay") is { } overlay)
                        chart.LegendOverlay = overlay;
                    break;
                }
            case "chart-axis":
                Axis(Chart(), line);
                break;
            case "chart-series":
                One(Series(), line);
                break;
            case "chart-add":
                Chart().AddSeries(line[0], line.Get("name"), line.Get("categories"));
                break;
            case "chart-remove":
                Series().Delete();
                break;
            case "chart-trend":
                Series().AddTrendline(new Trendline(line[1] switch
                {
                    "exponential" => TrendlineKind.Exponential, "logarithmic" => TrendlineKind.Logarithmic, "polynomial" => TrendlineKind.Polynomial, "power" => TrendlineKind.Power,
                    "movingAverage" => TrendlineKind.MovingAverage, _ => TrendlineKind.Linear,
                }, (int)(line.Number_("order") ?? line.Number_("period") ?? 2))
                {
                    Forward = line.Number_("forward") ?? 0, Backward = line.Number_("backward") ?? 0, Intercept = line.Number_("intercept"), Name = line.Get("name"),
                    ShowEquation = line.Flag("equation") ?? false, ShowRSquared = line.Flag("r2") ?? false,
                });
                break;
            case "chart-errors":
                Series().ErrorBars = new ErrorBars(line[1] switch { "fixed" => ErrorAmount.Fixed, "percent" => ErrorAmount.Percent, "deviation" => ErrorAmount.StandardDeviation, _ => ErrorAmount.StandardError }, line.Number_("value") ?? 1)
                {
                    Plus = line.Get("include") != "minus", Minus = line.Get("include") != "plus", Cap = line.Flag("cap") ?? true,
                };
                break;
            case "chart-group":
                {
                    var group = Chart().Groups[Whole(line[0]) - 1];
                    if (line.Number_("gap") is { } gap)
                        group.GapWidth = (int)gap;
                    if (line.Number_("overlap") is { } overlap)
                        group.Overlap = (int)overlap;
                    if (line.Number_("angle") is { } angle)
                        group.FirstSliceAngle = (int)angle;
                    if (line.Number_("hole") is { } hole)
                        group.HoleSize = (int)hole;
                    if (line.Flag("vary") is { } vary)
                        group.VariesColors = vary;
                    break;
                }
            case "chart-options":
                {
                    var chart = Chart();
                    if (line.Get("blanks") is { } blanks)
                        chart.EmptyCells = blanks switch { "zero" => EmptyCells.Zero, "connect" => EmptyCells.Connect, _ => EmptyCells.Gap };
                    if (line.Flag("hidden") is { } hidden)
                        chart.ShowsHiddenCells = hidden;
                    if (line.Get("fill") is { } fill)
                        Fill(chart.Look, fill);
                    if (line.Get("plot") is { } plot)
                        Fill(chart.PlotLook, plot);
                    if (line.Get("line") is { } around)
                        Line(chart.Look, around, null);
                    break;
                }
            case "chart-kind":
                Chart().Kind = Enum.Parse<ChartKind>(line[0]);
                break;
            case "chart-data":
                Chart().SetData(line[0], Rows());
                break;
            case "picture":
                {
                    var size = line[0].Split('x').Select(Whole).ToArray();
                    var at = Numbers(line.Get("at") ?? "0,0");
                    var given = line.Get("size") is { } wanted ? Numbers(wanted) : null;
                    var picture = DrawingsExcel.Picture(size[0], size[1], (int)(line.Number_("dpi") ?? 96));
                    _ = host?.AddPicture(picture, at[0] + inset, at[1] + inset, given?[0], given?[1]) ?? sheet.AddPicture(picture, at[0], at[1], given?[0], given?[1]);
                    break;
                }
            case "shape":
                {
                    var at = Numbers(line[1]);
                    var text = line.Words.Count > 2 ? line[2] : null;
                    _ = (line[0], host) switch
                    {
                        ("textbox", null) => sheet.AddTextBox(text ?? "", at[0], at[1], at[2], at[3]),
                        ("line", null) => sheet.AddLine(at[0], at[1], at[2], at[3]),
                        (var preset, null) => sheet.AddShape(preset, at[0], at[1], at[2], at[3], text),
                        ("textbox", _) => host.AddTextBox(text ?? "", at[0] + inset, at[1] + inset, at[2], at[3]),
                        ("line", _) => host.AddLine(at[0] + inset, at[1] + inset, at[2] + inset, at[3] + inset),
                        var (preset, _) => host.AddShape(preset, at[0] + inset, at[1] + inset, at[2], at[3], text),
                    };
                    break;
                }
            case "object":
                Change(Object(), line, inset);
                break;
            case "object-front":
                Object().BringToFront();
                break;
            case "object-back":
                Object().SendToBack();
                break;
            case "object-delete":
                Object().Delete();
                break;
            case "object-group":
                {
                    var members = line[0].Split(',').Select(n => Object(n)).ToArray();
                    _ = host?.GroupShapes(members) ?? sheet.Group(members);
                    break;
                }
            default:
                return false;
        }
        return true;
    }

    static void Fill(ShapeLook look, string color)
    {
        if (color == "none")
            look.Filled = false;
        else
            look.Fill = MakeEngine.Color(color);
    }

    static void Line(ShapeLook look, string? color, double? weight)
    {
        if (color == "none")
            look.Lined = false;
        else if (color != null)
            look.LineColor = MakeEngine.Color(color);
        if (weight is { } wide)
            look.LineWidth = wide;
    }

    static TickMarks Tick(string name) => name switch { "outside" => TickMarks.Outside, "inside" => TickMarks.Inside, "cross" => TickMarks.Cross, _ => TickMarks.None };

    static void Axis(Chart chart, MakeLine line)
    {
        var axis = (line[0] switch { "x" => chart.CategoryAxis, "y" => chart.ValueAxis, "x2" => chart.SecondCategoryAxis, "y2" => chart.SecondValueAxis, _ => chart.SeriesAxis })
            ?? throw new InvalidOperationException($"The chart has no axis {line[0]}.");
        if (line.Flag("visible") is { } visible)
            axis.Visible = visible;
        if (line.Get("title") is { } title)
        {
            if (title.StartsWith('='))
                axis.TitleFormula = title;
            else
                axis.Title = title == "none" ? null : title;
        }
        static double? Scale(string text) => text == "auto" ? null : double.Parse(text, Invariant);
        if (line.Get("min") is { } min)
            axis.Minimum = Scale(min);
        if (line.Get("max") is { } max)
            axis.Maximum = Scale(max);
        if (line.Get("major") is { } major)
            axis.MajorUnit = Scale(major);
        if (line.Get("minor") is { } minor)
            axis.MinorUnit = Scale(minor);
        if (line.Number_("log") is { } log)
            axis.LogBase = log > 0 ? log : null;
        if (line.Flag("reversed") is { } reversed)
            axis.Reversed = reversed;
        if (line.Get("format") is { } format)
            axis.NumberFormat = format;
        if (line.Flag("grid") is { } grid)
            axis.GridLines = grid;
        if (line.Flag("minor-grid") is { } fine)
            axis.MinorGridLines = fine;
        if (line.Get("ticks") is { } ticks)
            axis.MajorTicks = Tick(ticks);
        if (line.Get("minor-ticks") is { } small)
            axis.MinorTicks = Tick(small);
        if (line.Get("labels") is { } labels)
            axis.Labels = labels switch { "low" => TickLabels.Low, "high" => TickLabels.High, "none" => TickLabels.None, _ => TickLabels.NextTo };
        if (line.Get("crosses") is { } crosses)
        {
            if (crosses == "max")
                axis.CrossesAtMaximum = true;
            else
                axis.CrossesAt = Scale(crosses);
        }
        if (line.Flag("between") is { } between)
            axis.BetweenMarks = between;
        if (line.Number_("rotation") is { } rotation)
            axis.Text.Rotation = (int)rotation;
        if (line.Get("line") is { } color)
            Line(axis.Look, color, line.Number_("width"));
    }

    static void One(ChartSeries series, MakeLine line)
    {
        if (line.Get("kind") is { } kind)
            series.Kind = Enum.Parse<ChartKind>(kind);
        if (line.Number_("axis") is { } axis)
            series.OnSecondAxis = axis == 2;
        if (line.Get("name") is { } name)
            series.Name = name;
        if (line.Get("values") is { } values)
            series.Values = values;
        if (line.Get("categories") is { } categories)
            series.Categories = categories;
        if (line.Get("sizes") is { } sizes)
            series.Sizes = sizes;
        if (line.Get("color") is { } color)
            Fill(series.Look, color);
        if (line.Has("line") || line.Has("width"))
        {
            Line(series.Look, line.Get("line"), line.Number_("width"));
            // Excel changes the lines of the markers with the line they are on.
            if (series.Marker != MarkerSymbol.None && series.Kind.ToString().Contains("Markers", StringComparison.Ordinal))
                Line(series.MarkerLook, line.Get("line"), line.Number_("width"));
        }
        if (line.Get("marker") is { } marker)
            series.Marker = Enum.Parse<MarkerSymbol>(marker, ignoreCase: true);
        if (line.Number_("marker-size") is { } large)
            series.MarkerSize = (int)large;
        if (line.Get("marker-color") is { } dot)
            Fill(series.MarkerLook, dot);
        if (line.Flag("smooth") is { } smooth)
            series.Smooth = smooth;
        if (line.Number_("order") is { } order)
            series.MoveTo((int)order - 1);
        if (line.Flag("invert") is { } invert)
            series.InvertsNegative = invert;
        if (line.Number_("explosion") is { } explosion)
            series.Explosion = (int)explosion;
        if (line.Get("point") is { } point)
        {
            var cut = point.IndexOf(':');
            Fill(series.Point(Whole(point[..cut]) - 1).Look, point[(cut + 1)..]);
        }
        if (line.Get("labels") is { } labels)
        {
            var parts = labels.Split(',');
            series.Labels = labels == "none" ? null : new DataLabels
            {
                Value = parts.Contains("value"), Category = parts.Contains("category"), Series = parts.Contains("series"), Percent = parts.Contains("percent"), BubbleSize = parts.Contains("size"), LegendKey = parts.Contains("key"),
                Separator = line.Get("separator"), NumberFormat = line.Get("format"),
                Position = line.Get("position") switch
                {
                    null => DataLabelPosition.Automatic, "center" => DataLabelPosition.Center, "insideEnd" => DataLabelPosition.InsideEnd, "insideBase" => DataLabelPosition.InsideBase, "outsideEnd" => DataLabelPosition.OutsideEnd,
                    "above" => DataLabelPosition.Above, "below" => DataLabelPosition.Below, "left" => DataLabelPosition.Left, "right" => DataLabelPosition.Right, _ => DataLabelPosition.BestFit,
                },
            };
        }
    }

    static void Change(SheetDrawing drawing, MakeLine line, int inset)
    {
        if (line.Get("name") is { } name)
            drawing.Name = name;
        if (line.Get("alt") is { } alt)
            drawing.Description = alt;
        if (line.Get("placement") is { } placement)
            drawing.Placement = placement switch { "move" => DrawingPlacement.Move, "fixed" => DrawingPlacement.Fixed, _ => DrawingPlacement.MoveAndSize };
        if (line.Number_("left") is { } left)
            drawing.Left = left + inset;
        if (line.Number_("top") is { } top)
            drawing.Top = top + inset;
        if (line.Number_("width") is { } width)
            drawing.Width = width;
        if (line.Number_("height") is { } height)
            drawing.Height = height;
        if (line.Number_("rotation") is { } rotation)
            drawing.Rotation = rotation;
        if (line.Flag("hidden") is { } hidden)
            drawing.Hidden = hidden;
        if (line.Flag("prints") is { } prints)
            drawing.Prints = prints;
        if (line.Flag("locked") is { } locked)
            drawing.Locked = locked;
        if (line.Get("fill") is { } fill)
            Fill(drawing.Look, fill);
        if (line.Has("line") || line.Has("weight"))
            Line(drawing.Look, line.Get("line"), line.Number_("weight"));
        if (line.Get("text") is { } text)
            drawing.Text = text;
        if (line.Get("crop") is { } crop)
        {
            // The script gives points of the picture at the size it has of itself.
            var sides = Numbers(crop);
            drawing.Crop = (sides[0] / drawing.Width, sides[1] / drawing.Height, sides[2] / drawing.Width, sides[3] / drawing.Height);
        }
    }
}
