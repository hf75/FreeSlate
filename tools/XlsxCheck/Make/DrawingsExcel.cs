using System.Globalization;
using System.IO.Compression;
using XlsxCheck.Excel;

namespace XlsxCheck.Make;

/// <summary>Excel's side of the lines of a script about charts, pictures and shapes, through its object model.</summary>
static class DrawingsExcel
{
    const int None = -4142;

    internal static readonly Dictionary<string, int> Symbols = new()
    {
        ["none"] = None, ["automatic"] = -4105, ["circle"] = 8, ["square"] = 1, ["diamond"] = 2, ["triangle"] = 3, ["x"] = -4168, ["star"] = 5, ["dot"] = -4118, ["dash"] = -4115, ["plus"] = 9,
    };

    internal static readonly Dictionary<string, int> LabelPlaces = new()
    {
        ["center"] = -4108, ["insideEnd"] = 3, ["insideBase"] = 4, ["outsideEnd"] = 2, ["above"] = 0, ["below"] = 1, ["left"] = -4131, ["right"] = -4152, ["bestFit"] = 5,
    };

    static readonly Dictionary<string, int> Trends = new() { ["linear"] = -4132, ["exponential"] = 5, ["logarithmic"] = -4133, ["polynomial"] = 3, ["power"] = 4, ["movingAverage"] = 6 };

    static readonly Dictionary<string, int> Presets = new() { ["rect"] = 1, ["roundRect"] = 5, ["ellipse"] = 9, ["rightArrow"] = 33, ["star5"] = 92, ["triangle"] = 7 };

    /// <summary>Does a line about drawings; false for a line of another kind.</summary>
    public static bool Apply(dynamic app, dynamic sheet, MakeLine line, string folder, Func<string, int> kind)
    {
        dynamic Chart() => sheet.ChartObjects(int.Parse(line.Get("chart") ?? "1", CultureInfo.InvariantCulture)).Chart;
        dynamic Series() => Chart().SeriesCollection(int.Parse(line[0], CultureInfo.InvariantCulture));
        // The shapes of the sheet, or those that stand in a chart on it.
        dynamic Shapes() => line.Get("in") is { } around ? sheet.ChartObjects(int.Parse(around, CultureInfo.InvariantCulture)).Chart.Shapes : sheet.Shapes;
        dynamic Shape() => Shapes().Item(int.Parse(line[0], CultureInfo.InvariantCulture));
        switch (line.Op)
        {
            case "chart-title":
                {
                    dynamic chart = Chart();
                    if (line[0] == "none")
                    {
                        chart.HasTitle = false;
                        break;
                    }
                    chart.HasTitle = true;
                    if (line[0].StartsWith('='))
                        chart.ChartTitle.Formula = line[0];
                    else
                        chart.ChartTitle.Text = line[0].Replace('\n', '\r');
                    if (line.Flag("overlay") is { } overlay)
                        chart.ChartTitle.IncludeInLayout = !overlay;
                    break;
                }
            case "chart-legend":
                {
                    dynamic chart = Chart();
                    chart.HasLegend = line[0] != "none";
                    if (line[0] == "none")
                        break;
                    chart.Legend.Position = line[0] switch { "bottom" => -4107, "top" => -4160, "left" => -4131, "corner" => 2, _ => -4152 };
                    if (line.Flag("overlay") is { } overlay)
                        chart.Legend.IncludeInLayout = !overlay;
                    break;
                }
            case "chart-axis":
                Axis(Chart(), line);
                break;
            case "chart-series":
                One(Series(), line, kind);
                break;
            case "chart-add":
                {
                    dynamic made = Chart().SeriesCollection().NewSeries();
                    if (line.Get("name") is { } name)
                        made.Name = name;
                    made.Values = line[0];
                    if (line.Get("categories") is { } categories)
                        made.XValues = categories;
                    break;
                }
            case "chart-remove":
                Series().Delete();
                break;
            case "chart-trend":
                {
                    dynamic lines = Series().Trendlines();
                    var arguments = new List<(string, object)> { ("Type", Trends[line[1]]) };
                    foreach (var (key, name) in new[] { ("order", "Order"), ("period", "Period") })
                    {
                        if (line.Number_(key) is { } value)
                            arguments.Add((name, (int)value));
                    }
                    foreach (var (key, name) in new[] { ("forward", "Forward"), ("backward", "Backward"), ("intercept", "Intercept") })
                    {
                        if (line.Number_(key) is { } value)
                            arguments.Add((name, value));
                    }
                    arguments.Add(("DisplayEquation", line.Flag("equation") ?? false));
                    arguments.Add(("DisplayRSquared", line.Flag("r2") ?? false));
                    if (line.Get("name") is { } text)
                        arguments.Add(("Name", text));
                    ExcelSession.Call((object)lines, "Add", [.. arguments]);
                    break;
                }
            case "chart-errors":
                {
                    dynamic series = Series();
                    ExcelSession.Call((object)series, "ErrorBar", [("Direction", 1), ("Include", line.Get("include") switch { "plus" => 2, "minus" => 3, _ => 1 }),
                        ("Type", line[1] switch { "fixed" => 1, "percent" => 2, "deviation" => -4155, _ => 4 }), ("Amount", line.Number_("value") ?? 1)]);
                    if (line.Flag("cap") is { } cap)
                        series.ErrorBars.EndStyle = cap ? 1 : 2;
                    break;
                }
            case "chart-group":
                {
                    dynamic group = Chart().ChartGroups(int.Parse(line[0], CultureInfo.InvariantCulture));
                    if (line.Number_("gap") is { } gap)
                        group.GapWidth = (int)gap;
                    if (line.Number_("overlap") is { } overlap)
                        group.Overlap = (int)overlap;
                    if (line.Number_("angle") is { } angle)
                        group.FirstSliceAngle = (int)angle;
                    if (line.Number_("hole") is { } hole)
                        group.DoughnutHoleSize = (int)hole;
                    if (line.Flag("vary") is { } vary)
                        group.VaryByCategories = vary;
                    break;
                }
            case "chart-options":
                {
                    dynamic chart = Chart();
                    if (line.Get("blanks") is { } blanks)
                        chart.DisplayBlanksAs = blanks switch { "zero" => 2, "connect" => 3, _ => 1 };
                    if (line.Flag("hidden") is { } hidden)
                        chart.PlotVisibleOnly = !hidden;
                    if (line.Get("fill") is { } fill)
                        Fill(chart.ChartArea.Format.Fill, fill);
                    if (line.Get("plot") is { } plot)
                        Fill(chart.PlotArea.Format.Fill, plot);
                    if (line.Get("line") is { } around)
                        Line(chart.ChartArea.Format.Line, around, null);
                    break;
                }
            case "chart-kind":
                Chart().ChartType = kind(line[0]);
                break;
            case "chart-data":
                Chart().SetSourceData(Areas(app, sheet, line[0]), line.Get("by") switch { "rows" => 1, "columns" => 2, _ => Type.Missing });
                break;
            case "picture":
                {
                    var size = line[0].Split('x').Select(t => int.Parse(t, CultureInfo.InvariantCulture)).ToArray();
                    var file = Path.Combine(folder, "Picture.png");
                    File.WriteAllBytes(file, Picture(size[0], size[1], (int)(line.Number_("dpi") ?? 96)));
                    var at = Numbers(line.Get("at") ?? "0,0");
                    var given = line.Get("size") is { } wanted ? Numbers(wanted) : [-1, -1];
                    dynamic made = Shapes().AddPicture(file, false, true, at[0], at[1], given[0], given[1]);
                    break;
                }
            case "shape":
                {
                    var at = Numbers(line[1]);
                    dynamic made = line[0] switch
                    {
                        "textbox" => Shapes().AddTextbox(1, at[0], at[1], at[2], at[3]),
                        "line" => Shapes().AddConnector(1, at[0], at[1], at[2], at[3]),
                        _ => Shapes().AddShape(Presets[line[0]], at[0], at[1], at[2], at[3]),
                    };
                    if (line.Words.Count > 2)
                        made.TextFrame2.TextRange.Text = line[2].Replace('\n', '\r');
                    break;
                }
            case "object":
                Object(Shape(), line);
                break;
            case "object-front":
                Shape().ZOrder(0);
                break;
            case "object-back":
                Shape().ZOrder(1);
                break;
            case "object-delete":
                Shape().Delete();
                break;
            case "object-group":
                Shapes().Range(line[0].Split(',').Select(n => (object)int.Parse(n, CultureInfo.InvariantCulture)).ToArray()).Group();
                break;
            default:
                return false;
        }
        return true;
    }

    /// <summary>The cells a script names, areas apart by commas as one.</summary>
    public static dynamic Areas(dynamic app, dynamic sheet, string text)
    {
        dynamic? all = null;
        foreach (var part in text.Split(','))
            all = all == null ? sheet.Range[part] : app.Union(all, sheet.Range[part]);
        return all!;
    }

    static double[] Numbers(string text) => [.. text.Split(',').Select(t => double.Parse(t, CultureInfo.InvariantCulture))];

    internal static void Fill(dynamic fill, string color)
    {
        if (color == "none")
            fill.Visible = 0;
        else
            Color(fill.ForeColor, color);
    }

    internal static void Color(dynamic target, string color)
    {
        if (color[0] == '#')
            target.RGB = MakeExcel.Bgr(color);
        else
        {
            var parts = color.Split(':');
            // A program counts the theme's colors otherwise than a cell's format: text 1, background 1, text 2, background 2, the accents.
            target.ObjectThemeColor = int.Parse(parts[1], CultureInfo.InvariantCulture) switch { 0 => 14, 1 => 13, 2 => 16, 3 => 15, var accent => accent + 1 };
            if (parts.Length > 2)
                target.Brightness = double.Parse(parts[2], CultureInfo.InvariantCulture);
        }
    }

    internal static void Line(dynamic target, string? color, double? weight)
    {
        if (color == "none")
            target.Visible = 0;
        else if (color != null)
        {
            target.Visible = -1;
            Color(target.ForeColor, color);
        }
        if (weight is { } wide)
            target.Weight = wide;
    }

    static void Axis(dynamic chart, MakeLine line)
    {
        var (type, group) = line[0] switch { "x" => (1, 1), "y" => (2, 1), "x2" => (1, 2), "y2" => (2, 2), _ => (3, 1) };
        if (line.Flag("visible") is { } visible)
        {
            chart.HasAxis[type, group] = visible;
            if (!visible)
                return;
        }
        dynamic axis = chart.Axes(type, group);
        if (line.Get("title") is { } title)
        {
            axis.HasTitle = title != "none";
            if (title.StartsWith('='))
                axis.AxisTitle.Formula = title;
            else if (title != "none")
                axis.AxisTitle.Text = title;
        }
        foreach (var (key, property, automatic) in new[] { ("min", "MinimumScale", "MinimumScaleIsAuto"), ("max", "MaximumScale", "MaximumScaleIsAuto"), ("major", "MajorUnit", "MajorUnitIsAuto"), ("minor", "MinorUnit", "MinorUnitIsAuto") })
        {
            if (line.Get(key) is not { } value)
                continue;
            if (value == "auto")
                ExcelSession.Set((object)axis, automatic, true);
            else
                ExcelSession.Set((object)axis, property, double.Parse(value, CultureInfo.InvariantCulture));
        }
        if (line.Number_("log") is { } log)
        {
            axis.ScaleType = log > 0 ? -4133 : -4132;
            if (log > 0)
                axis.LogBase = log;
        }
        if (line.Flag("reversed") is { } reversed)
            axis.ReversePlotOrder = reversed;
        if (line.Get("format") is { } format)
            ExcelSession.Set((object)axis.TickLabels, "NumberFormat", format);
        if (line.Flag("grid") is { } grid)
            axis.HasMajorGridlines = grid;
        if (line.Flag("minor-grid") is { } fine)
            axis.HasMinorGridlines = fine;
        if (line.Get("ticks") is { } ticks)
            axis.MajorTickMark = Tick(ticks);
        if (line.Get("minor-ticks") is { } small)
            axis.MinorTickMark = Tick(small);
        if (line.Get("labels") is { } labels)
            axis.TickLabelPosition = labels switch { "low" => -4134, "high" => -4127, "none" => None, _ => 4 };
        if (line.Get("crosses") is { } crosses)
        {
            if (crosses is "auto" or "max" or "min")
                axis.Crosses = crosses switch { "max" => 2, "min" => 4, _ => -4105 };
            else
                axis.CrossesAt = double.Parse(crosses, CultureInfo.InvariantCulture);
        }
        if (line.Flag("between") is { } between)
            axis.AxisBetweenCategories = between;
        if (line.Number_("rotation") is { } rotation)
            axis.TickLabels.Orientation = (int)rotation;
        if (line.Get("line") is { } color)
            Line(axis.Format.Line, color, line.Number_("width"));
        static int Tick(string name) => name switch { "outside" => 3, "inside" => 2, "cross" => 4, _ => None };
    }

    static void One(dynamic series, MakeLine line, Func<string, int> kind)
    {
        if (line.Get("kind") is { } type)
            series.ChartType = kind(type);
        if (line.Number_("axis") is { } axis)
            series.AxisGroup = (int)axis;
        if (line.Get("name") is { } name)
            series.Name = name;
        if (line.Get("values") is { } values)
            series.Values = values;
        if (line.Get("categories") is { } categories)
            series.XValues = categories;
        if (line.Get("sizes") is { } sizes)
            series.BubbleSizes = sizes;
        if (line.Get("color") is { } color)
            Fill(series.Format.Fill, color);
        if (line.Get("line") is { } drawn || line.Has("width"))
            Line(series.Format.Line, line.Get("line"), line.Number_("width"));
        if (line.Get("marker") is { } marker)
            series.MarkerStyle = Symbols[marker];
        if (line.Number_("marker-size") is { } large)
            series.MarkerSize = (int)large;
        if (line.Get("marker-color") is { } dot)
            series.MarkerBackgroundColor = MakeExcel.Bgr(dot);
        if (line.Flag("smooth") is { } smooth)
            series.Smooth = smooth;
        if (line.Number_("order") is { } order)
            series.PlotOrder = (int)order;
        if (line.Flag("invert") is { } invert)
            series.InvertIfNegative = invert;
        if (line.Number_("explosion") is { } explosion)
            series.Explosion = (int)explosion;
        if (line.Get("point") is { } point)
        {
            var cut = point.IndexOf(':');
            Fill(series.Points(int.Parse(point[..cut], CultureInfo.InvariantCulture)).Format.Fill, point[(cut + 1)..]);
        }
        if (line.Get("labels") is { } labels)
        {
            series.HasDataLabels = labels != "none";
            if (labels != "none")
            {
                dynamic shown = series.DataLabels();
                var parts = labels.Split(',');
                shown.ShowValue = parts.Contains("value");
                foreach (var (key, property) in new[] { ("category", "ShowCategoryName"), ("series", "ShowSeriesName"), ("percent", "ShowPercentage"), ("size", "ShowBubbleSize"), ("key", "ShowLegendKey") })
                {
                    if (parts.Contains(key))
                        ExcelSession.Set((object)shown, property, true);
                }
                if (line.Get("position") is { } position)
                    shown.Position = LabelPlaces[position];
                if (line.Get("separator") is { } separator)
                    shown.Separator = separator;
                if (line.Get("format") is { } format)
                    ExcelSession.Set((object)shown, "NumberFormat", format);
            }
        }
    }

    static void Object(dynamic shape, MakeLine line)
    {
        if (line.Get("name") is { } name)
            shape.Name = name;
        if (line.Get("alt") is { } alt)
            shape.AlternativeText = alt;
        if (line.Get("placement") is { } placement)
            shape.Placement = placement switch { "move" => 2, "fixed" => 3, _ => 1 };
        if (line.Number_("left") is { } left)
            shape.Left = left;
        if (line.Number_("top") is { } top)
            shape.Top = top;
        if (line.Has("width") || line.Has("height"))
            shape.LockAspectRatio = 0;
        if (line.Number_("width") is { } width)
            shape.Width = width;
        if (line.Number_("height") is { } height)
            shape.Height = height;
        if (line.Number_("rotation") is { } rotation)
            shape.Rotation = rotation;
        if (line.Flag("hidden") is { } hidden)
            shape.Visible = hidden ? 0 : -1;
        if (line.Flag("prints") is { } prints)
            shape.DrawingObject.PrintObject = prints;
        if (line.Flag("locked") is { } locked)
            shape.Locked = locked;
        if (line.Get("fill") is { } fill)
            Fill(shape.Fill, fill);
        if (line.Get("line") is { } drawn || line.Has("weight"))
            Line(shape.Line, line.Get("line"), line.Number_("weight"));
        if (line.Get("text") is { } text)
            shape.TextFrame2.TextRange.Text = text.Replace('\n', '\r');
        if (line.Get("crop") is { } crop)
        {
            var sides = Numbers(crop);
            dynamic picture = shape.PictureFormat;
            (picture.CropLeft, picture.CropTop, picture.CropRight, picture.CropBottom) = (sides[0], sides[1], sides[2], sides[3]);
        }
    }

    /// <summary>A picture of its own for the scripts: a PNG of a size in pixels and a resolution, blue with a lighter corner.</summary>
    public static byte[] Picture(int width, int height, int dpi)
    {
        using var file = new MemoryStream();
        file.Write([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]);
        void Chunk(string name, byte[] data)
        {
            Span<byte> number = stackalloc byte[4];
            byte[] body = [.. System.Text.Encoding.ASCII.GetBytes(name), .. data];
            System.Buffers.Binary.BinaryPrimitives.WriteInt32BigEndian(number, data.Length);
            file.Write(number);
            file.Write(body);
            var crc = uint.MaxValue;
            foreach (var b in body)
            {
                crc ^= b;
                for (var k = 0; k < 8; k++)
                    crc = (crc & 1) != 0 ? 0xEDB88320 ^ crc >> 1 : crc >> 1;
            }
            System.Buffers.Binary.BinaryPrimitives.WriteUInt32BigEndian(number, ~crc);
            file.Write(number);
        }
        static byte[] Four(int value) => [(byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value];
        Chunk("IHDR", [.. Four(width), .. Four(height), 8, 2, 0, 0, 0]);
        var perMetre = (int)Math.Round(dpi / 0.0254);
        Chunk("pHYs", [.. Four(perMetre), .. Four(perMetre), 1]);
        using var packed = new MemoryStream();
        using (var deflate = new ZLibStream(packed, CompressionLevel.Optimal, true))
        {
            for (var y = 0; y < height; y++)
            {
                deflate.WriteByte(0);
                for (var x = 0; x < width; x++)
                    deflate.Write(x < width / 4 && y < height / 4 ? [0xBD, 0xD7, 0xEE] : [0x2E, 0x75, 0xB6]);
            }
        }
        Chunk("IDAT", packed.ToArray());
        Chunk("IEND", []);
        return file.ToArray();
    }
}
