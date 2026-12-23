using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Make;

/// <summary>
/// The scripts about the kinds of charts Excel 2016 and 2019 brought: words for what they alone have, and what their parts say,
/// with the cells themselves in place of the hidden names that stand for them.
/// </summary>
sealed class NewerCharts : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    static Chart Of(Worksheet sheet, MakeLine line) => sheet.Charts.ElementAt(int.Parse(line.Get("chart") ?? "1", Invariant) - 1);

    static int Series(MakeLine line) => int.Parse(line.Get("series") ?? "1", Invariant);

    static T? Choice<T>(MakeLine line, string key) where T : struct, Enum => line.Get(key) is { } name ? Enum.Parse<T>(name, true) : null;

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            // Excel gives a program no way to say what follows, or none that has an effect: its file is held against ours when it saved it (reopened).
            case "engine-only":
                return true;
            // newer-totals 1 5 : the points that are totals of a waterfall; -5 for one no more.
            case "newer-totals":
                foreach (var word in line.Words)
                {
                    var point = int.Parse(word, Invariant);
                    Of(sheet, line).Series[Series(line) - 1].Point(Math.Abs(point) - 1).IsTotal = point > 0;
                }
                return true;
            case "newer-connectors":
                Of(sheet, line).Groups[0].ConnectorLines = line[0] == "1";
                return true;
            // newer-bins Width 5 over=30 under=auto
            case "newer-bins":
                {
                    static double? Bound(string? text) => text == null ? null : text == "auto" ? double.NaN : double.Parse(text, Invariant);
                    Of(sheet, line).Groups[0].Bins = new ChartBins(Enum.Parse<BinKind>(line[0]), line.Words.Count > 1 ? double.Parse(line[1], Invariant) : 0) { Overflow = Bound(line.Get("over")), Underflow = Bound(line.Get("under")) };
                    return true;
                }
            // newer-box inclusive=1 line=1 marks=0 points=1 outliers=0
            case "newer-box":
                {
                    var series = Of(sheet, line).Series[Series(line) - 1];
                    var box = series.Box!;
                    series.Box = box with
                    {
                        InclusiveMedian = line.Flag("inclusive") ?? box.InclusiveMedian, MeanLine = line.Flag("line") ?? box.MeanLine, MeanMarkers = line.Flag("marks") ?? box.MeanMarkers,
                        InnerPoints = line.Flag("points") ?? box.InnerPoints, Outliers = line.Flag("outliers") ?? box.Outliers,
                    };
                    return true;
                }
            case "newer-parents":
                Of(sheet, line).Series[Series(line) - 1].ParentLabels = Enum.Parse<ParentLabels>(line[0], true);
                return true;
            case "newer-map":
                {
                    var series = Of(sheet, line).Series[Series(line) - 1];
                    var map = series.Map!;
                    series.Map = new MapDetails { Area = Choice<MapArea>(line, "area") ?? map.Area, Projection = Choice<MapProjection>(line, "projection") ?? map.Projection, Names = Choice<MapNames>(line, "names") ?? map.Names };
                    return true;
                }
            // newer-text title|legend|x|y|labels|chart size= bold= italic= color= font=
            case "newer-text":
                {
                    var chart = Of(sheet, line);
                    var text = line[0] switch { "title" => chart.TitleText, "legend" => chart.LegendText, "x" => chart.CategoryAxis!.Text, "y" => chart.ValueAxis!.Text, "labels" => chart.Series[0].LabelText, _ => chart.Text };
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
                    return true;
                }
            // newer-units y 1000 label=0
            case "newer-units":
                {
                    var axis = (line[0] == "x" ? Of(sheet, line).CategoryAxis : Of(sheet, line).ValueAxis)!;
                    axis.DisplayUnit = line[1] == "none" ? null : double.Parse(line[1], Invariant);
                    if (line.Flag("label") is { } label)
                        axis.DisplayUnitLabel = label;
                    return true;
                }
            // newer-format x|y|labels 0.00 : in the notation of files. These parts keep it in that of the language, which is German here.
            case "newer-format":
                {
                    book.Culture = Culture.DeDE;
                    var chart = Of(sheet, line);
                    if (line[0] == "labels")
                    {
                        var series = chart.Series[Series(line) - 1];
                        series.Labels = (series.Labels ?? new DataLabels { Value = true }) with { NumberFormat = line[1] };
                    }
                    else
                        (line[0] == "x" ? chart.CategoryAxis : chart.ValueAxis)!.NumberFormat = line[1];
                    return true;
                }
            // newer-edit insert 3:4 | delete 3:4 | delete B:B | rename Name | copy | drop
            case "newer-edit":
                {
                    // Rows 3:4, or columns B:B.
                    var ends = line.Words.Count > 1 && line[1].Contains(':') ? line[1].Split(':') : [];
                    var columns = ends.Length > 0 && char.IsAsciiLetter(ends[0][0]);
                    var rows = ends.Length == 0 ? [0, 0] : ends.Select(r => columns ? CellRef.Parse(r + "1").Column + 1 : int.Parse(r, Invariant)).ToArray();
                    switch (line[0])
                    {
                        case "insert" when columns:
                            sheet.InsertColumns(rows[0] - 1, rows[1] - rows[0] + 1);
                            break;
                        case "delete" when columns:
                            sheet.DeleteColumns(rows[0] - 1, rows[1] - rows[0] + 1);
                            break;
                        case "insert":
                            sheet.InsertRows(rows[0] - 1, rows[1] - rows[0] + 1);
                            break;
                        case "delete":
                            sheet.DeleteRows(rows[0] - 1, rows[1] - rows[0] + 1);
                            break;
                        case "rename":
                            book.RenameSheet(sheet, line[1]);
                            break;
                        case "copy":
                            book.CopySheet(sheet, after: sheet);
                            break;
                        default:
                            book.DeleteSheet(sheet);
                            break;
                    }
                    return true;
                }
            default:
                return false;
        }
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        if (!line.Op.StartsWith("newer-", StringComparison.Ordinal))
            return false;
        if (line.Op == "newer-edit")
        {
            _ = line[0] switch
            {
                "insert" => sheet.Range[line[1]].Insert(), "delete" => sheet.Range[line[1]].Delete(), "rename" => sheet.Name = line[1], "copy" => Copied(sheet), _ => sheet.Delete(),
            };
            return true;
        }
        dynamic chart = sheet.ChartObjects(int.Parse(line.Get("chart") ?? "1", Invariant)).Chart;
        dynamic series = chart.FullSeriesCollection(Series(line));
        switch (line.Op)
        {
            case "newer-totals":
                foreach (var word in line.Words)
                {
                    var point = int.Parse(word, Invariant);
                    series.Points(Math.Abs(point)).IsTotal = point > 0;
                }
                return true;
            case "newer-box":
                series.QuartileCalculationInclusiveMedian = line.Flag("inclusive") == true;
                return true;
            case "newer-parents":
                series.ParentDataLabelOption = (int)Enum.Parse<ParentLabels>(line[0], true);
                return true;
            case "newer-map":
                if (Choice<MapArea>(line, "area") is { } area)
                    series.GeoMappingLevel = (int)area;
                if (Choice<MapProjection>(line, "projection") is { } projection)
                    series.GeoProjectionType = (int)projection;
                if (Choice<MapNames>(line, "names") is { } names)
                    series.RegionLabelOption = (int)names;
                return true;
            case "newer-format":
                ExcelSession.Set((object)(line[0] switch { "labels" => series.DataLabels(), "x" => chart.Axes(1).TickLabels, _ => chart.Axes(2).TickLabels }), "NumberFormatLocal", FreeSlate.Xlsx.Formats.NumberFormat.ToLocal(line[1], Culture.DeDE));
                return true;
            case "newer-units":
                {
                    dynamic axis = chart.Axes(line[0] == "x" ? 1 : 2);
                    if (line[1] == "none")
                        axis.DisplayUnit = -4142;
                    else if (Array.IndexOf([1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e12], double.Parse(line[1], Invariant)) is >= 0 and var unit)
                        axis.DisplayUnit = -2 - unit;
                    else
                        axis.DisplayUnitCustom = double.Parse(line[1], Invariant);
                    if (line.Flag("label") is { } label)
                        axis.HasDisplayUnitLabel = label;
                    return true;
                }
            default:
                return false;
        }
    }

    /// <summary>Copies a sheet, and brings it to the front again: Excel shows the copy, the engine leaves that to who calls it.</summary>
    static bool Copied(dynamic sheet)
    {
        sheet.Copy(Type.Missing, sheet);
        sheet.Activate();
        return true;
    }

    public override IEnumerable<string> Facts(ZipArchive file)
    {
        var parts = file.Entries.Where(e => e.FullName.StartsWith("xl/charts/chartEx", StringComparison.OrdinalIgnoreCase) && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).OrderBy(e => e.FullName, StringComparer.Ordinal).ToList();
        if (parts.Count == 0)
            yield break;
        var names = (MakeFacts.Xml(file, "xl/workbook.xml")?.Descendants().Where(e => e.Name.LocalName == "definedName") ?? []).Where(e => Hidden((string?)e.Attribute("name"))).ToDictionary(e => (string)e.Attribute("name")!, e => e.Value, StringComparer.OrdinalIgnoreCase);
        foreach (var part in parts)
        {
            var root = MakeFacts.Xml(file, part.FullName)!;
            foreach (var formula in root.Descendants().Where(e => e.Name.LocalName is "f" or "nf"))
                formula.Value = names.GetValueOrDefault(formula.Value, formula.Value);
            // What tells series apart for those who work on a workbook together, whose service a map's shapes come from and those shapes.
            root.Descendants().Attributes("uniqueId").Remove();
            root.Descendants().Attributes().Where(a => a.Name.LocalName is "attribution" or "cultureLanguage" or "cultureRegion").Remove();
            root.Descendants().Where(e => e.Name.LocalName is "geoCache" or "extLst").ToList().ForEach(e => e.Remove());
            // A series that says the number its place gives it.
            foreach (var one in root.Descendants().Where(e => e.Name.LocalName == "series" && (string?)e.Attribute("formatIdx") == e.ElementsBeforeSelf(e.Name).Count().ToString(Invariant)))
                one.Attribute("formatIdx")!.Remove();
            // The number of the only axis, which no series names (a funnel's is 1 until Excel opens the file and saves it with 0),
            // and the formula of a name that has none.
            if (root.Descendants().Where(e => e.Name.LocalName == "axis").ToList() is [var only] && !root.Descendants().Any(e => e.Name.LocalName == "axisId"))
                only.Attribute("id")?.Remove();
            root.Descendants().Where(e => e.Name.LocalName == "f" && e.Parent!.Name.LocalName == "txData" && e.Value.Length == 0).ToList().ForEach(e => e.Remove());
            // Excel writes the halves of numbers it keeps.
            foreach (var number in root.Descendants().Attributes().Where(a => a.Value.Contains('.') && double.TryParse(a.Value, NumberStyles.Float, Invariant, out _)))
                number.Value = Math.Round(double.Parse(number.Value, Invariant), 6).ToString(Invariant);
            foreach (var piece in root.Elements())
            {
                if (piece.Name.LocalName == "chart")
                {
                    foreach (var inner in piece.Elements())
                    {
                        if (inner.Name.LocalName == "plotArea")
                        {
                            foreach (var element in inner.Elements().SelectMany(e => e.Name.LocalName == "plotAreaRegion" ? e.Elements() : [e]))
                                yield return "newer plot " + MakeFacts.Said(element);
                        }
                        else
                            yield return "newer " + MakeFacts.Said(inner);
                    }
                }
                else if (piece.Name.LocalName == "chartData")
                {
                    foreach (var data in piece.Elements())
                        yield return "newer " + MakeFacts.Said(data);
                }
                else
                    yield return "newer " + MakeFacts.Said(piece);
            }
            // The style whose looks the chart has.
            var relations = MakeFacts.Xml(file, $"xl/charts/_rels/{part.Name}.rels");
            foreach (var style in relations?.Elements().Where(r => ((string?)r.Attribute("Type"))?.EndsWith("/chartStyle", StringComparison.Ordinal) == true).Select(r => (string?)r.Attribute("Target")) ?? [])
                yield return "newer style " + (string?)MakeFacts.Xml(file, "xl/charts/" + Path.GetFileName(style))?.Attribute("id");
        }
    }

    /// <summary>Whether a name of the workbook is one of those that stand for a chart's cells: how Excel counts them says nothing.</summary>
    public static bool Hidden(string? name) => name?.StartsWith("_xlchart.", StringComparison.OrdinalIgnoreCase) == true;
}
