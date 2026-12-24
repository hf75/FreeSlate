using System.Globalization;
using System.IO.Compression;
using System.Runtime.Versioning;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using XlsxCheck.Make;
using XlsxCheck.Pivots;

namespace XlsxCheck.Cube;

// The words of script 58, about charts on the data model that show no table of a sheet:
//   olap-chart Column E2:L17       such a chart; the steps of olap go on with the table behind the sheet's first chart
//   olap-chart-off                 the first chart goes
//   olap-refresh                   everything is refreshed
//   olap-chart-kind Line           the first chart becomes one of another kind
sealed partial class ModelPivotWords
{
    static readonly Dictionary<string, int> Kinds = new(StringComparer.Ordinal)
    {
        ["Column"] = 51, ["ColumnStacked"] = 52, ["Column3D"] = 54, ["Bar"] = 57, ["Line"] = 4, ["LineMarkers"] = 65, ["Pie"] = 5, ["Doughnut"] = -4120, ["Area"] = 1, ["Radar"] = -4151, ["Surface"] = 83,
        ["Scatter"] = -4169, ["ScatterLines"] = 75, ["Bubble"] = 15, ["StockHighLowClose"] = 88, ["Treemap"] = 117, ["Waterfall"] = 119, ["Funnel"] = 123,
    };

    static PivotTable? Behind(Worksheet sheet) => sheet.Charts.Select(c => c.PivotTable).FirstOrDefault(t => t is { OnSheet: false });

    static bool Charts(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "olap-chart":
                sheet.AddPivotChart(Enum.Parse<ChartKind>(line[0]), book.Model, line[1]);
                return true;
            case "olap-refresh":
                book.RefreshPivotTables();
                return true;
            case "olap-chart-off":
                sheet.Charts.First().Drawing.Delete();
                return true;
            case "olap-chart-kind":
                sheet.Charts.First().Kind = Enum.Parse<ChartKind>(line[0]);
                return true;
            default:
                return false;
        }
    }

    [SupportedOSPlatform("windows")]
    static object? Behind(object sheet)
    {
        if ((int)Com.Get(Com.Call(sheet, "ChartObjects"), "Count")! == 0)
            return null;
        return Com.Get(Com.Get(Com.Get(Com.Call(sheet, "ChartObjects", 1), "Chart"), "PivotLayout"), "PivotTable");
    }

    [SupportedOSPlatform("windows")]
    static bool Charts(object book, object sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "olap-chart":
                var place = Com.Get(sheet, "Range", line[1])!;
                var connection = Com.Get(Com.Get(book, "Connections"), "Item", "ThisWorkbookDataModel")!;
                var cache = Com.Call(Com.Get(book, "PivotCaches"), "Create", 2, connection, 8);
                Com.Call(cache, "CreatePivotChart", sheet, Kinds[line[0]], Com.Get(place, "Left")!, Com.Get(place, "Top")!, Com.Get(place, "Width")!, Com.Get(place, "Height")!);
                return true;
            case "olap-refresh":
                Com.Call(book, "RefreshAll");
                return true;
            case "olap-chart-off":
                Com.Call(Com.Call(sheet, "ChartObjects", 1), "Delete");
                return true;
            case "olap-chart-kind":
                Com.Set(Com.Get(Com.Call(sheet, "ChartObjects", 1), "Chart"), "ChartType", Kinds[line[0]]);
                return true;
            default:
                return false;
        }
    }

    /// <summary>
    /// What a part of a table or a cache is called here: Excel numbers those of tables without a sheet from the newest on, so in a workbook with such
    /// tables they count by the tables' names.
    /// </summary>
    static string Numbered(ZipArchive file, ZipArchiveEntry entry)
    {
        var name = entry.Name[..^4];
        if (MakeFacts.Relations(file, "xl/workbook.xml").Values.All(r => !r.Type.EndsWith("/pivotTable", StringComparison.Ordinal)))
            return name;
        var tables = file.Entries.Where(e => e.FullName.StartsWith("xl/pivotTables/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal))
            .OrderBy(e => (string?)MakeFacts.Xml(file, e.FullName)!.Attribute("name"), StringComparer.Ordinal).Select(e => e.FullName).ToList();
        var place = name.StartsWith("pivotTable", StringComparison.Ordinal) ? tables.IndexOf(entry.FullName)
            : tables.FindIndex(t => MakeFacts.Relations(file, t).Values.Any(r => r.Target == entry.FullName));
        return place < 0 ? name : name.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9') + (place + 1).ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>What a chart shows of a table without a sheet: the kind of its groups, and the names, categories, values and formats of its series; null for others.</summary>
    internal static IEnumerable<string>? Plotted(XElement chart)
    {
        if (!chart.Elements().Where(e => e.Name.LocalName == "extLst").Descendants().Any(e => e.Name.LocalName == "pivotSource"))
            return null;
        return from plot in chart.Descendants().Where(e => e.Name.LocalName == "plotArea").Elements().Where(e => e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal))
               let series = plot.Elements().Where(e => e.Name.LocalName == "ser").ToList()
               from line in series.Select(s => $"shows {plot.Name.LocalName} {Points(s, "tx")}: {string.Join(", ", Pairs(s))} as {string.Concat(s.Descendants().Where(e => e.Name.LocalName == "formatCode").Select(e => e.Value))}")
                   .DefaultIfEmpty($"shows {plot.Name.LocalName} nothing")
               select line;

        static string Points(XElement series, string name) => string.Concat(series.Elements().Where(e => e.Name.LocalName == name).Descendants().Where(e => e.Name.LocalName == "v").Select(e => e.Value));

        static IEnumerable<string> Pairs(XElement series)
        {
            var (names, values) = (Of(series, "cat"), Of(series, "val"));
            return Enumerable.Range(0, Math.Max(names.Count, values.Count)).Select(i => $"{names.GetValueOrDefault(i, "").Replace("\n", "\\n")}={values.GetValueOrDefault(i, "")}");
        }

        static Dictionary<int, string> Of(XElement series, string name)
        {
            var found = series.Elements().Where(e => e.Name.LocalName == name).Descendants().ToList();
            var points = found.Where(e => e.Name.LocalName == "pt").ToDictionary(p => (int)p.Attribute("idx")!, p => double.TryParse(p.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && name == "val"
                ? number.ToString("G12", CultureInfo.InvariantCulture) : p.Value);
            for (var i = 0; i < ((int?)found.FirstOrDefault(e => e.Name.LocalName == "ptCount")?.Attribute("val") ?? 0); i++)
                points.TryAdd(i, "");
            return points;
        }
    }
}
