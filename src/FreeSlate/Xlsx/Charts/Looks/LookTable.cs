using System.Globalization;

namespace FreeSlate.Xlsx.Charts.Looks;

/// <summary>
/// What the numbered styles of Excel's gallery for charts look like and switch, measured from Excel piece by piece and told in words of the engine's own (Resources/chartStyles.txt). A line gives a piece
/// ("title", with ".t" its letters), a look (<see cref="LookWords"/>) and the numbers that have it; one that begins with a colon tells what else a number does to a chart.
/// </summary>
static class LookTable
{
    static readonly Lazy<Dictionary<string, List<(string Said, (int First, int Last)[] Numbers)>>> table = new(Load);

    static Dictionary<string, List<(string, (int, int)[])>> Load()
    {
        using var stream = typeof(LookTable).Assembly.GetManifestResourceStream("chartStyles.txt") ?? throw new InvalidOperationException("The table of chart styles is missing.");
        using var reader = new StreamReader(stream);
        var read = new Dictionary<string, List<(string, (int, int)[])>>(StringComparer.Ordinal);
        while (reader.ReadLine() is { } line)
        {
            if (line.Split('|') is not [var name, var said, var numbers])
                continue;
            if (!read.TryGetValue(name, out var list))
                read[name] = list = [];
            list.Add((said, Array.ConvertAll(numbers.Split(' '), n => n.Split('-') is [var a, var b] ? (Number(a), Number(b)) : (Number(n), Number(n)))));
        }
        return read;

        static int Number(string text) => int.Parse(text, CultureInfo.InvariantCulture);
    }

    static string? Find(string name, int number)
    {
        if (table.Value.TryGetValue(name, out var list))
        {
            foreach (var (said, numbers) in list)
            {
                foreach (var (first, last) in numbers)
                {
                    if (number >= first && number <= last)
                        return said;
                }
            }
        }
        return null;
    }

    /// <summary>The numbers of a style that can be told from others: those of today, from 201 on.</summary>
    public static bool Has(int number) => Find("chartArea", number) != null;

    /// <summary>The look of a piece in a style, and of its letters; null where it says none.</summary>
    public static string? Shape(string piece, int number) => Find(piece, number) is { } said && said != "-" ? said : piece == "seriesAxis" ? Find("categoryAxis", number) : null;

    public static string? Letters(string piece, int number) => Find(piece + ".t", number) is { } said && said != "-" ? said : piece == "seriesAxis" ? Find("categoryAxis.t", number) : null;

    /// <summary>What a style does to a chart beside its looks: puts pieces on, takes them away, sets distances. Null for what it leaves as it is.</summary>
    public static string? Switch(string name, int number) => Find(":" + name, number);

    /// <summary>The number of the style a new chart of a kind has.</summary>
    public static int Usual(ChartKind kind) => kind switch
    {
        ChartKind.Column => 201,
        ChartKind.Bar => 216,
        ChartKind.ColumnStacked or ChartKind.ColumnPercent or ChartKind.BarStacked or ChartKind.BarPercent => 297,
        >= ChartKind.Column and <= ChartKind.Bar3DPercent => 286,
        >= ChartKind.Line and < ChartKind.LineMarkers => 227,
        >= ChartKind.LineMarkers and <= ChartKind.LineMarkersPercent => 332,
        ChartKind.Pie3D or ChartKind.Pie3DExploded => 262,
        ChartKind.PieOfPie or ChartKind.BarOfPie => 333,
        >= ChartKind.Pie and <= ChartKind.DoughnutExploded => 251,
        >= ChartKind.Area and <= ChartKind.Area3DPercent => 276,
        ChartKind.Bubble or ChartKind.Bubble3D => 269,
        >= ChartKind.Scatter and <= ChartKind.ScatterLinesMarkers => 240,
        >= ChartKind.Radar and <= ChartKind.RadarFilled => 317,
        >= ChartKind.StockHighLowClose and <= ChartKind.StockVolumeOpenHighLowClose or ChartKind.Other => 322,
        ChartKind.Line3D or >= ChartKind.Surface and <= ChartKind.ContourWireframe => 307,
        ChartKind.Waterfall => 395,
        ChartKind.Funnel => 419,
        ChartKind.Treemap => 410,
        ChartKind.Sunburst => 381,
        ChartKind.BoxWhisker => 406,
        ChartKind.RegionMap => 494,
        ChartKind.Histogram or ChartKind.Pareto => 366,
        _ => 286,
    };

    /// <summary>Whether a style is the one new charts of some kind have: what is added to a chart looks as in these to begin with.</summary>
    public static bool IsUsual(int number) => number is 201 or 216 or 227 or 240 or 251 or 262 or 269 or 276 or 286 or 297 or 307 or 317 or 322 or 332 or 333;

    /// <summary>The numbers of the styles made for a kind of chart, the usual one first.</summary>
    public static IReadOnlyList<int> For(ChartKind kind) => Usual(kind) switch
    {
        201 => [.. Enumerable.Range(201, 15), 340],
        216 => [.. Enumerable.Range(216, 11), 341],
        227 => [.. Enumerable.Range(227, 13), 342],
        332 => [332, .. Enumerable.Range(228, 12), 342],
        240 => [.. Enumerable.Range(240, 11), 343],
        251 => [.. Enumerable.Range(251, 11), 344],
        262 => [.. Enumerable.Range(262, 7), 345],
        269 => [.. Enumerable.Range(269, 7), 343],
        276 => [.. Enumerable.Range(276, 10), 346],
        286 => [.. Enumerable.Range(286, 11), 347],
        297 => [.. Enumerable.Range(297, 10), 348],
        307 => [.. Enumerable.Range(307, 10), 350],
        317 => [.. Enumerable.Range(317, 5)],
        333 => [.. Enumerable.Range(333, 7)],
        366 => [.. Enumerable.Range(366, 9)],
        381 => [.. Enumerable.Range(381, 9)],
        395 => [.. Enumerable.Range(395, 6)],
        406 => [.. Enumerable.Range(406, 4)],
        410 => [.. Enumerable.Range(410, 9)],
        419 => [419, .. Enumerable.Range(423, 8)],
        494 => [.. Enumerable.Range(494, 4)],
        _ => [.. Enumerable.Range(322, 10), 351],
    };
}
