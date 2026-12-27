using System.Globalization;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The formats charts of Excel 4 and 5 were chosen from: the galleries of the commands GALLERY.…, which add to what the chart has, and those of the chart wizard (ChartWizard, AutoFormat,
/// CHART.WIZARD), which say its grid anew (all measured: tools' probes of today's Excel). Each is a line of words: the kind as ChartType has it, then
/// C V S and c v s, the grid of the categories, values and series and the finer one, with - before what goes; drop, hilo, updown, joined for lines and bars between the points;
/// log, logs for logarithmic values, or both axes; gap:n, overlap:n; vary for a color of its own for each point; bare for series without lines, drawn for those with them, smooth for curves, black for
/// black edges;
/// right and free for right angles; first:n, all:n for slices pulled out; named, valued, called, percent for what the labels say; unnamed for a net without names around it.
/// </summary>
static class ChartGalleries
{
    static readonly string[] Bars = ["57", "57", "58 V overlap:100", "57 V overlap:30", "59 V overlap:100", "57 V", "57 valued", "57 gap:0", "58 joined overlap:100", "59 joined overlap:100"];

    static readonly string[] Pies = ["5", "5 black called", "5 first:25", "69", "5 called", "5 percent", "5 called percent"];

    /// <summary>The formats of the wizard by its numbers for the types.</summary>
    static readonly Dictionary<int, string[]> formats = new()
    {
        [1] = ["76", "77", "76 drop", "76 C V", "76 named"],
        [2] = Bars,
        [3] = [.. Bars.Select(f => Uprightly(f))],
        [4] = ["65", "4", "65 bare", "65 V", "65 C V", "65 V v log", "65 bare hilo", "88 V", "89 V", "4 smooth"],
        [-4169] = ["-4169", "74", "-4169 C V", "-4169 V v log", "-4169 C c V v logs", "75 C"],
        [-4151] = ["81", "-4151", "-4151", "-4151 V", "-4151 V v log", "82"],
        [-4098] = ["78 right", "78 right named", "78 right drop", "78 right C V", "78 free", "78 free C V", "78 free C", "78 right"],
        [-4099] = ["60 right", "61 right", "62 right", "60 right V", "60 right"],
        [-4100] = ["54 right", "55 right", "56 right", "54 right V", "-4100", "-4100 C V S", "-4100 C S", "54 right"],
        [-4101] = ["-4101", "-4101 C V", "-4101 C", "-4101 V v log"],
        [-4103] = ["83 V", "84 V", "85 V", "86 V"],
        [5] = Pies,
        [-4102] = [.. Pies.Select(f => f.StartsWith("69", StringComparison.Ordinal) ? "70" : "-4102" + f[1..])],
        // Rings come with their parts pulled out, whatever the number says of that (measured).
        [-4120] = [.. Pies.Select(f => "80" + (f.StartsWith("69", StringComparison.Ordinal) || f.Contains("first", StringComparison.Ordinal) ? "" : f[1..]))],
    };

    static string Uprightly(string format) => (int.Parse(format.AsSpan(0, 2), CultureInfo.InvariantCulture) - 6).ToString(CultureInfo.InvariantCulture) + format[2..];

    static readonly string[] Lying = ["57 gap:150 overlap:0", "57 vary", "58 overlap:-100", "57 overlap:-30", "59 overlap:-100", "57 C", "57", "57 gap:0", "58 joined overlap:-100", "59 joined overlap:-100"];

    static readonly string[] Round = ["5", "5", "5 first:25", "5 all:25", "5", "5", "5"];

    static readonly Dictionary<string, string[]> galleries = new(StringComparer.Ordinal)
    {
        ["AREA"] = ["76", "77", "76 drop", "76 C", "76"],
        ["BAR"] = Lying,
        ["COLUMN"] = [.. Lying.Select(Uprightly)],
        ["LINE"] = ["65", "4", "65 bare", "4", "4 C", "4 log", "4 hilo", "88 drawn", "89 drawn", "4"],
        ["RADAR"] = ["81", "-4151 unnamed", "-4151 unnamed", "-4151 unnamed", "-4151 unnamed", "82"],
        ["SCATTER"] = ["-4169", "75", "-4169", "-4169 C c log", "-4169 C c V v logs", "73"],
        ["PIE"] = Round,
        ["DOUGHNUT"] = Round,
        ["3D.PIE"] = [.. Round.Select(f => "-4102" + f[1..])],
        ["3D.AREA"] = ["78", "78", "78 drop", "78 C", "-4098", "-4098 C V S", "-4098 C V S", "78"],
        ["3D.BAR"] = ["60", "61", "62", "60 C -V", "60 C -V"],
        ["3D.COLUMN"] = ["54", "55", "56", "54", "-4100", "-4100 C V S", "-4100 C S -V", "54 C -V"],
        ["3D.LINE"] = ["-4101", "-4101 C V S", "-4101 C S -V", "-4101 C S -V v log"],
        ["3D.SURFACE"] = ["83"],
    };

    /// <summary>The types the wizard's numbers 1 to 15 mean in CHART.WIZARD.</summary>
    static readonly int[] wizard = [1, 2, 3, 4, 5, -4151, -4169, -4111, -4098, -4099, -4100, -4101, -4102, -4103, -4120];

    /// <summary>The type CHART.WIZARD and CREATE.OBJECT mean by a number.</summary>
    public static int TypeOf(int number) => number is >= 1 and <= 15 ? wizard[number - 1] : throw ExcelErrors.Invalid();

    /// <summary>GALLERY.name(number): the chart takes the kind and what else the format says, and keeps the rest.</summary>
    public static async ValueTask ChooseAsync(ChartObject chart, string gallery, int number)
    {
        var known = galleries[gallery];
        var count = chart.Chart.Series.Count;
        if (number < 1 || number > known.Length || gallery == "LINE" && number == 9 && count != 4)
        {
            // The others of surfaces are errors, but the chart is one then (measured).
            if (gallery == "3D.SURFACE" && number is >= 2 and <= 4)
                await ApplyAsync(chart, known[0], false);
            throw ExcelErrors.Invalid();
        }
        await ApplyAsync(chart, gallery == "LINE" && number == 8 && count != 3 ? "4 hilo" : known[number - 1], false);
        if (Number(known[number - 1]) is var kind && chart.IsDeep)
        {
            await Put(chart, "RightAngleAxes", false);
            await Put(chart, "Elevation", 15);
            await Put(chart, "Rotation", kind == -4102 ? 0 : 20);
            await Put(chart, "Perspective", 30);
            await Put(chart, "AutoScaling", true);
        }
    }

    /// <summary>A format of the wizard: the kind, the grid as it says, and the rest. A number beyond the last sets the type alone (measured).</summary>
    public static async ValueTask FormatAsync(ChartObject chart, int type, int number)
    {
        if (type == -4111)
        {
            await CombineAsync(chart, number, true);
            return;
        }
        var known = formats[type];
        // The next number after the last gives the kind alone, whatever the grid is; any further one the first format (measured).
        if (number == known.Length + 1)
        {
            await ApplyAsync(chart, type switch { 1 => "1", 2 => "57", 3 => "51", 4 => "65", 5 => "5", -4169 => "72", -4151 => "81", -4098 => "78", -4099 => "60", -4100 => "54", -4101 => "-4101 -V", -4102 => "70", -4103 => "83", _ => "80" }, false);
            return;
        }
        var format = known[number >= 1 && number <= known.Length ? number - 1 : 0];
        // Highest, lowest and last values are three series, with the first ones before them four; others get lines and their grid (measured).
        if (type == 4 && (number == 8 && chart.Chart.Series.Count != 3 || number == 9 && chart.Chart.Series.Count != 4))
            format = "65 V";
        await ApplyAsync(chart, format, true);
    }

    /// <summary>Whether the wizard has formats for a type.</summary>
    public static bool Has(int type) => type == -4111 || formats.ContainsKey(type);

    static int Number(string format) => int.Parse(format.Split(' ')[0], CultureInfo.InvariantCulture);

    /// <summary>COMBINATION(number) and the wizard's combinations: the later half of the series are lines over the others.</summary>
    /// <returns>False where the chart has not the series for it.</returns>
    public static async ValueTask<bool> CombineAsync(ChartObject chart, int number, bool sets = false)
    {
        var count = chart.Chart.Series.Count;
        if (number is 5 or 6)
        {
            // Volumes with the values of shares: four series, or five with the first values.
            if (count != number - 1)
                return false;
            await Put(chart, "ChartType", number == 5 ? 90 : 91);
            await Put(Part(chart, "Axes", 2, 2), "HasMajorGridlines", false);
            return true;
        }
        if (number is < 1 or > 6)
            return false;
        await ApplyAsync(chart, number switch { 3 => "65", 4 => "76", _ => "51" }, true);
        await OverlayAsync(chart, number == 4 ? 51 : 65, number is 2 or 3);
        if (number is 2 or 3 && count > 1)
        {
            await PutAt(chart, "HasAxis", true, 2, 2);
            await PutAt(chart, "HasAxis", false, 1, 2);
        }
        return true;
    }

    /// <summary>The later half of the series get another kind, on second axes where said.</summary>
    public static async ValueTask OverlayAsync(ChartObject chart, int kind, bool isSecond)
    {
        var count = chart.Chart.Series.Count;
        for (var i = count - count / 2; i < count; i++)
        {
            var series = Part(chart, "SeriesCollection", i + 1);
            if (isSecond)
                await Put(series, "AxisGroup", 2);
            await Put(series, "ChartType", kind);
        }
    }

    static async ValueTask ApplyAsync(ChartObject chart, string format, bool sets)
    {
        var words = format.Split(' ');
        var kind = Number(format);
        if (!sets && chart.Chart.Groups.Count > 1 && !Charts.ChartMarkup.IsStock(chart.Chart.Kind))
        {
            // In a chart of several kinds the main one alone changes (measured).
            var main = chart.Chart.Groups[0].Series.Select(s => s.Index).ToList();
            foreach (var index in main)
                await Put(Part(chart, "SeriesCollection", index + 1), "ChartType", kind);
        }
        else
            await Put(chart, "ChartType", kind);

        bool Says(string word) => words.Contains(word);
        async ValueTask Grid(string major, string minor, int type)
        {
            if (!chart.Call("HasAxis", type, 1).ToBoolean())
                return;
            var axis = Part(chart, "Axes", type, 1);
            if (Says(major) || sets || Says("-" + major))
                await Put(axis, "HasMajorGridlines", Says(major));
            if (Says(minor) || sets && type != 3)
                await Put(axis, "HasMinorGridlines", Says(minor));
        }
        await Grid("C", "c", 1);
        await Grid("V", "v", 2);
        await Grid("S", "s", 3);
        if (Says("log") || Says("logs"))
            await Put(Part(chart, "Axes", 2, 1), "ScaleType", -4133);
        if (Says("logs"))
            await Put(Part(chart, "Axes", 1, 1), "ScaleType", -4133);
        if (Says("right") || Says("free"))
            await Put(chart, "RightAngleAxes", Says("right"));

        var group = Part(chart, "ChartGroups", 1);
        foreach (var word in words)
        {
            if (word.StartsWith("gap:", StringComparison.Ordinal))
                await Put(group, "GapWidth", After(word));
            else if (word.StartsWith("overlap:", StringComparison.Ordinal))
                await Put(group, "Overlap", After(word));
            else if (word switch { "drop" => "HasDropLines", "hilo" => "HasHiLoLines", "joined" => "HasSeriesLines", "vary" => "VaryByCategories", _ => null } is { } member)
                await Put(group, member, true);
        }
        if (Says("unnamed"))
            await Put(group, "HasRadarAxisLabels", false);

        for (var i = 1; i <= chart.Chart.Series.Count; i++)
        {
            var series = Part(chart, "SeriesCollection", i);
            if (Says("bare") || Says("drawn"))
                await Put(Part(series, "Border"), "LineStyle", Says("bare") ? -4142 : -4105);
            if (Says("smooth"))
                await Put(series, "Smooth", true);
            if (Says("black"))
                await Put(Part(series, "Border"), "ColorIndex", 1);
            foreach (var word in words)
            {
                if (word.StartsWith("all:", StringComparison.Ordinal))
                    await Put(series, "Explosion", After(word));
                else if (word.StartsWith("first:", StringComparison.Ordinal) && Part(series, "Points").Call("Count").ToInt32() > 0)
                    await Put(Part(series, "Points", 1), "Explosion", After(word));
            }
            if (Says("named") || Says("valued") || Says("called") || Says("percent"))
                await Do(series, "ApplyDataLabels", 2, false, VbaMissing, VbaMissing, Says("named"), Says("called"), Says("valued"), Says("percent"), false);
        }
    }

    static FreeSlate.Vba.VbaValue VbaMissing => FreeSlate.Vba.VbaValue.Missing;

    static int After(string word) => int.Parse(word.AsSpan(word.IndexOf(':') + 1), CultureInfo.InvariantCulture);
}
