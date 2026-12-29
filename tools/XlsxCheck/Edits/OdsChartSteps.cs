using System.IO.Compression;
using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Edits;

/// <summary>Charts in OpenDocument: what they are filled with, how far one sees through, and the title Excel makes, there and back.</summary>
public sealed class OdsChartSteps : SmallSteps
{
    public override string Name => "looks of charts in .ods";

    static string Told(GradientFill? fill) => fill == null ? "none"
        : (fill.Path ? $"around {fill.Left:0.##} {fill.Top:0.##}" : $"at {fill.Degree:0.##}") + ": " + string.Join(" ", fill.Stops.Select(s => $"{s.Position:0.##} {s.Color.Argb & 0xFFFFFF:X6}"));

    public override void Run(string folder)
    {
        var file = Path.Combine(folder, "charts.ods");
        var (red, blue) = (StyleColor.FromRgb(0xFF0000), StyleColor.FromRgb(0x0000FF));
        GradientFill[] fills = [.. new double[] { 0, 30, 90, 135, 270 }.Select(degree => new GradientFill { Degree = degree, Stops = [new(0, red), new(1, blue)] }), new() { Path = true, Left = 0.2, Right = 0.8, Top = 0.7, Bottom = 0.3, Stops = [new(0, red), new(1, blue)] }];
        using (var book = Workbook.Create("Plan"))
        {
            var sheet = book.Sheets[0];
            for (var i = 0; i < 4; i++)
                (sheet[i, 0], sheet[i, 1], sheet[i, 2]) = ("row " + i, 3 + i * 2, 9 - i);
            foreach (var fill in fills)
                sheet.AddChart(ChartKind.Column, "A1:C4", 150, 10, 200, 150).Look.Gradient = fill;
            var chart = sheet.AddChart(ChartKind.Column, "A1:C4", 150, 10, 200, 150);
            chart.Style = 209;
            chart.Look.Fill = blue;
            chart.Look.Transparency = 0.7;
            chart.Series[0].Look.Pattern = new PatternFill(ShapePattern.WideDiagonalUp, red, StyleColor.FromRgb(0xFFFFFF));
            chart.Series[1].Look.Gradient = fills[2];
            book.Save(file);
        }
        using (var book = Workbook.Open(file))
        {
            var charts = book.Sheets[0].Charts.ToList();
            Is("charts", fills.Length + 1, charts.Count);
            // OpenDocument has angles as they are drawn: Office's go with the sides of the chart, 200 by 150 points here.
            string[] drawn = [Told(fills[0]), Told(fills[1]).Replace("at 30:", $"at {37.59:0.##}:", StringComparison.Ordinal), Told(fills[2]), Told(fills[3]).Replace("at 135:", $"at {126.87:0.##}:", StringComparison.Ordinal), "at 90: 0 0000FF 1 FF0000", Told(fills[5])];
            for (var i = 0; i < fills.Length; i++)
                Is($"gradient {i + 1}", drawn[i], Told(charts[i].Look.Gradient));
            var last = charts[^1];
            Is("title", "Chart Title", last.Title);
            Is("seen through", (0.7, 0x0000FFu), (Math.Round(last.Look.Transparency, 2), last.Look.Fill!.Value.Argb & 0xFFFFFF));
            // A pattern is a small picture that is laid side by side, and comes back as what it was.
            Is("pattern", (ShapePattern.WideDiagonalUp, 0xFF0000u, 0xFFFFFFu), last.Series[0].Look.Pattern is { } pattern ? (pattern.Pattern, (pattern.Foreground?.Argb ?? 0) & 0xFFFFFF, (pattern.Background?.Argb ?? 0) & 0xFFFFFF) : default);
            Is("gradient of a series", Told(fills[2]), Told(last.Series[1].Look.Gradient));
        }
        MadeUp(folder);
    }

    /// <summary>The title Excel makes up of the name of the only series, which a file says nothing of: it is written as it shows, and becomes the chart's own once something about it changes.</summary>
    void MadeUp(string folder)
    {
        var (file, other) = (Path.Combine(folder, "title.xlsx"), Path.Combine(folder, "title.ods"));
        using (var book = Workbook.Create("Plan"))
        {
            var sheet = book.Sheets[0];
            for (var i = 0; i < 4; i++)
                (sheet[i, 0], sheet[i, 1]) = ("row " + i, 3 + i);
            sheet[0, 1] = "North";
            sheet.AddChart(ChartKind.Column, "A1:B4", 150, 10, 200, 150);
            book.Save(file);
        }
        using (var package = ZipFile.Open(file, ZipArchiveMode.Update))
        {
            var part = package.Entries.First(e => e.FullName.StartsWith("xl/charts/chart", StringComparison.Ordinal));
            string said;
            using (var reader = new StreamReader(part.Open()))
                said = reader.ReadToEnd();
            part.Delete();
            using var writer = new StreamWriter(package.CreateEntry(part.FullName).Open());
            writer.Write(Regex.Replace(said, "<c:title>.*?</c:title>(?=<c:autoTitleDeleted)", "", RegexOptions.Singleline));
        }
        using (var book = Workbook.Open(file))
        {
            var chart = book.Sheets[0].Charts.Single();
            Is("no title of its own", null, chart.Title);
            Is("letters of the one made up", (null, false), ((object?)chart.TitleText.FontSize, chart.TitleText.Bold));
            book.Save(other);
            chart.TitleText.FontSize = 20;
            Is("its own once it changes", ("North", 20.0), (chart.Title, chart.TitleText.FontSize ?? 0));
        }
        using (var book = Workbook.Open(other))
        {
            var chart = book.Sheets[0].Charts.Single();
            Is("the one made up in .ods", ("North", 18.0, true), (chart.Title, chart.TitleText.FontSize ?? 0, chart.TitleText.Bold));
        }
    }
}
