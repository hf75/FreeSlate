using System.Text.RegularExpressions;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Edits;

/// <summary>The pages of a workbook as HTML: what is drawn stands in a canvas of SVG and boxes outside of one, else a browser shows nothing of them.</summary>
public sealed partial class HtmlSteps : SmallSteps
{
    public override string Name => "pages as HTML";

    static readonly HashSet<string> Boxes = ["div", "section", "main", "span", "p"];
    static readonly HashSet<string> Drawn = ["g", "path", "rect", "text", "tspan", "line", "circle", "ellipse", "use", "image", "defs", "polygon", "polyline", "pattern", "clipPath"];

    [GeneratedRegex("<(/?)([a-zA-Z]+)(?:\"[^\"]*\"|[^>\"])*?(/?)>")]
    private static partial Regex Tags();

    /// <summary>The elements that stand where a browser does not show them, each once with what it stands in.</summary>
    static string Misplaced(string html)
    {
        var open = new Stack<string>();
        var told = new SortedSet<string>(StringComparer.Ordinal);
        foreach (Match tag in Tags().Matches(html[html.IndexOf("<body", StringComparison.Ordinal)..]))
        {
            var name = tag.Groups[2].Value;
            if (tag.Groups[1].Length > 0)
            {
                if (open.TryPop(out var last) && last != name)
                    told.Add($"{last} closed by {name}");
                continue;
            }
            if (Drawn.Contains(name) && !open.Contains("svg") || Boxes.Contains(name) && open.Contains("svg"))
                told.Add($"{name} in {(open.TryPeek(out var around) ? around : "nothing")}");
            if (tag.Groups[3].Length == 0)
                open.Push(name);
        }
        return string.Join(", ", told);
    }

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Plan");
        var sheet = book.Sheets[0];
        for (var i = 0; i < 6; i++)
            (sheet[i, 0], sheet[i, 1]) = ("row " + i, 3 + i * 2 % 5);
        sheet[7, 0] = "Alone";
        sheet.Format("A1:B1", new FormatChange { Bold = true });
        var chart = sheet.AddChart(ChartKind.Column, "A1:B6", 150, 10, 200, 150);
        chart.Title = "Heights";
        chart.AddShape("ellipse", 20, 20, 60, 40, "Inside");
        sheet.AddChart(ChartKind.Waterfall, "A1:B6", 150, 170, 200, 150);
        sheet.AddShape("rect", 10, 200, 80, 40, "Beside").Rotation = 20;
        sheet.Group(sheet.AddShape("rect", 10, 260, 30, 20), sheet.AddShape("ellipse", 50, 260, 30, 20));
        foreach (var scale in new[] { 100, 50, 130 })
        {
            sheet.PageSetup = sheet.PageSetup with { Scale = scale };
            var html = XlsxConverter.ToHtml(book);
            Is($"at {scale} %", "", Misplaced(html));
            Is($"texts at {scale} %", "Alone Heights Inside Beside", string.Join(' ', new[] { "Alone", "Heights", "Inside", "Beside" }.Where(w => html.Contains($">{w}<", StringComparison.Ordinal))));
        }
        sheet.PageSetup = sheet.PageSetup with { Scale = 100, GridLines = true, Headings = true };
        Is("with gridlines and headings", "", Misplaced(XlsxConverter.ToHtml(book)));
    }
}
