using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Edits;

/// <summary>Shapes that stand in charts: made, moved, grouped, copied, taken back and saved. What Excel's file says after such steps is held in questions/make/62.</summary>
public sealed class ChartShapeSteps : SmallSteps
{
    public override string Name => "shapes in charts";

    // In whole points: an .xls has places in parts of 4000 of the chart.
    static string All(Chart chart) => string.Join("; ", chart.Shapes.Select(d => string.Create(CultureInfo.InvariantCulture, $"{d.Name} {d.Left:0},{d.Top:0} {d.Width:0}x{d.Height:0}")));

    static string Counts(Workbook book) => string.Join(' ', book.Sheets.SelectMany(s => s.Charts).Select(c => c.Shapes.Count));

    static int Parts(Workbook book) => book.Package.PartNames.Count(n => n.StartsWith("/xl/drawings/drawing", StringComparison.OrdinalIgnoreCase));

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Plan");
        var sheet = book.Sheets[0];
        for (var i = 0; i < 4; i++)
            (sheet[i, 0], sheet[i, 1]) = ("abcd"[i].ToString(), 3 + i * 2 % 5);
        var chart = sheet.AddChart(ChartKind.Column, "A1:B4", 150, 10, 300, 200);
        Is("a new chart has none", (0, 1), (chart.Shapes.Count, Parts(book)));

        // One step of the history each, and back.
        void Step(string name, Action step)
        {
            book.History.Begin(name);
            step();
        }
        Step("one", () => chart.AddShape("ellipse", 20, 20, 60, 40, "Eins"));
        Step("two", () => chart.AddTextBox("Zwei", 100, 20, 60, 40));
        Is("two made", "Oval 1 20,20 60x40; TextBox 2 100,20 60x40", All(chart));
        Is("their part", 2, Parts(book));
        var (one, two) = (chart.Shapes[0], chart.Shapes[1]);
        Is("stands in the chart, and on its sheet", (chart.Drawing.Name, "Plan"), (one.InChart?.Drawing.Name, one.Sheet.Name));
        Is("not among the sheet's", 1, sheet.Drawings.Count);
        Step("moved", () => one.Place(50, 60, 60, 40));
        Step("grouped", () => chart.GroupShapes(one, two));
        Is("a group", "Group 3 50,20 110x80", All(chart));
        var back = new List<string>();
        for (var i = 0; i < 4; i++)
        {
            book.History.Undo();
            back.Add(All(chart));
        }
        Is("taken back", "Oval 1 50,60 60x40; TextBox 2 100,20 60x40|Oval 1 20,20 60x40; TextBox 2 100,20 60x40|Oval 1 20,20 60x40|", string.Join('|', back));
        Is("with the part", 1, Parts(book));
        for (var i = 0; i < 4; i++)
            book.History.Redo();
        Is("and done again", "Group 3 50,20 110x80", All(chart));

        // Beyond the edges a shape cannot go.
        var corner = chart.AddShape("rect", 290, 190, 50, 40);
        Is("held in the chart", (250.0, 160.0), (corner.Left, corner.Top));
        corner.Width = 400;
        Is("no wider than it", (0.0, 300.0), (corner.Left, corner.Width));
        chart.Drawing.Width = 600;
        Is("goes with the chart's size", "Group 3 100,20 220x80; Rectangle 4 0,160 600x40", All(chart));
        corner.Place(10, 10, 100, 20);
        corner.Placement = DrawingPlacement.Move;
        chart.Drawing.Width = 300;
        Is("or keeps its own", "Group 3 50,20 110x80; Rectangle 4 5,10 100x20", All(chart));
        corner.Rotation = 90;
        // The box it stands in now is held in the chart, too.
        Is("turned upright", (5.0, 40.0, 100.0, 20.0, 90.0), (corner.Left, corner.Top, corner.Width, corner.Height, corner.Rotation));
        corner.Delete();

        // Copies: into the chart, out of it, with it and with its sheet.
        chart.Shapes[0].CopyTo(sheet, 5, 300);
        sheet.Drawings[^1].CopyTo(chart, 5, 100);
        Is("out and in again", (2, 2), (sheet.Drawings.Count, chart.Shapes.Count));
        Refused<InvalidOperationException>("a chart in a chart", () => chart.Drawing.CopyTo(chart, 0, 0));
        Refused<InvalidOperationException>("a group of a chart's and a sheet's", () => chart.GroupShapes(chart.Shapes[0], sheet.Drawings[^1]));
        chart.Drawing.CopyTo(sheet, 500, 10);
        var copy = book.CopySheet(sheet, after: sheet);
        Is("copied with chart and sheet", "2 2 2 2", Counts(book));
        copy.Charts.First().Shapes[0].Delete();
        copy.Charts.First().Shapes[0].Delete();
        Is("one's own shapes", "2 2 0 2", Counts(book));
        // The part of the last is free now: a copy that gets its name gets the shapes it is a copy of.
        chart.Drawing.CopyTo(copy, 10, 400);
        Is("a copy in the place of a part that went", "2 2 0 2 2", Counts(book));

        foreach (var ending in new[] { "xlsx", "xlsb", "xls" })
        {
            var path = Path.Combine(folder, "shapes." + ending);
            book.Save(path);
            using var again = Workbook.Open(path);
            Is("saved as ." + ending, "2 2 0 2 2", Counts(again));
            Is("in their places in it", "Group 3 50,20 110x80; Group 5 5,100 110x80", All(again.Sheets[0].Charts.First()));
        }

        // The kinds known for long keep them, the newer ones have no place for them.
        chart.Kind = ChartKind.Pie;
        Is("in a pie", 2, chart.Shapes.Count);
        Step("newer", () => chart.Kind = ChartKind.Waterfall);
        Is("a newer kind", 0, chart.Shapes.Count);
        Refused<InvalidOperationException>("a shape in it", () => chart.AddShape("rect", 1, 1, 10, 10));
        book.History.Undo();
        Is("and back", (ChartKind.Pie, 2), (chart.Kind, chart.Shapes.Count));

        // A shape in a chart shows a cell as one on the sheet does.
        var linked = chart.AddShape("rect", 10, 10, 80, 20);
        linked.Formula = "Plan!$A$3";
        sheet[2, 0] = "neu";
        Is("shows a cell", "neu", linked.Text);
        sheet.InsertRows(0);
        Is("which is followed", ("Plan!$A$4", "neu"), (linked.Formula, linked.Text));
    }
}
