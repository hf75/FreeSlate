using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Checks;

/// <summary>Charts of pivot tables on sheets that programs make, the lines of the tables and the default layout (what Excel says of the same see vbaexcel3/27-pivotlines and 28-pivotcharts).</summary>
sealed class PivotChartSteps : SmallSteps
{
    public override string Name => "pivotcharts";

    static string Told(Chart chart)
    {
        // What the file holds of the values, as other programs read it.
        System.Xml.Linq.XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        return string.Join("; ", chart.Root.Descendants(c + "ser").Select(s => s.Element(c + "tx")?.Descendants(c + "v").FirstOrDefault()?.Value + "=" + string.Join(",", s.Element(c + "val")!.Descendants(c + "v").Select(v => v.Value))));
    }

    static string Lines(IReadOnlyList<PivotLine> lines) => string.Join(" ", lines.Select(l => $"{l.Kind}:{string.Join("/", l.Items.Select(i => i.Name))}@{string.Join("+", l.Cells)}"));

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        string[] regions = ["North", "South"], cities = ["Aix", "Bonn", "Cork", "Derry"];
        foreach (var (text, i) in new[] { "Region", "City", "Year", "Sales", "Cost" }.Select((t, i) => (t, i)))
            sheet[0, i] = text;
        for (var i = 0; i < 12; i++)
            (sheet[i + 1, 0], sheet[i + 1, 1], sheet[i + 1, 2], sheet[i + 1, 3], sheet[i + 1, 4]) = (regions[i % 2], cities[i % 4], 2020 + i / 4 % 2, i + 1, 2 * (i + 1));
        var table = sheet.AddPivotTable("H3", "Data!A1:E13", "P1");
        table.PlaceFields(["Region", "City"], ["Year"]);
        table.AddDataField("Sales", caption: "Sum S");

        Is("lines", "Items:North@H5 Items:North/Aix@H6 Items:North/Cork@H7 Items:South@H8 Items:South/Bonn@H9 Items:South/Derry@H10 GrandTotal:@H11", Lines(table.RowLines));
        Is("lines across", "Items:2020@I4 Items:2021@J4 GrandTotal:@K4", Lines(table.ColumnLines));

        var chart = sheet.AddPivotChart(ChartKind.Column, table, "M2:T18");
        const string First = "2020=10,14,12,16; 2021=5,7,6,8";
        Is("made", First, Told(chart));
        Is("its table", "P1", chart.PivotTable?.Name);
        Is("buttons at first", "All True", $"{chart.FieldButtons} {chart.ShowsFieldButtons}");
        Refused<InvalidOperationException>("a series of its own", () => chart.AddSeries());

        IEnumerable<string> Buttons(Chart c) => c.Layout.Parts.Where(p => p.Kind == ChartPartKind.FieldButton).Select(p => $"{p.Buttons}{p.Index}");
        Is("drawn", "Values0 Axis0 Axis1 Legend0", string.Join(" ", Buttons(chart)));
        chart.FieldButtons = ChartFieldButtons.Axis | ChartFieldButtons.Values;
        Is("some drawn", "Values0 Axis0 Axis1", string.Join(" ", Buttons(chart)));
        chart.ShowsFieldButtons = false;
        Is("none drawn", "", string.Join(" ", Buttons(chart)));
        chart.ShowsFieldButtons = true;
        Is("again", "Axis, Values, Opening", chart.FieldButtons.ToString());

        chart.Series[0].Kind = ChartKind.Line;
        table.SwapAxes();
        Is("axes exchanged", "North - Aix=10,5; North - Cork=14,7; South - Bonn=12,6; South - Derry=16,8", Told(chart));
        table.SwapAxes();
        Is("and back", First, Told(chart));
        Is("a line no more", "Column", chart.Series[0].Kind.ToString());

        book.History.Begin("Hide");
        table.Fields.First(f => f.SourceName == "City").Items.First(i => i.Name == "Bonn").Visible = false;
        Is("an item hidden", "2020=10,14,16; 2021=5,7,8", Told(chart));
        book.History.Undo();
        Is("undone", First, Told(chart));
        book.History.Redo();
        Is("done again", "2020=10,14,16; 2021=5,7,8", Told(chart));
        book.History.Undo();
        table = sheet.PivotTables[0];

        // Names are followed, and a copy of the sheet has a chart of the copy's table.
        table.Name = "Report";
        book.RenameSheet(sheet, "Data x");
        Is("renamed", "Report", chart.PivotTable?.Name);
        var copy = book.CopySheet(sheet, null);
        var other = copy.Charts.First();
        Is("copied", "Report True", $"{other.PivotTable?.Name} {ReferenceEquals(other.PivotTable?.Sheet, copy)}");
        copy.PivotTables[0].Clear();
        Is("the copy's table cleared", " | " + First, Told(other) + " | " + Told(chart));

        foreach (var (kind, bytes) in new[] { ("xlsx", book.ToArray()), ("xlsb", book.ToArray(WorkbookFormat.Binary)) })
        {
            using var again = Workbook.Open(bytes);
            var there = again.Sheets.First(s => s.Name == "Data x").Charts.First();
            Is(kind + " again", "Report " + First, there.PivotTable?.Name + " " + Told(there));
            Is(kind + " buttons", "Axis, Values, Opening True", $"{there.FieldButtons} {there.ShowsFieldButtons}");
            there.PivotTable!.Fields.First(f => f.SourceName == "Region").Orientation = PivotAxis.None;
            Is(kind + " follows", "2020=10,12,14,16; 2021=5,6,7,8", Told(there));
        }

        var plain = sheet.AddChart(ChartKind.Pie, "Data x!A1:B3", "M20:T30");
        Is("a chart of a cell of the table", "Report", sheet.AddChart(ChartKind.Pie, "Data x!H5", "M32:T44").PivotTable?.Name);
        Refused<InvalidOperationException>("buttons of an ordinary chart", () => plain.FieldButtons = ChartFieldButtons.Axis);
        Refused<Exception>("points of a table", () => sheet.AddPivotChart(ChartKind.Scatter, table, "M46:T58"));

        table.UseDefaultLayout();
        Is("default layout", "Compact", table.RowFields[0].Form.ToString());
        table.Remove();
        Is("the table gone", First + " ", Told(chart) + " " + chart.PivotTable?.Name);
        chart.AddSeries();
        Is("an ordinary one now", 3, chart.AllSeries.Count);
    }
}
