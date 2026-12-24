using System.Globalization;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Cube;

// Charts on the data model that show no table of a sheet.
sealed partial class ModelMoreSteps
{
    void Charts()
    {
        var (book, sheet) = Orders(700);
        book.History.Begin("Chart");
        var chart = sheet.AddPivotChart(ChartKind.Column, book.Model, "E2:L17");
        var table = chart.PivotTable!;
        Is("a table behind the chart", ("PivotChartTable1", false), (table.Name, table.OnSheet));
        Is("the sheet has none", 0, book.PivotTables.Count);
        Is("the workbook has it", 1, book.SheetlessPivotTables.Count);
        Is("empty", "", Plotted(chart));
        table.AddRowField("Orders[Item]");
        Is("without values", "", Plotted(chart));
        table.AddDataField("Orders[Amount]");
        const string items = "Total: Ink=767, Pen=413";
        Is("a value", items, Plotted(chart));
        table.AddDateFields("Orders[Day]", columns: true);
        Is("years beside", "2024: Ink=23, Pen=23; 2025: Ink=329, Pen=175; 2026: Ink=415, Pen=215", Plotted(chart));
        Is("its values are those of the table", Plotted(chart), Laid(table));
        table.Field("Orders[Item]")!.ShowOnly("Pen");
        Is("one item", "Pen", string.Join(",", Categories(chart)));
        table.Field("Orders[Item]")!.ClearFilters();

        // Kinds, names and what is refused.
        var (other, none) = (Orders(3), Workbook.Create("A"));
        chart.Kind = ChartKind.Line;
        Is("lines", Laid(table), Plotted(chart));
        Refused<InvalidOperationException>("points by two numbers", () => sheet.AddPivotChart(ChartKind.Scatter, book.Model, "E20:L30"));
        Refused<InvalidOperationException>("the name again", () => sheet.AddPivotChart(ChartKind.Column, book.Model, "E20:L30", "pivotcharttable1"));
        Refused<ArgumentException>("another workbook's model", () => sheet.AddPivotChart(ChartKind.Column, other.Book.Model, "E20:L30"));
        Refused<InvalidOperationException>("no tables in the model", () => none.Sheets[0].AddPivotChart(ChartKind.Column, none.Model, "A1:B2"));
        Refused<InvalidOperationException>("cleared as a table of a sheet", table.Remove);
        Is("one chart after what was refused", (1, 1), (sheet.Charts.Count(), book.SheetlessPivotTables.Count));

        // The model changes, and the chart with it.
        book.Sheets.First(s => s.Name == "Data")["C2"] = 1010;
        book.RefreshPivotTables();
        Is("refreshed", 2180d, chart.Root.Descendants().Where(e => e.Name.LocalName == "val").Descendants().Where(e => e.Name.LocalName == "v").Sum(e => double.Parse(e.Value, CultureInfo.InvariantCulture)));
        var shown = Plotted(chart);

        using var file = new MemoryStream();
        book.Save(file);
        var again = Workbook.Open(file.ToArray());
        var reopened = again.Sheets[0].Charts.Single();
        Is("reopened: the chart", shown, Plotted(reopened));
        var behind = reopened.PivotTable!;
        Is("reopened: the table", ("PivotChartTable1", shown), (behind.Name, Laid(behind)));
        behind.ColumnFields.ToList().ForEach(f => f.Orientation = PivotAxis.None);
        Is("reopened: a field less", shown.Length > Plotted(reopened).Length && Plotted(reopened).StartsWith("Total: Ink=", StringComparison.Ordinal), true);
        reopened.Drawing.Delete();
        Is("the table goes with its chart", (0, 0), (again.SheetlessPivotTables.Count, again.PivotCaches.Count));
        Is("nothing left of it", 0, again.Package.PartNames.Count(p => p.Contains("pivot", StringComparison.OrdinalIgnoreCase)));

        book.History.Undo();
        Is("undone", (0, 0), (sheet.Charts.Count(), book.SheetlessPivotTables.Count));
        book.History.Redo();
        Is("done again", shown, Plotted(sheet.Charts.Single()));

        var second = sheet.AddPivotChart(ChartKind.Pie, book.Model, "E20:L35", "Second");
        second.PivotTable!.AddRowField("Orders[Item]");
        second.PivotTable!.AddDataField("Orders[Amount]");
        Is("two tables", "PivotChartTable1, Second", string.Join(", ", book.SheetlessPivotTables.Select(t => t.Name)));
        sheet.Charts.First().Drawing.Delete();
        Is("the other stays", "Second", string.Join(", ", book.SheetlessPivotTables.Select(t => t.Name)));
        book.DeleteSheet(sheet);
        Is("a sheet takes the tables of its charts with it", 0, book.SheetlessPivotTables.Count);
    }

    static IEnumerable<string> Categories(Chart chart) => chart.Root.Descendants().First(e => e.Name.LocalName == "cat").Descendants().Where(e => e.Name.LocalName == "v").Select(e => e.Value);

    /// <summary>What a chart shows: "2025: Pen=1, Ink=2; 2026: …".</summary>
    static string Plotted(Chart chart) => string.Join("; ", chart.Root.Descendants().Where(e => e.Name.LocalName == "ser").Select(s =>
    {
        XElement Part(string name) => s.Elements().First(e => e.Name.LocalName == name);
        var names = Part("cat").Descendants().Where(e => e.Name.LocalName == "pt").ToDictionary(p => (int)p.Attribute("idx")!, p => p.Value);
        return Part("tx").Value + ": " + string.Join(", ", Part("val").Descendants().Where(e => e.Name.LocalName == "pt").Select(p => $"{names[(int)p.Attribute("idx")!]}={p.Value}"));
    }));

    /// <summary>What a table with a line of labels above and one before its values shows, in the words of <see cref="Plotted"/>.</summary>
    static string Laid(PivotTable table)
    {
        var (place, sheet) = (table.TableRange, table.Sheet);
        var (columns, rows) = (place.Columns - 2, place.Rows - 3);
        return string.Join("; ", Enumerable.Range(1, columns).Select(c => $"{sheet.Text(place.Row + 1, place.Column + c)}: " + string.Join(", ", Enumerable.Range(2, rows).Where(r => sheet[place.Row + r, place.Column + c].IsNumber)
            .Select(r => $"{sheet.Text(place.Row + r, place.Column)}={sheet[place.Row + r, place.Column + c].Number.ToString("R", CultureInfo.InvariantCulture)}"))));
    }
}
