using System.Globalization;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Slicers;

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

    /// <summary>Slicers of a chart without a table of a sheet, beside such a table and alone, and the settings of a hierarchy's levels.</summary>
    void SlicedCharts()
    {
        var (book, sheet) = Orders(700);
        var orders = book.Model.Tables[0];
        orders.AddHierarchy("Path", orders["Item"]!, orders["Day"]!);
        var table = sheet.AddPivotTable("A3", book.Model, "First");
        table.AddRowField("Orders[Item]");
        table.AddDataField("Orders[Amount]");
        var chart = sheet.AddPivotChart(ChartKind.Column, book.Model, "E2:L17");
        chart.PivotTable!.AddRowField("Orders[Item]");
        chart.PivotTable!.AddDataField("Orders[Amount]");
        const string all = "Total: Ink=767, Pen=413";
        var filter = sheet.AddSlicer(table, "Orders[Item]", 300, 300).Cache;
        filter.Choose("Pen");
        Is("a chart no slicer is tied to", all, Plotted(chart));
        filter.AddPivotTable(chart.PivotTable!);
        Is("tied: it shows what is chosen", ("First PivotChartTable1", "Total: Pen=413"), (Tied(filter), Plotted(chart)));
        filter.Choose("Ink");
        Is("another choice", "Total: Ink=767", Plotted(chart));
        XNamespace x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
        foreach (var format in (WorkbookFormat[])[WorkbookFormat.OpenXml, WorkbookFormat.Binary])
        {
            using var again = Workbook.Open(book.ToArray(format));
            var (cache, shown) = (again.SlicerCaches[0], again.Sheets[0].Charts.Single());
            Is($"{format}: both are tied", "First PivotChartTable1", Tied(cache));
            Is($"{format}: the entry", "4294967295 PivotChartTable1", string.Join(" ", cache.Root.Descendants(x15 + "slicerCachePivotTables").Single().Elements().Single().Attributes().Select(a => a.Value)));
            cache.Choose("Pen");
            Is($"{format}: chosen there", "Total: Pen=413", Plotted(shown));
            cache.RemovePivotTable(shown.PivotTable!);
            // It keeps hidden what the slicer hid as long as it shows the field, as a table of a sheet does.
            Is($"{format}: let go", ("First", "Total: Pen=413", 0), (Tied(cache), Plotted(shown), cache.Root.Descendants(x15 + "slicerCachePivotTables").Count()));
            cache.ClearFilter();
            Is($"{format}: on its own", "Total: Pen=413", Plotted(shown));
        }

        // One the chart's table has alone, which goes with neither of them.
        var own = sheet.AddSlicer(chart.PivotTable!, "Orders[Day]", 300, 500).Cache;
        Is("of the chart alone", "PivotChartTable1", Tied(own));
        chart.Drawing.Delete();
        Is("the chart is gone", ("First", "", 0), (Tied(filter), Tied(own), book.SheetlessPivotTables.Count));

        // Each level of a hierarchy has its own order and its own way with what is without data.
        var path = book.AddSlicerCache(table, "Orders[Path]");
        var (items, days) = (sheet.AddSlicer(path, 500, 10, level: 1), sheet.AddSlicer(path, 500, 200, level: 2));
        path.CrossFilter = SlicerCrossFilter.Hidden;
        filter.Choose("Pen");
        Is("the items with data", ("Pen", 14), (string.Join(' ', items.Items.Select(i => i.Caption)), days.Items.Count));
        path.SetCrossFilter(1, SlicerCrossFilter.WithDataFirst);
        path.SetSortOrder(1, SlicerSortOrder.Descending);
        Is("one level shows them again", ("Pen Ink-", 14), (string.Join(' ', items.Items.Select(i => i.Caption + (i.HasData ? "" : "-"))), days.Items.Count));
        Is("what each says", (SlicerCrossFilter.WithDataFirst, SlicerCrossFilter.Hidden, SlicerSortOrder.Descending, SlicerSortOrder.Source), (path.CrossFilterOf(1), path.CrossFilterOf(2), path.SortOrderOf(1), path.SortOrderOf(2)));
        foreach (var format in (WorkbookFormat[])[WorkbookFormat.OpenXml, WorkbookFormat.Binary])
        {
            using var again = Workbook.Open(book.ToArray(format));
            var cache = again.SlicerCaches.Single(c => c.SourceName == "[Orders].[Path]");
            Is($"{format}: the levels", (1, 26, 0), (cache.Root.Descendants(x15 + "slicerCacheOlapLevelName").Count(), (int)cache.Root.Descendants(x15 + "slicerCacheOlapLevelName").Single().Attribute("count")!, cache.Root.Descendants().First(e => e.Name.LocalName == "level").Attributes().Count(a => a.Name.LocalName is "sortOrder" or "crossFilter")));
            Is($"{format}: and what they show", ("Pen Ink", 14), (string.Join(' ', again.Sheets[0].Slicers.First(s => s.Cache.Name == cache.Name && s.Level == 1).Items.Select(i => i.Caption)), again.Sheets[0].Slicers.First(s => s.Cache.Name == cache.Name && s.Level == 2).Items.Count));
        }
        path.CrossFilter = SlicerCrossFilter.None;
        Is("all levels at once", (SlicerCrossFilter.None, SlicerCrossFilter.None, 0), (path.CrossFilterOf(1), path.CrossFilterOf(2), path.Root.Descendants(x15 + "slicerCacheOlapLevelName").Count()));

        static string Tied(SlicerCache cache) => string.Join(' ', cache.PivotTables.Select(t => t.Name));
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
