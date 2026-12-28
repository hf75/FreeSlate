using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Checks;

/// <summary>
/// Pivot tables in OpenDocument spreadsheets: of each kind one is saved, read back and refreshed, which leaves its cells
/// as they were; and what LibreOffice writes with words of its own is read (its markup made by hand).
/// </summary>
public sealed class OdfPivotSteps : SmallSteps
{
    public override string Name => "odfpivots";

    public override void Run(string folder)
    {
        foreach (var (name, make) in Kinds())
            Back(name, make);
        Lost();
        Given();
        Hostile();
    }

    /// <summary>A workbook with a list of forty sales, a table, whose cells give all pivot tables their records.</summary>
    static Workbook Sales()
    {
        var book = Workbook.Create("Data");
        var data = book.Sheets[0];
        string[] names = ["Region", "Product", "Day", "Amount", "Price"], regions = ["North", "South", "West"], products = ["Pen", "Book", "Cup", "Lamp"];
        for (var c = 0; c < names.Length; c++)
            data[0, c] = names[c];
        for (var i = 0; i < 40; i++)
        {
            data[i + 1, 0] = regions[i % 3];
            data[i + 1, 1] = products[i * 7 % 4];
            data.Enter(i + 1, 2, new DateTime(2023, 1, 5).AddDays(i * 17).ToString("M/d/yyyy", CultureInfo.InvariantCulture));
            data[i + 1, 3] = (double)(i * 13 % 29 + 1);
            data[i + 1, 4] = i * 1.5 + 2;
        }
        data.AddTable("A1:E41", "Sales");
        return book;
    }

    static void Plain(PivotTable t)
    {
        t.AddRowField("Region");
        t.AddColumnField("Product");
        t.AddDataField("Amount");
    }

    static void Rows(PivotTable t)
    {
        t.AddRowField("Region");
        t.AddRowField("Product");
        t.AddDataField("Amount");
    }

    static IEnumerable<(string Name, Action<PivotTable> Make)> Kinds()
    {
        yield return ("compact", Rows);
        yield return ("fields on both axes", Plain);
        yield return ("no totals at the right", t => { Plain(t); t.RowGrandTotals = false; });
        yield return ("no totals below", t => { Plain(t); t.ColumnGrandTotals = false; });
        yield return ("no totals", t => { Plain(t); t.RowGrandTotals = t.ColumnGrandTotals = false; });
        yield return ("sorted by name", t => { Plain(t); t.Field("Region")!.Sort(PivotSortOrder.Descending); });
        yield return ("sorted by values", t => { Plain(t); t.Field("Region")!.Sort(PivotSortOrder.Descending, t.DataFields[0]); t.Field("Product")!.Sort(PivotSortOrder.Ascending, t.DataFields[0]); });
        yield return ("sorted by hand", t => { Plain(t); t.Field("Region")!.Item("West")!.Position = 1; });
        yield return ("a filter for one item", t => { Plain(t); t.AddPageField("Price"); t.Field("Region")!.Orientation = PivotAxis.Page; t.Field("Region")!.ChosenItem = "South"; });
        yield return ("a filter for several", t => { t.AddRowField("Product"); t.AddDataField("Amount"); t.AddPageField("Region"); t.Field("Region")!.MultipleItems = true; t.Field("Region")!.Item("West")!.Visible = false; });
        yield return ("hidden and closed items", t => { Rows(t); t.Field("Product")!.Item("Cup")!.Visible = false; t.Field("Region")!.Item("South")!.ShowDetail = false; });
        yield return ("the first two", t => { Rows(t); t.Field("Product")!.FilterTop(t.DataFields[0], 2); });
        yield return ("the last one", t => { Rows(t); t.Field("Region")!.FilterTop(t.DataFields[0], 1, bottom: true); });
        yield return ("a filter of labels", t => { Rows(t); t.Field("Product")!.FilterLabels(PivotLabelFilter.BeginsWith, "P"); });
        foreach (var kind in new[] { PivotShowAs.PercentOfRow, PivotShowAs.PercentOfColumn, PivotShowAs.PercentOfTotal, PivotShowAs.Index })
            yield return (kind.ToString(), t => { Plain(t); t.DataFields[0].Show(kind); });
        foreach (var kind in new[] { PivotShowAs.Difference, PivotShowAs.Percent, PivotShowAs.PercentDifference })
            yield return (kind + " to an item", t => { Plain(t); t.DataFields[0].Show(kind, t.Field("Region")!, "South"); });
        yield return ("difference to the one before", t => { Plain(t); t.DataFields[0].ShowToPrevious(PivotShowAs.Difference, t.Field("Region")!); });
        yield return ("percent of the next", t => { Plain(t); t.DataFields[0].ShowToNext(PivotShowAs.Percent, t.Field("Region")!); });
        yield return ("running total", t => { Plain(t); t.DataFields[0].Show(PivotShowAs.RunningTotal, t.Field("Region")!); });
        yield return ("all functions", t =>
        {
            t.AddRowField("Region");
            foreach (var function in Enum.GetValues<PivotFunction>().Where(f => f != PivotFunction.DistinctCount))
                t.AddDataField("Amount", function);
        });
        yield return ("subtotals of several functions", t => { Rows(t); t.Field("Region")!.Subtotals = [PivotFunction.Sum, PivotFunction.Average, PivotFunction.CountNumbers]; });
        yield return ("no subtotals", t => { Rows(t); t.Field("Region")!.AutomaticSubtotal = false; });
        yield return ("tabular, labels repeated, blank lines", t => { Rows(t); t.SetForm(PivotForm.Tabular); t.Field("Region")!.RepeatLabels = true; t.Field("Region")!.BlankLines = true; });
        yield return ("outlined, subtotals below", t => { Rows(t); t.SetForm(PivotForm.Outline); t.Field("Region")!.SubtotalsAtTop = false; t.Field("Product")!.ShowAllItems = true; });
        yield return ("captions", t =>
        {
            Rows(t);
            t.DataFields[0].Caption = "All of it";
            t.Field("Region")!.Item("West")!.Caption = "Far west";
            t.RowHeaderCaption = "Rows here";
            t.GrandTotalCaption = "Everything";
        });
        yield return ("a table's records", t => { t.Cache.SetSource("Sales"); Plain(t); });
        yield return ("values below each other", t => { t.AddRowField("Region"); t.AddDataField("Amount"); t.AddDataField("Price"); t.ValuesField.Orientation = PivotAxis.Row; });
        yield return ("values outside the columns", t => { t.AddColumnField("Region"); t.AddDataField("Amount"); t.AddDataField("Price"); t.ValuesField.Position = 1; });
        yield return ("a row for the values' name", t => { t.AddRowField("Region"); t.AddDataField("Amount"); t.AddDataField("Price"); t.ShowValuesRow = true; });
        yield return ("a number format", t => { Plain(t); t.DataFields[0].NumberFormat = "0.00"; });
        yield return ("groups of numbers", t => { t.AddRowField("Price"); t.AddDataField("Amount"); t.Field("Price")!.GroupNumbers(10, 0, 60); });
        yield return ("months and years", t => { t.AddRowField("Day"); t.AddDataField("Amount"); t.Field("Day")!.GroupDates(PivotGroupBy.Months, PivotGroupBy.Years); });
        yield return ("thirty days", t => { t.AddRowField("Day"); t.AddDataField("Amount"); t.Field("Day")!.GroupDays(30); });
        yield return ("groups of items", t => { t.AddRowField("Product"); t.AddDataField("Amount"); t.Field("Product")!.GroupItems("Desk", "Pen", "Lamp"); });
    }

    static Dictionary<(int, int), string> Cells(PivotTable table)
    {
        var range = table.TableRange;
        return (from r in Enumerable.Range(range.Row, range.Rows) from c in Enumerable.Range(range.Column, range.Columns) select (r, c)).ToDictionary(p => p, p => table.Sheet.Text(p.r, p.c));
    }

    /// <summary>What another state of a table has otherwise, a few cells of it; nothing where it is the same.</summary>
    static string Other(Dictionary<(int, int), string> before, Dictionary<(int, int), string> now) =>
        string.Join(' ', before.Keys.Union(now.Keys).Order().Where(k => before.GetValueOrDefault(k) != now.GetValueOrDefault(k)).Take(4)
            .Select(k => $"{new CellRef(k.Item1, k.Item2)}: {before.GetValueOrDefault(k)} -> {now.GetValueOrDefault(k)}"));

    void Back(string name, Action<PivotTable> make)
    {
        using var book = Sales();
        var table = book.AddSheet("Report").AddPivotTable("B5", "Data!A1:E41");
        make(table);
        var before = Cells(table);
        using var again = Workbook.Open(book.ToOds());
        if (again.PivotTables.FirstOrDefault() is not { } other)
        {
            Is(name, "a pivot table", "none");
            return;
        }
        Is(name + ": its cells", "", Other(before, Cells(other)));
        other.Refresh();
        Is(name + ": refreshed", "", Other(before, Cells(other)));
    }

    /// <summary>What the format has no words for: such a table comes back as cells, or shows more after a refresh.</summary>
    void Lost()
    {
        using var book = Sales();
        var table = book.AddSheet("Report").AddPivotTable("A3", "Data!A1:E41");
        table.AddRowField("Region");
        table.AddCalculatedField("Worth", "Amount*Price");
        table.AddDataField("Worth");
        using var again = Workbook.Open(book.ToOds());
        Is("a calculated field: no pivot table", 0, again.PivotTables.Count());
        Is("a calculated field: the cells", book.Sheets[1].Text(6, 1), again.Sheets[1].Text(6, 1));
    }

    static byte[] Flat(string cells, string pivots) => Encoding.UTF8.GetBytes("""
        <office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:tableooo="http://openoffice.org/2009/table"
        office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet>
        """ + cells + "<table:data-pilot-tables>" + pivots + "</table:data-pilot-tables></office:spreadsheet></office:body></office:document>");

    static string Row(params object[] values) => "<table:table-row>" + string.Concat(values.Select(v => v is string text
        ? $"<table:table-cell office:value-type=\"string\"><text:p>{text}</text:p></table:table-cell>" : $"<table:table-cell office:value-type=\"float\" office:value=\"{v}\"><text:p>{v}</text:p></table:table-cell>")) + "</table:table-row>";

    static readonly string records = "<table:table table:name=\"Data\">" + Row("Who", "What", "Much") + Row("Ann", "tea", 3) + Row("Ben", "milk", 4) + Row("Ann", "milk", 5) + Row("Cora", "tea", 6) + "</table:table>";

    const string Source = "<table:source-cell-range table:cell-range-address=\"Data.A1:Data.C5\"/>";

    /// <summary>A pivot table as LibreOffice writes one, with its captions, a filter that shows all pages, and all members listed.</summary>
    void Given()
    {
        static string Level(string inside = "", string layout = "") => "<table:data-pilot-level table:show-empty=\"false\" calcext:repeat-item-labels=\"false\"><table:data-pilot-subtotals/>" + inside
            + "<table:data-pilot-display-info table:enabled=\"false\" table:data-field=\"\" table:member-count=\"0\" table:display-member-mode=\"from-top\"/>"
            + $"<table:data-pilot-sort-info table:order=\"ascending\" table:sort-mode=\"manual\"/><table:data-pilot-layout-info table:add-empty-lines=\"false\" {layout} table:layout-mode=\"tabular-layout\"/></table:data-pilot-level>";
        static string Member(string name, bool shown = true, string more = "") => $"<table:data-pilot-member table:name=\"{name}\" {more} table:display=\"{(shown ? "true" : "false")}\" table:show-details=\"true\"/>";
        var report = "<table:table table:name=\"Report\">" + Row("What", "- all -") + "<table:table-row/>" + Row("Who", "Sum of it") + Row("Cora", 6) + Row("Anna", 8) + Row("All", 14) + "</table:table>";
        var pivot = "<table:data-pilot-table table:name=\"DataPilot1\" table:application-data=\"\" table:target-range-address=\"Report.A1:Report.B6\" table:buttons=\"Report.B1 Report.A3\" table:show-filter-button=\"false\" table:drill-down-on-double-click=\"false\">"
            + "<tableooo:data-pilot-grand-total table:display=\"true\" table:orientation=\"both\" tableooo:display-name=\"All\"/>" + Source
            + "<table:data-pilot-field table:source-field-name=\"What\" table:orientation=\"page\" table:function=\"auto\" loext:ignore-selected-page=\"true\" table:selected-page=\"milk\">" + Level() + "</table:data-pilot-field>"
            + "<table:data-pilot-field table:source-field-name=\"Who\" table:orientation=\"row\" table:function=\"auto\">"
            + Level("<table:data-pilot-members>" + Member("Cora") + Member("Ben", shown: false) + Member("Ann", more: "tableooo:display-name=\"Anna\"") + "</table:data-pilot-members>") + "</table:data-pilot-field>"
            + "<table:data-pilot-field table:source-field-name=\"Much\" tableooo:display-name=\"Sum of it\" table:orientation=\"data\" table:function=\"sum\">" + Level() + "</table:data-pilot-field>"
            + "<table:data-pilot-field table:source-field-name=\"\" table:is-data-layout-field=\"true\" table:orientation=\"hidden\" table:function=\"auto\">" + Level() + "</table:data-pilot-field></table:data-pilot-table>";
        using var book = Workbook.Open(Flat(records + report, pivot));
        var table = book.PivotTables.Single();
        Is("LibreOffice's table: its name", "DataPilot1", table.Name);
        Is("LibreOffice's table: its place", "A3:B6", table.Location.ToString());
        Is("LibreOffice's table: a filter that shows all", null, table.Field("What")!.ChosenItem);
        Is("LibreOffice's table: no details by a double click", false, table.AllowDetails);
        Is("LibreOffice's table: the order of its items", "Cora Ben Ann", string.Join(' ', table.Field("Who")!.Items.Select(i => i.Value.ToString())));
        var before = Cells(table);
        table.Refresh();
        Is("LibreOffice's table: refreshed", "B1: - all - -> (All)", Other(before, Cells(table)));

        // The totals: "row" is one of them below the table, "column" one beside it.
        foreach (var (total, range) in new[] { ("none", "A1:B4"), ("row", "A1:B5"), ("column", "A1:B4") })
        {
            var cells = "<table:table table:name=\"Report\">" + Row("Who", "Sum of Much") + Row("Ann", 8) + Row("Ben", 4) + Row("Cora", 6) + (total == "row" ? Row("Grand Total", 18) : "") + "</table:table>";
            using var one = Workbook.Open(Flat(records + cells, $"<table:data-pilot-table table:name=\"T\" table:grand-total=\"{total}\" table:show-filter-button=\"false\" table:target-range-address=\"Report.{range.Replace(":", ":Report.", StringComparison.Ordinal)}\">" + Source
                + "<table:data-pilot-field table:source-field-name=\"Who\" table:orientation=\"row\"/><table:data-pilot-field table:source-field-name=\"Much\" table:orientation=\"data\" table:function=\"sum\"/></table:data-pilot-table>"));
            var made = one.PivotTables.Single();
            made.Refresh();
            Is($"totals \"{total}\"", range, made.Location.ToString());
        }

        // What cannot be a pivot table stays as cells: a database's records, a source that is not there, a field nobody knows.
        foreach (var (what, source, field) in new[]
        {
            ("a database's records", "<table:database-source-query table:database-name=\"a\" table:query-name=\"b\"/>", "Who"),
            ("a source that is not there", "<table:source-cell-range table:cell-range-address=\"Nowhere.A1:Nowhere.C5\"/>", "Who"),
            ("a field nobody knows", Source, "Whom"),
        })
        {
            using var none = Workbook.Open(Flat(records, "<table:data-pilot-table table:name=\"T\" table:target-range-address=\"Data.F1:Data.G4\">" + source
                + $"<table:data-pilot-field table:source-field-name=\"{field}\" table:orientation=\"row\"/></table:data-pilot-table>"));
            Is(what, "0 pivot tables, Ann", $"{none.PivotTables.Count()} pivot tables, {none.Sheets[0].Text(1, 0)}");
        }
    }

    /// <summary>A file with pivot tables of more records than one can take does not keep its reader busy for ever.</summary>
    void Hostile()
    {
        var many = string.Concat(Enumerable.Range(0, 3000).Select(i => $"<table:data-pilot-table table:name=\"T{i}\" table:target-range-address=\"Data.F{i * 4 + 1}:Data.G{i * 4 + 4}\"><table:source-cell-range table:cell-range-address=\"Data.A1:Data.C{i + 5}\"/>"
            + "<table:data-pilot-field table:source-field-name=\"Who\" table:orientation=\"row\"/></table:data-pilot-table>"));
        var far = $"<table:table table:name=\"Data\">" + Row("Who", "What", "Much") + $"<table:table-row table:number-rows-repeated=\"200000\"><table:table-cell table:number-columns-repeated=\"3\" office:value-type=\"float\" office:value=\"1\"><text:p>1</text:p></table:table-cell></table:table-row></table:table>";
        var begun = DateTime.UtcNow;
        using var book = Workbook.Open(Flat(far, many));
        Is("three thousand pivot tables of many records", "500, within a minute", $"{book.PivotTables.Count()}, {(DateTime.UtcNow - begun < TimeSpan.FromSeconds(60) ? "within a minute" : "after more")}");
    }
}
