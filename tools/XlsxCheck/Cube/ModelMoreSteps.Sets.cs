using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Cube;

// Named sets of tables on the data model.
sealed partial class ModelMoreSteps
{
    void Sets()
    {
        var (book, sheet) = Orders(700);
        var table = sheet.AddPivotTable("A3", book.Model);
        table.AddDataField("Orders[Amount]");
        table.AddDateFields("Orders[Day]");
        Is("no sets", 0, table.Sets.Count);
        book.History.Begin("Set");
        var set = table.AddSet("Pens in two years", "{([Orders].[Item].&[Pen],[Orders].[Day (Year)].&[2025]),([Orders].[Item].&[Pen],[Orders].[Day (Year)].&[2026]),([Orders].[Item].[All],[Orders].[Day (Year)].[All])}", "Pens");
        Is("the set", "[Pens in two years] Pens Pens in two years", $"{set.UniqueName} {set.Caption} {set.Name}");
        Is("not shown", PivotAxis.None, set.Orientation);
        Refused<InvalidOperationException>("beside a field its members are of", () => set.Orientation = PivotAxis.Row);
        foreach (var field in table.RowFields.ToList())
            field.Orientation = PivotAxis.None;
        set.Orientation = PivotAxis.Row;
        const string shown = "Row Labels Sum of Amount|Pen |2025 175|2026 215|Grand Total 1180";
        Is("on the rows", shown, Told(sheet));
        Is("its fields", "Orders, Orders", string.Join(", ", set.Fields.Select(f => f.Caption)));
        set.Caption = "Chosen";
        Is("another caption", "Chosen", set.Caption);
        Refused<InvalidOperationException>("as a filter", () => set.Orientation = PivotAxis.Page);
        Refused<InvalidOperationException>("a field of its members", () => table.AddColumnField("Orders[Item]"));
        Refused<InvalidOperationException>("items chosen", () => set.Fields[0].ShowOnly("Pen"));
        Refused<InvalidOperationException>("the name again", () => table.AddSet("[Pens in two years]", "{[Orders].[Item].&[Pen]}"));
        Refused<InvalidOperationException>("what the model does not have", () => table.AddSet("Wrong", "{[Orders].[Thing].&[Pen]}"));
        Refused<InvalidOperationException>("no set", () => table.AddSet("Wrong", "Pen, Ink"));
        Refused<InvalidOperationException>("measures", () => table.AddSet("Wrong", "{([Orders].[Item].&[Pen],[Measures].[Sum of Amount])}"));
        Is("after what was refused", shown, Told(sheet));
        Is("one set", 1, table.Sets.Count);

        // The orders change, and the set with them; a member that is no more leaves it.
        book.Sheets.First(s => s.Name == "Data")["C2"] = 1010;
        book.RefreshPivotTables();
        Is("another amount outside the set", "Row Labels Sum of Amount|Pen |2025 175|2026 215|Grand Total 2180", Told(sheet));

        using var file = new MemoryStream();
        book.Save(file);
        var again = Workbook.Open(file.ToArray());
        var reopened = again.Sheets[0].PivotTables[0];
        Is("reopened: the set", "[Pens in two years] Chosen", string.Join(", ", reopened.Sets.Select(s => $"{s.UniqueName} {s.Caption}")));
        reopened.Refresh();
        Is("reopened: the table", "Row Labels Sum of Amount|Pen |2025 175|2026 215|Grand Total 2180", Told(again.Sheets[0]));
        reopened.Sets[0].Remove();
        Is("taken away", "Sum of Amount |2180 ", Told(again.Sheets[0]));
        Is("no set any more", 0, reopened.Sets.Count);

        book.History.Undo();
        table = sheet.PivotTables[0];
        Is("undone: the set", 0, table.Sets.Count);
        Is("undone: the table", "Row Labels Sum of Amount|2024 46|2025 504|2026 630|Grand Total 1180", Told(sheet));
        book.History.Redo();
        Is("redone: the set", 1, sheet.PivotTables[0].Sets.Count);
        Is("redone: the table", "Row Labels Sum of Amount|Pen |2025 175|2026 215|Grand Total 2180", Told(sheet));

        // The column of a set leaves the model with its header: the table shows the set no more, which stays defined (Excel does the same once the table is refreshed).
        (book, sheet) = Orders(700);
        table = sheet.AddPivotTable("A3", book.Model);
        table.AddDataField("Orders[Amount]");
        table.AddSet("Pens", "{[Orders].[Item].&[Pen]}").Orientation = PivotAxis.Row;
        Is("a set by itself", "Row Labels Sum of Amount|Pen 413", Told(sheet));
        var data = book.Sheets.First(s => s.Name == "Data");
        book.History.Begin("Header");
        data["B1"] = "Thing";
        book.Refresh();
        Is("its column gone", "Sum of Amount |1180 ", Told(sheet));
        Is("still defined", "{[Orders].[Item].&[Pen]}", string.Join(' ', table.Sets.Select(s => s.Mdx)));
        Refused<InvalidOperationException>("a set of a column that is gone", () => table.Sets[0].Orientation = PivotAxis.Row);
        var saved = Workbook.Open(book.ToArray());
        saved.RefreshPivotTables();
        Is("saved and refreshed", "Sum of Amount |1180 ", Told(saved.Sheets[0]));
        data["B1"] = "Item";
        book.Refresh();
        table.Sets[0].Orientation = PivotAxis.Row;
        Is("its column back", "Row Labels Sum of Amount|Pen 413", Told(sheet));
        book.History.Undo();
        Is("the header as it was", "Row Labels Sum of Amount|Pen 413", Told(sheet));
    }
}
