using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Cube;

// What the columns of a query become in the data model, and an item of a table shown by another field.
sealed partial class ModelMoreSteps
{
    /// <summary>
    /// What Excel 16 made of a query with a column of each of M's types when it loaded it into the model (asked through Queries.Add and
    /// Connections.Add2): the type, the format and the first value.
    /// </summary>
    static readonly (string M, string Value, string Excel)[] ColumnTypes =
    [
        ("any", "1", "Text  1"), ("any", "1.5", "Text  1,5"), ("any", "#date(2024,1,2)", "Text  02.01.2024"), ("any", "true", "Text  TRUE"), ("text", "\"a\"", "Text  a"),
        ("number", "1.25", "DecimalNumber  1.25"), ("Int64.Type", "2", "WholeNumber  2"), ("Decimal.Type", "2.5", "DecimalNumber  2.5"),
        ("Currency.Type", "3.12345", "Currency #,0.00 \"€\";-#,0.00 \"€\";#,0.00 \"€\" 3.1234"), ("Percentage.Type", "0.5", "DecimalNumber  0.5"), ("Single.Type", "1.5", "DecimalNumber  1.5"),
        ("Byte.Type", "7", "WholeNumber  7"), ("Int8.Type", "-7", "WholeNumber  -7"), ("Int16.Type", "300", "WholeNumber  300"), ("Int32.Type", "70000", "WholeNumber  70000"),
        ("date", "#date(2024,1,2)", "Date General Date 45293"), ("datetime", "#datetime(2024,1,2,6,0,0)", "Date General Date 45293.25"),
        ("datetimezone", "#datetimezone(2024,1,2,6,0,0,6,30)", "Date General Date 45293.25"), ("time", "#time(6,0,0)", "Date General Date 0.25"),
        ("duration", "#duration(1,12,0,0)", "DecimalNumber  1.5"), ("logical", "true", "TrueFalse \"TRUE\";\"TRUE\";\"FALSE\" 1"),
    ];

    void Typed()
    {
        var book = Workbook.Create("P");
        book.Culture = Culture.Get("de-DE");
        var formula = $"#table(type table [{string.Join(", ", ColumnTypes.Select((t, i) => $"C{i} = {t.M}"))}], {{{{{string.Join(", ", ColumnTypes.Select(t => t.Value))}}}}})";
        var table = book.Queries.Add("Types", formula).Load(LoadPlace.Model).ModelTable!;
        var row = book.Model.Evaluate("EVALUATE 'Types'");
        for (var i = 0; i < ColumnTypes.Length; i++)
        {
            var (column, value) = (table[$"C{i}"]!, row[0, i]);
            Is("a column of the type " + ColumnTypes[i].M, ColumnTypes[i].Excel, $"{column.Type} {column.Format} {(value.Kind == ModelValue.TextKind ? value.Text : value.Number.ToString("R", CultureInfo.InvariantCulture))}");
        }
        // A format someone gave stays when the query is refreshed.
        table["C15"]!.Format = "Short Date";
        book.Refresh();
        Is("refreshed", "Short Date", book.Model.Tables[0]["C15"]!.Format);
    }

    void Jumps()
    {
        var (book, sheet) = Orders(700);
        var table = sheet.AddPivotTable("A5", book.Model);
        table.AddRowField("Orders[Item]");
        table.AddDataField("Orders[Amount]");
        table.AddDateFields("Orders[Day]", columns: true);
        var before = Told(sheet);
        book.History.Begin("Jump");
        var shown = table.DrillTo(table.Field("Orders[Item]")!.Item("Pen")!, "Orders[Amount]");
        Is("the field that shows now", ("[Orders].[Amount].[Amount]", PivotAxis.Row), (shown.SourceName, shown.Orientation));
        Is("the item above the table", ("Pen", PivotAxis.Page), (table.Field("Orders[Item]")!.ChosenItem, table.Field("Orders[Item]")!.Orientation));
        Refused<ArgumentException>("a field the model does not have", () => table.DrillTo(shown.Items[0], "Orders[Color]"));
        book.History.Undo();
        Is("undone", before, Told(sheet));
    }
}
