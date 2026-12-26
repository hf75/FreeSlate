using System.Diagnostics;
using System.Runtime.Versioning;
using FreeSlate;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Queries;
using XlsxCheck.Excel;

namespace XlsxCheck.Model;

/// <summary>
/// Tables of models that come from outside of the workbook, with Excel at the other end: text files in a folder that Microsoft's provider for Access reads
/// as tables. Excel opens and refreshes what the engine made, once the files say something else; and the engine reads, refreshes and saves what Excel made.
/// </summary>
[SupportedOSPlatform("windows")]
static class ModelOutside
{
    const string Statement = "SELECT Product, Qty FROM [goods.csv] WHERE Qty > 2";

    static readonly string[] First = ["Id,Product,Qty,Weight,Since", "1,Pen,5,1.5,2024-01-31", "2,Ink,2,4.25,2024-02-29", "3,Cup,9,7.5,2024-03-31"];
    static readonly string[] Then = ["Id,Product,Color,Qty,Weight", "1,Pen,red,6,1.5", "2,Ink,blue,1,4.25", "3,Cup,green,9,7.5", "4,Mug,black,3,8.75"];
    static readonly string[] Orders = ["Number,Product,Count", "1,Pen,3", "2,Ink,1", "3,Pen,2"];

    /// <summary>The kinds of the columns, for the provider and for the engine's own source.</summary>
    static readonly (string Name, string Word, SourceType Type)[] Columns =
    [
        ("Id", "Long", SourceType.WholeNumber), ("Product", "Text", SourceType.Text), ("Color", "Text", SourceType.Text), ("Qty", "Long", SourceType.WholeNumber), ("Weight", "Double", SourceType.Number),
        ("Since", "DateTime", SourceType.DateTime), ("Number", "Long", SourceType.WholeNumber), ("Count", "Long", SourceType.WholeNumber),
    ];

    /// <summary>Reads the files as the provider does.</summary>
    sealed class Files(string folder) : IConnectionSource
    {
        public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel)
        {
            if (request.CommandKind == CommandKind.Table)
                return new(Table(request.Command));
            var goods = Table("goods.csv");
            int product = Place(goods, "Product"), quantity = Place(goods, "Qty");
            return new(request.Command == Statement ? new SourceTable([goods.Columns[product], goods.Columns[quantity]], goods.Rows.Where(r => (int)r[quantity]! > 2).Select(r => new[] { r[product], r[quantity] }))
                : throw new InvalidOperationException("The files know no such statement: " + request.Command));
        }

        static int Place(SourceTable table, string column) => table.Columns.ToList().FindIndex(c => c.Name == column);

        SourceTable Table(string name)
        {
            // The provider calls goods.csv goods#csv.
            var lines = File.ReadAllLines(Path.Combine(folder, name.Replace('#', '.')));
            var columns = lines[0].Split(',').Select(n => new SourceColumn(n, Array.Find(Columns, c => c.Name == n).Type)).ToList();
            return new(columns, lines.Skip(1).Select(l => l.Split(',').Select((v, i) => columns[i].Type switch
            {
                SourceType.WholeNumber => int.Parse(v, System.Globalization.CultureInfo.InvariantCulture),
                SourceType.Number => double.Parse(v, System.Globalization.CultureInfo.InvariantCulture),
                SourceType.DateTime => DateTime.Parse(v, System.Globalization.CultureInfo.InvariantCulture),
                _ => (object?)v,
            }).ToArray()));
        }
    }

    static void Put(string folder, bool isChanged)
    {
        File.WriteAllLines(Path.Combine(folder, "goods.csv"), isChanged ? Then : First);
        File.WriteAllLines(Path.Combine(folder, "orders.csv"), Orders);
        var scheme = new List<string>();
        foreach (var (file, lines) in new[] { ("goods.csv", isChanged ? Then : First), ("orders.csv", Orders) })
        {
            scheme.AddRange([$"[{file}]", "Format=CSVDelimited", "ColNameHeader=True", "DecimalSymbol=.", "DateTimeFormat=yyyy-mm-dd"]);
            scheme.AddRange(lines[0].Split(',').Select((n, i) => $"Col{i + 1}={n} {Array.Find(Columns, c => c.Name == n).Word}"));
        }
        File.WriteAllLines(Path.Combine(folder, "schema.ini"), scheme);
    }

    public static int Run(bool verbose)
    {
        var folder = Directory.CreateTempSubdirectory("freeslate-outside-").FullName;
        var wrong = 0;
        void Is(string what, IEnumerable<string> wanted, IEnumerable<string> got)
        {
            var (a, b) = (wanted.ToList(), got.ToList());
            var isSame = a.Order(StringComparer.Ordinal).SequenceEqual(b.Order(StringComparer.Ordinal));
            wrong += isSame ? 0 : 1;
            if (isSame && !verbose)
                return;
            Console.WriteLine($"  {what}: {(isSame ? "ok" : "otherwise")}");
            foreach (var line in isSame ? [] : a.Except(b).Select(l => "    wanted " + l).Concat(b.Except(a).Select(l => "    got    " + l)))
                Console.WriteLine(line);
        }
        try
        {
            Put(folder, false);
            var way = $"Provider=Microsoft.ACE.OLEDB.16.0;Data Source={folder};Extended Properties=\"text;HDR=Yes;FMT=Delimited\"";
            string ours = Path.Combine(folder, "ours.xlsx"), saved = Path.Combine(folder, "saved.xlsx"), theirs = Path.Combine(folder, "theirs.xlsx"), back = Path.Combine(folder, "back.xlsx");
            List<string> made, refreshed;
            using (var book = Workbook.Create("Data"))
            {
                book.Connections.Sources.Add(new Files(folder));
                book.Connections.Add("files", ConnectionKind.OleDb, way, "\"goods#csv\",\"orders#csv\"", CommandKind.Tables, "Two files").Load(LoadPlace.Model);
                book.Connections.Add("said", ConnectionKind.OleDb, way, Statement).Load(LoadPlace.Model);
                book.Model.Tables[0].AddMeasure("Total", "SUM('goods#csv'[Qty])");
                made = Facts(book.Model);
                book.Save(ours);
                Put(folder, true);
                book.Refresh();
                refreshed = Facts(book.Model);
            }
            using var turn = new ExcelTurn();
            turn.WaitOne();
            try
            {
                using var excel = new ExcelSession { StepLimit = TimeSpan.FromSeconds(60) };
                Put(folder, false);
                Is("Excel opens the engine's", made, excel.Step(() => (List<string>)Told(excel.Application, ours, null, "")));
                Put(folder, true);
                Is("and refreshes it", refreshed, excel.Step(() => (List<string>)Told(excel.Application, ours, saved, "refresh")));
                Put(folder, false);
                Is("Excel makes one", made.Where(f => !f.StartsWith("measure", StringComparison.Ordinal)), excel.Step(() => (List<string>)Made(excel.Application, theirs, way)));
                using (var book = Workbook.Open(saved))
                {
                    Is("the engine reads what Excel saved", refreshed, Facts(book.Model));
                    Is("the ways", [$"files Tables \"goods#csv\",\"orders#csv\" {way}", $"said Sql {Statement} {way}"], Ways(book));
                }
                using (var book = Workbook.Open(theirs))
                {
                    book.Connections.Sources.Add(new Files(folder));
                    Is("the engine reads Excel's", made.Where(f => !f.StartsWith("measure", StringComparison.Ordinal)), Facts(book.Model));
                    Is("its ways", [$"files Tables \"goods#csv\",\"orders#csv\" {way}", $"said Sql {Statement} {way}"], Ways(book));
                    Put(folder, true);
                    book.Refresh();
                    Is("and refreshes it", refreshed.Where(f => !f.StartsWith("measure", StringComparison.Ordinal)), Facts(book.Model));
                    book.Connections["said"]!.Command = Statement.Replace("2", "5");
                    book.Connections["files"]!.Command = "\"orders#csv\"";
                    book.Connections["files"]!.Refresh();
                    book.Save(back);
                }
                Is("Excel refreshes it with another command", ["orders#csv: 3 rows", "Query: 2 rows"], excel.Step(() => (List<string>)Told(excel.Application, back, null, "rows")));
            }
            finally
            {
                turn.Release();
            }
        }
        finally
        {
            Directory.Delete(folder, true);
        }
        Console.WriteLine($"model outside: {(wrong == 0 ? "ok" : wrong + " otherwise")}");
        return wrong;
    }

    static List<string> Ways(Workbook book) => [.. book.Connections.Where(c => c.Kind == ConnectionKind.OleDb).Select(c => $"{c.Name} {c.CommandKind} {c.Command} {c.ConnectionString}")];

    /// <summary>What a model has, but for what Excel does not tell alike.</summary>
    static List<string> Facts(DataModel model) =>
    [
        .. model.Tables.Select(t => $"table {Plain(t.Name)}: {t.Rows} rows, {string.Join(", ", t.Columns.Select(c => $"{c.Name} {c.Type}"))}"),
        .. model.Measures.Select(m => $"measure {m.Name} = {m.Formula}"),
    ];

    /// <summary>The name of a table in English: that of the rows of a statement is a word of Excel's language.</summary>
    static string Plain(string name) => name == "Abfrage" ? "Query" : name;

    static List<string> Told(dynamic app, string file, string? save, string how)
    {
        dynamic book = app.Workbooks.Open(file, 0);
        try
        {
            if (how.Length > 0)
                book.Model.Refresh();
            var facts = Facts(book, how == "rows");
            if (save != null)
                book.SaveAs(save, 51);
            return facts;
        }
        finally
        {
            ExcelSession.Close(book);
        }
    }

    static List<string> Made(dynamic app, string file, string way)
    {
        dynamic book = app.Workbooks.Add();
        try
        {
            book.Connections.Add2("files", "Two files", "OLEDB;" + way, "\"goods#csv\",\"orders#csv\"", 6, true, false);
            book.Connections.Add2("said", "", "OLEDB;" + way, Statement, 2, true, false);
            book.SaveAs(file, 51);
            return Facts(book, false);
        }
        finally
        {
            ExcelSession.Close(book);
        }
    }

    static List<string> Facts(dynamic book, bool rows)
    {
        var facts = new List<string>();
        // Excel's collections of a model have no enumerator.
        for (var i = 1; i <= (int)book.Model.ModelTables.Count; i++)
        {
            dynamic table = book.Model.ModelTables.Item(i);
            if (rows)
            {
                facts.Add($"{Plain(table.Name)}: {table.RecordCount} rows");
                continue;
            }
            var columns = new List<string>();
            for (var c = 1; c <= (int)table.ModelTableColumns.Count; c++)
            {
                dynamic column = table.ModelTableColumns.Item(c);
                columns.Add($"{column.Name} {((int)column.DataType switch { 130 => ModelType.Text, 20 => ModelType.WholeNumber, 5 => ModelType.DecimalNumber, 7 => ModelType.Date, 6 => ModelType.Currency, 11 => ModelType.TrueFalse, var other => (object)other })}");
            }
            facts.Add($"table {Plain(table.Name)}: {table.RecordCount} rows, {string.Join(", ", columns)}");
        }
        for (var i = 1; i <= (int)book.Model.ModelMeasures.Count; i++)
            facts.Add($"measure {book.Model.ModelMeasures.Item(i).Name} = {book.Model.ModelMeasures.Item(i).Formula}");
        return facts;
    }
}
