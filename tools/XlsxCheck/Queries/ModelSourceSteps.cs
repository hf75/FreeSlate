using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Queries;

/// <summary>
/// Tables of the data model that a database fills through a connection of its own: how they are loaded, named, asked for, refreshed, saved, undone. What
/// Excel does was measured with its provider for Access and text files (`XlsxCheck model outside` lets Excel refresh what the engine made).
/// </summary>
sealed class ModelSourceSteps : SmallSteps
{
    public override string Name => "modelsources";

    public override void Run(string folder)
    {
        Loads();
        Names();
        Refreshes();
        Commands();
        Keeps();
        Goes();
        Types();
        Refusals();
    }

    /// <summary>A database: its tables by their names, and statements by their texts.</summary>
    internal sealed class Shop : IConnectionSource
    {
        public Dictionary<string, SourceTable> Tables { get; } = new(StringComparer.OrdinalIgnoreCase)
        {
            ["Goods"] = Goods(("Pen", 5, 1.5m), ("Ink", 2, 4m), ("Cup", 9, 7.25m)),
            ["Orders"] = new([new("Id", SourceType.WholeNumber), new("Product", SourceType.Text), new("Count", SourceType.WholeNumber)], [[1, "Pen", 3], [2, "Ink", 1], [3, "Pen", 2]])
                { References = [new("Product", "Goods", "Product")] },
        };

        /// <summary>What was asked: the kind of the command and the command.</summary>
        public List<string> Asked { get; } = [];
        public string? Reached;

        public static SourceTable Goods(params (string Product, int Qty, decimal Price)[] rows) =>
            new([new("Product", SourceType.Text), new("Qty", SourceType.WholeNumber), new("Price", SourceType.Currency)], rows.Select(r => new object?[] { r.Product, r.Qty, r.Price }));

        public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel)
        {
            Asked.Add($"{request.CommandKind} {request.Command}");
            Reached = request.ConnectionString;
            return new(Tables.TryGetValue(request.Command, out var table) ? table : throw new InvalidOperationException($"The table '{request.Command}' was not found."));
        }

        /// <summary>What was asked since somebody looked last.</summary>
        public string Told()
        {
            var told = string.Join(" | ", Asked);
            Asked.Clear();
            return told;
        }
    }

    const string Way = "Provider=Shop.1;Data Source=shop.db";

    static (Workbook Book, Shop Shop) Fresh()
    {
        var (book, shop) = (Workbook.Create("Data"), new Shop());
        book.Connections.Sources.Add(shop);
        return (book, shop);
    }

    static string Told(DataModel model) => string.Join(" | ", model.Tables.Select(t => $"{t.Name} from {t.Source} through {t.Connection}: {string.Join(',', t.Columns.Select(c => c.Name))} {t.Rows}"));

    static string Told(Workbook book) => book.HasModel ? Told(book.Model) : "none";

    void Loads()
    {
        var (book, shop) = Fresh();
        using var _ = book;
        var connection = book.Connections.Add("shop", ConnectionKind.OleDb, Way, "Goods", CommandKind.Table, "The shop");
        var result = connection.Load(LoadPlace.Model, new RefreshOptions { Step = "Load" });
        Is("a table", "Goods from Goods through shop: Product,Qty,Price 3", Told(book));
        Is("asked as a table", "Table Goods", shop.Told());
        Is("the result", "Goods 3 shop ", $"{result.ModelTable!.Name} {result.Rows} {result.Connection!.Name} {result.Error}");
        Is("the kinds", "Text WholeNumber Currency", string.Join(' ', result.ModelTable.Columns.Select(c => c.Type)));
        Is("the statement", "External SELECT [Goods].*   FROM [Goods]", $"{result.ModelTable.SourceKind} {result.ModelTable.Command}");
        Is("the connection says", "OleDb Tables \"Goods\" " + Way + " The shop", $"{connection.Kind} {connection.CommandKind} {connection.Command} {connection.ConnectionString} {connection.Description}");
        Is("the connections", "shop ThisWorkbookDataModel", string.Join(' ', book.Connections.Select(c => c.Name)));
        Is("its tables", "Goods | Goods", $"{string.Join(',', connection.ModelTables.Select(t => t.Name))} | {string.Join(',', book.Connections["ThisWorkbookDataModel"]!.ModelTables.Select(t => t.Name))}");
        Is("a measure over it", "16", book.Model.Calculate("SUM(Goods[Qty])").ToString());
        // Once more: a connection and a table with numbers, as Excel gives them.
        connection.Load(LoadPlace.Model);
        Is("a second one", "Goods from Goods through shop: Product,Qty,Price 3 | Goods 1 from Goods through shop1: Product,Qty,Price 3", Told(book));
        book.History.Undo();
        Is("undone", "none False", $"{Told(book)} {book.Connections["shop1"] != null}");
        Is("the connection is what it was", "OleDb Table Goods " + Way, $"{connection.Kind} {connection.CommandKind} {connection.Command} {connection.ConnectionString}");
        book.History.Redo();
        Is("and again", "2", book.Model.Tables.Count.ToString());

        var sheet = book.Sheets[0];
        var other = book.Connections.Add("cells", ConnectionKind.OleDb, Way, "Orders", CommandKind.Table);
        other.Load(LoadPlace.Table(sheet, "A1"));
        other.Load(LoadPlace.Model);
        Is("one that fills a sheet goes on to do so", "1 Table | cells1 Tables", $"{sheet.Tables.Count()} {book.Connections["cells"]!.CommandKind} | {book.Model["Orders"]!.Connection} {book.Connections["cells1"]!.CommandKind}");
    }

    void Names()
    {
        foreach (var (culture, word) in new[] { (Culture.EnUS, "Query"), (Culture.DeDE, "Abfrage") })
        {
            var (book, shop) = Fresh();
            using var _ = book;
            book.Culture = culture;
            const string statement = "SELECT Product, Qty FROM Goods";
            shop.Tables[statement] = new([new("Product", SourceType.Text)], [["Pen"], ["Ink"]]);
            var said = book.Connections.Add("said", ConnectionKind.OleDb, Way, statement);
            said.Load(LoadPlace.Model);
            said.Load(LoadPlace.Model);
            Is("tables of a statement, " + culture.Name, $"{word} from {statement} through said: Product 2 | {word} 1 from {statement} through said1: Product 2", Told(book));
            Is("asked as a statement", $"Sql {statement} | Sql {statement}", shop.Told());
            Is("the command", $"Sql {statement}", $"{said.CommandKind} {said.Command}");
        }
        var (many, source) = Fresh();
        using var __ = many;
        source.Tables["\"dbo\".\"Big \"\"orders\"\"\""] = source.Tables["Orders"];
        source.Tables["Goods, new"] = source.Tables["Goods"];
        many.Connections.Add("all", ConnectionKind.OleDb, Way, "\"Goods\", \"dbo\".\"Big \"\"orders\"\"\",Orders", CommandKind.Tables).Load(LoadPlace.RelatedModel);
        Is("three tables", "Goods Goods | Big  orders dbo.Big \"orders\" | Orders Orders", string.Join(" | ", many.Model.Tables.Select(t => $"{t.Name} {t.Source}")));
        Is("asked one by one", "Table Goods | Table \"dbo\".\"Big \"\"orders\"\"\" | Table Orders", source.Told());
        Is("what the engine behind Excel asks", "SELECT [dbo].[Big \"orders\"].*   FROM [dbo].[Big \"orders\"]", many.Model.Tables[1].Command);
        Is("the connection's words", "\"Goods\",\"dbo\".\"Big \"\"orders\"\"\",\"Orders\"", many.Connections["all"]!.Command);
        Is("related as the source says", "Big  orders[Product] -> Goods[Product] | Orders[Product] -> Goods[Product]", string.Join(" | ", many.Model.Relationships.Select(r => $"{r.From} -> {r.To}")).Replace("'", "", StringComparison.Ordinal));
        many.Connections.Add("comma", ConnectionKind.OleDb, Way, "Goods, new", CommandKind.Table).Load(LoadPlace.Model);
        Is("a name with a comma", "Goods  new Goods, new", $"{many.Model.Tables[3].Name} {many.Model.Tables[3].Source}");
        var signs = many.Queries.Add("50% off (new)", "#table(type table [#\"Q%ty\"=number],{{1}})");
        signs.Load(LoadPlace.Model);
        Is("a query with signs", "50  off  new Q%ty", $"{many.Model.Tables[4].Name} {many.Model.Tables[4].Columns[0].Name}");
        source.Tables["+"] = source.Tables["Goods"];
        many.Connections.Add("plus", ConnectionKind.OleDb, Way, "+", CommandKind.Table).Load(LoadPlace.Model);
        Is("a sign alone", "A", many.Model.Tables[5].Name);
        Refused<InvalidOperationException>("a name with signs", () => many.Model.AddTable("a+b"));
        many.Connections.Add("Two", ConnectionKind.OleDb, Way, "Goods,Orders", CommandKind.Tables).Load(LoadPlace.Model);
        Is("not related unless asked", 2, many.Model.Relationships.Count);
    }

    void Refreshes()
    {
        var (book, shop) = Fresh();
        using var _ = book;
        var connection = book.Connections.Add("shop", ConnectionKind.OleDb, Way, "\"Goods\",\"Orders\"", CommandKind.Tables);
        connection.Load(LoadPlace.RelatedModel);
        book.Model["Goods"]!.AddMeasure("Total", "SUM(Goods[Qty])");
        shop.Tables["Goods"] = Shop.Goods(("Pen", 6, 1.5m), ("Ink", 2, 4m), ("Cup", 9, 7.25m), ("Mug", 1, 9m));
        shop.Told();
        Is("a refresh of the connection", "Goods: 4 rows | Orders: 3 rows", string.Join(" | ", connection.Refresh()));
        Is("both were asked", "Table Goods | Table Orders", shop.Told());
        Is("the measure", "18", book.Model.Calculate("[Total]").ToString());
        Is("of the model", "Goods: 4 rows | Orders: 3 rows", string.Join(" | ", book.Connections["ThisWorkbookDataModel"]!.Refresh()));
        Is("of the workbook", "Goods: 4 rows | Orders: 3 rows", string.Join(" | ", book.Refresh()));
        connection.RefreshWithAll = false;
        Is("not of the workbook any more", "", string.Join(" | ", book.Refresh()));
        connection.RefreshWithAll = true;
        shop.Tables["Goods"] = new([new("Color", SourceType.Text), new("Product", SourceType.Text), new("Qty", SourceType.Number)], [["red", "Pen", 1.5], ["blue", "Ink", 2.25]]);
        connection.Refresh(new RefreshOptions { Step = "Refresh" });
        Is("other columns", "Color Text,Product Text,Qty DecimalNumber", string.Join(',', book.Model["Goods"]!.Columns.Select(c => $"{c.Name} {c.Type}")));
        Is("the relationship stays", 1, book.Model.Relationships.Count);
        book.History.Undo();
        Is("undone", "Product,Qty,Price 4", $"{string.Join(',', book.Model["Goods"]!.Columns.Select(c => c.Name))} {book.Model["Goods"]!.Rows}");
        shop.Tables.Remove("Orders");
        Is("one that is gone keeps its rows", "Goods: 2 rows | Orders: The table 'Orders' was not found.", string.Join(" | ", connection.Refresh()));
        Is("they are there", "2 3", $"{book.Model["Goods"]!.Rows} {book.Model["Orders"]!.Rows}");
        Refused<InvalidOperationException>("a table by itself", () => book.Model["Goods"]!.Refresh());
        book.Connections.Sources.Clear();
        Is("nobody answers", "Goods: No source of Workbook.Connections.Sources answers for the connection shop.", connection.Refresh()[0].ToString());
    }

    void Commands()
    {
        var (book, shop) = Fresh();
        using var _ = book;
        var connection = book.Connections.Add("shop", ConnectionKind.OleDb, Way, "Goods", CommandKind.Table);
        connection.Load(LoadPlace.Model);
        book.Model["Goods"]!.AddMeasure("Total", "SUM(Goods[Qty])");
        connection.Command = "\"Orders\"";
        Is("said", "\"Orders\" Goods", $"{connection.Command} {string.Join(',', book.Model.Tables.Select(t => t.Name))}");
        Is("the other one comes", "Orders: 3 rows", string.Join(" | ", connection.Refresh(new RefreshOptions { Step = "Refresh" })));
        Is("the first one is gone, its measure too", "Orders from Orders through shop: Id,Product,Count 3 0", $"{Told(book)} {book.Model.Measures.Count()}");
        connection.Command = "Orders,Goods";
        connection.Refresh();
        Is("two", "\"Orders\",\"Goods\" Orders,Goods", $"{connection.Command} {string.Join(',', book.Model.Tables.Select(t => t.Name))}");
        connection.Command = "SELECT 1, 2";
        Is("a statement is no list of tables", "The table 'SELECT 1' was not found.", connection.Refresh()[0].Error);
        Is("the tables stay", "Orders,Goods", string.Join(',', book.Model.Tables.Select(t => t.Name)));
        connection.Command = "Goods,Nothing";
        connection.Refresh();
        Is("all or none", "Orders,Goods", string.Join(',', book.Model.Tables.Select(t => t.Name)));
        book.History.Undo();
        Is("undone", "Goods from Goods through shop: Product,Qty,Price 3 1 \"Orders\"", $"{Told(book)} {book.Model.Measures.Count()} {connection.Command}");

        const string first = "SELECT Product FROM Goods", second = "SELECT Product, Count FROM Orders";
        shop.Tables[first] = new([new("Product", SourceType.Text)], [["Pen"]]);
        shop.Tables[second] = new([new("Product", SourceType.Text), new("Count", SourceType.WholeNumber)], [["Pen", 3], ["Ink", 1]]);
        var said = book.Connections.Add("said", ConnectionKind.OleDb, Way, first);
        said.Load(LoadPlace.Model);
        said.Command = second;
        said.ConnectionString = Way + "2";
        said.Refresh();
        Is("another statement, another way", $"Query from {second} through said: Product,Count 2 {Way}2", $"{Told(book).Split(" | ")[1]} {shop.Reached}");
    }

    void Keeps()
    {
        var (book, shop) = Fresh();
        byte[] saved;
        const string statement = "SELECT Product, Qty FROM Goods", secret = Way + ";Password=\"se;cret\"";
        using (book)
        {
            shop.Tables[statement] = new([new("Product", SourceType.Text)], [["Pen"], ["Ink"]]);
            book.Connections.Add("shop", ConnectionKind.OleDb, secret, "\"Goods\",\"dbo\".\"Orders\"", CommandKind.Tables);
            shop.Tables["\"dbo\".\"Orders\""] = shop.Tables["Orders"];
            book.Connections["shop"]!.Load(LoadPlace.RelatedModel);
            book.Connections.Add("said", ConnectionKind.OleDb, Way, statement).Load(LoadPlace.Model);
            saved = book.ToArray();
        }
        using var again = Workbook.Open(saved);
        again.Connections.Sources.Add(shop);
        shop.Told();
        var connection = again.Connections["shop"]!;
        Is("the tables of a file", "Goods Goods External | Orders dbo.Orders External | Query " + statement + " External", string.Join(" | ", again.Model.Tables.Select(t => $"{t.Name} {t.Source} {t.SourceKind}")));
        Is("one way for two of them", 2, again.Model.Tables.Select(t => t.DataSourceId).Distinct().Count());
        Is("their connections", "OleDb Tables \"Goods\",\"dbo\".\"Orders\" | OleDb Sql " + statement, $"{connection.Kind} {connection.CommandKind} {connection.Command} | {again.Connections["said"]!.Kind} {again.Connections["said"]!.CommandKind} {again.Connections["said"]!.Command}");
        Is("no password is shown", Way + " True", $"{connection.ConnectionString.TrimEnd(';')} {connection.HasPassword}");
        shop.Tables["Goods"] = Shop.Goods(("Pen", 1, 1m));
        Is("a refresh", "Goods: 1 rows | Orders: 3 rows", string.Join(" | ", connection.Refresh()));
        Is("the source is told it", secret, shop.Reached);
        connection.Command = "\"Goods\"";
        connection.ConnectionString = Way + "3";
        again.Connections["said"]!.Command = statement + " WHERE Qty > 1";
        shop.Tables[statement + " WHERE Qty > 1"] = shop.Tables[statement];
        again.Refresh();
        using var third = Workbook.Open(again.ToArray());
        Is("what was changed is kept", $"Goods 1 {Way}3 \"Goods\" | Query 2 {Way} {statement} WHERE Qty > 1",
            string.Join(" | ", third.Model.Tables.Select(t => $"{t.Name} {t.Rows} {third.Connections[t.Connection!]!.ConnectionString} {third.Connections[t.Connection!]!.Command}")));
        Is("a copy with nothing changed is the same", true, third.ToArray().AsSpan().SequenceEqual(Reopened(third)));

        static byte[] Reopened(Workbook book)
        {
            using var other = Workbook.Open(book.ToArray());
            _ = other.Model.Tables.Count;
            return other.ToArray();
        }
    }

    void Goes()
    {
        var (book, _) = Fresh();
        using var __ = book;
        var connection = book.Connections.Add("shop", ConnectionKind.OleDb, Way, "Goods,Orders", CommandKind.Tables);
        connection.Load(LoadPlace.Model);
        connection.Name = "store";
        Is("another name", "store,store", string.Join(',', book.Model.Tables.Select(t => t.Connection)));
        book.Model.Remove(book.Model["Goods"]!);
        Is("a table goes", "\"Orders\"", connection.Command);
        connection.Refresh();
        Is("and stays away", "Orders", string.Join(',', book.Model.Tables.Select(t => t.Name)));
        connection.Delete();
        Is("the connection takes its tables", "none 0 False", $"{Told(book)} {book.Connections.Count} {connection.Exists}");
        using var saved = Workbook.Open(book.ToArray());
        Is("nothing is left", "False 0", $"{saved.HasModel} {saved.Connections.Count}");
    }

    void Types()
    {
        var (book, shop) = Fresh();
        using var _ = book;
        shop.Tables["All"] = new(
            [new("W", SourceType.WholeNumber), new("M", SourceType.Currency), new("N", SourceType.Number), new("D", SourceType.DateTime), new("L", SourceType.Logical), new("T", SourceType.Text), new("B", SourceType.Hidden)],
            [[(byte)1, 2.5m, 3.5f, new DateTime(2024, 1, 31), true, "x", new byte[] { 1 }], [null, DBNull.Value, null, null, null, null, null]]);
        shop.Tables["Untold"] = new([new("W"), new("N"), new("D"), new("L"), new("T"), new("Mixed"), new("None"), new("B")],
            [[1, 1, new DateTime(2024, 1, 31), true, "x", 1, null, new byte[] { 1 }], [2L, 2.5, null, false, null, "x", null, null]]);
        book.Connections.Add("all", ConnectionKind.OleDb, Way, "All,Untold", CommandKind.Tables).Load(LoadPlace.Model);
        Is("told kinds", "W WholeNumber,M Currency,N DecimalNumber,D Date,L TrueFalse,T Text", string.Join(',', book.Model["All"]!.Columns.Select(c => $"{c.Name} {c.Type}")));
        Is("their formats", ",#,0.00 \"$\";-#,0.00 \"$\";#,0.00 \"$\",,General Date,\"TRUE\";\"TRUE\";\"FALSE\",", string.Join(',', book.Model["All"]!.Columns.Select(c => c.Format)));
        Is("kinds nobody told", "W WholeNumber,N DecimalNumber,D Date,L TrueFalse,T Text,Mixed Text,None Text", string.Join(',', book.Model["Untold"]!.Columns.Select(c => $"{c.Name} {c.Type}")));
    }

    void Refusals()
    {
        var (book, shop) = Fresh();
        using var _ = book;
        var none = book.Connections.Add("none", ConnectionKind.OleDb, Way, "Nothing", CommandKind.Table);
        Refused<InvalidOperationException>("an unknown table", () => none.Load(LoadPlace.Model));
        Is("changes nothing", "False Table Nothing", $"{book.HasModel} {none.CommandKind} {none.Command}");
        shop.Tables["Bytes"] = new([new("B", SourceType.Hidden)], []);
        Refused<InvalidOperationException>("a table of nothing the model can hold", () => book.Connections.Add("bytes", ConnectionKind.OleDb, Way, "Bytes", CommandKind.Table).Load(LoadPlace.Model));
        Is("nor does this", "False", book.HasModel.ToString());
        Refused<InvalidOperationException>("no command", () => book.Connections.Add("empty", ConnectionKind.OleDb, Way).Load(LoadPlace.Model));
        Refused<NotSupportedException>("a command of an unknown kind", () => book.Connections.Add("any", ConnectionKind.OleDb, Way, "Goods", CommandKind.Default).Load(LoadPlace.Model));
        Refused<NotSupportedException>("a driver of ODBC", () => book.Connections.Add("odbc", ConnectionKind.Odbc, "DSN=x", "SELECT 1").Load(LoadPlace.Model));
        Refused<NotSupportedException>("a text file", () => book.Connections.Add("text", ConnectionKind.Text, "list.csv").Load(LoadPlace.Model));
        var held = book.Connections.Add("shop", ConnectionKind.OleDb, Way, "Goods", CommandKind.Table);
        held.Load(LoadPlace.Model);
        Refused<InvalidOperationException>("a sheet through one of the model", () => held.Load(LoadPlace.Table(book.Sheets[0], "A1")));
        Refused<ArgumentException>("an empty command", () => held.Command = " ");
    }
}
