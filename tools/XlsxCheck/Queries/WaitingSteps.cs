using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Mashup;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Queries;

/// <summary>
/// Sources that answer late on the very thread that asks, as in a browser: whatever waited for them would wait for ever. The
/// thread here does one thing after the other, and an answer comes only when it has nothing else to do.
/// </summary>
sealed class WaitingSteps : SmallSteps
{
    public override string Name => "waiting";

    /// <summary>A thread with a queue of things to do, as that of a window or a browser.</summary>
    internal sealed class Loop : SynchronizationContext
    {
        readonly Queue<(SendOrPostCallback Do, object? With)> next = new();
        readonly Queue<Action> later = new();
        readonly int thread = Environment.CurrentManagedThreadId;

        /// <summary>How often the thread had nothing to do but to wait for answers.</summary>
        public int Idle { get; private set; }

        public override void Post(SendOrPostCallback d, object? state)
        {
            lock (next)
                next.Enqueue((d, state));
        }

        /// <summary>Does something when there is nothing else to do.</summary>
        public void Later(Action work) => later.Enqueue(work);

        public bool IsHere => Environment.CurrentManagedThreadId == thread;

        public T Run<T>(Func<Task<T>> work)
        {
            var before = Current;
            SetSynchronizationContext(this);
            try
            {
                var task = work();
                var waited = 0;
                while (!task.IsCompleted)
                {
                    (SendOrPostCallback Do, object? With) one;
                    lock (next)
                        next.TryDequeue(out one);
                    if (one.Do != null)
                        one.Do(one.With);
                    else if (later.Count > 0)
                    {
                        Idle++;
                        for (var n = later.Count; n > 0; n--)
                            later.Dequeue()();
                    }
                    else if (++waited > 5_000)
                        throw new InvalidOperationException("Nothing goes on any more.");
                    else
                        Thread.Sleep(1);
                }
                return task.GetAwaiter().GetResult();
            }
            finally
            {
                SetSynchronizationContext(before);
            }
        }
    }

    /// <summary>What a program can reach, which it has only a while later.</summary>
    internal sealed class Late(Loop loop) : IConnectionSource, IMashupHost
    {
        public Dictionary<string, string> All { get; } = [];
        public List<string> Asked { get; } = [];
        public int Open { get; private set; }
        public int MostOpen { get; private set; }
        public bool IsElsewhere { get; private set; }

        async ValueTask<T?> Found<T>(string what, Func<string, T> make) where T : class
        {
            IsElsewhere |= !loop.IsHere;
            Asked.Add(what);
            MostOpen = Math.Max(MostOpen, ++Open);
            var coming = new TaskCompletionSource();
            loop.Later(coming.SetResult);
            await coming.Task;
            IsElsewhere |= !loop.IsHere;
            Open--;
            return All.GetValueOrDefault(what) is not { } found ? null : found.StartsWith('!') ? throw new IOException(found[1..]) : make(found);
        }

        public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) =>
            Found(request.Command, text => new SourceTable([new("a", SourceType.Text)], [[text]]));

        public ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel) => Found(request.ConnectionString, Encoding.UTF8.GetBytes);

        TimeZoneInfo IMashupHost.TimeZone => TimeZoneInfo.Utc;

        DateTimeOffset IMashupHost.Now => new(2024, 1, 2, 3, 4, ++looks, TimeSpan.Zero);

        int looks;

        async ValueTask<MashupResponse> IMashupHost.Send(MashupRequest request, CancellationToken cancel) =>
            await Found(request.Url, text => new MashupResponse(Encoding.UTF8.GetBytes(text), text == "busy" ? 503 : 200)) ?? new MashupResponse([], 404);

        async ValueTask<IReadOnlyList<MashupFile>> IMashupHost.ReadFolder(string path, CancellationToken cancel) =>
            await Found(path, text => text.Split(',').Select(name => new MashupFile(path + "\\" + name)).ToArray()) ?? throw new DirectoryNotFoundException(path);

        async ValueTask<byte[]> IMashupHost.ReadFile(string path, CancellationToken cancel) => await Found(path, Encoding.UTF8.GetBytes) ?? throw new FileNotFoundException("There is no such file.", path);

        async ValueTask<MValue> IMashupHost.Connect(string function, IReadOnlyList<MValue> arguments, CancellationToken cancel) =>
            await Found(function, _ => MashupTables.Database([("dbo", "Orders", () => MashupTables.Of([new("n", typeof(int))], [[1], [2]]))])) ?? throw IMashupHost.Refused(function);

        async ValueTask<MValue?> IMashupHost.NativeQuery(MValue target, string query, MValue parameters, MValue options, CancellationToken cancel) =>
            await Found(query, text => MashupTables.Of([new("n", typeof(int))], [[text.Length]]));

        /// <summary>What was asked for since the last time.</summary>
        public string Told()
        {
            var told = string.Join(" | ", Asked);
            Asked.Clear();
            MostOpen = Open;
            return told;
        }
    }

    public override void Run(string folder)
    {
        Books();
        Together();
        Failures();
        Engines();
    }

    static string Held(Worksheet sheet, string range)
    {
        var cells = RangeRef.Parse(range);
        return string.Join(" | ", Enumerable.Range(cells.Row, cells.Rows).Select(row => string.Join(',', Enumerable.Range(cells.Column, cells.Columns).Select(column => sheet[row, column] switch
        {
            { Kind: ValueKind.Number } number => number.Number.ToString(CultureInfo.InvariantCulture),
            { Kind: ValueKind.Text } text => text.Text,
            _ => "",
        }))));
    }

    void Books()
    {
        var loop = new Loop();
        var source = new Late(loop);
        using var book = Workbook.Create(["Data", "Other"]);
        book.Connections.Sources.Add(new Late(loop));
        book.Connections.Sources.Add(source);
        source.All[@"C:\a.csv"] = "Item,Count\r\nPens,4\r\nInk,2\r\n";
        source.All["https://example.com/b"] = "[{\"Item\": \"Ink\", \"Price\": 7.5}]";
        var orders = book.Queries.Add("Orders", """let Source = Csv.Document(File.Contents("C:\a.csv")), Top = Table.PromoteHeaders(Source) in Top""");
        var loaded = loop.Run(() => orders.LoadAsync(LoadPlace.Table(book.Sheets[0], "A1")));
        Is("a query loads a file that comes late", "Item,Count | Pens,4 | Ink,2", Held(book.Sheets[0], "A1:B3"));
        Is("which was asked for once", @"C:\a.csv", source.Told());
        Is("its rows", 2, loaded.Rows);
        book.Queries.Add("Prices", """
            let Source = Json.Document(Web.Contents("https://example.com/b")), Rows = Table.FromRecords(Source),
                Joined = Table.NestedJoin(Orders, {"Item"}, Rows, {"Item"}, "P"), Opened = Table.ExpandTableColumn(Joined, "P", {"Price"}) in Opened
            """);
        loop.Run(() => book.Queries["Prices"]!.LoadAsync(LoadPlace.Table(book.Sheets[1], "A1")));
        Is("one with two sources", "Item,Count,Price | Pens,4, | Ink,2,7.5", Held(book.Sheets[1], "A1:C3"));
        Is("each asked for once", @"C:\a.csv | https://example.com/b", source.Told());
        source.All[@"C:\a.csv"] = "Item,Count\r\nPens,5\r\n";
        var results = loop.Run(() => book.RefreshAsync());
        Is("refresh all", "1 1", string.Join(" ", results.Select(r => r.Error ?? r.Rows.ToString(CultureInfo.InvariantCulture))));
        Is("the cells of both", "Pens,5 / Pens,5,", $"{Held(book.Sheets[0], "A2:B2")} / {Held(book.Sheets[1], "A2:C2")}");
        Is("two queries that want the same file ask for it once", @"C:\a.csv | https://example.com/b", string.Join(" | ", source.Told().Split(" | ").Order(StringComparer.Ordinal)));
        var one = loop.Run(() => loaded.Table!.RefreshAsync());
        Is("one table", "1 " + @"C:\a.csv", $"{one.Rows} {source.Told()}");
        Is("one connection", 1, loop.Run(() => loaded.Connection!.RefreshAsync()).Count);
        source.Told();
        var data = book.Connections.Add("Base", ConnectionKind.OleDb, "Provider=x", "select 1");
        source.All["select 1"] = "one";
        loop.Run(() => data.LoadAsync(LoadPlace.Range(book.Sheets[1], "H1")));
        Is("a connection that is no query", "a | one", Held(book.Sheets[1], "H1:H2"));
        source.All["select 2"] = "two";
        book.Queries.Add("Asked", """Sql.Database("server", "sales", [Query = "select 2"])""");
        var model = loop.Run(() => book.Queries["Asked"]!.LoadAsync(LoadPlace.Model));
        Is("into the data model", "1 select 1 | select 2", $"{model.Rows} {source.Told()}");
        Is("refresh all with the model", 4, loop.Run(() => book.RefreshAsync()).Count);
        Is("nothing ran on another thread", false, source.IsElsewhere);
        source.All.Clear();
        Refused<InvalidOperationException>("a source that knows nothing", () => loop.Run(() => orders.LoadAsync(LoadPlace.Table(book.Sheets[0], "J1"))));
    }

    void Together()
    {
        var loop = new Loop();
        var source = new Late(loop);
        using var book = Workbook.Create();
        book.Connections.Sources.Add(source);
        for (var i = 0; i < 6; i++)
        {
            source.All[$@"C:\{i}.txt"] = $"t{i}";
            book.Queries.Add("Q" + i, $$$"""#table({"a"}, {{Text.FromBinary(File.Contents("C:\{{{i}}}.txt"))}})""");
            loop.Run(() => book.Queries["Q" + i]!.LoadAsync(LoadPlace.Table(book.Sheets[0], new CellRef(0, i * 2).ToString())));
        }
        source.Told();
        for (var i = 0; i < 6; i++)
            source.All[$@"C:\{i}.txt"] = $"u{i}";
        var idle = loop.Idle;
        loop.Run(() => book.RefreshAsync());
        Is("queries wait side by side", 6, source.MostOpen);
        Is("and so but once", 1, loop.Idle - idle);
        Is("all are filled", "u0,,u1,,u2,,u3,,u4,,u5", Held(book.Sheets[0], "A2:K2"));

        // The files of a folder put together: what the rows behind want is asked for with the first.
        source.Told();
        for (var i = 0; i < 40; i++)
            source.All[$@"C:\many\{i}.csv"] = $"n,t\r\n{i},x\r\n";
        idle = loop.Idle;
        var list = string.Join(", ", Enumerable.Range(0, 40).Select(i => $"{{\"C:\\many\\{i}.csv\"}}"));
        book.Queries.Add("Many", $$"""
            let Files = #table({"Path"}, {{{list}}}), Read = Table.AddColumn(Files, "T", each Table.PromoteHeaders(Csv.Document(File.Contents([Path]), 2))),
                Opened = Table.ExpandTableColumn(Read, "T", {"n", "t"}) in Opened
            """);
        var rows = loop.Run(() => book.Queries["Many"]!.LoadAsync(LoadPlace.NewSheet)).Rows;
        Is("forty files in one table", "40 40", $"{rows} {source.Asked.Count}");
        Is("in few goes", true, loop.Idle - idle is > 1 and <= 3);
        source.Told();
        idle = loop.Idle;
        var paths = string.Join(", ", Enumerable.Range(0, 40).Select(i => $"\"C:\\many\\{i}.csv\""));
        book.Queries.Add("Lists", $$"""Table.Combine(List.Transform({{{paths}}}, each Table.PromoteHeaders(Csv.Document(File.Contents(_)))))""");
        rows = loop.Run(() => book.Queries["Lists"]!.LoadAsync(LoadPlace.NewSheet)).Rows;
        Is("the same as a list of tables", "40 40", $"{rows} {source.Asked.Count}");
        Is("in few goes, too", true, loop.Idle - idle is > 1 and <= 3);
        source.Told();
        idle = loop.Idle;
        book.Queries.Add("Cells", $$"""Table.AddColumn(#table({"Path"}, {{{list}}}), "T", each Text.FromBinary(File.Contents([Path])))""");
        rows = loop.Run(() => book.Queries["Cells"]!.LoadAsync(LoadPlace.NewSheet)).Rows;
        Is("a cell for each file", "40 40", $"{rows} {source.Asked.Count}");
        Is("and there", true, loop.Idle - idle is > 1 and <= 3);
    }

    void Failures()
    {
        var loop = new Loop();
        var source = new Late(loop);
        using var book = Workbook.Create();
        book.Connections.Sources.Add(source);
        source.All[@"C:\a.txt"] = "x";
        var query = book.Queries.Add("Q", """#table({"a"}, {{Text.FromBinary(File.Contents("C:\a.txt"))}})""");
        loop.Run(() => query.LoadAsync(LoadPlace.Table(book.Sheets[0], "A1")));
        source.All[@"C:\a.txt"] = "!The disk is gone.";
        var result = loop.Run(() => book.RefreshAsync())[0];
        // An error in a cell leaves it empty, and is counted.
        Is("a source that fails late", "1 1 ", $"{result.Rows} {result.Errors} {result.Error}");
        query.Formula = """let a = Text.FromBinary(File.Contents("C:\a.txt")) in #table({a}, {{1}})""";
        Is("an error that ends the query", "[DataSource.Error] The disk is gone.", loop.Run(() => book.RefreshAsync())[0].Error);
        query.Formula = """#table({"a"}, {{try Text.FromBinary(File.Contents("C:\a.txt")) otherwise "none"}})""";
        Is("one the formula catches", null, loop.Run(() => book.RefreshAsync())[0].Error);
        Is("and goes on from", "none", Held(book.Sheets[0], "A2:A2"));
        using var stop = new CancellationTokenSource();
        source.All[@"C:\a.txt"] = "y";
        var before = source.Asked.Count;
        Refused<OperationCanceledException>("a refresh is cancelled while it waits", () => loop.Run(() =>
        {
            var going = book.RefreshAsync(cancel: stop.Token);
            stop.Cancel();
            return going;
        }));
        Is("it had asked", before + 1, source.Asked.Count);
        Is("nothing is changed", "none", Held(book.Sheets[0], "A2:A2"));
        loop.Run(() => book.RefreshAsync());
        Is("the next one goes through", "y", Held(book.Sheets[0], "A2:A2"));
    }

    void Engines()
    {
        var loop = new Loop();
        var host = new Late(loop);
        string Value(string formula) => loop.Run(() => MashupEngine.RunAsync(host, engine => engine.Evaluate(formula) switch { MText text => text.Text, MNumber number => number.ToString()!, var other => other.ToString()! }));
        host.All["https://a.test/x"] = "hello";
        Is("an engine without a workbook", "hello", Value("Text.FromBinary(Web.Contents(\"https://a.test/x\"))"));
        Is("one question", "https://a.test/x", host.Told());
        Is("an address read twice", "hellohello", Value("let a = () => Text.FromBinary(Web.Contents(\"https://a.test/x\")) in a() & a()"));
        Is("is asked for once", "https://a.test/x", host.Told());
        Is("read anew each time", "hellohello", Value("let a = () => Text.FromBinary(Web.Contents(\"https://a.test/x\", [IsRetry = true])) in a() & a()"));
        Is("it is asked for twice", "https://a.test/x | https://a.test/x", host.Told());
        host.All["https://a.test/busy"] = "busy";
        Is("an answer that is none", "no", Value("let a = () => Text.FromBinary(Web.Contents(\"https://a.test/busy\")) in try a() otherwise try a() otherwise \"no\""));
        Is("is asked for again", "https://a.test/busy | https://a.test/busy", host.Told());
        // What is new each time somebody looks stays the same until the answers are there.
        host.All["https://a.test/x?t=03%3A04%3A01"] = "first";
        host.All["https://a.test/x?t=03%3A04%3A02"] = "second";
        Is("an address with the time in it", "first", Value("Text.FromBinary(Web.Contents(\"https://a.test/x\", [Query = [t = Time.ToText(DateTime.Time(DateTime.LocalNow()), [Format = \"HH:mm:ss\", Culture = \"\"])]]))"));
        Is("and with a number by chance", 1, (Value("(try Text.FromBinary(Web.Contents(\"https://a.test/x?r=\" & Text.From(Number.Random()) & Text.NewGuid())) otherwise \"none\")"), host.Asked.Count(a => a.Contains("?r="))).Item2);
        host.Told();
        host.All[@"C:\f"] = "a.txt,b.txt";
        host.All[@"C:\f\a.txt"] = "A";
        host.All[@"C:\f\b.txt"] = "B";
        Is("a folder and its files", "AB", Value("""Text.Combine(Table.AddColumn(Folder.Contents("C:\f"), "t", each Text.FromBinary([Content]))[t])"""));
        Is("each once", @"C:\f | C:\f\a.txt | C:\f\b.txt", host.Told());
        host.All["Sql.Database"] = "";
        host.All["select n"] = "12345";
        Is("a table of a database", "3", Value("""List.Sum(Sql.Database("s", "d"){[Schema="dbo", Item="Orders"]}[Data][n])"""));
        Is("a query put to a database", "10", Value("""let d = Sql.Database("s", "d"), q = () => Value.NativeQuery(d, "select n"){0}[n] in q() + q()"""));
        Is("asked for once", "Sql.Database | Sql.Database | select n", host.Told());
        Is("a query put to a table in it", "10", Value("""let d = Sql.Database("s", "d"){[Schema="dbo", Item="Orders"]}[Data], q = () => Value.NativeQuery(d, "select n"){0}[n] in q() + q()"""));
        Is("what the host refuses", "no", Value("""try Oracle.Database("s") otherwise "no" """));
        Refused<MException>("an error passes through", () => Value("error \"x\""));
        // Rows are worked out only when somebody goes through them, and what they need comes then.
        host.All[@"C:\1.txt"] = "one";
        var rows = loop.Run(() => MashupEngine.RunAsync(host, engine => ((MTable)engine.Evaluate("""Table.AddColumn(#table({"a"}, {{1}}), "b", each Text.FromBinary(File.Contents("C:\1.txt")))""")).Rows.Select(r => r[1].Value.ToString()).ToList()));
        Is("rows that need answers", "one", rows[0]!.Trim('"'));
        Is("nothing ran on another thread", false, host.IsElsewhere);
        // Work that wants something else each time it is done again would never end.
        var round = 0;
        Is("work that asks for something else each time", "Expression.Error: The formula asks for something else each time it is evaluated.", loop.Run(async () =>
        {
            try
            {
                return await MashupEngine.RunAsync(host, engine => engine.Evaluate($"Text.FromBinary(Web.Contents(\"https://a.test/{++round}\"))").ToString());
            }
            catch (MException error)
            {
                return $"{error.Reason}: {error.Message}";
            }
        }));
        Is("is given up", true, round is > 100 and < 110);
        host.Told();
        // Deep down, where the stack ran out, the evaluation goes on in another thread; the host is asked in its own.
        host.Told();
        host.All["https://a.test/deep"] = "deep";
        Is("asked from far below", "deep", Value("let f = (n) => if n = 0 then Text.FromBinary(Web.Contents(\"https://a.test/deep\")) else let x = @f(n - 1) in x & \"\" in f(20000)"));
        Is("in the thread that evaluates", false, host.IsElsewhere);
    }
}
