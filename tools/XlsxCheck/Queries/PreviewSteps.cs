using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Queries;

/// <summary>
/// What a program sees of a query before it is loaded: the first rows of each step, with the errors in cells, the tables and
/// lists in them, and what the columns hold.
/// </summary>
sealed class PreviewSteps : SmallSteps
{
    public override string Name => "preview";

    public override void Run(string folder)
    {
        Rows();
        Cells();
        Errors();
        Values();
        Profiles();
        Late();
    }

    static string Row(QueryPreview preview, int row) => string.Join(" | ", preview.Rows[row].Select(c => c.Text));

    void Rows()
    {
        using var book = Workbook.Create(["Data"]);
        var sheet = book.Sheets[0];
        sheet.SetValue(0, 0, "Name");
        sheet.SetValue(0, 1, "Count");
        for (var i = 0; i < 1500; i++)
        {
            sheet.SetValue(i + 1, 0, "n" + i.ToString(CultureInfo.InvariantCulture));
            sheet.SetValue(i + 1, 1, i % 7);
        }
        sheet.AddTable("A1:B1501", "Data");
        var query = book.Queries.Add("Counts", """
            let
                Source = Excel.CurrentWorkbook(){[Name="Data"]}[Content],
                #"Changed Type" = Table.TransformColumnTypes(Source,{{"Name", type text}, {"Count", Int64.Type}}),
                #"Filtered Rows" = Table.SelectRows(#"Changed Type", each [Count] > 4)
            in
                #"Filtered Rows"
            """);
        var changes = book.Package.Changes;
        var preview = query.Preview();
        Is("a query shows its last step", "Filtered Rows Table 428 False 428", $"{preview.Step} {preview.Kind} {preview.Rows.Count} {preview.HasMore} {preview.Count}");
        Is("its columns", "Name nullable text Text, Count nullable Int64.Type WholeNumber", string.Join(", ", preview.Columns.Select(c => $"{c.Name} {c.TypeText} {c.Type}")));
        Is("its first row", "n5 | 5", Row(preview, 0));
        preview = query.Steps["Changed Type"]!.Preview();
        Is("a step shows a thousand rows", "Changed Type 1000 True ", $"{preview.Step} {preview.Rows.Count} {preview.HasMore} {preview.Count}");
        Is("whose columns are measured", "1000 7", $"{preview.Columns[1].Profile!.Count} {preview.Columns[1].Profile!.Distinct}");
        preview = query.Steps[0].Preview(new() { Rows = 10, Profile = PreviewProfile.AllRows });
        Is("as many as asked for, all of them measured", "10 True 1500 1500 any", $"{preview.Rows.Count} {preview.HasMore} {preview.Count} {preview.Columns[0].Profile!.Distinct} {preview.Columns[0].TypeText}");
        preview = query.Steps[0].Preview(new() { Rows = 1500, Profile = PreviewProfile.None });
        Is("all there are", "1500 False 1500 True", $"{preview.Rows.Count} {preview.HasMore} {preview.Count} {preview.Columns[0].Profile == null}");
        preview = query.Steps[0].Preview(new() { Rows = 0 });
        Is("no rows, but the columns", "0 True Name Count 0", $"{preview.Rows.Count} {preview.HasMore} {string.Join(' ', preview.Columns.Select(c => c.Name))} {preview.Columns[0].Profile!.ValidShare}");
        Is("nothing of the workbook changed", true, ReferenceEquals(changes, book.Package.Changes));
        Is("nor was the query loaded", QueryResult.Unknown, query.LastResult);
        Refused<ArgumentOutOfRangeException>("fewer than no rows", () => query.Preview(new() { Rows = -1 }));
        Refused<OperationCanceledException>("one that was called off", () => query.Preview(null, new CancellationToken(true)));
        query.Delete();
        Refused<InvalidOperationException>("a query that is gone", () => query.Preview());
    }

    void Cells()
    {
        using var book = Workbook.Create(["Data"]);
        book.Culture = Culture.DeDE;
        var query = book.Queries.Add("All", """
            let
                Made = #table(type table [n = number, m = Currency.Type, p = Percentage.Type, t = text, l = logical, d = date, h = time, w = datetime, z = datetimezone, s = duration, x = any], {
                    {1234.5, 1234.5, 0.125, "a b", true, #date(2026, 3, 4), #time(13, 14, 15), #datetime(2026, 3, 4, 5, 6, 7), #datetimezone(2026, 3, 4, 5, 6, 7, 2, 0), #duration(1, 2, 3, 4), #table({"A", "B"}, {{1, {2, 3}}})},
                    {null, null, null, null, null, null, null, null, null, null, [a = 1, #"b c" = [d = "deep"]]},
                    {1/3, 0, 1, "", false, null, null, null, null, null, () => 1},
                    {error "no", 1, 1, "x", true, null, null, null, null, null, error Error.Record("Own", "Text of it", [Value = "v", Other = 2])},
                    {0, 1, 1, "x", true, null, null, null, null, null, {1, "b", null}},
                    {1, 1, 1, "x", true, null, null, null, null, null, type text},
                    {1, 1, 1, "x", true, null, null, null, null, null, #binary({1, 2})}
                })
            in
                Made
            """);
        var preview = query.Preview();
        Is("values as the region writes them", "1234,5 | 1.234,50 | 12,50 % | a b | TRUE | 04.03.2026 | 13:14:15 | 04.03.2026 05:06:07 | 04.03.2026 05:06:07 +02:00 | 1.02:03:04 | Table", Row(preview, 0).Replace('\u00a0', ' '));
        Is("nothing", "null | null | null | null | null | null | null | null | null | null | Record", Row(preview, 1));
        Is("many digits", "0,33333333333333331 | 0,00 |  | FALSE | Function", string.Join(" | ", new[] { 0, 1, 3, 4, 10 }.Select(i => preview.Rows[2][i].Text)));
        Is("errors", "Error Error", $"{preview.Rows[3][0].Text} {preview.Rows[3][10].Text}");
        Is("what they say", "Expression.Error: no / Own: Text of it / Value=v\nOther=2", $"{preview.Rows[3][0].Error} / {preview.Rows[3][10].Error} / {preview.Rows[3][10].Error!.Detail}");
        Is("the others", "List Type Binary", string.Join(' ', new[] { 4, 5, 6 }.Select(i => preview.Rows[i][10].Text)));
        Is("which a click leads into", "True True True False True True True", string.Join(' ', preview.Rows.Select(r => r[10].IsLink)));
        Is("the values", "1234.5 1234.5 0.125 a b True 03/04/2026 13:14 03/04/2026 05:06:07 03/04/2026 05:06:07 +02:00 1.02:03:04 ", string.Join(' ', preview.Rows[0].Select(c => Convert.ToString(c.Value, CultureInfo.InvariantCulture))));
        Is("an expression leads there", "Made{0}[x]", preview.Link(0, 10));
        var inner = preview.Open(0, 10);
        Is("into a table", "Table A B 1 | List  Made{0}[x]{0}[B]", $"{inner.Kind} {string.Join(' ', inner.Columns.Select(c => c.Name))} {Row(inner, 0)} {inner.Step} {inner.Link(0, 1)}");
        inner = inner.Open(0, 1);
        Is("a list in it", "List List 2 3 Made{0}[x]{0}[B]{1}", $"{inner.Kind} {inner.Columns[0].Name} {string.Join(' ', inner.Rows.Select(r => r[0].Text))} {inner.Link(1, 0)}");
        inner = inner.Open(1, 0);
        Is("an item of the list", "Number 3 0", $"{inner.Kind} {inner.Value} {inner.Columns.Count}");
        inner = preview.Open(1, 10);
        Is("a record", "Record a | 1 / b c | Record Made{1}[x][b c]", $"{inner.Kind} {Row(inner, 0)} / {Row(inner, 1)} {inner.Link(1, 1)}");
        Is("a record in a record", "d | deep", Row(inner.Open(1, 1), 0));
        Is("a function", "Function function () as any", $"{preview.Open(2, 10).Kind} {preview.Open(2, 10).Value}");
        Is("an error", "Error Own", $"{preview.Open(3, 10).Kind} {preview.Open(3, 10).Error!.Reason}");
        query.Steps.Add("x", preview.Link(0, 10));
        Is("a step with the expression", "x Table 1 | List", $"{query.Preview().Step} {query.Preview().Kind} {Row(query.Preview(), 0)}");
        Refused<ArgumentOutOfRangeException>("a row that is not shown", () => preview.Link(7, 0));
        Refused<ArgumentOutOfRangeException>("a column there is none", () => preview.Open(0, 11));

        book.Sheets[0].SetValue(0, 0, "H");
        book.Sheets[0].SetValue(1, 0, 1);
        book.Sheets[0].AddTable("A1:A2", "First");
        book.Queries.Add("Here", "Excel.CurrentWorkbook()");
        preview = book.Queries["Here"]!.Preview();
        Is("rows a table tells apart are found by their names", "Source{[Name=\"First\"]}[Content]", preview.Link(0, 0));
        Is("a query without steps", " Source H 1", $"{preview.Step} {preview.Formula} {preview.Open(0, 0).Columns[0].Name} {Row(preview.Open(0, 0), 0)}");
    }

    void Errors()
    {
        using var book = Workbook.Create(["Data"]);
        var query = book.Queries.Add("Q", """
            let
                Source = #table({"a"}, {{1}, {2}}),
                Wrong = Table.RemoveColumns(Source,{"b"}),
                Next = NoSuch(Wrong)
            in
                Next
            """);
        Is("a step before what is wrong", "1 2", string.Join(' ', query.Steps[0].Preview().Rows.Select(r => r[0].Text)));
        var preview = query.Steps[1].Preview();
        Is("a step that ends in an error", "Error Expression.Error b 0", $"{preview.Kind} {preview.Error!.Reason} {preview.Error.Detail} {preview.Rows.Count}");
        preview = query.Preview();
        Is("a name nobody knows", "Next Error Expression.Error True", $"{preview.Step} {preview.Kind} {preview.Error!.Reason} {preview.Error.Message.Contains("NoSuch")}");
        query.Formula = "let a = ";
        Is("no formula", "Error Expression.SyntaxError", $"{query.Preview().Kind} {query.Preview().Error!.Reason}");
        query.Formula = "let b = a + 1, a = 1, c = 7 in b * 2";
        Is("steps in another order", "2 1 7 4", $"{query.Steps["b"]!.Preview().Value} {query.Steps["a"]!.Preview().Value} {query.Steps["c"]!.Preview().Value} {query.Preview().Value}");
        Is("a result that is no step", "|(b * 2)", $"{query.Preview().Step}|{query.Preview().Formula}");
        query.Formula = """
            let Source = Table.FromRecords({[a = 1], [a = 2], [a = 0], [a = 5]}), Kept = Table.SelectRows(Source, each if [a] = 0 then error "none" else true) in Kept
            """;
        preview = query.Preview();
        Is("rows before one that fails", "Table 1 2 none True ", $"{preview.Kind} {string.Join(' ', preview.Rows.Select(r => r[0].Text))} {preview.Error!.Message} {preview.HasMore || preview.Rows.Count == 2} {preview.Count}");
        Is("which a preview that ends before it does not meet", "2 True", $"{query.Preview(new() { Rows = 2 }).Rows.Count} {query.Preview(new() { Rows = 2 }).HasMore}");
        query.Formula = "File.Contents(\"C:\\none.txt\")";
        Is("a file no source knows", "Error", query.Preview().Kind.ToString());
        query.Formula = "let f = (n) => @f(n + 1) in f(0)";
        Is("functions without end", "Error", query.Preview().Kind.ToString());
    }

    void Values()
    {
        using var book = Workbook.Create(["Data"]);
        var query = book.Queries.Add("Q", "5");
        string Of(string formula)
        {
            query.Formula = formula;
            var shown = query.Preview();
            return $"{shown.Kind} {shown.Value?.Text} {shown.Columns.Count} {shown.Rows.Count}";
        }
        Is("a number", "Number 5 0 0", Of("5"));
        Is("nothing", "Null null 0 0", Of("null"));
        Is("a text", "Text a 0 0", Of("\"a\""));
        Is("a list", "List  1 3", Of("{1, 2, 3}"));
        Is("a list of a type", "number", ListType());
        Is("a record", "Record  2 1", Of("[a = 1]"));
        Is("a type", "Type table [a = number] 0 0", Of("type table [a = number]"));
        Is("a function", "Function function (x as number) as text 0 0", Of("(x as number) as text => \"\""));
        Is("a parameter", "Text x 0 0", Of("\"x\" meta [IsParameterQuery=true, Type=\"Text\", IsParameterQueryRequired=true]"));
        Is("a list without end", "List  1 1000", Of("List.Generate(() => 0, each true, each _ + 1)"));

        string ListType()
        {
            query.Formula = "Table.FromRecords({[a = 1]}, type table [a = number])[a]";
            return query.Preview().Columns[0].TypeText;
        }
    }

    void Profiles()
    {
        using var book = Workbook.Create(["Data"]);
        var query = book.Queries.Add("Q", """
            let
                Source = #table(type table [n = number, t = text, d = date, l = logical, x = any, r = record, c = Currency.Type, u = duration], {
                    {1, "b", #date(2026, 1, 1), true, 1, [], 1, #duration(1, 0, 0, 0)}, {2, "a", #date(2026, 1, 3), true, "a", [], 2.5, #duration(0, 0, 0, 0)}, {2, "", null, false, null, [], 1, null},
                    {null, "b", null, null, 1, [], 0, null}, {error "e", "b", null, null, 2, [], 1, null}, {#nan, null, null, null, 2, null, 1, null}, {0, "c", null, null, 2, [], 1, null}, {-0.0, "c", null, null, 2, [], 1, null}
                }),
                Measured = Table.Profile(Table.SelectRows(Table.ReplaceErrorValues(Source, {{"n", null}}), each [n] = null or not Number.IsNaN([n])))
            in
                Source
            """);
        var columns = query.Steps[0].Preview().Columns;
        ColumnProfile Of(string name) => columns.First(c => c.Name == name).Profile!;
        var n = Of("n");
        Is("numbers", "8 1 1 6", $"{n.Count} {n.Errors} {n.Empty} {n.Valid}");
        Is("the parts of them", "0.75 0.125 0.125", string.Create(CultureInfo.InvariantCulture, $"{n.ValidShare} {n.ErrorShare} {n.EmptyShare}"));
        Is("the different ones", "5 3 2 1", $"{n.Distinct} {n.Unique} {n.Zeros} {n.NotNumbers}");
        var t = Of("t");
        Is("texts", "8 0 1 7 5 3 1 ", $"{t.Count} {t.Errors} {t.Empty} {t.Valid} {t.Distinct} {t.Unique} {t.EmptyTexts} {t.Zeros}");
        Is("the most frequent first", "b 3, c 2, a 1,  1, null 1", string.Join(", ", t.Frequent.Select(f => $"{f.Value} {f.Count}")));
        Is("least and greatest text", " c  ", $"{t.Minimum} {t.Maximum} {t.Average} {t.Deviation}");
        Is("dates", "01/01/2026 01/03/2026 01/02/2026", $"{Shown(Of("d").Minimum)} {Shown(Of("d").Maximum)} {Shown(Of("d").Average)}");
        Is("logicals", "FALSE TRUE  3", $"{Of("l").Minimum} {Of("l").Maximum} {Of("l").Average} {Of("l").Distinct}");
        Is("a column of any type has no least", "True 4", $"{Of("x").Minimum == null} {Of("x").Distinct}");
        Is("records are not told apart", "True 0 7 1", $"{Of("r").Distinct == null} {Of("r").Frequent.Count} {Of("r").Valid} {Of("r").Empty}");
        Is("money", "0 2.5 1.0625", string.Create(CultureInfo.InvariantCulture, $"{Of("c").Minimum!.Value} {Of("c").Maximum!.Value} {Of("c").Average!.Value}"));
        Is("lengths of time", "12:00:00", Of("u").Average!.Text);
        Is("as many of the frequent ones as asked for", "2", query.Steps[0].Preview(new() { FrequentValues = 2 }).Columns[1].Profile!.Frequent.Count.ToString(CultureInfo.InvariantCulture));

        // The same as the function says of the columns that hold no error and no #nan.
        query.Formula = query.Formula.Replace("Source\r\nin", "Source\nin").Replace("Table.SelectRows(Table.ReplaceErrorValues(Source, {{\"n\", null}}), each [n] = null or not Number.IsNaN([n]))", "Clean")
            .Replace("Measured =", "Clean = Table.SelectRows(Table.ReplaceErrorValues(Source, {{\"n\", null}}), each [n] = null or not Number.IsNaN([n])), Measured =");
        var (measured, clean) = (query.Steps["Measured"]!.Preview(), query.Steps["Clean"]!.Preview());
        foreach (var row in measured.Rows)
        {
            var profile = clean.Columns.First(c => c.Name == row[0].Text).Profile!;
            string Cell(string name) => row[measured.Columns.ToList().FindIndex(c => c.Name == name)] is { Kind: not QueryResult.Null } cell ? cell.Value + "" : "";
            Is($"the column {row[0]} as Table.Profile", $"{Cell("Min")} {Cell("Max")} {Cell("Average")} {Cell("StandardDeviation")} {Cell("Count")} {Cell("NullCount")}",
                $"{profile.Minimum?.Value} {profile.Maximum?.Value} {profile.Average?.Value} {profile.Deviation?.Value} {profile.Count} {profile.Empty}");
            if (Cell("DistinctCount") is { Length: > 0 } distinct)
                Is($"the different values of {row[0]}", distinct, profile.Distinct + "");
        }

        static string Shown(PreviewCell? cell) => Convert.ToString(cell?.Value, CultureInfo.InvariantCulture) + "";
    }

    void Late()
    {
        var loop = new WaitingSteps.Loop();
        var source = new WaitingSteps.Late(loop);
        using var book = Workbook.Create(["Data"]);
        book.Connections.Sources.Add(source);
        for (var i = 0; i < 40; i++)
            source.All[$@"C:\{i}.txt"] = "t" + i.ToString(CultureInfo.InvariantCulture);
        var query = book.Queries.Add("Q", """
            let Source = Text.FromBinary(File.Contents("C:\0.txt")), Paths = Table.FromList({0..39}, each {"C:\" & Text.From(_) & ".txt"}, {"Path"}),
                Read = Table.AddColumn(Paths, "T", each Text.FromBinary(File.Contents([Path]))), Named = Table.AddColumn(Read, "S", each Source) in Named
            """);
        var kept = new PreviewAnswers();
        var preview = loop.Run(() => query.PreviewAsync(new() { Answers = kept }));
        Is("files that come late", "40 C:\\39.txt | t39 | t0 40", $"{preview.Rows.Count} {Row(preview, 39)} {source.Asked.Count}");
        Is("in few goes", true, loop.Idle <= 3);
        source.Told();
        source.All[@"C:\0.txt"] = "new";
        Is("the next step asks for nothing", "t0 ", $"{loop.Run(() => query.Steps[2].PreviewAsync(new() { Answers = kept })).Rows[0][1]} {source.Told()}");
        Is("one that keeps nothing does", @"new C:\0.txt", $"{loop.Run(() => query.Steps[0].PreviewAsync()).Value} {source.Told()}");
        Is("a click", "t5", loop.Run(() => preview.OpenAsync(5, 1, new() { Answers = kept })).Value!.Text);
        Is("nothing ran on another thread", false, source.IsElsewhere);
        source.All.Remove(@"C:\7.txt");
        preview = loop.Run(() => query.Steps["Read"]!.PreviewAsync());
        Is("a file that is missing is an error of its cell", "Error 1 39", $"{preview.Rows[7][1]} {preview.Columns[1].Profile!.Errors} {preview.Columns[1].Profile!.Valid}");
    }
}
