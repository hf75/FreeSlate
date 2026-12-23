using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Queries;

/// <summary>
/// Queries kept in a workbook: names and formulas as Excel takes and writes them (measured with Excel 16 through Queries.Add
/// and WorkbookQuery), steps, groups, parameters, undoing, and that the part stays as it was where nobody changed it.
/// </summary>
sealed class QueryFileSteps : SmallSteps
{
    public override string Name => "queries";

    public override void Run(string folder)
    {
        Names();
        References();
        Taken();
        Written();
        Evaluated();
        Unreadable(folder);
        Steps_();
        Groups();
        Parameters();
        Kept(folder);
    }

    void Names()
    {
        using var book = Workbook.Create();
        var queries = book.Queries;
        foreach (var name in new[] { " lead", "trail ", "x", "X", "a/b [c] %", "let", "Ümläut", "1st" })
            queries.Add(name, "1");
        Is("names in their order", " lead|trail |x|X|a/b [c] %|let|Ümläut|1st", string.Join('|', queries));
        foreach (var name in new[] { "", "  ", "a.b", "a\"b", "x", "let" })
            Refused<InvalidOperationException>($"a query named '{name}'", () => queries.Add(name, "1"));
        Is("written as the language writes names",
            "section Section1;\r\n\r\nshared #\" lead\" = 1;\r\n\r\nshared #\"trail \" = 1;\r\n\r\nshared x = 1;\r\n\r\nshared X = 1;\r\n\r\nshared #\"a/b [c] %\" = 1;\r\n\r\nshared #\"let\" = 1;\r\n\r\n"
            + "shared Ümläut = 1;\r\n\r\nshared #\"1st\" = 1;", queries.Section);
        Refused<InvalidOperationException>("a name another query has", () => queries["x"]!.Name = "X");
        Is("a query of the other case", "X", queries["X"]!.Name);
        foreach (var query in queries.ToList())
            query.Delete();
        Is("nothing left", "section Section1;", queries.Section);
        Is("no queries", 0, queries.Count);
    }

    void References()
    {
        using var book = Workbook.Create();
        var one = book.Queries.Add("Q1", "#table({\"Q1\"},{{1}})");
        var user = book.Queries.Add("User", """
            let
                /* Q1 in a comment */ A = Q1, // Q1
                B = Q1[Q1],
                C = [Q1 = 1, D = Q1],
                D = let Q1 = 5 in Q1,
                E = (Q1) => Q1 + 1,
                F = (x) => Q1,
                G = each [Q1],
                H = "Q1",
                I = Section1!Q1,
                J = type table [Q1 = number],
                K = #"Q1",
                L = #shared[Q1],
                M = [Q1 = Q1],
                N = Q1.x
            in
                {A, B, C, D, E(1), F(1), H, I, J, K, L, M}
            """.ReplaceLineEndings("\n"));
        one.Name = "New name";
        // What Excel made of the same formula.
        Is("a query's name in the others", """
            let
                /* Q1 in a comment */ A = #"New name", // Q1
                B = #"New name"[Q1],
                C = [Q1 = 1, D = Q1],
                D = let Q1 = 5 in Q1,
                E = (Q1) => Q1 + 1,
                F = (x) => #"New name",
                G = each [Q1],
                H = "Q1",
                I = Section1!#"New name",
                J = type table [Q1 = number],
                K = #"New name",
                L = #shared[Q1],
                M = [Q1 = #"New name"],
                N = Q1.x
            in
                {A, B, C, D, E(1), F(1), H, I, J, K, L, M}
            """.ReplaceLineEndings("\n"), user.Formula);
        one.Name = "each";
        user.Formula = "#\"each\" + 1";
        one.Name = "Plain";
        Is("without quotation marks where it needs none", "Plain + 1", user.Formula);
    }

    /// <summary>Queries named as something the formulas have already, each with what Excel makes of it.</summary>
    void Taken()
    {
        // The formula that uses One, and what it is once One is called Rates; null where Excel refuses the name.
        foreach (var (formula, wanted) in new[]
        {
            ("Rates + One", "Rates + Rates"), ("Rates + 1", "Rates + 1"), ("let Rates = One in Rates", "let Rates = Rates in Rates"),
            ("[a = let Rates = 5 in Rates, b = One]", "[a = let Rates = 5 in Rates, b = Rates]"), ("[Rates = One, b = 2]", "[Rates = Rates, b = 2]"),
            ("[Rates = 7, b = Section1!One]", "[Rates = 7, b = Section1!Rates]"), ("let One = ", "let One = "),
            ("let Rates = 5, T = One in Rates + T", null), ("(Rates) => One + Rates", null),
        })
        {
            using var book = Workbook.Create();
            var one = book.Queries.Add("One", "1");
            var other = book.Queries.Add("Other", formula);
            if (wanted != null)
            {
                one.Name = "Rates";
                Is(formula, wanted, other.Formula);
                continue;
            }
            Refused<InvalidOperationException>(formula, () => one.Name = "Rates");
            Is(formula + " stays", formula + " beside One", $"{other.Formula} beside {one.Name}");
        }
        using var self = Workbook.Create();
        var query = self.Queries.Add("One", "(x) => if x = 0 then 0 else @One(x - 1)");
        query.Name = "Rates";
        Is("a function that calls itself", "(x) => if x = 0 then 0 else @Rates(x - 1)", query.Formula);
        Is("it is a function", true, query.IsFunction);
    }

    /// <summary>What a formula means among the others: each query by its name, by that of its section, and all of them.</summary>
    void Evaluated()
    {
        using var book = Workbook.Create();
        book.Queries.Add("One", "1");
        book.Queries.Add("Two", "Section1!One + 1");
        book.Queries.Add("Sum", "#sections[Section1][Two] + #shared[One] + List.Sum({One, Two})");
        book.Queries.Add("Bad", "1 1");
        book.Queries.Add("Nobody", "Nothing + 1");
        object? Value(string query) => book.Queries.Evaluator.Evaluate(book, query, default).Result.Rows.Single()[0];
        Is("a query by its section", 2.0, Value("Two"));
        Is("queries by their names", 6.0, Value("Sum"));
        Refused<InvalidOperationException>("a text that is no formula", () => Value("Bad"));
        Refused<InvalidOperationException>("a name that means nothing", () => Value("Nobody"));
        Is("queries used", "One|Two", $"{book.Queries["Two"]!.Uses.Single()}|{string.Join(',', book.Queries["Sum"]!.Uses.Where(q => q.Name == "Two"))}");
    }

    /// <summary>Comments around formulas, and a document with a formula that cannot be read.</summary>
    void Unreadable(string folder)
    {
        var path = Path.Combine(folder, "unreadable.xlsx");
        using (var book = Workbook.Create())
        {
            book.Queries.Add("One", "1");
            book.Save(path);
        }
        Put("section Section1;\r\n\r\n// before\r\nshared One = /* in front */ 1 // behind\r\n;\r\n/* between */\r\nshared Two =\r\n    // a line\r\n    2;\r\n// at the end\r\n");
        using (var book = Workbook.Open(path))
        {
            Is("comments belong to the formula they stand beside", "/* in front */ 1 // behind|// a line\r\n    2", string.Join('|', book.Queries.Select(q => q.Formula)));
            book.Queries["Two"]!.Formula = "3";
            Is("the others stay", "section Section1;\r\n\r\n// before\r\nshared One = /* in front */ 1 // behind\r\n;\r\n/* between */\r\nshared Two =\r\n    3;\r\n// at the end\r\n", book.Queries.Section);
        }
        // Excel lists none of the queries then, and adds none.
        Put("section Section1;\r\n\r\nshared One = 1;\r\n\r\nshared Two = let x = ;");
        var part = Part(path);
        using (var book = Workbook.Open(path))
        {
            Is("no queries", 0, book.Queries.Count);
            Refused<InvalidOperationException>("a query beside those nobody can read", () => book.Queries.Add("Three", "3"));
            book.Sheets[0][0, 0] = CellValue.From(1);
            book.Save(path);
        }
        Is("the part stays", Convert.ToHexString(part), Convert.ToHexString(Part(path)));

        // Another section document in the file.
        void Put(string section)
        {
            var data = Convert.FromBase64String(XDocument.Load(new MemoryStream(Part(path))).Root!.Value);
            var length = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(4));
            using var made = new MemoryStream();
            using (var inner = new OpcPackage(new MemoryStream(data, 8, length)))
            {
                inner.Replace("/Formulas/Section1.m", Encoding.UTF8.GetBytes(section));
                inner.Save(made);
            }
            var size = new byte[8];
            BinaryPrimitives.WriteInt32LittleEndian(size.AsSpan(4), (int)made.Length);
            var root = new XElement(XName.Get("DataMashup", "http://schemas.microsoft.com/DataMashup"), Convert.ToBase64String([.. size, .. made.ToArray(), .. data.AsSpan(8 + length)]));
            using var file = ZipFile.Open(path, ZipArchiveMode.Update);
            var entry = file.Entries.First(e => e.FullName.StartsWith("customXml/item1", StringComparison.Ordinal));
            var name = entry.FullName;
            entry.Delete();
            using var stream = file.CreateEntry(name).Open();
            root.Save(stream);
        }
    }

    void Written()
    {
        using var book = Workbook.Create();
        var queries = book.Queries;
        queries.Add("Bad", "let x = ");
        queries.Add("Bad2", "1 1");
        queries.Add("Comment", "1 // note");
        queries.Add("Lines", "let#(lf) x = 1 in x");
        queries.Add("Empty", "");
        queries.Add("Blank", "  1 + 1  ");
        queries.Add("Semicolon", "1; shared Extra = 2");
        queries.Add("Said", "1", "line one\nand \"quotes\" #(lf)");
        Is("formulas that are none, comments, blanks and descriptions",
            "section Section1;\r\n\r\nshared Bad = #!\"let x = \";\r\n\r\nshared Bad2 = #!\"1 1\";\r\n\r\nshared Comment = 1 // note\r\n;\r\n\r\nshared Lines = #!\"let#(#)(lf) x = 1 in x\";\r\n\r\n"
            + "shared Empty = #!\"\";\r\n\r\nshared Blank =   1 + 1  ;\r\n\r\nshared Semicolon = #!\"1; shared Extra = 2\";\r\n\r\n[ Description = \"line one#(lf)and \"\"quotes\"\" #(#)(lf)\" ]\r\nshared Said = 1;",
            queries.Section);
        Is("read again", "let x = |1 1|1 // note|let#(lf) x = 1 in x||1 + 1|1; shared Extra = 2|1", string.Join('|', queries.Select(q => q.Formula)));
        Is("the description", "line one\nand \"quotes\" #(lf)", queries["Said"]!.Description);
        queries["Said"]!.Description = "";
        Is("no description", true, queries.Section!.EndsWith(";\r\n\r\nshared Said = 1;", StringComparison.Ordinal));
        Refused<InvalidOperationException>("a step of a formula that is none", () => queries["Bad"]!.Steps.Add("a", "1"));
        Is("no steps", 0, queries["Bad"]!.Steps.Count);
    }

    void Steps_()
    {
        using var book = Workbook.Create();
        var query = book.Queries.Add("Q", "let\n    Source = Sales,\n    #\"Filtered Rows\" = Table.SelectRows(Source, each [Qty] > 1),\n    Sorted = Table.Sort(#\"Filtered Rows\", \"Qty\")\nin\n    Sorted");
        Is("steps", "Source|Filtered Rows|Sorted", string.Join('|', query.Steps));
        query.Steps.Add("First", "Table.FirstN(#\"Filtered Rows\", 3)", query.Steps["Filtered Rows"]);
        Is("the next step works on the new one", "Table.Sort(First, \"Qty\")", query.Steps["Sorted"]!.Formula);
        query.Steps.Add("Last", "Table.LastN(Sorted, 1)");
        Is("the query gives the new last step", true, query.Formula.EndsWith("in\n    Last", StringComparison.Ordinal));
        query.Steps["First"]!.Name = "Top 3";
        Is("a step's name follows", "Table.Sort(#\"Top 3\", \"Qty\")", query.Steps["Sorted"]!.Formula);
        query.Steps["Top 3"]!.Delete();
        Is("the next step works on the one before", "Table.Sort(#\"Filtered Rows\", \"Qty\")", query.Steps["Sorted"]!.Formula);
        query.Steps["Sorted"]!.Index = 1;
        Is("moved", "Source|Sorted|Filtered Rows|Last", string.Join('|', query.Steps));
        Is("moved steps work on those before them", "Table.Sort(Source, \"Qty\")|Table.SelectRows(Sorted, each [Qty] > 1)|Table.LastN(#\"Filtered Rows\", 1)", string.Join('|', query.Steps.Skip(1).Select(s => s.Formula)));
        query.Steps["Sorted"]!.Index = 2;
        Is("and back", "Table.SelectRows(Source, each [Qty] > 1)|Table.Sort(#\"Filtered Rows\", \"Qty\")|Table.LastN(Sorted, 1)", string.Join('|', query.Steps.Skip(1).Select(s => s.Formula)));
        Refused<InvalidOperationException>("a step before the one it works on", () => query.Steps["Sorted"]!.Index = 0);
        Refused<InvalidOperationException>("the source behind what works on it", () => query.Steps["Source"]!.Index = 2);
        Refused<InvalidOperationException>("two steps of a name", () => query.Steps["Last"]!.Name = "Sorted");
        Refused<InvalidOperationException>("a step that is no expression", () => query.Steps.Add("Wrong", "1 1"));
        var plain = book.Queries.Add("Plain", "Sales");
        plain.Steps.Add("Rows", "Table.RowCount(Source)");
        Is("a formula without steps becomes the first", "Source = Sales|Rows = Table.RowCount(Source)", string.Join('|', plain.Steps.Select(s => $"{s} = {s.Formula}")));
    }

    void Groups()
    {
        using var book = Workbook.Create();
        var (one, two) = (book.Queries.Add("One", "1"), book.Queries.Add("Two", "2"));
        var outer = book.Queries.AddGroup("Outer", "what is outside");
        var inner = book.Queries.AddGroup("Inner", null, outer);
        (one.Group, two.Group) = (outer, inner);
        Is("groups", "Outer: One|Inner: Two", string.Join('|', book.Queries.Groups.Select(g => $"{g}: {string.Join(',', g.Queries)}")));
        Is("a group in another", "Outer", two.Group?.Parent?.Name);
        inner.Delete();
        Is("what was in a group moves out of it", "Outer", two.Group?.Name);
        Refused<InvalidOperationException>("two groups of a name", () => book.Queries.AddGroup("outer"));
        two.Group = null;
        Is("in no group", null, two.Group);
    }

    void Parameters()
    {
        using var book = Workbook.Create();
        var query = book.Queries.Add("Region", "\"North\"");
        Is("no parameter", null, query.Parameter);
        query.Parameter = new QueryParameter("\"South\"", "Text", true, ["\"North\"", "\"South\""], null, "\"North\"");
        Is("written as Excel's editor does", "\"South\" meta [IsParameterQuery=true, List={\"North\", \"South\"}, DefaultValue=\"North\", Type=\"Text\", IsParameterQueryRequired=true]", query.Formula);
        Is("read", "Text \"South\" of \"North\",\"South\"", query.Parameter is { } p ? $"{p.Type} {p.Value} of {string.Join(',', p.Values ?? [])}" : null);
        query.Parameter = null;
        Is("a plain value again", "\"South\"", query.Formula);
    }

    void Kept(string folder)
    {
        var path = Path.Combine(folder, "queries.xlsx");
        using (var book = Workbook.Create())
        {
            book.Queries.Add("One", "let a = 1 in a", "first");
            book.Queries.Add("Two", "One + 1");
            book.Save(path);
        }
        var part = Part(path);
        Is("a part for the queries", true, part.Length > 0);
        using (var book = Workbook.Open(path))
        {
            Is("read from the file", "One: let a = 1 in a (first)|Two: One + 1 ()", string.Join('|', book.Queries.Select(q => $"{q}: {q.Formula} ({q.Description})")));
            book.Sheets[0][0, 0] = CellValue.From(1);
            book.Save(path + "2.xlsx");
        }
        Is("a part nobody changed stays byte for byte", Convert.ToHexString(part), Convert.ToHexString(Part(path + "2.xlsx")));
        using (var book = Workbook.Open(path))
        {
            var one = book.Queries["One"]!;
            book.History.Begin("Rename");
            one.Name = "Uno";
            Is("the same query under its new name", true, ReferenceEquals(one, book.Queries["Uno"]));
            Is("one step to undo", 1, book.History.Steps.Count);
            book.History.Undo();
            Is("undone", "One|Two: One + 1", $"{string.Join('|', book.Queries)}: {book.Queries[1].Formula}");
            Is("still the same query", true, ReferenceEquals(one, book.Queries["One"]));
            book.History.Redo();
            Is("done again", "Uno + 1", book.Queries[1].Formula);
            book.History.Undo();
            book.Save(path + "3.xlsx");
        }
        Is("undone, the part is the one read", Convert.ToHexString(part), Convert.ToHexString(Part(path + "3.xlsx")));
    }

    static byte[] Part(string path)
    {
        using var file = ZipFile.OpenRead(path);
        foreach (var entry in file.Entries.Where(e => e.FullName.StartsWith("customXml/item", StringComparison.Ordinal) && !e.FullName.Contains("Props", StringComparison.Ordinal)))
        {
            using var stream = entry.Open();
            var made = new MemoryStream();
            stream.CopyTo(made);
            return made.ToArray();
        }
        return [];
    }
}
