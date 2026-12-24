using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;
using XlsxCheck.Vba;

namespace XlsxCheck.Checks;

/// <summary>
/// Values formulas get from outside the workbook: a server's (RTD), another program's (DDE), a web page's (WEBSERVICE), Python's. What
/// they are without anybody who answers is measured (questions/live, questions/make/60-live); here somebody does.
/// </summary>
sealed class LiveSteps : SmallSteps
{
    public override string Name => "outside";

    public override void Run(string folder)
    {
        Servers();
        Links();
        Pages();
        Undone();
        Macros();
        Service();
        Importing();
        Code();
        Order();
        Written(folder);
    }

    static string Shown(Worksheet sheet, string cells) => string.Join(" ", Values(sheet, RangeRef.Parse(cells)).Select(v => v.IsEmpty ? "-" : v.IsText ? v.Text : v.ToString()));

    static IEnumerable<CellValue> Values(Worksheet sheet, RangeRef range)
    {
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
                yield return sheet[r, c];
        }
    }

    static Workbook Again(Workbook book) => Again(book, out _);

    static Workbook Again(Workbook book, out byte[] file)
    {
        using var stream = new MemoryStream();
        book.Save(stream);
        return Workbook.Open(file = stream.ToArray());
    }

    void Servers()
    {
        using var book = Workbook.Create("Prices");
        var sheet = book.Sheets[0];
        sheet.SetFormula("A1", "=RTD(\"prices.server\",\"\",\"EUR\",\"bid\")");
        sheet.SetFormula("A2", "=RTD(\"prices.server\",,\"EUR\",\"bid\")*2");
        sheet.SetFormula("A3", "=IFERROR(RTD(\"prices.server\",\"\",\"USD\"),\"none\")");
        sheet.SetFormula("A4", "=A1+1");
        book.Recalculate();
        Is("nobody answers", "#N/A #N/A none #N/A", Shown(sheet, "A1:A4"));
        var asked = new List<string>();
        var gone = new List<string>();
        book.Live.Unused = t => gone.Add(t.ToString());
        book.Live.Source = t =>
        {
            asked.Add(t.ToString());
            return t.Names[0] == "EUR" ? 1.25 : null;
        };
        Is("a source is asked with the next calculation", true, book.NeedsCalculation);
        book.Recalculate();
        Is("its values", "1.25 2.5 none 2.25", Shown(sheet, "A1:A4"));
        Is("each topic once", "prices.server, , EUR, bid|prices.server, , USD", string.Join('|', asked.Order()));
        var topic = book.Live.Topics.Single(t => t.Names[0] == "EUR");
        Is("where it stands", "A1 A2", string.Join(' ', topic.Cells.Select(c => c.Cell)));
        book.Live.Set(topic, 1.25);
        Is("the same value changes nothing", false, book.NeedsCalculation);
        book.Live.Set(topic, 1.5);
        Is("another one does", true, book.NeedsCalculation);
        book.Recalculate();
        Is("and is calculated with", "1.5 3 none 2.5", Shown(sheet, "A1:A4"));
        book.Calculate();
        Is("everything calculated anew asks nobody again", "1.5 3", Shown(sheet, "A1:A2"));
        sheet["A1"] = 7;
        sheet["A2"] = 8;
        book.Recalculate();
        Is("nobody wants it any more", "prices.server, , EUR, bid", string.Join('|', gone));
        Is("one topic is left", 1, book.Live.Topics.Count);
        book.Live.Set(topic, 9);
        book.Recalculate();
        Is("its later values reach nobody", "7 8", Shown(sheet, "A1:A2"));
    }

    void Links()
    {
        using var book = Workbook.Create("Prices");
        var sheet = book.Sheets[0];
        sheet.SetFormula("A1", "=Prices|Bank!Euro*2");
        sheet.SetFormula("A2", "=SUM(Prices|'[a b.xlsx]Sheet1'!'R1C1:R2C2',1)");
        sheet.SetFormula("A3", "=Prices|Bank!'R2C1'");
        book.Recalculate();
        Is("no program is started", "#BLOCKED! #BLOCKED! #BLOCKED!", Shown(sheet, "A1:A3"));
        Is("the links", "Prices|Bank Dde, Prices|[a b.xlsx]Sheet1 Dde", string.Join(", ", book.LinkSources.Select(l => $"{l.Path} {l.Kind}")));
        Is("in German", "=SUMME(Prices|'[a b.xlsx]Sheet1'!'R1C1:R2C2';1)", sheet.FormulaLocal(1, 0, null, Culture.DeDE));
        book.Live.Source = t => t.Names[0] switch { "Euro" => 3, _ => null };
        book.Recalculate();
        Is("a source answers for one", "6 #BLOCKED! #BLOCKED!", Shown(sheet, "A1:A3"));
        book.Live.Set(book.Live.Topics.Single(t => t.About.StartsWith('[')), new CellValue[,] { { 1, 2 }, { 3, 4 } });
        book.Live.Set(book.Live.Topics.Single(t => t.Names[0] == "R2C1"), "text");
        book.Recalculate();
        Is("a range, a text", "6 11 text", Shown(sheet, "A1:A3"));

        using (var again = Again(book))
        {
            sheet = again.Sheets[0];
            again.Calculate();
            Is("a file keeps the values", "6 11 text", Shown(sheet, "A1:A3"));
            again.Live.Source = t => t.Names[0] == "Euro" ? 5 : null;
            again.Recalculate();
            Is("until somebody answers", "10 11 text", Shown(sheet, "A1:A3"));
            again.ChangeLink("Prices|Bank", "Rates|Today");
            again.Recalculate();
            Is("another program", "=@Rates|Today!Euro*2", sheet.FormulaLocal(0, 0, null, Culture.EnUS));
            Is("its values", "10 11", Shown(sheet, "A1:A2"));
            again.BreakLink("Rates|Today");
            Is("a link broken", "10 11 False False", $"{Shown(sheet, "A1:A2")} {sheet.HasFormula(0, 0)} {sheet.HasFormula(2, 0)}");
            Is("the other one is left", "Prices|[a b.xlsx]Sheet1", string.Join(", ", again.LinkSources.Select(l => l.Path)));
            Refused<ArgumentException>("a program that is none", () => again.ChangeLink("Prices|[a b.xlsx]Sheet1", "book.xlsx"));
        }
        sheet = book.Sheets[0];
        sheet.InsertRows(0, 2);
        Is("rows put in leave what the program calls a range", "=SUM(Prices|'[a b.xlsx]Sheet1'!'R1C1:R2C2',1)", sheet.FormulaLocal(3, 0, null, Culture.EnUS));
    }

    sealed class Pages_ : IConnectionSource
    {
        public readonly List<string> Asked = [];
        public int Delay;

        public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) => default;

        public async ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel)
        {
            Asked.Add(request.Function + " " + request.ConnectionString);
            if (Delay > 0)
                await Task.Delay(Delay, cancel).ConfigureAwait(false);
            return request.ConnectionString.EndsWith("/none", StringComparison.Ordinal) ? null
                : request.ConnectionString.EndsWith("/wrong", StringComparison.Ordinal) ? throw new InvalidOperationException("no") : Encoding.UTF8.GetBytes("<a>ä</a>");
        }
    }

    void Pages()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet.SetFormula("A1", "=WEBSERVICE(\"https://example.com/a\")");
        sheet.SetFormula("A2", "=LEN(WEBSERVICE(\"https://example.com/a\"))");
        sheet.SetFormula("A3", "=WEBSERVICE(\"https://example.com/none\")");
        sheet.SetFormula("A4", "=WEBSERVICE(\"https://example.com/wrong\")");
        sheet.SetFormula("A5", "=WEBSERVICE(\"nonsense\")");
        sheet.SetFormula("A6", "=FILTERXML(A1,\"/a\")");
        book.Recalculate();
        Is("nobody to ask", "#VALUE!", Shown(sheet, "A5"));
        var pages = new Pages_ { Delay = 20 };
        book.Connections.Sources.Add(pages);
        book.Recalculate();
        Is("on its way", "#BUSY! #BUSY!", Shown(sheet, "A1:A2"));
        book.RecalculateAsync().GetAwaiter().GetResult();
        Is("there", "<a>ä</a> 8 #VALUE! #VALUE! #VALUE! ä", Shown(sheet, "A1:A6"));
        Is("each address once", "WEBSERVICE https://example.com/a|WEBSERVICE https://example.com/none|WEBSERVICE https://example.com/wrong", string.Join('|', pages.Asked.Order(StringComparer.Ordinal)));
        sheet["B1"] = 1;
        book.Recalculate();
        Is("not again for another cell", 3, pages.Asked.Count);
        pages.Delay = 0;
        book.Calculate();
        Is("again where everything is calculated", 6, pages.Asked.Count);
        using var stop = new CancellationTokenSource();
        stop.Cancel();
        pages.Delay = 1000;
        sheet.SetFormula("A1", "=WEBSERVICE(\"https://example.com/late\")");
        var failed = false;
        try
        {
            book.RecalculateAsync(stop.Token).GetAwaiter().GetResult();
        }
        catch (OperationCanceledException)
        {
            failed = true;
        }
        Is("not waited for", true, failed);
    }

    void Undone()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        book.Live.Source = t => t.Names[0].Length;
        sheet["A1"] = "abc";
        book.History.Begin();
        sheet.SetFormula("B1", "=RTD(\"p\",\"\",A1)");
        book.Recalculate();
        Is("asked by a cell's text", "3", Shown(sheet, "B1"));
        book.History.Begin();
        sheet["A1"] = "abcde";
        book.Recalculate();
        Is("another text", "5 abcde", $"{Shown(sheet, "B1")} {book.Live.Topics.Single().Names[0]}");
        book.History.Undo();
        book.Recalculate();
        Is("undone", "3 abc", $"{Shown(sheet, "B1")} {book.Live.Topics.Single().Names[0]}");
        book.History.Undo();
        book.Recalculate();
        Is("the formula too", "- 0", $"{Shown(sheet, "B1")} {book.Live.Topics.Count}");
        book.History.Redo();
        book.Recalculate();
        Is("and back", "3 1", $"{Shown(sheet, "B1")} {book.Live.Topics.Count}");
    }

    void Macros()
    {
        var macros = new MacroWorkbook([("Live", """"""
            Function Rate()
                Rate = WorksheetFunction.RTD("prices.server", "", "EUR")
            End Function
            Function Again()
                Range("A1").Formula2 = "=RTD(""prices.server"","""",""EUR"")"
                Application.Calculate
                Again = Range("A1").Value
                Application.RTD.RestartServers
                Again = Again & " " & Range("A1").Value
                Application.RTD.RefreshData
                Again = Again & " " & Range("A1").Value
            End Function
            Function Page()
                Page = WorksheetFunction.WebService("https://example.com/a")
            End Function
            Function Python()
                Range("B1").Formula2 = "=PY(""xl(""""A1:A2"""")"",1)"
                Python = Range("B1").Formula
            End Function
            """""")], new DateTime(2026, 3, 4));
        var said = 0;
        macros.Application.ActiveWorkbook = macros.Book;
        macros.Book.Live.Source = _ => ++said;
        macros.Book.Connections.Sources.Add(new Pages_ { Delay = 10 });
        Is("WorksheetFunction.RTD", "1", macros.Run("Rate"));
        Is("Application.RTD", "1 2 2", macros.Run("Again"));
        Is("WorksheetFunction.WebService", "<a>ä</a>", macros.Run("Page"));
        Is("Python by a macro", "=PY(\"xl(\"\"A1:A2\"\")\",1)", macros.Run("Python"));
    }

    /// <summary>What Microsoft's services answer in Excel, a program can answer itself, as a function of its own.</summary>
    void Service()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet["A1"] = "Hello";
        sheet.SetDynamicFormula("B1", "=TRANSLATE(A1,\"en\",\"de\")");
        sheet.SetDynamicFormula("B3", "=STOCKHISTORY(\"MSFT\",DATE(2026,1,1))");
        sheet.SetDynamicFormula("B7", "=COPILOT(\"Say\",A1)");
        sheet.SetFormula("C1", "=LEN(B1)");
        book.RegisterFunction("TRANSLATE", call => call[0].Value.Text == "Hello" ? "Hallo" : CellError.NotAvailable);
        book.RegisterFunction("STOCKHISTORY", _ => new CellValue[,] { { "Date", "Close" }, { 46023, 1.5 } });
        book.RegisterFunction("COPILOT", call => call[0].Value.Text + " " + call[1].Value.Text);
        book.Calculate();
        Is("a program's own answers", "Hallo 5 Say Hello", $"{Shown(sheet, "B1:C1")} {Shown(sheet, "B7")}");
        Is("several values", "Date Close 46023 1.5", Shown(sheet, "B3:C4"));
        Is("as files name it", "=_xlfn.TRANSLATE(A1,\"en\",\"de\")", sheet.Formula("B1"));

        var asked = 0;
        book.RegisterFunction("TRANSLATE", async (call, cancel) =>
        {
            asked++;
            await Task.Delay(10, cancel).ConfigureAwait(false);
            return call[0].Value.Text == "wrong" ? throw new InvalidOperationException("no") : call[0].Value.Text + "!";
        });
        sheet.SetDynamicFormula("D1", "=TRANSLATE(A1,\"en\",\"de\")");
        book.Recalculate();
        Is("another function, its answer under way", "#BUSY! #BUSY!", $"{Shown(sheet, "B1")} {Shown(sheet, "D1")}");
        book.RecalculateAsync().GetAwaiter().GetResult();
        Is("and there, asked once for both", "Hello! 6 Hello! 1", $"{Shown(sheet, "B1:D1")} {asked}");
        sheet["B9"] = 1;
        book.Recalculate();
        Is("not asked again", 1, asked);
        sheet["A1"] = "wrong";
        book.RecalculateAsync().GetAwaiter().GetResult();
        Is("one that fails", "#VALUE! 2", $"{Shown(sheet, "B1")} {asked}");
        sheet["A1"] = "a";
        book.Recalculate();
        sheet["A1"] = "b";
        book.RecalculateAsync().GetAwaiter().GetResult();
        Is("an answer nobody waits for any more", "b! 4", $"{Shown(sheet, "B1")} {asked}");
    }

    /// <summary>Files of text read into cells: once however many formulas want them, and again when everything is refreshed.</summary>
    void Importing()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        sheet.SetDynamicFormula("A1", "=IMPORTCSV(\"prices.csv\",1)");
        sheet.SetDynamicFormula("D1", "=SUM(IMPORTCSV(\"prices.csv\",1))");
        book.Recalculate();
        Is("a file nobody gives", "#VALUE! #VALUE!", $"{Shown(sheet, "A1")} {Shown(sheet, "D1")}");
        var files = new Given { Text = "What,Sum\r\nPens,1.5\r\nInk,2/3/2026" };
        book.Connections.Sources.Add(files);
        book.Recalculate();
        Is("read, and once for both", "Pens 1.5 Ink 46056 46057.5 1", $"{Shown(sheet, "A1:B2")} {Shown(sheet, "D1")} {files.Asked}");
        Is("a date comes with its format", "2/3/2026", sheet.Text("B2"));
        Is("as files name it", "=_xlfn.IMPORTCSV(\"prices.csv\",1)", sheet.Formula("A1"));
        files.Text = "What,Sum\r\nPens,4";
        sheet["F1"] = 1;
        book.Recalculate();
        Is("not read again by calculating", "Pens 1.5 1", $"{Shown(sheet, "A1:B1")} {files.Asked}");
        book.Refresh();
        Is("but by refreshing", "Pens 4 4 2", $"{Shown(sheet, "A1:B1")} {Shown(sheet, "D1")} {files.Asked}");
        Is("with fewer rows", ValueKind.Empty, sheet["A2"].Kind);
        sheet.SetDynamicFormula("A5", "=IMPORTTEXT(\"prices.csv\",\";\",,,,\"de-DE\")");
        files.Text = "a;1.234,5";
        book.Recalculate();
        Is("in another language", "a 1234.5", Shown(sheet, "A5:B5"));
        using var again = Workbook.Open(book.ToArray());
        Is("kept in the file", "Pens 4", Shown(again.Sheets[0], "A1:B1"));
    }

    sealed class Given : IConnectionSource
    {
        public string Text = "";
        public int Asked;

        public ValueTask<SourceTable?> Read(ConnectionRequest request, CancellationToken cancel) => new((SourceTable?)null);

        public ValueTask<byte[]?> Fetch(ConnectionRequest request, CancellationToken cancel)
        {
            Asked++;
            return new(request is { ConnectionString: "prices.csv", Function: "IMPORTCSV" or "IMPORTTEXT" } ? Encoding.UTF8.GetBytes(Text) : null);
        }
    }

    sealed class Interpreter : IPythonRunner
    {
        public readonly List<string> Ran = [];
        public int Delay;
        double memory;

        public async ValueTask<PythonAnswer> Run(PythonRun run, CancellationToken cancel)
        {
            Ran.Add($"{run.Cell}{(run.IsFirst ? "!" : "")}{(run.Initialization is { } begins ? "[" + begins + "]" : "")}");
            if (run.IsFirst)
                memory = 0;
            if (Delay > 0)
                await Task.Delay(Delay, cancel).ConfigureAwait(false);
            double Sum() => run.Names.Sum(n => Enumerable.Range(0, run[n].Rows).Sum(r => Enumerable.Range(0, run[n].Columns).Sum(c => run[n][r, c].IsNumber ? run[n][r, c].Number : 0)));
            return run.Code.Split('\n')[^1] switch
            {
                "sum" => PythonAnswer.Of(memory = Sum()),
                "memory" => PythonAnswer.Of(memory),
                "table" => PythonAnswer.Of(new CellValue[,] { { "a", "b" }, { 1, 2 } }),
                "frame" => PythonAnswer.Object("   a\n0  1", "<class 'pandas.core.frame.DataFrame'>", "DataFrame"),
                "text" => PythonAnswer.Object("said", "<class 'str'>", "str", "said"),
                "fails" => PythonAnswer.Failed("NameError"),
                _ => throw new InvalidOperationException("SyntaxError"),
            };
        }
    }

    void Code()
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        for (var i = 0; i < 3; i++)
            sheet[i, 0] = i + 1;
        sheet.SetPython("C1", "# xl(\"A9\")\nx = 'xl(\"A9\")'\nxl(\"A1:A3\"); xl('A1')\nsum");
        sheet.SetPython("C2", "memory");
        sheet.SetPython("C3", "table");
        sheet.SetPython("E1", "frame", asObject: true);
        sheet.SetPython("E2", "text", asObject: true);
        sheet.SetPython("E3", "fails");
        sheet.SetPython("E4", "(");
        sheet.SetFormula("F1", "=C1*2&E2");
        Is("what the file keeps", "=_xlfn._xlws.PY(0,0,A1:A3,A1)", sheet.Formula("C1"));
        Is("what the formula bar shows", "=PY(\"table\",0)", sheet.EntryText("C3"));
        Is("the code", "# xl(\"A9\")\nx = 'xl(\"A9\")'\nxl(\"A1:A3\"); xl(\"A1\")\nsum", sheet.PythonCode("C1"));
        Is("no code", null, sheet.PythonCode("F1"));
        book.Recalculate();
        Is("nobody runs it", "#BLOCKED!", Shown(sheet, "C1"));
        var python = new Interpreter();
        book.Python.Runner = python;
        book.Python.Initialization = "import";
        book.Recalculate();
        Is("in the order of the cells", "C1![import] E1 C2 E2 C3 E3 E4", string.Join(' ', python.Ran));
        Is("values, and a table that spills", "7 7 a b 1 2", $"{Shown(sheet, "C1:C2")} {Shown(sheet, "C3:D4")}");
        Is("an object by the name of its class, a text as itself", "DataFrame said", $"{sheet.Text(0, 4)} {sheet.Text(1, 4)}");
        Is("read by other formulas", "14said", Shown(sheet, "F1"));
        sheet.SetColumnWidth("E", 20);
        Is("failures", "#PYTHON! #PYTHON! NameError SyntaxError", $"{sheet.Text(2, 4)} {sheet.Text(3, 4)} {string.Join(' ', book.Python.Cells.Where(c => c.Failure != null).Select(c => c.Failure))}");
        python.Ran.Clear();
        sheet["B9"] = 1;
        book.Recalculate();
        Is("nothing runs that reads nothing new", 0, python.Ran.Count);
        sheet["A2"] = 20;
        book.Recalculate();
        Is("all run where one does", "7 25 25", $"{python.Ran.Count} {Shown(sheet, "C1:C2")}");
        sheet.InsertRows(0, 1);
        Is("references go with their cells", "xl(\"A2:A4\"); xl(\"A2\")", sheet.PythonCode("C2")!.Split('\n')[2]);
        sheet.DeleteRows(0, 1);
        python.Delay = 5;
        python.Ran.Clear();
        book.Python.Reset();
        book.Recalculate();
        Is("under way", "#BUSY!", Shown(sheet, "C1"));
        book.RecalculateAsync().GetAwaiter().GetResult();
        Is("run anew and waited for", "7 25 25", $"{python.Ran.Count} {Shown(sheet, "C1:C2")}");
        book.Python.Runner = null;
        sheet["A2"] = 2;
        book.Recalculate();
        Is("nobody any more: the values stay", "25 25", Shown(sheet, "C1:C2"));
        Refused<ArgumentException>("no code", () => sheet.SetPython("G1", ""));
        sheet.Protect();
        Refused<InvalidOperationException>("a locked cell typed into", () => sheet.Enter("C1", "=PY(\"1\",0)"));
    }

    /// <summary>A cell that reads what another one gives runs once more where that is another value than before.</summary>
    void Order()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet["A1"] = 5;
        sheet.SetPython("B1", "xl(\"B2\")\nsum");
        sheet.SetPython("B2", "xl(\"A1\")\nsum");
        var python = new Interpreter();
        book.Python.Runner = python;
        book.Recalculate();
        Is("what stands below is read by a second run", "5 5", Shown(sheet, "B1:B2"));
        sheet.SetPython("B1", "xl(\"B1:B2\")\nsum");
        book.Recalculate();
        Is("a cell that reads itself ends", true, python.Ran.Count < 50);
    }

    void Written(string folder)
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        sheet["A1"] = "Name";
        sheet["B1"] = "Value";
        sheet["A2"] = "x";
        sheet["B2"] = 4;
        sheet.AddTable("A1:B2", "Sales");
        sheet.SetPython("D1", "xl(\"Sales[#All]\", headers=True)\nsum");
        sheet.SetPython("D2", "xl(\"Sales\")\nsum");
        sheet.SetPython("D3", "text", asObject: true);
        sheet.SetPython("D4", "frame", asObject: true);
        sheet.SetPython("D5", "fails");
        book.Python.Runner = new Interpreter();
        book.Recalculate();
        sheet["D2"] = CellValue.Empty;
        using var again = Again(book, out var file);
        string Part(byte[] from)
        {
            using var zip = new ZipArchive(new MemoryStream(from));
            if (zip.GetEntry("xl/python.xml") is not { } entry)
                return "";
            using var reader = new StreamReader(entry.Open());
            var text = reader.ReadToEnd();
            return text[text.IndexOf("<python", StringComparison.Ordinal)..];
        }
        Is("the part", "<python xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2023/python\"><pythonScripts><pythonScript><code>xl(%P2%, headers=True)\nsum</code></pythonScript>"
            + "<pythonScript><code></code></pythonScript><pythonScript><code>text</code></pythonScript><pythonScript><code>frame</code></pythonScript><pythonScript><code>fails</code></pythonScript></pythonScripts></python>",
            Part(file).ReplaceLineEndings("\n"));
        var read = again.Sheets[0];
        again.Calculate();
        read.SetColumnWidth("D", 20);
        Is("read again", "4 said DataFrame #PYTHON!", $"{read.Text(0, 3)} {read.Text(2, 3)} {read.Text(3, 3)} {read.Text(4, 3)}");
        Is("its code", "xl(\"Sales[#All]\", headers=True)\nsum", read.PythonCode("D1"));
        again.Culture = Culture.DeDE;
        Is("in German", "=PY(\"xl(\"\"Sales[#Alle]\"\", headers=True)\nsum\",0)", read.EntryText("D1"));
        read.Enter("D1", read.EntryText("D1"));
        Is("taken as shown", "=_xlfn._xlws.PY(0,0,Sales[#All])", read.Formula("D1"));
        read.SetPython("D1", "xl(\"Sales[#All]\")\nsum");
        Is("English words are understood", "xl(\"Sales[#Alle]\")\nsum", read.PythonCode("D1"));
        using (var binary = Again(again.SaveAs(folder, "python.xlsb")))
        {
            Is("in the binary format", "xl(\"Sales[#All]\")\nsum", binary.Sheets[0].PythonCode("D1"));
        }
        read.ClearCells("D1:D5");
        using var none = Again(again, out var bare);
        Is("no part without Python", "", Part(bare));
        Is("and none of its cells", 0, none.Python.Cells.Count);
    }
}

file static class Saving
{
    /// <summary>The workbook opened from a file of some format.</summary>
    public static Workbook SaveAs(this Workbook book, string folder, string name)
    {
        var path = Path.Combine(folder, name);
        book.Save(path);
        return Workbook.Open(path);
    }
}
