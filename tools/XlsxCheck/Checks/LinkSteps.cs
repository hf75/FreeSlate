using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>Links to other workbooks: what a program sees of them, how they are undone, the ways a file names them by.</summary>
public sealed class LinkSteps : SmallSteps
{
    public override string Name => "links";

    const string Rates = "C:\\Reports\\Rates.xlsx", Fees = "C:\\Reports\\data\\Fees.xlsx";

    static Workbook Other(double value, double second = 20, string sheet = "One")
    {
        var other = Workbook.Create(sheet, "Two");
        other.Sheets[0]["A1"] = value;
        other.Sheets[0]["A2"] = second;
        other.Sheets[1].SetFormula("A1", $"{sheet}!A1*2");
        other.Names.Set("Total", $"={sheet}!$A$1:$A$2");
        return other;
    }

    static (Workbook, Worksheet, Dictionary<string, Workbook>) Book()
    {
        var files = new Dictionary<string, Workbook>(StringComparer.OrdinalIgnoreCase) { [Rates] = Other(10), [Fees] = Other(3) };
        var book = Workbook.Create("Data");
        book.LinkOpener = files.GetValueOrDefault;
        book.Culture = Culture.EnUS;
        return (book, book.Sheets[0], files);
    }

    public override void Run(string folder)
    {
        Typing();
        Undoing();
        Folders();
        Elsewhere();
        Refusing();
        Formats();
        Programs();
    }

    /// <summary>What another program gives (DDE): kept with its last value where nobody answers for the program, named among the links, and not run.</summary>
    void Programs()
    {
        const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using var made = Workbook.Create("Data");
        made.Sheets[0].SetFormula("A1", "1+1");
        made.Calculate();
        using var bytes = new MemoryStream();
        bytes.Write(made.ToArray());
        using (var file = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true))
        {
            Change(file, "[Content_Types].xml", "</Types>", "<Override PartName=\"/xl/externalLinks/externalLink1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml\"/></Types>");
            Change(file, "xl/_rels/workbook.xml.rels", "</Relationships>", $"<Relationship Id=\"rLink\" Type=\"{Office}/externalLink\" Target=\"externalLinks/externalLink1.xml\"/></Relationships>");
            Change(file, "xl/workbook.xml", "</sheets>", $"</sheets><externalReferences><externalReference xmlns:r=\"{Office}\" r:id=\"rLink\"/></externalReferences>");
            Change(file, "xl/worksheets/sheet1.xml", "<f>1+1</f><v>2</v>", "<f>[1]!Price*2</f><v>84</v>");
            using var link = new StreamWriter(file.CreateEntry("xl/externalLinks/externalLink1.xml").Open());
            link.Write($"<externalLink xmlns=\"{Main}\"><ddeLink ddeService=\"Quotes\" ddeTopic=\"Exchange\"><ddeItems><ddeItem name=\"Price\" advise=\"1\"><values><value><val>42</val></value></values></ddeItem></ddeItems></ddeLink></externalLink>");
        }
        using var book = Workbook.Open(bytes.ToArray());
        var data = book.Sheets[0];
        Is("a link to another program", "Dde Quotes|Exchange", string.Join(", ", book.LinkSources.Select(s => $"{s.Kind} {s.Path}")));
        book.Calculate();
        Is("its formulas keep their values", 84.0, data["A1"].Number);
        var source = book.LinkSources[0].Path;
        book.UpdateLink(source);
        book.Recalculate();
        Is("also where they are to be brought over and nobody answers for the program", 84.0, data["A1"].Number);
        Refused<ArgumentException>("leading it to a file", () => book.ChangeLink(source, Rates, Other(1)));
        data["B1"] = 1.0;
        book.Recalculate();
        using var again = Workbook.Open(book.ToArray());
        Is("and it is saved with the workbook", ("=[1]!Price*2", 84.0, "Quotes|Exchange"), (again.Sheets[0].Formula("A1"), again.Sheets[0]["A1"].Number, again.LinkSources.FirstOrDefault()?.Path));
        again.BreakLink(source);
        Is("broken, its value stays", (null, 84.0, 0), (again.Sheets[0].Formula("A1"), again.Sheets[0]["A1"].Number, again.LinkSources.Count));

        static void Change(ZipArchive file, string part, string old, string with)
        {
            string text;
            using (var reader = new StreamReader(file.GetEntry(part)!.Open()))
                text = reader.ReadToEnd();
            if (!text.Contains(old, StringComparison.Ordinal))
                throw new InvalidDataException($"{part} has no {old}");
            file.GetEntry(part)!.Delete();
            using var writer = new StreamWriter(file.CreateEntry(part).Open());
            writer.Write(text.Replace(old, with, StringComparison.Ordinal));
        }
    }

    /// <summary>The links in the files of other formats.</summary>
    void Formats()
    {
        var (book, data, files) = Book();
        files["C:\\Reports\\in the year 2026\\Rates.xlsx"] = Other(7);
        files["\\\\server\\share\\Rates.xlsx"] = Other(8);
        book.FileName = "C:\\Reports\\Book.xlsx";
        data.SetFormulaLocal("A1", "='C:\\Reports\\[Rates.xlsx]One'!A1");
        data.SetFormulaLocal("A2", "='C:\\Reports\\data\\[Fees.xlsx]One'!A1");
        data.SetFormulaLocal("A3", "='C:\\Reports\\in the year 2026\\[Rates.xlsx]One'!A1");
        data.SetFormulaLocal("A4", "='\\\\server\\share\\[Rates.xlsx]One'!A1");
        data.SetFormulaLocal("A5", "='https://example.com/files/[Rates.xlsx]One'!A1");
        book.Recalculate();
        var paths = string.Join(", ", book.LinkSources.Select(s => s.Path));
        using (var old = Workbook.Open(book.ToArray(WorkbookFormat.Excel97)))
        {
            old.FileName = "C:\\Reports\\Book.xls";
            Is("the same files in one of Excel 97", paths, string.Join(", ", old.LinkSources.Select(s => s.Path)));
        }
        using var file = new ZipArchive(new MemoryStream(book.ToArray(WorkbookFormat.OpenDocument)));
        using var reader = new StreamReader(file.GetEntry("content.xml")!.Open(), Encoding.UTF8);
        var content = reader.ReadToEnd().Replace("&apos;", "'", StringComparison.Ordinal);
        foreach (var address in new[] { "file:///C:/Reports/Rates.xlsx", "file:///C:/Reports/data/Fees.xlsx", "file:///C:/Reports/in%20the%20year%202026/Rates.xlsx", "file://server/share/Rates.xlsx", "https://example.com/files/Rates.xlsx" })
            Is(address + " in an OpenDocument spreadsheet", true, content.Contains($"['{address}'#$One.A1]", StringComparison.Ordinal));
        book.Dispose();
    }

    void Typing()
    {
        var (book, data, _) = Book();
        data.SetFormulaLocal("A1", $"='C:\\Reports\\[Rates.xlsx]One'!A1");
        data.SetFormulaLocal("A2", "=[Rates.xlsx]Two!A1+1");
        data.SetFormulaLocal("A3", "=SUM(Rates.xlsx!Total)");
        data.SetFormula("A4", "[1]One!A2*2");
        data.SetFormulaLocal("A5", "='C:\\Reports\\data\\Fees.xlsx'!Total");
        book.Recalculate();
        Is("the file holds the link's number", "=[1]One!A1", data.Formula("A1"));
        Is("found again by the file's name", "=[1]Two!A1+1", data.Formula("A2"));
        Is("a name of the other workbook", "=SUM([1]!Total)", data.Formula("A3"));
        Is("another workbook is another link", "=[2]!Total", data.Formula("A5"));
        Is("its values are there", (10.0, 21.0, 30.0, 40.0), (data["A1"].Number, data["A2"].Number, data["A3"].Number, data["A4"].Number));
        Is("a range of it spills", (3.0, 20.0), (data["A5"].Number, data["A6"].Number));
        Is("the user sees the path", "='C:\\Reports\\[Rates.xlsx]One'!A1", data.FormulaLocal("A1"));
        Is("and that of a name", "=SUM('C:\\Reports\\Rates.xlsx'!Total)", data.FormulaLocal("A3"));
        Is("two files", $"{Rates} Updated, {Fees} Updated", string.Join(", ", book.LinkSources.Select(s => $"{s.Path} {s.State}")));
        using var opened = Workbook.Open(book.ToArray());
        opened.Calculate();
        Is("the file keeps the values", (10.0, 21.0, 30.0, 40.0), (opened.Sheets[0]["A1"].Number, opened.Sheets[0]["A2"].Number, opened.Sheets[0]["A3"].Number, opened.Sheets[0]["A4"].Number));
        Is("they are kept ones there", LinkState.Kept, opened.LinkSources[0].State);
        opened.Sheets[0].SetFormula("B1", "[1]One!A1+[1]One!A3");
        opened.Calculate();
        Is("a cell nothing is known of is empty", 10.0, opened.Sheets[0]["B1"].Number);
        data.SetValue(4, 0, CellValue.Empty);
        Is("a link nothing uses is none", 1, book.LinkSources.Count);
        Is("nor does the file have it", 1, Parts(book).Count(p => p.StartsWith("xl/externalLinks/externalLink", StringComparison.Ordinal)));
        book.Dispose();
    }

    static List<string> Parts(Workbook book)
    {
        using var file = new ZipArchive(new MemoryStream(book.ToArray()));
        return [.. file.Entries.Select(e => e.FullName)];
    }

    static string Text(Workbook book, string part)
    {
        using var file = new ZipArchive(new MemoryStream(book.ToArray()));
        using var reader = new StreamReader(file.GetEntry(part)!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    void Undoing()
    {
        var (book, data, files) = Book();
        data["B1"] = 1;
        book.History.Begin("Typing");
        data.SetFormulaLocal("A1", "='C:\\Reports\\[Rates.xlsx]One'!A1");
        data.SetFormulaLocal("A2", "='C:\\Reports\\[Rates.xlsx]One'!A1*2");
        book.Recalculate();
        book.History.Begin("Updating");
        files[Rates].Sheets[0]["A1"] = 11;
        book.UpdateLink("Rates.xlsx");
        book.Recalculate();
        Is("the new value", (11.0, 22.0), (data["A1"].Number, data["A2"].Number));
        book.History.Begin("Leading");
        book.ChangeLink(Rates, Fees);
        book.Recalculate();
        Is("another file's", (3.0, 6.0, "='C:\\Reports\\data\\[Fees.xlsx]One'!A1"), (data["A1"].Number, data["A2"].Number, data.FormulaLocal("A1")));
        book.History.Begin("Breaking");
        book.BreakLink("Fees.xlsx");
        Is("values alone", (3.0, null, 6.0, null, 0), (data["A1"].Number, data.Formula("A1"), data["A2"].Number, data.Formula("A2"), book.LinkSources.Count));
        Is("undone", true, book.History.Undo());
        book.Recalculate();
        Is("the link is there again", (3.0, "=[1]One!A1", Fees), (data["A1"].Number, data.Formula("A1"), book.LinkSources[0].Path));
        book.History.Undo();
        book.Recalculate();
        Is("the first file again", (11.0, Rates), (data["A1"].Number, book.LinkSources[0].Path));
        book.History.Undo();
        book.Recalculate();
        Is("the first value again", (10.0, 20.0), (data["A1"].Number, data["A2"].Number));
        book.History.Undo();
        Is("no link", (0, null, false), (book.LinkSources.Count, data.Formula("A1"), book.History.CanUndo));
        Is("nor in the file", 0, Parts(book).Count(p => p.Contains("externalLink", StringComparison.Ordinal)));
        for (var i = 0; i < 4; i++)
            Is("done again", true, book.History.Redo());
        Is("values alone again", (3.0, null, 0), (data["A1"].Number, data.Formula("A1"), book.LinkSources.Count));
        Is("nothing more to do", false, book.History.CanRedo);
        // Saving does not take away what can be done again.
        book.History.Undo();
        _ = book.ToArray();
        Is("saved meanwhile", true, book.History.CanRedo);
        book.Dispose();
    }

    void Folders()
    {
        var (book, data, _) = Book();
        book.FileName = "C:\\Reports\\Book.xlsx";
        data.SetFormulaLocal("A1", "='C:\\Reports\\[Rates.xlsx]One'!A1");
        data.SetFormulaLocal("A2", "='C:\\Reports\\data\\[Fees.xlsx]One'!A1");
        var ways = Text(book, "xl/externalLinks/_rels/externalLink2.xml.rels");
        Is("a file below the folder is named by the way there", true, ways.Contains("Target=\"data/Fees.xlsx\"", StringComparison.Ordinal) && ways.Contains("Target=\"file:///C:\\Reports\\data\\Fees.xlsx\"", StringComparison.Ordinal));
        using (var opened = Workbook.Open(book.ToArray()))
        {
            Is("the whole path is known", Fees, opened.LinkSources[1].Path);
            opened.FileName = "D:\\Copies\\Book.xlsx";
            Is("in another folder it is what lies there", "D:\\Copies\\data\\Fees.xlsx", opened.LinkSources[1].Path);
        }
        // Saved elsewhere, the links go on leading to the same files.
        book.FileName = "C:\\Archive\\2024\\Book.xlsx";
        Is("the same files", (Rates, Fees), (book.LinkSources[0].Path, book.LinkSources[1].Path));
        ways = Text(book, "xl/externalLinks/_rels/externalLink2.xml.rels");
        Is("by other ways", true, ways.Contains("Target=\"/Reports/data/Fees.xlsx\"", StringComparison.Ordinal) && ways.Contains("Target=\"../../Reports/data/Fees.xlsx\"", StringComparison.Ordinal));
        using (var opened = Workbook.Open(book.ToArray()))
        {
            opened.FileName = "C:\\Archive\\2024\\Book.xlsx";
            Is("which are the same files", (Rates, Fees), (opened.LinkSources[0].Path, opened.LinkSources[1].Path));
            opened.FileName = "D:\\Book.xlsx";
            ways = Text(opened, "xl/externalLinks/_rels/externalLink1.xml.rels");
            Is("on another drive the whole path", true, ways.Contains("Target=\"file:///C:\\Reports\\Rates.xlsx\"", StringComparison.Ordinal));
        }
        book.Dispose();
    }

    /// <summary>The links of a workbook that change with others, and what else counts them.</summary>
    void Elsewhere()
    {
        var (book, data, _) = Book();
        data.SetFormulaLocal("A1", "='C:\\Reports\\[Rates.xlsx]One'!A1");
        data.SetFormulaLocal("A2", "='C:\\Reports\\data\\[Fees.xlsx]One'!A1");
        data.SetFormulaLocal("A3", "='C:\\Reports\\data\\[Fees.xlsx]Two'!A1*A1");
        book.Names.Set("Fee", "='C:\\Reports\\data\\[Fees.xlsx]One'!$A$1");
        book.Recalculate();
        book.BreakLink(Rates);
        book.Recalculate();
        Is("the second link is the first", ("=[1]One!A1", "=[1]Two!A1*A1", "=[1]One!$A$1"), (data.Formula("A2"), data.Formula("A3"), book.Names["Fee"]!.Formula));
        Is("with its values", (10.0, 3.0, 60.0), (data["A1"].Number, data["A2"].Number, data["A3"].Number));
        book.BreakLink(Fees);
        Is("the name keeps it", (1, "=[1]One!$A$1", null), (book.LinkSources.Count, book.Names["Fee"]!.Formula, data.Formula("A3")));
        // Copied and filled, a formula reads cells nothing asked for before.
        data.SetFormulaLocal("D1", "='C:\\Reports\\[Rates.xlsx]One'!A1");
        data.CopyCells("D1", "E1");
        data.CopyCells("D1", "D2");
        data.Fill("D1:D2", "D1:D3");
        book.Recalculate();
        Is("copies know their values", (10.0, 20.0, 0.0, 0.0), (data["D1"].Number, data["D2"].Number, data["D3"].Number, data["E1"].Number));
        data.ClearCells("D1:E3");
        // Led to the workbook itself: its own sheets.
        var own = book.AddSheet("One");
        own["A1"] = 77;
        data.SetFormula("B1", "Fee*2");
        book.FileName = "C:\\Reports\\Book.xlsx";
        book.ChangeLink(Fees, "C:\\Reports\\Book.xlsx");
        book.Recalculate();
        Is("its own sheet", ("=One!$A$1", 154.0, 0), (book.Names["Fee"]!.Formula, data["B1"].Number, book.LinkSources.Count));
        book.Dispose();

        // A sheet the other file does not have: the program is asked which one is meant.
        (book, data, _) = Book();
        data.SetFormulaLocal("A1", "='C:\\Reports\\[Rates.xlsx]One'!A1");
        book.ChangeLink(Rates, "C:\\Reports\\Other.xlsx", Other(5, sheet: "Uno"));
        book.Recalculate();
        Is("no such sheet", (CellError.Reference, LinkState.MissingSheet), (data["A1"].Error, book.LinkSources[0].State));
        book.UpdateLink("Other.xlsx", Other(5, sheet: "Uno"), missing => missing == "One" ? "Uno" : null);
        book.Recalculate();
        Is("the sheet that is meant", (5.0, "=[1]Uno!A1", LinkState.Updated), (data["A1"].Number, data.Formula("A1"), book.LinkSources[0].State));
        book.Dispose();
    }

    void Refusing()
    {
        var (book, data, _) = Book();
        data.SetFormulaLocal("A1", "='C:\\Reports\\[Rates.xlsx]One'!A1");
        Refused<InvalidOperationException>("no such link", () => book.BreakLink("Nowhere.xlsx"));
        Refused<InvalidOperationException>("a file that cannot be opened", () =>
        {
            book.LinkOpener = null;
            book.UpdateLink(Rates);
        });
        Refused<InvalidOperationException>("a rule for formats with a link", () => data.AddConditionalFormat("B1", new ConditionalRule { Kind = ConditionKind.Formula, First = "'C:\\Reports\\[Rates.xlsx]One'!$A$1>1" }));
        book.Recalculate();
        Is("nothing changed", (10.0, "=[1]One!A1"), (data["A1"].Number, data.Formula("A1")));
        // Without a way to open files a reference has no value until one is given.
        data.SetFormulaLocal("A2", "='C:\\Reports\\[Gone.xlsx]One'!A1");
        book.Recalculate();
        Is("nothing is known", CellError.Reference, data["A2"].Error);
        book.UpdateLink("Gone.xlsx", Other(8));
        book.Recalculate();
        Is("until somebody gives it", 8.0, data["A2"].Number);
        book.Dispose();
    }
}
