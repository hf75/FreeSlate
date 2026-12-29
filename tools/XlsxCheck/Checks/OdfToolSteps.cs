using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;

namespace XlsxCheck.Checks;

/// <summary>
/// What OpenDocument spreadsheets keep of the tools beside their cells, in markup as LibreOffice writes it (made by hand): the arrows of the auditing, labels in formulas,
/// scenarios and the last consolidation; read, changed, saved into the file and as a new one.
/// </summary>
public sealed partial class OdfToolSteps : SmallSteps
{
    public override string Name => "odftools";

    public override void Run(string folder)
    {
        Arrows();
        Labels();
        LabelsGone();
        Found();
        Scenarios();
        NewScenarios();
        Consolidations();
        Iterations();
        Hostile();
    }

    /// <summary>A file of one piece whose spreadsheet holds what is given.</summary>
    static byte[] File(string content) => Encoding.UTF8.GetBytes("""
        <?xml version="1.0" encoding="UTF-8"?>
        <office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
         xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"
         xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet">
        <office:automatic-styles><style:style style:name="ta1" style:family="table"><style:table-properties table:display="true"/></style:style>
        <style:style style:name="ta2" style:family="table"><style:table-properties table:display="false"/></style:style></office:automatic-styles><office:body><office:spreadsheet>
        """ + content + "</office:spreadsheet></office:body></office:document>");

    /// <summary>A table of rows of cells, divided by "|": numbers, texts, formulas with their value ("=[.A1]+1:2"), and markup to stand before it in braces.</summary>
    static string Sheet(string name, params string[] rows)
    {
        var table = new StringBuilder($"<table:table table:name=\"{name}\" table:style-name=\"ta1\"><table:table-column table:number-columns-repeated=\"9\"/>");
        foreach (var row in rows)
        {
            table.Append("<table:table-row>");
            foreach (var cell in row.Split('|'))
                table.Append(Cell(cell));
            table.Append("</table:table-row>");
        }
        return table.Append("</table:table>").ToString();
    }

    static string Cell(string cell)
    {
        var (marks, text) = cell.StartsWith('{') ? (cell[1..cell.IndexOf('}')], cell[(cell.IndexOf('}') + 1)..]) : ("", cell);
        if (text.StartsWith('='))
        {
            var at = text.LastIndexOf(':');
            return $"<table:table-cell table:formula=\"of:{text[..at].Replace("&", "&amp;")}\" office:value-type=\"float\" office:value=\"{text[(at + 1)..]}\">{marks}<text:p>{text[(at + 1)..]}</text:p></table:table-cell>";
        }
        return text.Length == 0 ? $"<table:table-cell>{marks}</table:table-cell>"
            : double.TryParse(text, System.Globalization.CultureInfo.InvariantCulture, out _) ? $"<table:table-cell office:value-type=\"float\" office:value=\"{text}\">{marks}<text:p>{text}</text:p></table:table-cell>"
            : $"<table:table-cell office:value-type=\"string\">{marks}<text:p>{text}</text:p></table:table-cell>";
    }

    static string Marks(params string[] ranges) => "{<table:detective>" + string.Concat(ranges.Select(r => r[0] switch
    {
        '<' => $"<table:highlighted-range table:direction=\"from-another-table\"/>",
        '>' => $"<table:highlighted-range table:cell-range-address=\"{r[1..]}\" table:direction=\"to-another-table\"/>",
        '!' => $"<table:highlighted-range table:cell-range-address=\"{r[1..]}\" table:direction=\"from-same-table\" table:contains-error=\"true\"/>",
        'o' => "<table:highlighted-range table:marked-invalid=\"true\"/>",
        '-' => $"<table:operation table:name=\"{r[1..]}\" table:index=\"0\"/>",
        _ => $"<table:highlighted-range table:cell-range-address=\"{r}\" table:direction=\"from-same-table\"/>",
    })) + "</table:detective>}";

    static string Said(Worksheet sheet) => string.Join(" ", sheet.Arrows.Select(a =>
        $"{string.Join("+", a.From.Select(f => f.Sheet == sheet ? f.Range.ToString() : f.Sheet.Name + "!" + f.Range))}{(a.IsError ? "!" : "")}>{string.Join("+", a.To.Select(t => t.Sheet == sheet ? t.Range.ToString() : t.Sheet.Name + "!" + t.Range))}"))
        + (sheet.Circles.Count > 0 ? " o" + string.Join(",", sheet.Circles) : "");

    /// <summary>The workbook in one piece, as the files here are.</summary>
    static byte[] Flat(Workbook book) => book.InOpenDocument(false, true, null);

    /// <summary>A file's markup, an element without content written as the files here have it.</summary>
    static string Text(byte[] flat) => Encoding.UTF8.GetString(flat).Replace(" />", "/>");

    static string Content(byte[] file)
    {
        using var package = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(package.GetEntry("content.xml")!.Open());
        return reader.ReadToEnd();
    }

    [GeneratedRegex("<table:detective>.*?</table:detective>", RegexOptions.Singleline)]
    private static partial Regex Detective();

    [GeneratedRegex("table:(?:formula|name|index|direction|cell-range-address|contains-error|marked-invalid)=")]
    private static partial Regex Words();

    static string Short(string markup) => Words().Replace(markup, "").Replace("<table:", "<").Replace("</table:", "</").Replace("highlighted-range", "h").Replace("operation", "op").Replace("detective", "d").Replace("\"", "");

    void Arrows()
    {
        var file = File(Sheet("One", $"1|{Marks("One.A1:One.A4", "-trace-precedents")}=SUM([.A1:.A4]):10|{Marks("One.B1:One.B1", "One.A2:One.A2")}=[.B1]*[.A2]:20|{Marks("One.C1:One.C1", "<", ">One.D1:One.D1")}=[.C1]+[$Two.A1]:27",
            $"{Marks("-trace-dependents")}2", $"{Marks("o")}3|=1/0:0|{Marks("!One.B3:One.B3")}=[.B3]+1:0", $"{Marks("o")}", "|||{<table:detective><table:highlighted-range table:direction=\"from-same-table\"/></table:detective>}5")
            + Sheet("Two", "7|=[$One.D1]:27"));
        using var book = Workbook.Open(file);
        var sheet = book.Sheets[0];
        Is("arrows: read", "A1:A4>B1 B1>C1 A2>C1 C1>D1 Two!A1>D1 D1>Two!B1 B3!>C3 oA3,A4", Said(sheet));
        Is("arrows: nothing changed", "True", (Text(Flat(book)) == Text(file)).ToString());

        sheet[1, 0] = 8;
        var saved = Text(Flat(book));
        Is("arrows: another number", string.Join("\n", Detective().Matches(Text(file)).Select(m => m.Value)), string.Join("\n", Detective().Matches(saved).Select(m => m.Value)));

        // One more, the circles gone.
        sheet.ShowPrecedents("B3");
        sheet.ShowDependents("A1");
        sheet.ClearCircles();
        Is("arrows: another one", "A1:A4>B1 B1>C1 A2>C1 C1>D1 Two!A1>D1 D1>Two!B1 B3!>C3 A1>B1", Said(sheet));
        saved = Text(Flat(book));
        Is("arrows: another one saved", "<d><h One.A1:One.A4 from-same-table/><h One.A1 from-same-table/></d>", Short(Detective().Match(saved).Value));
        using (var again = Workbook.Open(Encoding.UTF8.GetBytes(saved)))
            Is("arrows: another one read", "A1:A4>B1 A1>B1 B1>C1 A2>C1 C1>D1 Two!A1>D1 D1>Two!B1 B3!>C3", Said(again.Sheets[0]));
        using (var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml)))
        {
            again.Sheets[0].ShowPrecedents("C1");
            again.Sheets[0].ShowPrecedents("D1");
            var made = again.ToArray(WorkbookFormat.OpenDocument);
            using var back = Workbook.Open(made);
            Is("arrows: a new file", "B1>C1 A2>C1 C1>D1 Two!A1>D1", Said(back.Sheets[0]));
        }

        // Without the last arrow the commands go, too; what was not understood stays.
        sheet.ClearArrows();
        saved = Text(Flat(book));
        Is("arrows: none", "<d><h from-same-table/></d>", string.Join(" ", Detective().Matches(saved).Select(m => Short(m.Value))));

        // Rows put in take them all, as in Excel.
        using var other = Workbook.Open(file);
        other.Sheets[0].InsertRows(1, 1);
        using var moved = Workbook.Open(other.ToArray(WorkbookFormat.OpenDocument));
        Is("arrows: a row put in", "", Said(moved.Sheets[0]));
    }

    static string Formulas(Worksheet sheet, params string[] cells) => string.Join(" ", cells.Select(c => $"{c}{sheet.Formula(CellRef.Parse(c).Row, CellRef.Parse(c).Column) ?? "-"}:{sheet[c]}"));

    void Labels()
    {
        // The cells of a label's column or row; where one value is asked for, that in the formula's own row or column.
        var file = File("""<table:label-ranges><table:label-range table:label-cell-range-address="L.E2:L.E3" table:data-cell-range-address="L.F2:L.H3" table:orientation="row"/><table:label-range table:label-cell-range-address="L.A1:L.C1" table:data-cell-range-address="L.A2:L.C5" table:orientation="column"/></table:label-ranges>"""
            + Sheet("L", "jan|feb|it's", "11|21|31||north|100|101|102", "12|22|32|='jan'*'feb':264|south|200|201|202", "13|23|33", "14|24|34", "", "|||||='north'+1:101",
                "=SUM('jan'):50|=SUM('it''s'):130|=MAX('SOUTH'):202", "=SUM('jan';'feb'):140|='nobody'+1:7|='jan':0") + Sheet("M o", "=SUM('feb'):90|x"));
        using var book = Workbook.Open(file);
        var sheet = book.Sheets[0];
        book.Calculate();
        Is("labels: read", "D3=$A$2:$A$5*$B$2:$B$5:264 F7=$F$2:$H$2+1:101 A8=SUM($A$2:$A$5):50 B8=SUM($C$2:$C$5):130 C8=MAX($F$3:$H$3):202 A9=SUM($A$2:$A$5,$B$2:$B$5):140 B9-:7 C9=$A$2:$A$5:#VALUE!",
            Formulas(sheet, "D3", "F7", "A8", "B8", "C8", "A9", "B9", "C9"));
        Is("labels: of another table", "A1=SUM(L!$B$2:$B$5):90", Formulas(book.Sheets[1], "A1"));
        // The file keeps its own words where nothing was changed.
        sheet[1, 0] = 1;
        book.Calculate();
        var saved = Text(Flat(book));
        Is("labels: kept", "True True True", $"{saved.Contains("of:=SUM('jan')\"")} {saved.Contains("of:='jan'*'feb'\"")} {saved.Contains("of:='nobody'+1\"")}");
        book.RenameSheet(sheet, "New one");
        sheet.InsertColumns(0, 1);
        saved = Text(Flat(book));
        Is("labels: the ranges go along", "'New one'.B1:'New one'.D1 'New one'.B2:'New one'.D5", Regex.Match(saved, "label-cell-range-address=\"([^\"]*)\" table:data-cell-range-address=\"([^\"]*)\" table:orientation=\"column\"") is { Success: true } m
            ? m.Groups[1].Value.Replace("&apos;", "'") + " " + m.Groups[2].Value.Replace("&apos;", "'") : "none");
        using var again = Workbook.Open(Encoding.UTF8.GetBytes(saved));
        again.Calculate();
        Is("labels: read again", "E3=$B$2:$B$5*$C$2:$C$5:264 B8=SUM($B$2:$B$5):40", Formulas(again.Sheets[0], "E3", "B8"));
    }

    /// <summary>A label that is written over, or whose sheet is copied: the formulas go on standing for the cells they stood for.</summary>
    void LabelsGone()
    {
        var file = File(Sheet("L", "jan|feb", "1|10", "2|20", "", "=SUM('jan'):3|=SUM('feb'):30|='none'+1:5"));
        string Saved(Action<Workbook> change)
        {
            using var book = Workbook.Open(file);
            change(book);
            book.Calculate();
            var flat = Text(Flat(book));
            using var again = Workbook.Open(Encoding.UTF8.GetBytes(flat));
            return string.Join(" ", again.Sheets.Select(s => Formulas(s, "A5", "B5", "C5"))) + " | " + string.Join(" ", Regex.Matches(flat, "table:formula=\"([^\"]*)\"").Select(m => m.Groups[1].Value.Replace("&apos;", "'")));
        }
        Is("labels: another number", "A5=SUM($A$2:$A$3):8 B5=SUM($B$2:$B$3):30 C5-:5 | of:=SUM('jan') of:=SUM('feb') of:='none'+1", Saved(b => b.Sheets[0][1, 0] = 6));
        Is("labels: one written over", "A5=SUM($A$2:$A$3):3 B5=SUM($B$2:$B$3):30 C5-:5 | of:=SUM([.$A$2:.$A$3]) of:=SUM([.$B$2:.$B$3])", Saved(b => b.Sheets[0][0, 0] = "January"));
        Is("labels: one more", "A5=SUM($A$2:$A$3):3 B5=SUM($B$2:$B$3):30 C5-:5 | of:=SUM([.$A$2:.$A$3]) of:=SUM([.$B$2:.$B$3])", Saved(b => { b.Sheets[0][0, 2] = "none"; b.Sheets[0][1, 2] = 4; }));
        Is("labels: of a copy", "A5=SUM($A$2:$A$3):3 B5=SUM($B$2:$B$3):30 C5-:5 A5=SUM($A$2:$A$3):8 B5=SUM($B$2:$B$3):30 C5-:5 | of:=SUM('jan') of:=SUM('feb') of:='none'+1 of:=SUM('jan') of:=SUM('feb') of:='none'+1",
            Saved(b => b.CopySheet(b.Sheets[0], after: b.Sheets[0])[1, 0] = 6));
        Is("labels: rows put in", "A5=SUM($A$2:$A$4):3 B5=SUM($B$2:$B$4):30 C5-:5 | of:=SUM([.$A$2:.$A$4]) of:=SUM([.$B$2:.$B$4]) of:='none'+1", Saved(b => { b.Sheets[0].InsertRows(2, 1); b.Sheets[0].DeleteRows(4, 1); }));
    }

    /// <summary>Labels no range tells, as LibreOffice finds them (measured).</summary>
    void Found()
    {
        string Of(string settings, string formula, string at, params string[] rows)
        {
            var place = CellRef.Parse(at);
            var all = rows.Select(r => r.Split('|').ToList()).ToList();
            while (all.Count <= place.Row)
                all.Add([""]);
            while (all[place.Row].Count <= place.Column)
                all[place.Row].Add("");
            all[place.Row][place.Column] = "=" + formula + ":-1";
            using var book = Workbook.Open(File(settings + Sheet("S", [.. all.Select(r => string.Join("|", r))])));
            return book.Sheets[0].Formula(place.Row, place.Column) ?? "-";
        }
        string[] two = ["", "", "||x", "||1", "||2", "", "||x", "||8", "||16"];
        Is("labels: found", "=SUM($C$4:$C$5) =SUM($C$8:$C$9) =SUM($C$4:$C$5) =SUM($C$4:$C$5)", string.Join(" ", new[] { "C6", "C12", "H6", "A1" }.Select(a => Of("", "SUM('x')", a, two))));
        Is("labels: the nearest", "=SUM($C$4:$C$5) =SUM($D$4:$D$5) =SUM($D$4:$D$5) =SUM($D$4:$D$5)", string.Join(" ", new[] { "C7", "D7", "H5", "H1" }.Select(a => Of("", "SUM('X')", a, "", "", "||x|x", "||1|8", "||2|16"))));
        Is("labels: below or beside", "=SUM($C$4:$C$5) =SUM($D$3:$E$3) =SUM($C$5:$C$6) =SUM($C$4)", string.Join(" ", Of("", "SUM('x')", "H9", "", "", "||x|10|20", "||1", "||2"), Of("", "SUM('x')", "H9", "", "", "||x|10|20", "||t", "||2"),
            Of("", "SUM('x')", "H9", "", "", "||x", "", "||1", "||2"), Of("", "SUM('x')", "H9", "", "", "||x", "||1", "", "||2")));
        Is("labels: not looked for", "-", Of("<table:calculation-settings table:automatic-find-labels=\"false\"/>", "SUM('x')", "H9", two));
        Is("labels: none", "- -", Of("", "SUM('y')", "H9", two) + " " + Of("", "SUM('2')", "H9", two));
    }

    static string Told(Worksheet sheet) => string.Join("; ", sheet.Scenarios.Select(s => $"{s.Name}{(s.Locked ? " locked" : "")}{(s.Hidden ? " hidden" : "")} {string.Join(" ", s.Cells.Zip(s.Values, (c, v) => $"{c}={v}"))}{(s.Comment.Length > 0 ? " (" + s.Comment + ")" : "")}"));

    static string Scene(string name, string ranges, string attributes, params string[] rows) =>
        Sheet(name, rows).Replace("ta1", "ta2").Replace("<table:table-column", $"<table:scenario table:border-color=\"#c0c0c0\" table:copy-styles=\"false\" table:scenario-ranges=\"{ranges}\" table:is-active=\"false\"{attributes}/><table:table-column");

    void Scenarios()
    {
        var file = File(Sheet("Plan", "Price|5", "|=[.B1]+1:6||mid", "|=[.B1]*[.B2]:30") + Scene("Best", "Best.B1:Best.B2", " table:protected=\"true\" table:comment=\"the best\"", "|11", "|=[.B1]+1:12")
            + Scene("Worst case", "'Worst case'.B1:'Worst case'.B2 'Worst case'.D2:'Worst case'.D2", "", "|0.5", "|||low") + Scene("Wide", "Wide.A5:Wide.Z99", "") + Sheet("Rest", "1"));
        using var book = Workbook.Open(file);
        var sheet = book.Sheets[0];
        Is("scenarios: the sheets", "Plan Rest", string.Join(" ", book.Sheets.Select(s => s.Name)));
        Is("scenarios: read", "Best locked B1=11 B2=12 (the best); Worst case B1=0.5 B2= D2=low", Told(sheet));
        Is("scenarios: nothing changed", "True", (Text(Flat(book)) == Text(file)).ToString());
        // A file says numbers, not texts of a language: they are said in that of the workbook.
        book.Culture = Culture.DeDE;
        Is("scenarios: in German", "Best locked B1=11 B2=12 (the best); Worst case B1=0,5 B2= D2=low", Told(sheet));
        Is("scenarios: in German, nothing changed", "True", (Text(Flat(book)) == Text(file)).ToString());
        sheet.Scenarios["Worst case"]!.Show();
        book.Calculate();
        Is("scenarios: shown", "0,5  low", $"{sheet.Text(0, 1)} {sheet.Text(1, 1)} {sheet.Text(1, 3)}");
        book.Culture = Culture.EnUS;

        string Tables(byte[] flat) => string.Join(" ", XDocument.Parse(Text(flat)).Descendants().Where(e => e.Name.LocalName == "table").Select(t => t.Attributes().First(a => a.Name.LocalName == "name").Value.Replace(' ', '.')
            + (t.Elements().FirstOrDefault(e => e.Name.LocalName == "scenario") is { } s ? "(" + s.Attributes().First(a => a.Name.LocalName == "scenario-ranges").Value + (s.Attributes().Any(a => a.Name.LocalName == "border-color") ? " own" : "") + ")" : "")));
        sheet.Scenarios["Best"]!.Change("B1", [7]);
        sheet.Scenarios["Best"]!.Comment = "";
        sheet.Scenarios.Add("Worst case 2", "A1,B2", ["High", true]);
        sheet.Scenarios["Worst case"]!.Delete();
        sheet.InsertRows(0, 1);
        var saved = Flat(book);
        Is("scenarios: changed, the tables", "Plan Best(Best.B2:Best.B2 own) Wide(Wide.A5:Wide.Z99 own) Worst.case.2('Worst case 2'.A2:'Worst case 2'.A2 'Worst case 2'.B3:'Worst case 2'.B3) Rest", Tables(saved));
        using (var again = Workbook.Open(saved))
            Is("scenarios: changed", "Best locked B2=7; Worst case 2 locked A2=High B3=TRUE", Told(again.Sheets[0]));

        // A copy of the sheet has its own, which go by other names among the tables; a sheet that goes takes its own along.
        book.RenameSheet(book.CopySheet(sheet, after: sheet), "Copy");
        saved = Flat(book);
        using (var again = Workbook.Open(saved))
        {
            Is("scenarios: of a copy", "Best locked B2=7; Worst case 2 locked A2=High B3=TRUE", Told(again.Sheet("Copy")!));
            again.DeleteSheet(again.Sheets[0]);
            Is("scenarios: with their sheet", "Copy Best_2(Best_2.B2:Best_2.B2) Worst.case.2_2('Worst case 2_2'.A2:'Worst case 2_2'.A2 'Worst case 2_2'.B3:'Worst case 2_2'.B3) Rest",
                string.Join(" ", Tables(Flat(again)).Split(' ').OrderBy(t => t.StartsWith("Rest"))));
        }
    }

    void NewScenarios()
    {
        using var book = Workbook.Create("Plan", "Best");
        var sheet = book.Sheets[0];
        sheet[0, 0] = 1;
        sheet[1, 1] = 2;
        sheet.Scenarios.Add("Best", "A1:B2,D7", [1.5, "two", false, CellValue.From(CellError.NotAvailable), "a\nb  c"], "Note", locked: false, hidden: true);
        sheet.Scenarios.Add("what / if?", "XFD1048576", [""], locked: true);
        var file = book.ToArray(WorkbookFormat.OpenDocument);
        using var again = Workbook.Open(file);
        Is("scenarios: of a new file", "Best hidden A1=1.5 B1=two A2=FALSE B2=#N/A D7=a\nb  c (Note); what / if? locked XFD1048576=", Told(again.Sheets[0]));
        Is("scenarios: names of their tables", "Plan Best_2 what _ if_ Best", string.Join(" ", XDocument.Parse(Content(file)).Descendants().Where(e => e.Name.LocalName == "table").Select(t => t.Attributes().First(a => a.Name.LocalName == "name").Value)));
        Is("scenarios: sheets of a new file", "Plan Best", string.Join(" ", again.Sheets.Select(s => s.Name)));
        Is("scenarios: a new file kept", "True", again.ToArray(WorkbookFormat.OpenDocument).AsSpan().SequenceEqual(file).ToString());
    }

    static string Kept(Workbook book) => string.Join("; ", book.Sheets.Where(s => s.Consolidation != null).Select(s => $"{s.Name}: {s.Consolidation!.Function}{(s.Consolidation.TopLabels ? " top" : "")}{(s.Consolidation.LeftLabels ? " left" : "")}{(s.Consolidation.Links ? " links" : "")} {string.Join(" ", s.Consolidation.Sources)}"));

    static string Kept(byte[] flat) => Regex.Match(Text(flat), "<table:consolidation[^>]*>").Value.Replace("table:", "").Replace("&apos;", "'");

    void Consolidations()
    {
        var tables = Sheet("Sum", "") + Sheet("A one", "|v", "r0|10", "r1|11") + Sheet("B", "|v", "r0|20", "r1|21");
        var file = File(tables + """<table:consolidation table:function="stdevp" table:source-cell-range-addresses="&apos;A one&apos;.A1:&apos;A one&apos;.B3 B.A1:B.B3" table:target-cell-address="Sum.B2" table:use-label="both" table:link-to-source-data="true"/>""");
        using var book = Workbook.Open(file);
        Is("consolidation: read", "Sum: StdDevP top left links 'A one'!A1:B3 B!A1:B3", Kept(book));
        Is("consolidation: nothing changed", "True", (Text(Flat(book)) == Text(file)).ToString());
        book.RenameSheet(book.Sheets[1], "A 1");
        book.Sheets[1].InsertRows(0, 2);
        Is("consolidation: a sheet renamed, rows put in", "<consolidation function=\"stdevp\" source-cell-range-addresses=\"'A 1'.A3:'A 1'.B5 B.A1:B.B3\" target-cell-address=\"Sum.B2\" use-label=\"both\" link-to-source-data=\"true\"/>",
            Kept(Flat(book)));
        book.Sheets[2].Consolidate("D4", ["'A 1'!A3:B5", "'A 1'!A3:B5"], PivotFunction.Max, topLabels: true);
        Is("consolidation: another one", "<consolidation function=\"max\" source-cell-range-addresses=\"'A 1'.A3:'A 1'.B5 'A 1'.A3:'A 1'.B5\" target-cell-address=\"B.D4\" use-labels=\"column\" use-label=\"column\"/>",
            Kept(Flat(book)));
        using var again = Workbook.Open(Workbook.Open(book.ToArray(WorkbookFormat.OpenXml)).ToArray(WorkbookFormat.OpenDocument));
        Is("consolidation: a new file", "Sum: StdDevP top left links 'A 1'!A1:B3 B!A1:B3", Kept(again));
    }

    void Iterations()
    {
        var file = File("<table:calculation-settings><table:iteration table:status=\"enable\" table:steps=\"7\" table:maximum-difference=\"0.5\"/></table:calculation-settings>" + Sheet("S", "=[.A1]+1:3"));
        using var book = Workbook.Open(file);
        Is("iterations: read", "True 7 0.5", $"{book.Iterate} {book.MaxIterations} {book.MaxChange.ToString(System.Globalization.CultureInfo.InvariantCulture)}");
        Is("iterations: kept", "True", (Text(Flat(book)) == Text(file)).ToString());
        book.Iterate = false;
        using var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenDocument));
        Is("iterations: switched off", "False", again.Iterate.ToString());
    }

    /// <summary>What names nothing, too much or itself: the rest is read, and saved as it was.</summary>
    void Hostile()
    {
        void Opens(string what, string content, string wanted, Func<Workbook, string> said)
        {
            var file = File(content);
            using var book = Workbook.Open(file);
            Is("hostile: " + what, wanted, said(book));
            book.Sheets[0][20, 0] = 5;
            using var again = Workbook.Open(Flat(book));
            Is("hostile: " + what + ", saved", wanted, said(again));
        }
        Opens("arrows", Sheet("One", "1|{<table:detective><table:highlighted-range table:cell-range-address=\"Nowhere.A1:Nowhere.A2\" table:direction=\"from-same-table\"/><table:highlighted-range table:cell-range-address=\"%%\" table:direction=\"to-another-table\"/>"
            + "<table:highlighted-range table:cell-range-address=\"One.A1:One.XFD1048576\" table:direction=\"sideways\"/><table:highlighted-range/><table:operation/><other/></table:detective>}2"), "", b => Said(b.Sheets[0]));
        Opens("scenarios", Scene("First", "First.A1", "", "1") + Sheet("One", "1", "2") + Scene("Empty", "", "", "1") + Scene("Far", "Nowhere.A1", "", "1") + Scene("Wide", "Wide.A1:Wide.XFD20", "", "7")
            + Scene("One", "One.A1", "", "8") + Scene("one", "one.A2", "", "9"), "Far A1=1; Wide A1=7 A2=; One A1=8", b => Told(b.Sheets[0]));
        Opens("consolidation", Sheet("One", "1") + "<table:consolidation/><table:consolidation table:function=\"guess\" table:source-cell-range-addresses=\"Nowhere.A1 One.A1\" table:target-cell-address=\"One.A1\"/>"
            + "<table:consolidation table:function=\"sum\" table:source-cell-range-addresses=\"One.A1\" table:target-cell-address=\"Nowhere.A1\"/>", "", Kept);
        Opens("labels", "<table:label-ranges><table:label-range/><table:label-range table:label-cell-range-address=\"One.A1:One.XFD1048576\" table:data-cell-range-address=\"One.A1:One.A1\" table:orientation=\"column\"/>"
            + "<table:label-range table:label-cell-range-address=\"No.A1\" table:data-cell-range-address=\"One.A1:One.A1\" table:orientation=\"row\"/></table:label-ranges>" + Sheet("One", "a|b|=SUM('a'):1|=SUM('b'):2|=SUM(''):3|=SUM('):4", "7|8"),
            "C1=SUM($A$1):1 D1=SUM($B$2):2 E1-:3 F1-:4", b => Formulas(b.Sheets[0], "C1", "D1", "E1", "F1"));

        // Thousands of formulas with a label thousands of cells say.
        var rows = Enumerable.Range(0, 20_000).Select(i => $"x|{i}|=SUM('x'):1").ToArray();
        var watch = System.Diagnostics.Stopwatch.StartNew();
        using var many = Workbook.Open(File(Sheet("One", rows)));
        Is("hostile: a label said by all rows", (20_000, true), (Enumerable.Range(0, 20_000).Count(r => many.Sheets[0].Formula(r, 2) != null), watch.Elapsed.TotalSeconds < 20));
    }
}
