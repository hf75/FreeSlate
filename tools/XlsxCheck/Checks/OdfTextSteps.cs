using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Docx;

namespace XlsxCheck.Checks;

/// <summary>
/// What texts calculate and what depends on where it stands: the formulas of Word's fields (measured with Word 365 under German regional
/// settings) and of OpenDocument's cells, styles with conditions, texts with conditions; read, calculated, changed, saved into the file
/// and as a new one. The markup is made by hand, as LibreOffice writes it.
/// </summary>
public sealed partial class OdfTextSteps : SmallSteps
{
    public override string Name => "odftexts";

    string at = "";

    /// <summary>The document saved as one XML file.</summary>
    byte[] Flat(WordDocument document)
    {
        var path = Path.Combine(at, "text.fodt");
        document.Save(path);
        return System.IO.File.ReadAllBytes(path);
    }

    /// <summary>What stands on a document's pages.</summary>
    IEnumerable<FreeSlate.Rendering.SceneItem> Drawn(WordDocument document)
    {
        var path = Path.Combine(at, "drawn.fodt");
        document.Save(path);
        static IEnumerable<FreeSlate.Rendering.SceneItem> All(IEnumerable<FreeSlate.Rendering.SceneItem> items) =>
            items.SelectMany(i => i is FreeSlate.Rendering.IHoldsItems holder ? All(holder.Items).Prepend(i) : [i]);
        return DocxConverter.ToScenes(path).SelectMany(s => All(s.Items));
    }

    public override void Run(string folder)
    {
        at = folder;
        var before = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");
        try
        {
            Formulas();
            Cells();
            CalculatedCells();
            WordsCells();
            TypedOver();
            Conditions();
            ConditionalTexts();
            LinkedParts();
            Marks();
            Citations();
            Notices();
            FieldsWithin();
            NumberedLines();
            Columns();
            Letters();
            Blanks();
            Undated();
            Sheets();
        }
        finally
        {
            CultureInfo.CurrentCulture = before;
        }
    }

    static byte[] File(string body, string styles = "", string automatic = "", string masters = "", string settings = "") => Encoding.UTF8.GetBytes("""
        <?xml version="1.0" encoding="UTF-8"?>
        <office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
         xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
         xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"
         xmlns:ooow="http://openoffice.org/2004/writer" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
        """ + (settings.Length > 0 ? $"<office:settings>{settings}</office:settings>" : "") + $"<office:styles><style:style style:name=\"Standard\" style:family=\"paragraph\"/>{styles}</office:styles><office:automatic-styles>{automatic}</office:automatic-styles>"
        + $"<office:master-styles>{masters}</office:master-styles><office:body><office:text>{body}</office:text></office:body></office:document>");

    static string P(string text, string style = "Standard") => $"<text:p text:style-name=\"{style}\">{text}</text:p>";

    /// <summary>A table of rows of cells, divided by "¦": texts, and formulas with what they show ("=&lt;A1&gt;+1:2").</summary>
    static string Table(string name, params string[] rows) => $"<table:table table:name=\"{name}\"><table:table-column table:number-columns-repeated=\"{rows[0].Split('¦').Length}\"/>"
        + string.Concat(rows.Select(r => "<table:table-row>" + string.Concat(r.Split('¦').Select(Cell)) + "</table:table-row>")) + "</table:table>";

    static string Cell(string cell)
    {
        if (!cell.StartsWith('='))
            return $"<table:table-cell office:value-type=\"string\">{P(cell)}</table:table-cell>";
        var at = cell.LastIndexOf(':');
        var shown = cell[(at + 1)..];
        return $"<table:table-cell table:formula=\"ooow:{cell[1..at].Replace("<", "&lt;").Replace(">", "&gt;")}\" office:value-type=\"float\" office:value=\"{shown.Replace(',', '.')}\">{P(shown)}</table:table-cell>";
    }

    /// <summary>The fields of a document's text: code and what each shows.</summary>
    static List<(string Code, string Shown)> Fields(WordDocument document)
    {
        using var package = new ZipArchive(new MemoryStream(document.ToArray(WordFormat.OpenXml)));
        using var stream = package.GetEntry("word/document.xml")!.Open();
        var result = new List<(string Code, string Shown)>();
        var open = new Stack<(int At, bool Shows)>();
        foreach (var e in XDocument.Load(stream).Descendants())
        {
            if (e.Name.LocalName == "fldChar")
            {
                switch ((string?)e.Attributes().First(a => a.Name.LocalName == "fldCharType"))
                {
                    case "begin":
                        result.Add(("", ""));
                        open.Push((result.Count - 1, false));
                        break;
                    case "separate":
                        open.Push((open.Pop().At, true));
                        break;
                    default:
                        open.Pop();
                        break;
                }
            }
            else if (open.TryPeek(out var field) && e.Name.LocalName is "instrText" or "t" && (e.Name.LocalName == "t") == field.Shows)
                result[field.At] = field.Shows ? (result[field.At].Code, result[field.At].Shown + e.Value) : (result[field.At].Code + e.Value, result[field.At].Shown);
        }
        return [.. result.Select(r => (r.Code.Trim(), r.Shown))];
    }

    static string Said(IEnumerable<(string Code, string Shown)> fields) => string.Join(" | ", fields.Select(f => $"{f.Code} -> {f.Shown}"));

    /// <summary>The content of a file saved, as one text without what is told by the way.</summary>
    static string Content(byte[] file)
    {
        if (file[0] != 'P')
            return Encoding.UTF8.GetString(file);
        using var package = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(package.GetEntry("content.xml")!.Open());
        return reader.ReadToEnd();
    }

    static string CellsOf(byte[] file) => string.Join(" | ", CellMarkup().Matches(Content(file)).Select(m =>
    {
        var (formula, value) = (Regex.Match(m.Value, "table:formula=\"([^\"]*)\"").Groups[1].Value.Replace("&lt;", "<").Replace("&gt;", ">"), Regex.Match(m.Value, "office:value=\"([^\"]*)\"").Groups[1].Value);
        return Regex.Replace(m.Groups[1].Value, "<[^>]+>", "") + (value.Length > 0 ? "(" + value + ")" : "") + (formula.Length > 0 ? "[" + formula + "]" : "");
    }));

    [GeneratedRegex("<table:table-cell[^>]*?(?:/>|>(.*?)</table:table-cell>)", RegexOptions.Singleline)]
    private static partial Regex CellMarkup();

    sealed class Grid(params string[][] rows) : FieldFormula.IPlace, FieldFormula.ICells
    {
        public (int Row, int Cell) At { get; set; }
        public Dictionary<string, string> Marks { get; } = new(StringComparer.OrdinalIgnoreCase) { ["net"] = "100", ["two"] = "7 Stück", ["neg"] = "-5", ["cur"] = "5,00 €", ["words"] = "none" };

        public string? Bookmark(string name) => Marks.GetValueOrDefault(name);
        public FieldFormula.ICells? Table(string? bookmark) => rows.Length > 0 && bookmark == null ? this : null;
        public int Rows => rows.Length;
        public int Count(int row) => rows[row].Length;
        public string Text(int row, int cell) => rows[row][cell];
        public int Across(int row, (int Row, int Cell) other) => other.Cell < rows[row].Length ? other.Cell : -1;
    }

    /// <summary>What Word's formulas come to, with nothing round them; "!" where Word shows an error.</summary>
    void Formulas()
    {
        const string Measured = """
            10/4 -> 2,5 ¦ 1/3 -> 0,33 ¦ 2/0 -> ! ¦ 2^10 -> 1024 ¦ 7% -> 0,07 ¦ 5>3 -> 1 ¦ 1<>2 -> 1 ¦ AND(1,0) -> ! ¦ SIGN(-3) -> -1 ¦ TRUE -> 1 ¦ DEFINED(xx) -> 0 ¦ DEFINED(net) -> 1 ¦ net*2 -> 200 ¦ NET+1 -> 101 ¦ words -> 0
            ¦ 1234567.891 -> 1.234.567.891 ¦ (1+2)*3 -> 9 ¦ -2^2 -> 4 ¦ 1+2 3 -> ! ¦ SUM(1;2;3) -> 6 ¦ 1e3 -> ! ¦ 1234,5 -> 1234,5 ¦ 1.234,5+1 -> 1.235,5 ¦ 1234,5 + 1.000 -> 2.234,5 ¦ INT(-2,5) -> -2 ¦ MOD(-7;3) -> -1
            ¦ ROUND(2,345;2) -> 2,35 ¦ ROUND(1234;-2) -> 1200 ¦ ROUND(-2,5;0) -> -3 ¦ AND(1;2) -> 1 ¦ OR(0;0) -> 0 ¦ IF(0;10;20) -> 20 ¦ AVERAGE(1;2;4) -> 2,33 ¦ PRODUCT(2;3;4) -> 24 ¦ 1000000/3 -> 333333,33 ¦ -1/3 -> -0,33 ¦ 50%*4 -> 2
            ¦ 2^3^2 -> 512 ¦ 8-2-1 -> 5 ¦ 1=1=1 -> 1 ¦ 3--2 -> 5 ¦ NOT(5) -> 0 ¦ TRUE() -> ! ¦ 1,5*1,5 -> 2,3 ¦ 1,25+1,25 -> 2,5 ¦ 5 €+1 -> 6,00 € ¦ €5 -> ! ¦ 1,255*1,5 -> 1,883 ¦ 4/2 -> 2 ¦ 1/1000 -> 0,0 ¦ AVERAGE(1;2) -> 1,5
            ¦ 2^-10 -> 0,00097656 ¦ ROUND(1/3;4) -> 0,3333 ¦ (5) -> (5) ¦ (5)+1 -> (4) ¦ 5 €-7 € -> (2,00 €) ¦ 1.000/3 -> 333,33 ¦ 100,000/7 -> 14,286 ¦ 0/5 -> 0,0 ¦ 1-1 -> 0 ¦ 5,10*2 -> 10,2 ¦ MOD(5;0) -> ! ¦ 0^0 -> 1 ¦ MAX() -> !
            ¦ 1<=1 -> 1 ¦ 1=>2 -> ! ¦ two -> 7 ¦ cur*2 -> 10,00 € ¦ neg^2 -> 25 ¦ SUM(net;two) -> 107 ¦ net net -> ! ¦ A1 -> 0 ¦ SUM(A1:B2) -> !
            ¦ 1234,5 \# "#.##0,00" -> 1.234,50 ¦ 1234,5 \# "0" -> 1235 ¦ 0,256 \# "0,0%" -> 0,3% ¦ -5 \# "#.##0,00;(#.##0,00)" -> (   5,00) ¦ 0 \# "#.##0,00;(#.##0,00);null" -> null ¦ 5 \# "#.##0,00 €" ->    5,00 € ¦ 5 \# "000" -> 005 ¦ 5 \# "###" ->   5
            ¦ 1234567,891 \# "#.##0" -> 1.234.568 ¦ 5 \# "+0" -> +5 ¦ 5 \# "-0" ->  5 ¦ 15 \# "x##" ->  15 ¦ 5 \# "'Wert' 0" -> Wert 5 ¦ 0,5 \# "#,##" ->  ,5  ¦ 12,345 \# "0,##" -> 12,35 ¦ -3,14159 \# "0,00;[0,00]" -> [3,14] ¦ 5,25 \# "0,0#" -> 5,25
            ¦ 12 \# "0.000" -> 0.012 ¦ 1234 \# "0-0" -> 123 4 ¦ -1234 \# "0,00-" -> 1234,00- ¦ -1234 \# "$ #.##0,00" -> $ -1.234,00 ¦ 0 \# "0;-0;" ->  ¦ 126 \# "x#" -> 26 ¦ 50% \# "0%" -> 1% ¦ -5 \# "#,##0.00;(#,##0.00)" -> (5,  000)
            ¦ 1/3 \* CardText -> zero ¦ 12 \* roman -> xii ¦ 12 \* Ordinal -> 12th ¦ 3 \* ALPHABETIC -> C ¦ 255 \* Hex -> FF ¦ 5 \* DollarText -> five and 00/100 ¦ 21 \* OrdText -> twenty-first ¦ -3 \* roman -> ! ¦ 5 \# "0,00" \* MERGEFORMAT -> 5,00
            """;
        foreach (var step in Measured.ReplaceLineEndings(" ").Split('¦'))
        {
            var parts = step.Split(" ->", 2);
            var formula = parts[0].Trim();
            var result = FieldFormula.Result(" =" + formula + " ", CultureInfo.CurrentCulture, "en-US", new Grid());
            Is("Word: " + formula, parts[1].Trim(), (result ?? "!").Trim());
        }
        // Formulas come from files: whatever they hold, none ends the program.
        static string Nested(int count, string before, string within, string after) => string.Concat(Enumerable.Repeat(before, count)) + within + string.Concat(Enumerable.Repeat(after, count));
        Is("Word: a sum of many parts", "301", FieldFormula.Result("=1" + Nested(300, "+1", "", ""), CultureInfo.CurrentCulture, null, new Grid()));
        Is("Word: many brackets", "(1)", FieldFormula.Result("=" + Nested(100, "(", "1", ")"), CultureInfo.CurrentCulture, null, new Grid()));
        foreach (var (what, formula) in new[] { ("parts", "1" + Nested(60_000, "+1", "", "")), ("brackets", Nested(60_000, "(", "1", ")")), ("signs", Nested(60_000, "-", "1", "")), ("powers", "1" + Nested(60_000, "^1", "", "")), ("functions", Nested(60_000, "ABS(", "1", ")")) })
        {
            Is("Word: very many " + what, "!", FieldFormula.Result("=" + formula, CultureInfo.CurrentCulture, null, new Grid()) ?? "!");
            // In a text of OpenDocument what the file shows stays.
            var document = WordDocument.Open(File(P($"<text:expression text:formula=\"ooow:{formula.Replace("ABS(", "abs(")}\" office:value-type=\"float\" office:value=\"7\">7</text:expression>")));
            document.RefreshFormulas();
            Is("ODF: very many " + what, "7", document.Text(document.Beginning!.Value));
        }
    }

    /// <summary>What Word counts of the cells round a formula.</summary>
    void Cells()
    {
        var table = new Grid(["Betrag 2024", "1", "a", "9"], ["5", "2 €", "", "8 Stück"], ["7", "1,5", "4", "2"], ["", "", "", ""]);
        string? Of(string formula, int row, int cell)
        {
            table.At = (row, cell);
            return FieldFormula.Result("=" + formula, CultureInfo.CurrentCulture, null, table);
        }
        Is("Word: the cells above, as long as they are numbers alone", "12", Of("SUM(ABOVE)", 3, 0));
        Is("Word: up to one that is more than a number", "1,5", Of("SUM(ABOVE)", 3, 1));
        Is("Word: up to an empty one", "4", Of("SUM(ABOVE)", 3, 2));
        Is("Word: the next cell counts whatever it says", "17", Of("SUM(ABOVE)", 2, 3));
        Is("Word: the cells at the left", "12,5", Of("SUM(LEFT)", 2, 3));
        Is("Word: cells by name", "10,00 €", Of("A2*B2", 3, 0));
        Is("Word: an area", "24,00 €", Of("SUM(A1:B1;B2;A3:B3) - 2018,5 + 7", 3, 3));
        Is("Word: a column without the cell itself", "1", Of("COUNT(C:C)", 0, 2));
        Is("Word: a cell that is not there", null, Of("Z9", 0, 0));
    }

    /// <summary>Cells OpenDocument calculates become fields of Word's, are calculated, and go back into their file.</summary>
    void CalculatedCells()
    {
        var file = File(P("before") + Table("Sums", "2¦3¦=<A1>*<B1>:6", "4¦5¦=<A2>*<B2>:20", "x¦y¦=sum <C1:C2>:26", "=mean(<A1>|<A2>):3¦=<A1> G 1 AND 1:1¦=(<A1>+<B1>) POW 2 ROUND 1:25") + P("after ")
            + Table("Other", "=<Sums.C3>*0,5:13¦=sin <A1>:0,5"));
        var document = WordDocument.Open(file);
        Is("ODF: cells that are calculated are fields", "=A1*B1 -> 6 | =A2*B2 -> 20 | =SUM(C1:C2) -> 26 | =AVERAGE(A1;A2) -> 3 | =AND(A1>1;1) -> 1 | =ROUND((A1+B1)^2;1) -> 25 | =SUM(Sums_table C3)*0,5 -> 13", Said(Fields(document)));
        Is("ODF: nothing to calculate anew", false, document.RefreshFormulas());
        Is("ODF: an unchanged file is the same", true, file.AsSpan().SequenceEqual(Flat(document)));

        Set(document, "4", "10");
        Is("ODF: another number and what comes of it", true, document.RefreshFormulas());
        Is("ODF: all that depends on it", "=A1*B1 -> 6 | =A2*B2 -> 50 | =SUM(C1:C2) -> 56 | =AVERAGE(A1;A2) -> 6 | =AND(A1>1;1) -> 1 | =ROUND((A1+B1)^2;1) -> 25 | =SUM(Sums_table C3)*0,5 -> 28", Said(Fields(document)));
        Is("ODF: saved into the file", "2 | 3 | 6(6)[ooow:<A1>*<B1>] | 10 | 5 | 50(50)[ooow:<A2>*<B2>] | x | y | 56(56)[ooow:sum <C1:C2>] | 6(6)[ooow:mean(<A1>|<A2>)] | 1(1)[ooow:<A1> G 1 AND 1] | 25(25)[ooow:(<A1>+<B1>) POW 2 ROUND 1]"
            + " | 28(28)[ooow:<Sums.C3>*0,5] | 0,5(0.5)[ooow:sin <A1>]", CellsOf(Flat(document)));
        using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
        Is("ODF: through a file of Word's the formulas are the same", "2(2) | 3(3) | 6(6)[ooow:<A1>*<B1>] | 10(10) | 5(5) | 50(50)[ooow:<A2>*<B2>] | x | y | 56(56)[ooow:sum <C1:C2>] | 6(6)[ooow:mean(<A1>|<A2>)] | 1(1)[ooow:<A1> G 1 AND 1]"
            + " | 25(25)[ooow:(<A1>+<B1>) POW 2 ROUND 1] | 28(28)[ooow:<Sums.C3>*0,5] | 0,5", CellsOf(word.ToArray(WordFormat.OpenDocument)));
    }

    /// <summary>Formulas of Word's fields become cells that calculate, where they come to what the document shows.</summary>
    void WordsCells()
    {
        var file = File(Table("T", "Januar¦1.000,50€¦3", "Februar¦7 %¦4 Stück", "Summe¦a¦b", "c¦d¦e", "f¦g¦h"));
        var document = WordDocument.Open(file);
        Field(document, "a", " =SUM(ABOVE) \\# \"#.##0,00 €\" ", "1.000,57 €");
        Field(document, "b", " =SUM(ABOVE)/3 ", "2,33");
        Field(document, "c", " =C3*3 ", "6,99");
        Field(document, "d", " =B1*2 ", "5");
        Field(document, "e", " =IF(C1>2;1;0) ", "1");
        Field(document, "f", " =C1^2-SQRT ", "9");
        Field(document, "g", " =COUNT(A1:C2) \\* CardText ", "three");
        using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
        var saved = word.ToArray(WordFormat.OpenDocument);
        Is("Word to ODF: what can be calculated is", "Januar | 1.000,50€(1000.5) | 3(3) | Februar | 7 %(0.07) | 4 Stück(4) | Summe | 1.000,57 €(1000.57)[ooow:sum(<B2>|<B1>)] | 2,33(2.33)[ooow:((sum(<C2>|<C1>))/3) round 2]"
            .Replace("<B2>|<B1>", "<B1:B2>").Replace("<C2>|<C1>", "<C1:C2>") + " | 6,99(6.99)[ooow:<C3>*3] | 5 | 1 | 9 | three | h", CellsOf(saved));
        using var again = WordDocument.Open(saved);
        Is("Word to ODF: and comes back as Word has it", "=SUM(ABOVE) \\# \"#.##0,00 €\" -> 1.000,57 € | =SUM(ABOVE)/3 -> 2,33 | =C3*3 -> 6,99 | =B1*2 -> 5 | =IF(C1>2;1;0) -> 1 | =C1^2-SQRT -> 9 | =COUNT(A1:C2) \\* CardText -> three", Said(Fields(again)));
        Is("Word to ODF: with the looks of the numbers", true, Content(saved).Contains("number:grouping=\"true\"") && Content(saved).Contains("<number:text> €</number:text>") && Content(saved).Contains("number:percentage-style"));
    }

    /// <summary>Makes a field of a paragraph that says one thing.</summary>
    static void Field(WordDocument document, string said, string code, string shows)
    {
        for (var at = document.Beginning; at is { } paragraph; at = document.Next(paragraph))
        {
            if (document.Text(paragraph) != said)
                continue;
            document.Replace(paragraph, 0, said.Length, "");
            // Fields within its code stand in braces.
            var inner = Regex.Replace(code.Replace("<", "&lt;"), "[{}]", m => "</w:instrText></w:r>" + (m.Value == "{" ? "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
                : "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>7</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>") + "<w:r><w:instrText xml:space=\"preserve\">");
            document.InsertMarkup(paragraph, 0, "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\">" + inner + "</w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>"
                + shows + "</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>");
            return;
        }
        throw new InvalidOperationException("no paragraph says " + said);
    }

    /// <summary>Numbers typed over in cells that have one of their own, which programs show rather than the text.</summary>
    void TypedOver()
    {
        const string Styles = "<number:number-style style:name=\"N1\"><number:number number:decimal-places=\"2\" number:min-integer-digits=\"1\" number:grouping=\"true\"/><number:text> €</number:text></number:number-style>"
            + "<style:style style:name=\"c1\" style:family=\"table-cell\" style:data-style-name=\"N1\"/>";
        static string Number(string value, string text) => $"<table:table-cell table:style-name=\"c1\" office:value-type=\"float\" office:value=\"{value}\">{P(text)}</table:table-cell>";
        var file = File("<table:table table:name=\"T\"><table:table-column table:number-columns-repeated=\"4\"/><table:table-row>" + Number("1234.5", "1.234,50 €") + Number("5", "5,00 €") + Number("6", "6,00 €")
            + "<table:table-cell office:value-type=\"percentage\" office:value=\"0.07\">" + P("7 %") + "</table:table-cell></table:table-row></table:table>", automatic: Styles);
        var document = WordDocument.Open(file);
        Set(document, "1.234,50 €", "2.000,75 €");
        Set(document, "5,00 €", "keine");
        Set(document, "7 %", "19 %");
        var saved = Flat(document);
        Is("ODF: a number goes with its text", "2.000,75 €(2000.75) | keine | 6,00 €(6) | 19 %(0.19)", CellsOf(saved));
        Is("ODF: and is one no more where the text is none", true, Content(saved).Contains("table:style-name=\"c1\" office:value-type=\"string\"><text:p text:style-name=\"Standard\">keine"));
        Is("ODF: looks stay", 3, Regex.Matches(Content(saved), "table:style-name=\"c1\"").Count);
    }

    /// <summary>Styles that give way to others where a paragraph stands in a table, a heading of a level, a list and so on.</summary>
    void Conditions()
    {
        string[] places = ["table-header()", "table()", "text-box()", "section()", "footnote()", "outline-level()=2", "list-level()=1", "list-level()=2", "header()"];
        var styles = "<style:style style:name=\"Cond\" style:family=\"paragraph\" style:parent-style-name=\"Standard\"><style:text-properties fo:font-size=\"30pt\"/>"
            + string.Concat(places.Select((c, i) => $"<style:map style:condition=\"{c}\" style:apply-style-name=\"C{i}\"/>")) + "</style:style>"
            + string.Concat(places.Select((_, i) => $"<style:style style:name=\"C{i}\" style:family=\"paragraph\" style:parent-style-name=\"Standard\"><style:text-properties fo:font-size=\"{10 + i}pt\"/></style:style>"));
        string C(string text) => P(text, "Cond");
        var body = C("plain") + "<text:h text:style-name=\"Cond\" text:outline-level=\"1\">one</text:h><text:h text:style-name=\"Cond\" text:outline-level=\"2\">two</text:h>"
            + "<text:list><text:list-item>" + C("item") + "<text:list><text:list-item>" + C("inner") + "</text:list-item></text:list></text:list-item></text:list>"
            + "<text:section text:name=\"S\">" + C("section") + "</text:section>" + P("own", "P1")
            + "<table:table table:name=\"T\"><table:table-column/><table:table-header-rows><table:table-row><table:table-cell>" + C("head") + "</table:table-cell></table:table-row></table:table-header-rows>"
            + "<table:table-row><table:table-cell>" + C("cell") + "<text:section text:name=\"S2\">" + C("section in cell") + "</text:section><text:list><text:list-item>" + P("own in cell", "P1") + "</text:list-item></text:list></table:table-cell></table:table-row></table:table>" + P("end");
        var document = WordDocument.Open(File(body, styles, "<style:style style:name=\"P1\" style:family=\"paragraph\" style:parent-style-name=\"Cond\"><style:text-properties fo:font-weight=\"bold\"/></style:style>"));
        var sizes = Drawn(document).OfType<FreeSlate.Rendering.TextItem>().Where(t => t.Text.Trim().Length > 0 && char.IsLetter(t.Text.Trim()[0]))
            .GroupBy(t => Math.Round(t.Y)).OrderBy(g => g.Key).Select(g => string.Concat(g.OrderBy(t => t.X).Select(t => t.Text)) + " " + Math.Round(g.First().Size, 1).ToString(CultureInfo.InvariantCulture)).ToList();
        Is("ODF: styles by place", "plain 30 | one 30 | two 15 | item 16 | inner 17 | section 13 | own 30 | head 10 | cell 11 | section in cell 13 | own in cell 11 | end 12", string.Join(" | ", sizes));
        Set(document, "cell", "another cell");
        Is("ODF: conditions stay in the file", places.Length, Regex.Matches(Content(Flat(document)), "<style:map ").Count);
    }

    /// <summary>Texts that depend on a condition.</summary>
    void ConditionalTexts()
    {
        static string Text(string condition, string then, string otherwise, string shows) =>
            $"<text:conditional-text text:condition=\"ooow:{condition}\" text:string-value-if-true=\"{then}\" text:string-value-if-false=\"{otherwise}\">{shows}</text:conditional-text>";
        var file = File("<text:user-field-decls><text:user-field-decl office:value-type=\"string\" office:string-value=\"2\" text:name=\"State\"/></text:user-field-decls>"
            + P(Text("[db.people.sex] == &quot;m&quot;", "Herrn", "Frau", "Herrn") + " " + Text("State EQ 2", "ready", "draft", "ready") + " " + Text("[db.people.age] G 17", "grown", "young", "young")
            + " " + Text("x == 2", "yes", "no", "no") + " " + Text("x + 1", "a", "b", "a") + " end"));
        var document = WordDocument.Open(file);
        Is("ODF: conditions as Word's", "IF  = \"m\" \"Herrn\" \"Frau\" -> Herrn | MERGEFIELD \"sex\" -> m | IF  = 2 \"ready\" \"draft\" -> ready | DOCVARIABLE \"State\" -> 2 | IF  > 17 \"grown\" \"young\" -> young | MERGEFIELD \"age\" -> 17"
            + " | IF 3 = 2 \"yes\" \"no\" -> no", Said(Fields(document)));
        Is("ODF: the pages say what the file does", "Herrnreadyyoungno a end", string.Concat(Drawn(document).OfType<FreeSlate.Rendering.TextItem>().OrderBy(t => t.X).Select(t => t.Text)));
        Set(document, document.Text(document.Beginning!.Value), document.Text(document.Beginning!.Value) + "!");
        document.Undo();
        document.Insert(document.Beginning!.Value, document.Text(document.Beginning!.Value).Length, "!");
        Is("ODF: conditions stay in the file", 5, Regex.Matches(Content(Flat(document)), "<text:conditional-text ").Count);
        using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
        Is("ODF: and in one written anew", 4, Regex.Matches(Content(word.ToArray(WordFormat.OpenDocument)), "<text:conditional-text ").Count);
    }

    /// <summary>Parts of a text that come from other files are the results of fields that name them.</summary>
    void LinkedParts()
    {
        var file = File("<text:section text:name=\"A\" text:protected=\"true\"><text:section-source xlink:href=\"../part%20one.odt\" text:filter-name=\"writer8\"/>" + P("first") + P("second") + "</text:section>" + P("between")
            + "<text:section text:name=\"B\"><text:section-source xlink:href=\"file:///C:/texts/two.odt\" text:section-name=\"Some part\"/>" + P("third") + "</text:section>"
            + "<text:section text:name=\"C\"><text:section-source text:section-name=\"A\"/>" + P("own") + "</text:section>" + P("end"));
        using var document = WordDocument.Open(file);
        Is("ODF: parts from other files", "INCLUDETEXT \"part one.odt\" -> firstsecond | INCLUDETEXT \"C:\\\\texts\\\\two.odt\" \"Some part\" -> third", Said(Fields(document)));
        Set(document, "second", "second word");
        Is("ODF: the links stay in the file", 3, Regex.Matches(Content(Flat(document)), "<text:section-source ").Count);
        using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
        var saved = Content(word.ToArray(WordFormat.OpenDocument));
        Is("ODF: and are in a new one", "../part%20one.odt|file:///C:/texts/two.odt", string.Join('|', Regex.Matches(saved, "<text:section-source [^>]*xlink:href=\"([^\"]*)\"").Select(m => m.Groups[1].Value)));
        Is("ODF: with all they hold", true, Regex.IsMatch(saved, "<text:section [^>]*><text:section-source [^>]*/><text:p [^>]*>first</text:p><text:p [^>]*>second word</text:p></text:section><text:p [^>]*>between</text:p><text:section "));
    }

    /// <summary>The marks of a bibliography become Word's citations, their data its sources.</summary>
    void Marks()
    {
        static string Mark(string name, string shown, string data) => $"<text:bibliography-mark text:identifier=\"{name}\" {data}>{shown}</text:bibliography-mark>";
        const string Book = "text:bibliography-type=\"book\" text:author=\"Smith, John A.; Miller, Ann\" text:title=\"A title\" text:year=\"2001\" text:custom2=\"kept\"",
            Thesis = "text:bibliography-type=\"phdthesis\" text:author=\"J. Doe\" text:title=\"On all\" text:year=\"1999\" text:school=\"A school\"";
        var file = File(P("One " + Mark("Smi 01", "[Smi 01]", Book) + ", two " + Mark("ref", "[ref]", Thesis) + ", three " + Mark("Ref", "[Ref]", "text:bibliography-type=\"www\" text:title=\"A page\" text:url=\"http://example.com/\"") + ", again "
            + Mark("Smi 01", "[Smi 01]", Book) + ".") + P("end"));
        var document = WordDocument.Open(file);
        Is("ODF: marks are citations", "CITATION \"Smi 01\" -> [Smi 01] | CITATION ref -> [ref] | CITATION \"Ref 2\" -> [Ref] | CITATION \"Smi 01\" -> [Smi 01]", Said(Fields(document)));
        Is("ODF: with their sources", "Smi 01 (Book): Smith/John/A., Miller/Ann/; Title=A title, Year=2001, Custom2=kept | ref (Report): J. Doe; Title=On all, Year=1999, Institution=A school, BibliographyType=phdthesis"
            + " | Ref 2 (InternetSite): ; Title=A page, URL=http://example.com/", Said(document.Sources));
        Set(document, "end", "the end");
        Is("ODF: marks stay in the file", string.Concat(Regex.Matches(Content(file), "<text:bibliography-mark .*?</text:bibliography-mark>").Select(m => m.Value)),
            string.Concat(Regex.Matches(Content(Flat(document)), "<text:bibliography-mark .*?</text:bibliography-mark>").Select(m => m.Value)));
        using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
        var saved = Content(word.ToArray(WordFormat.OpenDocument));
        Is("ODF: and are the same in a new one", 2, Regex.Matches(saved, Regex.Escape("text:identifier=\"Smi 01\" " + "text:bibliography-type=\"book\" text:author=\"Smith, John A.; Miller, Ann\" text:title=\"A title\" text:year=\"2001\" text:custom2=\"kept\"")).Count);
        Is("ODF: a thesis too", true, saved.Contains("text:identifier=\"ref\" text:bibliography-type=\"phdthesis\" text:author=\"J. Doe\" text:title=\"On all\" text:year=\"1999\" text:school=\"A school\""));
        Is("ODF: formatted as Word does", true, document.RefreshCitations());
        Is("ODF: with names and years", "CITATION \"Smi 01\" -> (Smith & Miller, 2001) | CITATION ref -> (J. Doe, 1999) | CITATION \"Ref 2\" -> (A page, n.d.) | CITATION \"Smi 01\" -> (Smith & Miller, 2001)", Said(Fields(document)));
        // LibreOffice shows the title of a mark that begins as a citation of Word's does, and nothing round it.
        Is("ODF: which other programs show", 4, Regex.Matches(Content(Flat(document)), "text:identifier=\"[^\"]*CITATION [^>]*text:title=\"\\([^>]*\\)\"").Count);
    }

    static string Said(FreeSlate.Docx.Citations.SourceList? list) => string.Join(" | ", list?.Sources.Select(s => $"{s.Tag} ({s.Type}): "
        + (s.Role("Author") is { } authors ? authors.Corporate ?? string.Join(", ", authors.People.Select(p => p.Last + "/" + p.First + "/" + p.Middle)) : "") + "; " + string.Join(", ", s.Fields.Select(f => f.Key + "=" + f.Value))) ?? []);

    /// <summary>Word's citations in OpenDocument: shown alike, with all their sources, and the same again in Word.</summary>
    void Citations()
    {
        FreeSlate.Docx.Citations.Source[] sources =
        [
            new("Smi01", "Book", new Dictionary<string, FreeSlate.Docx.Citations.Contributors> { ["Author"] = new([new("Smith", "John", "A.")]) }, [new("Title", "A title"), new("Year", "2001"), new("City", "London")]),
            new("Jon03", "JournalArticle", new Dictionary<string, FreeSlate.Docx.Citations.Contributors> { ["Author"] = new([new("Jones", "Mary")]) }, [new("Title", "On things"), new("JournalName", "Things"), new("Year", "2003")]),
            new("W3C", "InternetSite", new Dictionary<string, FreeSlate.Docx.Citations.Contributors> { ["Author"] = new([], "W3C") }, [new("Title", "Names"), new("Year", "2006"), new("YearAccessed", "2020")]),
            new("None", "Film", new Dictionary<string, FreeSlate.Docx.Citations.Contributors>(), [new("Title", "Nobody cites this")]),
        ];
        foreach (var (style, shown, marks) in new[]
        {
            ("APA", "(Smith, 2001) (Jones, 2003) (Smith, 2001, p. 12) (Smith, 2001; W3C, 2006)", "Smith, 2001|Jones, 2003| CITATION Smi01 \\p 12 \\l 1033 | CITATION Smi01 \\l 1033 \\m W3C "),
            ("IEEE", "[1] [2] [1, p. 12] [1, 3]", "1|2| CITATION Smi01 \\p 12 \\l 1033 | CITATION Smi01 \\l 1033 \\m W3C "),
        })
        {
            var document = WordDocument.Open(File(P("a") + P("b") + P("c") + P("d") + P("end")));
            using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
            Field(word, "a", " CITATION Smi01 \\l 1033 ", "?");
            Field(word, "b", " CITATION Jon03 \\l 1033 ", "?");
            Field(word, "c", " CITATION Smi01 \\p 12 \\l 1033 ", "?");
            Field(word, "d", " CITATION Smi01 \\l 1033 \\m W3C ", "?");
            word.SetSources(new([.. sources], style == "APA" ? "\\APASixthEditionOfficeOnline.xsl" : "\\IEEE2006OfficeOnline.xsl", style));
            word.RefreshCitations();
            Is(style + ": citations", shown, string.Join(' ', Fields(word).Select(f => f.Shown)));
            var saved = word.ToArray(WordFormat.OpenDocument);
            var content = Content(saved);
            Is(style + ": short names of the marks", marks, string.Join('|', Regex.Matches(content, "<text:bibliography-mark text:identifier=\"([^\"]*)\"").Select(m => m.Groups[1].Value)));
            Is(style + ": what they show", shown, string.Join(' ', Regex.Matches(content, "<text:bibliography-mark [^>]*>([^<]*)<").Select(m => m.Groups[1].Value)));
            using var again = WordDocument.Open(saved);
            Is(style + ": the same fields again", Said(Fields(word)), Said(Fields(again)));
            Is(style + ": the same sources again", Said(word.Sources), Said(again.Sources));
            Is(style + ": and their style", word.Sources!.SelectedStyle, again.Sources?.SelectedStyle);
            Set(again, "end", "the end");
            var changed = again.ToArray(WordFormat.OpenDocument);
            static string Marks(byte[] file) => string.Concat(Regex.Matches(Content(file), "<text:bibliography-mark .*?</text:bibliography-mark>").Select(m => Regex.Replace(m.Value, "p[0-9]+:|xmlns:p[0-9]+=", "own:")));
            Is(style + ": and in a file saved again", Marks(saved), Marks(changed));
            again.SetSources(new([.. sources[..3], new("New", "Book", new Dictionary<string, FreeSlate.Docx.Citations.Contributors>(), [new("Title", "One that came later")])], word.Sources.SelectedStyle, style));
            using var later = WordDocument.Open(again.ToArray(WordFormat.OpenDocument));
            Is(style + ": other sources in a file saved again", Said(again.Sources), Said(later.Sources));
        }
    }

    /// <summary>What the lines of each page say, from its top to its bottom.</summary>
    List<List<string>> Lines(WordDocument document, string ending)
    {
        var path = Path.Combine(at, "lines" + ending);
        document.Save(path);
        static IEnumerable<FreeSlate.Rendering.TextItem> All(IEnumerable<FreeSlate.Rendering.SceneItem> items) =>
            items.SelectMany(i => i is FreeSlate.Rendering.IHoldsItems holder ? All(holder.Items) : i is FreeSlate.Rendering.TextItem text ? [text] : []);
        return [.. DocxConverter.ToScenes(path).Select(s => All(s.Items).GroupBy(t => Math.Round(t.Y)).OrderBy(g => g.Key).Select(g => string.Concat(g.OrderBy(t => t.X).Select(t => t.Text)).Trim()).Where(l => l.Length > 0).ToList())];
    }

    /// <summary>Footnotes that go on over several pages, with the words below and above them there.</summary>
    void Notices()
    {
        const string pages = "<style:page-layout style:name=\"pm\"><style:page-layout-properties fo:page-width=\"14cm\" fo:page-height=\"12cm\" fo:margin-top=\"2cm\" fo:margin-bottom=\"2cm\" fo:margin-left=\"2cm\" fo:margin-right=\"2cm\"/></style:page-layout>";
        const string master = "<style:master-page style:name=\"Standard\" style:page-layout-name=\"pm\"/>";
        static string Configuration(string words) => "<text:notes-configuration text:note-class=\"footnote\" style:num-format=\"1\" text:start-value=\"0\">" + words + "</text:notes-configuration>";
        var note = "<text:note text:id=\"ftn1\" text:note-class=\"footnote\"><text:note-citation>1</text:note-citation><text:note-body>" + P(string.Join(' ', Enumerable.Range(1, 500).Select(i => "n" + i))) + "</text:note-body></text:note>";
        var body = P("Begin" + note) + string.Concat(Enumerable.Range(1, 5).Select(i => P("Line " + i)));
        // The words above the rest of a note and those below it, and whether text stands on the page.
        static string Told(List<List<string>> lines) => string.Join(" | ", lines.Select(l =>
        {
            var said = l.FindIndex(s => s.StartsWith("from", StringComparison.Ordinal));
            var words = l.FindIndex(s => Regex.IsMatch(s, "\\bn[0-9]+\\b"));
            return (l.Any(s => s.StartsWith("Line", StringComparison.Ordinal) || s.StartsWith("Begin", StringComparison.Ordinal)) ? "text " : "") + (said >= 0 && said == words - 1 ? l[said] + " " : said >= 0 ? "elsewhere " : "")
                + (words >= 0 ? "note" : "") + (l[^1].StartsWith("on ", StringComparison.Ordinal) ? " " + l[^1] : "");
        }));
        foreach (var (what, words, wanted) in new[]
        {
            ("LibreOffice's words", "<text:footnote-continuation-notice-forward>on </text:footnote-continuation-notice-forward><text:footnote-continuation-notice-backward>from </text:footnote-continuation-notice-backward>",
                "text note on 2 | from 1 note on 3 | from 2 note on 4 | text from 3 note"),
            ("the standard's words", "<text:note-continuation-notice-forward>on and on</text:note-continuation-notice-forward>", "text note on and on | note on and on | note on and on | text note"),
            ("no words", "", "text note | note | note | text note"),
        })
        {
            using var document = WordDocument.Open(File(body, Configuration(words), pages, master));
            Is("Notes that go on, " + what, wanted, Told(Lines(document, ".fodt")));
            using (var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml)))
            {
                Is("Notes that go on, " + what + ", as a Word document", wanted, Told(Lines(word, ".docx")));
                using var anew = WordDocument.Open(word.ToArray(WordFormat.OpenDocument));
                Is("Notes that go on, " + what + ", written anew", wanted, Told(Lines(anew, ".odt")));
            }
            Set(document, "Line 5", "The last line");
            var saved = Encoding.UTF8.GetString(Flat(document));
            Is("Notes that go on, " + what + ", in the file saved again", words, Regex.Match(saved, "(?<=<text:notes-configuration [^>]*note-class=\"footnote\"[^>]*>).*?(?=</text:notes-configuration>)").Value);
        }
    }

    /// <summary>Each page's lines with the numbers before or after them.</summary>
    string Numbered(WordDocument document, string ending)
    {
        var path = Path.Combine(at, "numbered" + ending);
        document.Save(path);
        static IEnumerable<FreeSlate.Rendering.SceneItem> All(IEnumerable<FreeSlate.Rendering.SceneItem> items) =>
            items.SelectMany(i => i is FreeSlate.Rendering.IHoldsItems holder ? All(holder.Items) : [i]);
        return string.Join(" | ", DocxConverter.ToScenes(path).Select(s => All(s.Items).ToList()).Select(items => string.Join(' ', items.OfType<FreeSlate.Rendering.TextItem>().Select(t => (t.Text, t.X, t.Y))
            .Concat(items.OfType<FreeSlate.Rendering.LabelItem>().Select(l => ("[" + l.Text + "]", l.X, l.Y))).GroupBy(t => Math.Round(t.Y / 10)).OrderBy(g => g.Key).Select(g => string.Concat(g.OrderBy(t => t.X).Select(t => t.Item1.Trim()))))));
    }

    /// <summary>Numbers of lines as OpenDocument has them.</summary>
    void NumberedLines()
    {
        const string pages = "<style:page-layout style:name=\"pm\"><style:page-layout-properties fo:page-width=\"14cm\" fo:page-height=\"8cm\" fo:margin-top=\"2cm\" fo:margin-bottom=\"2cm\" fo:margin-left=\"3cm\" fo:margin-right=\"3cm\"/></style:page-layout>"
            + "<style:style style:name=\"Off\" style:family=\"paragraph\"><style:paragraph-properties text:number-lines=\"false\"/></style:style>"
            + "<style:style style:name=\"From\" style:family=\"paragraph\"><style:paragraph-properties text:number-lines=\"true\" text:line-number=\"30\"/></style:style>";
        const string master = "<style:master-page style:name=\"Standard\" style:page-layout-name=\"pm\"/>";
        var body = P("a") + P("b") + P("") + P("c") + P("d", "Off") + P("e") + P("f") + P("g") + P("h") + P("i") + P("j") + P("k") + P("l", "From") + P("m");
        foreach (var (what, said, wanted) in new[]
        {
            ("as Word has them", "text:increment=\"1\" style:num-format=\"1\" text:number-position=\"left\"", "[1]a [2]b [3] [4]c d [5]e [6]f [7]g | [8]h [9]i [10]j [11]k [30]l [31]m"),
            ("on the right", "text:increment=\"2\" style:num-format=\"i\" text:number-position=\"right\"", "a b[ii] c[iv] d e f[vi] g | h[viii] i j[x] k l[xxx] m"),
            ("outside", "text:increment=\"1\" style:num-format=\"A\" text:number-position=\"outer\"", "a[A] b[B] [C] c[D] d e[E] f[F] g[G] | [H]h [I]i [J]j [K]k [AD]l [AE]m"),
            ("inside, in LibreOffice's word", "text:increment=\"1\" style:num-format=\"a\" style:num-letter-sync=\"true\" text:number-position=\"inside\"", "[a]a [b]b [c] [d]c d [e]e [f]f [g]g | h[h] i[i] j[j] k[k] l[dd] m[ee]"),
            ("without empty lines, anew on each page", "text:increment=\"1\" style:num-format=\"1\" text:number-position=\"left\" text:count-empty-lines=\"false\" text:restart-on-page=\"true\"", "[1]a [2]b [3]c d [4]e [5]f [6]g | [1]h [2]i [3]j [4]k [30]l [31]m"),
            ("with signs between", "text:increment=\"3\" style:num-format=\"1\" text:number-position=\"left\"><text:linenumbering-separator text:increment=\"2\">*</text:linenumbering-separator><!--", "a [*]b [3] [*]c d e [6]f g | [*]h [9]i [*]j k [30]l m"),
        })
        {
            var configuration = $"<text:linenumbering-configuration text:number-lines=\"true\" text:offset=\"0.5cm\" {said}" + (said.EndsWith("<!--", StringComparison.Ordinal) ? "--></text:linenumbering-configuration>" : "/>");
            using var document = WordDocument.Open(File(body, configuration, pages, master));
            Is("Numbers of lines, " + what, wanted, Numbered(document, ".fodt"));
            using (var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml)))
            {
                Is("Numbers of lines, " + what + ", as a Word document", wanted, Numbered(word, ".docx"));
                using var anew = WordDocument.Open(word.ToArray(WordFormat.OpenDocument));
                Is("Numbers of lines, " + what + ", written anew", wanted, Numbered(anew, ".odt"));
            }
            Set(document, "m", "n");
            Is("Numbers of lines, " + what + ", in the file saved again", wanted.Replace('m', 'n'), Numbered(document, ".odt"));
        }
    }

    /// <summary>Columns that are filled one after the other, and what stands below them.</summary>
    void Columns()
    {
        const string master = "<style:master-page style:name=\"Standard\" style:page-layout-name=\"pm\"/>";
        static string Automatic(string balanced, string columns) => "<style:page-layout style:name=\"pm\"><style:page-layout-properties fo:page-width=\"14cm\" fo:page-height=\"8cm\" fo:margin-top=\"2cm\" fo:margin-bottom=\"2cm\" fo:margin-left=\"2cm\" fo:margin-right=\"2cm\"/></style:page-layout>"
            + $"<style:style style:name=\"Sec\" style:family=\"section\"><style:section-properties text:dont-balance-text-columns=\"{balanced}\">{columns}</style:section-properties></style:style>";
        const string two = "<style:columns fo:column-count=\"2\" fo:column-gap=\"1cm\"><style:column style:rel-width=\"1*\"/><style:column style:rel-width=\"3*\"/></style:columns>";
        const string uneven = "<style:columns fo:column-count=\"2\"><style:column style:rel-width=\"1*\"/><style:column style:rel-width=\"3*\"/></style:columns>";
        static string Body(int count) => P("above") + "<text:section text:style-name=\"Sec\" text:name=\"S\">" + string.Concat(Enumerable.Range(1, count).Select(i => P("w" + i))) + "</text:section>" + P("below");
        foreach (var (what, automatic, count, wanted) in new[]
        {
            ("of one height", Automatic("false", two), 6, "above w1w4 w2w5 w3w6 below"),
            ("filled one after the other", Automatic("true", two), 5, "above w1 w2 w3 w4 w5 below"),
            ("filled up to the page's end", Automatic("true", two), 9, "above w1w8 w2w9 w3 w4 w5 w6 w7 | below"),
        })
        {
            using var document = WordDocument.Open(File(Body(count), "", automatic, master));
            Is("Columns " + what, wanted, Numbered(document, ".fodt"));
            using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
            using var anew = WordDocument.Open(word.ToArray(WordFormat.OpenDocument));
            Is("Columns " + what + ", written anew", wanted, Numbered(anew, ".odt"));
        }
        // Where the second column begins: LibreOffice goes by the gap where the columns say nothing of indents, else by their shares.
        foreach (var (what, columns, wanted) in new[] { ("with a gap", two, 57 + (283.5 + 28.35) / 2), ("without one", uneven, 56.7 + 283.5 / 4) })
        {
            using var document = WordDocument.Open(File(Body(6), "", Automatic("false", columns), master));
            Is("The second column " + what, true, Math.Abs(Drawn(document).OfType<FreeSlate.Rendering.TextItem>().First(t => t.Text.StartsWith("w4", StringComparison.Ordinal)).X - wanted) < 0.7);
        }
    }

    /// <summary>A text of pages that hold nothing but frames.</summary>
    void Sheets()
    {
        static string Layout(string name, string width) => $"<style:page-layout style:name=\"{name}\"><style:page-layout-properties fo:page-width=\"{width}\" fo:page-height=\"12cm\" fo:margin-top=\"2cm\" fo:margin-bottom=\"2cm\" fo:margin-left=\"2cm\" fo:margin-right=\"2cm\"/></style:page-layout>";
        const string master = "<style:master-page style:name=\"Standard\" style:page-layout-name=\"pm\"/><style:master-page style:name=\"Wide\" style:page-layout-name=\"pw\"/>";
        const string look = "<style:style style:name=\"Fr\" style:family=\"graphic\"><style:graphic-properties style:vertical-pos=\"from-top\" style:vertical-rel=\"page\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"page\" fo:padding=\"0cm\" fo:border=\"none\"/></style:style>";
        static string Frame(int page, string at, string text) => $"<draw:frame draw:style-name=\"Fr\" draw:name=\"F{text}\" text:anchor-type=\"page\" text:anchor-page-number=\"{page}\" svg:x=\"3cm\" svg:y=\"{at}\" svg:width=\"6cm\"><draw:text-box fo:min-height=\"1cm\">{P(text)}</draw:text-box></draw:frame>";
        using var document = WordDocument.Open(File("<text:page-sequence><text:page text:master-page-name=\"Standard\"/><text:page text:master-page-name=\"Wide\"/><text:page text:master-page-name=\"Wide\"/><text:page text:master-page-name=\"Standard\"/></text:page-sequence>"
            + Frame(2, "3cm", "second") + Frame(1, "6cm", "first") + Frame(4, "3cm", "last") + Frame(2, "7cm", "again"), "", Layout("pm", "14cm") + Layout("pw", "20cm") + look, master));
        string Told(WordDocument said, string ending) => string.Join(" | ", Lines(said, ending).Select(l => string.Join(' ', l))) + " " + string.Join(' ', DocxConverter.ToScenes(Path.Combine(at, "lines" + ending)).Select(s => Math.Round(s.Width / 72 * 2.54)));
        const string wanted = "first | second again |  | last 14 20 20 14";
        Is("Pages of frames alone", wanted, Told(document, ".fodt"));
        using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
        Is("Pages of frames alone, as a Word document", wanted, Told(word, ".docx"));
        using var anew = WordDocument.Open(word.ToArray(WordFormat.OpenDocument));
        Is("Pages of frames alone, written anew", wanted, Told(anew, ".odt"));
        Is("Pages of frames alone, in the file saved unchanged", true, Encoding.UTF8.GetString(Flat(document)).Contains("<text:page-sequence>", StringComparison.Ordinal));
    }

    /// <summary>White space: a run of it is one blank, none stands at a paragraph's start, one does behind a line break.</summary>
    void Blanks()
    {
        using var document = WordDocument.Open(File(P("  a \n  b") + P("one<text:line-break/> two") + P("one<text:line-break/><text:s/>three") + P("one<text:tab/> four")));
        static string Said(WordDocument document)
        {
            var texts = new List<string>();
            for (var at = document.Beginning; at is { } paragraph; at = document.Next(paragraph))
                texts.Add(document.Text(paragraph).Replace('\t', '>').Replace('\v', '/').Replace('\n', '/'));
            return string.Join('|', texts);
        }
        const string wanted = "a b|one/ two|one/ three|one> four";
        Is("Blanks", wanted, Said(document));
        var second = document.Next(document.Beginning!.Value)!.Value;
        document.Format(second, 0, document.Text(second).Length, new TextFormatting { Color = "FF0000" });
        foreach (var (what, bytes) in new[] { ("saved again", document.ToArray(WordFormat.OpenDocument)), ("as a Word document", document.ToArray(WordFormat.OpenXml)) })
        {
            using var again = WordDocument.Open(bytes);
            Is("Blanks, " + what, wanted, Said(again));
        }
    }

    /// <summary>A change of which nobody knows when it was made: OpenDocument wants a day, for which LibreOffice says the first one of 1970; Word's markup says none.</summary>
    void Undated()
    {
        string[] dates = ["<dc:date>2026-03-04T05:06:07</dc:date>", "<dc:date>1970-01-01T00:00:00</dc:date>", ""];
        var body = "<text:tracked-changes>" + string.Concat(dates.Select((date, i) => $"<text:changed-region xml:id=\"c{i}\" text:id=\"c{i}\"><text:insertion><office:change-info><dc:creator>Somebody</dc:creator>{date}</office:change-info></text:insertion></text:changed-region>"))
            + "</text:tracked-changes>" + P(string.Concat(dates.Select((_, i) => $"a<text:change-start text:change-id=\"c{i}\"/>b<text:change-end text:change-id=\"c{i}\"/>")));
        static string Entry(byte[] file, string name, string pattern)
        {
            using var package = new ZipArchive(new MemoryStream(file));
            using var reader = new StreamReader(package.GetEntry(name)!.Open());
            return string.Join('|', System.Text.RegularExpressions.Regex.Matches(reader.ReadToEnd(), pattern).Select(m => m.Groups[1].Value));
        }
        using var document = WordDocument.Open(Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(File(body)).Replace("office:version", "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" office:version", StringComparison.Ordinal)));
        var word = document.ToArray(WordFormat.OpenXml);
        Is("Changes with and without a day", "2026-03-04T05:06:07||", Entry(word, "word/document.xml", "<w:ins [^>]*?(?:w:date=\"([^\"Z]*)Z?\"[^>]*)?>"));
        using var again = WordDocument.Open(word);
        Is("Changes with and without a day, in OpenDocument", "2026-03-04T05:06:07|1970-01-01T00:00:00|1970-01-01T00:00:00", Entry(again.ToArray(WordFormat.OpenDocument), "content.xml", "<dc:date>([^<]*)</dc:date>"));
    }

    /// <summary>Letters that count on after z.</summary>
    void Letters()
    {
        static string Style(string synchronous) => $"<text:list-style style:name=\"L\"><text:list-level-style-number text:level=\"1\" style:num-suffix=\".\" style:num-format=\"a\"{synchronous}><style:list-level-properties text:list-level-position-and-space-mode=\"label-alignment\">"
            + "<style:list-level-label-alignment text:label-followed-by=\"space\"/></style:list-level-properties></text:list-level-style-number></text:list-style>";
        var body = "<text:list text:style-name=\"L\">" + string.Concat(Enumerable.Range(1, 54).Select(i => "<text:list-item>" + P("x") + "</text:list-item>")) + "</text:list>";
        string Told(WordDocument document, string ending)
        {
            var lines = Lines(document, ending).SelectMany(p => p).ToList();
            return $"{lines[0]} {lines[25]} {lines[26]} {lines[27]} {lines[52]}";
        }
        foreach (var (what, synchronous, wanted) in new[] { ("as in a sheet's columns", "", "a. x z. x aa. x ab. x ba. x"), ("all alike", " style:num-letter-sync=\"true\"", "a. x z. x aa. x bb. x aaa. x") })
        {
            using var document = WordDocument.Open(File(body, "", Style(synchronous)));
            Is("Letters " + what, wanted, Told(document, ".fodt"));
            using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
            Is("Letters " + what + ", as a Word document", wanted, Told(word, ".docx"));
            using var anew = WordDocument.Open(word.ToArray(WordFormat.OpenDocument));
            Is("Letters " + what + ", written anew", wanted, Told(anew, ".odt"));
        }
    }

    /// <summary>Fields in the codes of others, which pages work out for themselves.</summary>
    void FieldsWithin()
    {
        using var document = WordDocument.Open(File(string.Concat("abcdefg".Select(c => P(c.ToString())))));
        using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
        foreach (var (at, code) in new[]
        {
            ("a", " = { PAGE } + 1 "), ("b", " IF { PAGE } < { NUMPAGES } \"more\" \"the end\" "), ("c", " QUOTE \"p{ PAGE }\" "), ("d", " = { PAGE } - 1 "), ("e", " = { PAGE } + 12 "),
            ("f", " IF { = MOD({ PAGE };2) } = 0 \"even\" \"odd\" "), ("g", " = 1 + 1 "),
        })
            Field(word, at, code, "?");
        const string shown = "2|the end|p1|0|13|odd|?";
        Is("Fields within fields", shown, string.Join('|', Lines(word, ".docx")[0]));
        var saved = word.ToArray(WordFormat.OpenDocument);
        Is("Fields within fields, in the words OpenDocument has", "next|previous|current 12", string.Join('|', Regex.Matches(Content(saved), "<text:page-number text:select-page=\"([a-z]+)\"(?: text:page-adjust=\"([-0-9]+)\")?").Select(m => (m.Groups[1].Value + " " + m.Groups[2].Value).Trim())));
        using var again = WordDocument.Open(saved);
        Is("Fields within fields, read again", shown, string.Join('|', Lines(again, ".docx")[0]));
        static string Codes(WordDocument document) => string.Join('|', Fields(document).Select(f => Regex.Replace(f.Code, " +", " ")));
        Is("Fields within fields, their codes", Codes(word), Codes(again));
    }

    /// <summary>Sets a paragraph that says one thing to say another.</summary>
    static void Set(WordDocument document, string said, string now)
    {
        for (var at = document.Beginning; at is { } paragraph; at = document.Next(paragraph))
        {
            if (document.Text(paragraph) != said)
                continue;
            document.Replace(paragraph, 0, said.Length, now);
            return;
        }
        throw new InvalidOperationException("no paragraph says " + said);
    }
}
