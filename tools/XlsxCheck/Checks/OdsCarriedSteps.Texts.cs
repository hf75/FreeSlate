using System.Globalization;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

// The letters of cells: their white space, and what LibreOffice shows of those that lead somewhere.
public sealed partial class OdsCarriedSteps
{
    /// <summary>What LibreOffice shows of a cell (measured): the characters that stand directly in a link and nothing else of it, white space as it stands.</summary>
    static string Shown(XElement cell)
    {
        static string Of(XNode node, bool linked) => node switch
        {
            XText text => text.Value,
            XElement { Name.LocalName: "a" } link => string.Concat(link.Nodes().OfType<XText>().Select(t => t.Value)),
            XElement when linked => "",
            XElement { Name.LocalName: "s" } blanks => new string(' ', int.Parse(Said(blanks, "c") ?? "1", CultureInfo.InvariantCulture)),
            XElement { Name.LocalName: "tab" } => "\t",
            XElement { Name.LocalName: "line-break" } => "\n",
            XElement element => string.Concat(element.Nodes().Select(n => Of(n, false))),
            _ => "",
        };
        return string.Join("\n", cell.Elements().Where(e => e.Name.LocalName == "p").Select(p => Of(p, false)));
    }

    static string? Said(XElement element, string name) => Of(element, name);

    static XElement CellOf(byte[] file, int row) => Part(file, "content.xml").Descendants().Where(e => e.Name.LocalName == "table-row").ElementAt(row).Elements().First();

    static string Spelled(string text) => text.Replace('\t', '>').Replace('\n', '/').Replace(' ', '_');

    /// <summary>The letters of a cell that leads somewhere: both programs read all of them.</summary>
    void Leading()
    {
        const string Page = "https://example.org/";
        var texts = new[] { "word", "two words", "a   b", "  a", " a  b  c ", "a ", "a  ", " ", "   ", "a\tb", "a \t b", "one\ntwo", "one \n\n  two" };
        var looks = new (string Text, int Look)[][]
        {
            [("red", 1), ("green", 2)], [("red ", 1), ("  own ", 0), (" green", 2)], [("own", 0), (" red", 1)], [("a", 1), (" ", 2), (" b", 1)], [("a  ", 1), (" ", 2), ("  b", 1), ("\t", 2), (" c ", 1)],
            [("one\n", 1), ("two", 2), (" three", 2)],
        };
        using var book = Workbook.Create("S");
        var sheet = book.Sheets[0];
        List<RichTextRun> Pieces((string Text, int Look)[] pieces, CellFont own) =>
            [.. pieces.Select(p => new RichTextRun(p.Text, p.Look == 0 ? own : own with { Color = StyleColor.FromRgb(p.Look == 1 ? 0xFF0000u : 0x00AA00u), Bold = p.Look == 2 }))];
        static string Runs(Worksheet sheet, int row) => string.Join(' ', sheet.TextRuns(row, 0).Select(r => $"{Spelled(r.Text)}({((sheet.Workbook.Styles.Resolve(r.Font.Color ?? default) ?? 0) & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture)}{(r.Font.Bold ? " bold" : "")})"));
        for (var i = 0; i < texts.Length + looks.Length; i++)
        {
            sheet.SetHyperlink($"A{i + 1}", Page, "x");
            if (i < texts.Length)
                sheet.SetValue(i, 0, texts[i]);
            else
                sheet.SetTextRuns(i, 0, Pieces(looks[i - texts.Length], sheet.Style(i, 0).Font));
        }
        var file = Saved(book);
        using var again = Workbook.Open(file);
        for (var i = 0; i < texts.Length + looks.Length; i++)
        {
            var text = i < texts.Length ? texts[i] : string.Concat(looks[i - texts.Length].Select(l => l.Text));
            // A single blank at the end of a line cannot be seen, and would be two in Excel.
            var seen = string.Join('\n', text.Split('\n').Select(l => l.EndsWith(' ') && !l.EndsWith("  ", StringComparison.Ordinal) && l != " " ? l[..^1] : l));
            Is($"a link's letters in LibreOffice: {Spelled(text)}", Spelled(seen), Spelled(Shown(CellOf(file, i))));
            Is($"a link's letters read again: {Spelled(text)}", (Spelled(text), Page), (Spelled(again.Sheets[0].Text(i, 0)), again.Sheets[0].Hyperlinks.FirstOrDefault(h => h.Range.Row == i)?.Address));
            if (i >= texts.Length)
                Is($"a link's looks read again: {Spelled(text)}", Runs(sheet, i), Runs(again.Sheets[0], i));
        }
        Is("a word stands alone in its link", "p<a href=https://example.org/ type=simple>", Whole(CellOf(file, 0).Elements().First()));
        Is("every look has a link in its span", "span:a:red span:a:green", string.Join(' ', CellOf(file, texts.Length).Elements().First().Elements().Select(s => $"{s.Name.LocalName}:{s.Elements().Single().Name.LocalName}:{s.Value}")));
    }

    /// <summary>White space in cells: as it stands in LibreOffice's files, one blank and none at the ends in Excel's (both measured).</summary>
    void Blanks()
    {
        var given = new[] { "a ", " a", "a  b", "a\tb", "a\nb", "a <text:s text:c=\"2\"/>b", "a <text:s/>", "<text:span>a </text:span> b", " " };
        var rows = Row([.. given.Take(4).Select(g => Cell(g))]) + Row([.. given.Skip(4).Take(4).Select(g => Cell(g))]) + Row(Cell(given[8]));
        static string Read(byte[] file)
        {
            using var book = Workbook.Open(file);
            return string.Join(" | ", Enumerable.Range(0, 9).Select(i => Spelled(book.Sheets[0].Text(i / 4, i % 4))));
        }
        Is("white space in a file of LibreOffice", "a_ | _a | a__b | a>b | a/b | a___b | a__ | a__b | _", Read(Book(rows)));
        using (var returns = Workbook.Open(Book(Row(Cell("a&#13;b"), Cell("a&#13;&#10;b"), Cell("a&#13;")))))
            Is("carriage returns in a file of LibreOffice", "a/b a/b a/", string.Join(' ', Enumerable.Range(0, 3).Select(c => Spelled(returns.Sheets[0].Text(0, c)))));
        Is("white space in a file of Excel", "a | a | a_b | a_b | a_b | a___b | a__ | a_b | ", Read(Book(rows, generator: "MicrosoftOffice/16.0 MicrosoftExcel")));
        // Changed in place the other cells stay as they are, and what is written into one is read as it was meant.
        using var changed = Workbook.Open(Book(rows));
        changed.Sheets[0].SetValue(0, 3, " x  y ");
        changed.Sheets[0].SetHyperlink("B2", "https://example.org/");
        changed.Sheets[0].SetValue(1, 1, " to  the page ");
        var saved = Saved(changed);
        Is("white space changed in place", "a_ | _a | a__b | _x__y_ | a/b | _to__the_page_ | a__ | a__b | _", Read(saved));
        Is("a new link in place, in LibreOffice", "_to__the_page", Spelled(Shown(Part(saved, "content.xml").Descendants().Where(e => e.Name.LocalName == "table-row").ElementAt(1).Elements().ElementAt(1))));
    }

    /// <summary>Number formats with sections that show nothing, and those of numbers before a section for texts.</summary>
    void Unseen()
    {
        static string Numbers(string name, string text = "", string kind = "number-style") =>
            $"<number:{kind} style:name=\"{name}\">{text}<number:number number:decimal-places=\"0\" number:min-decimal-places=\"0\" number:min-integer-digits=\"1\"/></number:{kind}>";
        static string Empty(string name, string kind = "number-style") => $"<number:{kind} style:name=\"{name}\"><number:text/></number:{kind}>";
        static string Texts(string parts, params (string When, string Name)[] maps) => $"<number:text-style style:name=\"N\">{parts}{Maps(maps)}</number:text-style>";
        static string Maps((string When, string Name)[] maps) => string.Concat(maps.Select(m => $"<style:map style:condition=\"value(){m.When}\" style:apply-style-name=\"{m.Name}\"/>"));
        const string Content = "<number:text-content/>", Below = "&lt;0", Above = "&gt;0", Any = "&lt;=1.79769313486232E+308", Excel = "MicrosoftOffice/16.0 MicrosoftExcel", Libre = "LibreOffice/26.8";
        // How LibreOffice writes 0;-0;;@ and ;;; and "" and [<0]"";0 and 0;"t"@, and what it shows then of -2, 0, 2 and a text (measured); to Excel a number style of nothing is the general format.
        foreach (var (what, generator, styles, code, shown) in new[]
        {
            ("zeros hidden", Libre, Numbers("A") + Numbers("B", "<number:text>-</number:text>") + Empty("E") + Texts(Content, (Above, "A"), (Below, "B"), ("=0", "E")), "0;\"-\"0;;@", "-2, , 2, word"),
            ("zeros of nothing in Excel", Excel, Numbers("A") + Numbers("B", "<number:text>-</number:text>") + Empty("E") + Texts(Content, (Above, "A"), (Below, "B"), ("=0", "E")), "0;\"-\"0;General;@", "-2, 0, 2, word"),
            ("everything hidden", Libre, Empty("A") + Empty("B") + Empty("E") + Texts("<number:text/>", (Above, "A"), (Below, "B"), ("=0", "E")), ";;;", ", , , "),
            ("numbers hidden", Libre, Empty("N"), ";;", ", , , word"),
            ("numbers below zero hidden", Libre, Empty("E") + Numbers("N").Replace("</number:number-style>", Maps([(Below, "E")]) + "</number:number-style>", StringComparison.Ordinal), "[<0]\"\";0", ", 0, 2, word"),
            ("numbers and texts", Libre, Numbers("A") + Texts("<number:text>t</number:text>" + Content, (Any, "A")), "0;\"t\"@", "-2, 0, 2, tword"),
            ("two conditions for one style", Libre, Numbers("A") + Texts(Content, ("&gt;=0", "A"), (Below, "A")), "0;0;@", "2, 0, 2, word"),
        })
        {
            var look = styles + "<style:style style:name=\"c\" style:family=\"table-cell\" style:parent-style-name=\"Default\" style:data-style-name=\"N\"/>";
            using var book = Workbook.Open(Book(Row(Number(-2, "c"), Number(0, "c"), Number(2, "c"), Cell("word", "c")), look, generator: generator));
            Is("a format of LibreOffice: " + what, (code, shown), (book.Sheets[0].Style(0, 0).NumberFormatCode, string.Join(", ", Enumerable.Range(0, 4).Select(c => book.Sheets[0].Text(0, c)))));
        }
        // What the engine writes comes back; numbers before a section for texts have one condition, as Excel writes it: with a second LibreOffice shows no minus sign.
        foreach (var (code, conditions) in new[]
        {
            ("[<0]\"\";0%", "value()<0"), ("[Red]\"\";0.0", "value()>=0"), ("0.0;[Red]\"\"", "value()>=0"), ("0.0;[Red]\"\";[Blue]0", "value()>0 value()<0"), ("\"\"", ""), (";;;", "value()>0 value()<0 value()=0"),
            ("0.0\"!\";\"t\"@", "value()>=0"), ("0.0;[Red]\"-\"0.0;\"t\"@", "value()>=0 value()<0"),
        })
        {
            using var book = Workbook.Create("S");
            book.Sheets[0]["A1"] = -1.5;
            book.Sheets[0].Format("A1", new FormatChange { NumberFormat = code });
            var file = Saved(book);
            using var again = Workbook.Open(file);
            Is(code + " read again", (code, conditions), (again.Sheets[0].Style(0, 0).NumberFormatCode,
                string.Join(' ', Part(file, "styles.xml").Descendants().Concat(Part(file, "content.xml").Descendants()).Where(e => e.Name.LocalName == "map").Select(e => Of(e, "condition")))));
        }
    }
}
