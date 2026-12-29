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
}
