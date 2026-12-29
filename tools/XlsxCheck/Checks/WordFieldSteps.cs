using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Docx;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>
/// What fields of Word's own files print: those that Word works out as it prints, in headers more than in the body, and fields within the
/// codes of others (measured with Word 365 under German regional settings on fields saved with results that are wrong on purpose). The
/// markup is made by hand.
/// </summary>
public sealed class WordFieldSteps : SmallSteps
{
    public override string Name => "wordfields";

    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    static readonly DateTime When = new(2026, 12, 29, 10, 20, 30);

    static string Text(string text) => $"<w:r><w:t xml:space=\"preserve\">{new XText(text)}</w:t></w:r>";

    /// <summary>A field saved with a result; those within its code stand in braces, each with what it had said after a bar.</summary>
    static string Field(string code, string saved = "saved", string form = "")
    {
        static string Code(string words) => words.Length == 0 ? "" : $"<w:r><w:instrText xml:space=\"preserve\">{new XText(words)}</w:instrText></w:r>";
        const string end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>", separate = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>";
        return $"<w:r><w:fldChar w:fldCharType=\"begin\">{form}</w:fldChar></w:r>" + string.Concat(Regex.Split(code, "([{][^{}]*[}])").Select(p => p.StartsWith('{')
            ? "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" + Code(p[1..p.IndexOf('|')]) + separate + Text(p[(p.IndexOf('|') + 1)..^1]) + end : Code(p))) + separate + Text(saved) + end;
    }

    static string Paragraph(params string[] runs) => "<w:p>" + string.Concat(runs) + "</w:p>";

    static byte[] Document(string body, string header, string says)
    {
        using var file = new MemoryStream();
        using (var package = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Part(string name, string text)
            {
                using var writer = new StreamWriter(package.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(text);
            }
            const string types = "application/vnd.openxmlformats-officedocument.wordprocessingml.", relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
            Part("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/><Override PartName=\"/word/header1.xml\" ContentType=\"{types}header+xml\"/>"
                + $"<Override PartName=\"/word/styles.xml\" ContentType=\"{types}styles+xml\"/>"
                + "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/></Types>");
            Part("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + $"<Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/>"
                + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/></Relationships>");
            Part("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + $"<Relationship Id=\"rId1\" Type=\"{relations}header\" Target=\"header1.xml\"/>"
                + $"<Relationship Id=\"rId2\" Type=\"{relations}styles\" Target=\"styles.xml\"/></Relationships>");
            Part("word/styles.xml", $"<w:styles {W}><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/>"
                + "<w:basedOn w:val=\"Normal\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style></w:styles>");
            Part("docProps/core.xml", $"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\">{says}</cp:coreProperties>");
            Part("word/header1.xml", $"<w:hdr {W}>{header}</w:hdr>");
            Part("word/document.xml", $"<w:document {W}><w:body>{Paragraph("<w:bookmarkStart w:id=\"1\" w:name=\"bm\"/>", Text("marked text"), "<w:bookmarkEnd w:id=\"1\"/>")}{body}<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId1\"/>"
                + "<w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"360\" w:footer=\"360\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }
        return file.ToArray();
    }

    static IEnumerable<T> All<T>(IEnumerable<SceneItem> items) where T : SceneItem => items.SelectMany(i => i is IHoldsItems holder ? All<T>(holder.Items) : i is T one ? [one] : []);

    static List<PageScene> Pages(string folder, string body, string header, string says, DateTime? when = null)
    {
        var path = Path.Combine(folder, "fields.docx");
        File.WriteAllBytes(path, Document(body, header, says));
        return [.. DocxConverter.ToScenes(path, culture: CultureInfo.GetCultureInfo("de-DE"), printed: when ?? When)];
    }

    /// <summary>The lines of a document's pages that begin with a word and a colon, without these.</summary>
    static string Lines(string folder, string word, string body, string header, string says, DateTime? when = null) =>
        string.Join('|', Pages(folder, body, header, says, when).SelectMany(page => All<TextItem>(page.Items).GroupBy(t => Math.Round(t.Y)).OrderBy(g => g.Key))
            .Select(g => string.Concat(g.OrderBy(t => t.X).Select(t => t.Text)).Trim()).Where(l => l.StartsWith(word + ":", StringComparison.Ordinal)).Select(l => l[(word.Length + 1)..].Trim()));

    /// <summary>A table of one row that fits itself to its cells.</summary>
    static string Fitting(params string[] cells) => "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/></w:tblPr><w:tblGrid>" + string.Concat(cells.Select(_ => "<w:gridCol w:w=\"900\"/>")) + "</w:tblGrid><w:tr>"
        + string.Concat(cells.Select(c => $"<w:tc><w:tcPr><w:tcW w:w=\"0\" w:type=\"auto\"/></w:tcPr>{Paragraph(c)}</w:tc>")) + "</w:tr></w:tbl>" + Paragraph();

    /// <summary>A table of one column with a row for each content of cells.</summary>
    static string Table(params string[] cells) => "<w:tbl><w:tblPr><w:tblW w:w=\"9000\" w:type=\"dxa\"/><w:tblLayout w:type=\"fixed\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid>"
        + string.Concat(cells.Select(c => $"<w:tr><w:tc><w:tcPr><w:tcW w:w=\"9000\" w:type=\"dxa\"/></w:tcPr>{c}</w:tc></w:tr>")) + "</w:tbl>";

    static string Marked(string name, string text) => $"<w:bookmarkStart w:id=\"{name.Length + 10}\" w:name=\"{name}\"/>{Text(text)}<w:bookmarkEnd w:id=\"{name.Length + 10}\"/>";

    /// <summary>A text box in the line.</summary>
    static string Box(string content) => "<w:r><w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"4000000\" cy=\"600000\"/>"
        + "<wp:docPr id=\"9\" name=\"box\"/><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">"
        + "<wps:wsp xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"4000000\" cy=\"600000\"/></a:xfrm>"
        + $"<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";

    public override void Run(string folder)
    {
        const string says = "<dc:title>The title</dc:title><dc:creator>The author</dc:creator><cp:keywords>one two</cp:keywords>";
        string[] told =
        [
            "TITLE", "TITLE \\* Upper", "TITLE \"New words\" \\* Lower", "SUBJECT", "AUTHOR \\* Caps", "KEYWORDS \\* FirstCap", "MERGEFIELD name", "MERGEFIELD \"two words\" \\b \"before \" \\f \" after\" \\* Upper",
            "IF 1 = 1 \"mail: {MERGEFIELD x|in} end\" \"no\"", "IF 1 = 1 \"v:{TITLE|in}:w\" \"no\"", "REF {QUOTE \"bm\"|in}", "PAGEREF {QUOTE \"bm\"|in}", "MERGEFIELD {QUOTE \"y\"|in}",
        ];
        string Said(string code) => Paragraph(Text("h: "), Field($" {code} "), Text(" ."));
        Is("Fields of headers tell of the document as it is, and name the data of a mail merge", "The title .|THE TITLE .|new words .|.|The Author .|One two .|«name» .|BEFORE «TWO WORDS» AFTER .|mail: «x» end .|v:The title:w .|marked text .|1 .|«y» .",
            Lines(folder, "h", "", string.Concat(told.Select(Said)), says));
        Is("Without an author the saved one stays, a title is empty", "saved .|.", Lines(folder, "h", "", string.Concat(new[] { "AUTHOR", "TITLE" }.Select(Said)), ""));
        Is("In the body they stay as they were saved, and so do those within the codes of others", "saved .|saved .|saved .|saved .|marked text .|1 .",
            Lines(folder, "h", string.Concat(new[] { "TITLE", "MERGEFIELD name", "IF 1 = 1 \"v:{TITLE|in}:w\" \"no\"", "QUOTE \"a\"", "REF {QUOTE \"no\"|bm}", "PAGEREF {QUOTE \"no\"|bm}" }.Select(Said)), "", says));
        // A form's field of the current date has a date field in its code too, with a result of its own.
        static string Form(string type, string format) => $"<w:ffData><w:name w:val=\"Text1\"/><w:enabled/><w:calcOnExit w:val=\"0\"/><w:textInput><w:type w:val=\"{type}\"/><w:format w:val=\"{format}\"/></w:textInput></w:ffData>";
        Is("Form fields of the current date and time show them", "29-12-26|10:20:30", Lines(folder, "h", Paragraph(Text("h: "), Field(" FORMTEXT {DATE \\@ \"d-MM-yy\"|1-10-18}", "1-10-18", Form("currentDate", "d-MM-yy")))
            + Paragraph(Text("h: "), Field(" FORMTEXT {TIME \\@ \"HH:mm:ss\"|05:19:27}", "05:19:27", Form("currentTime", "HH:mm:ss"))), "", says));
        // Pages: the first refers to what stands in cells and boxes of the others.
        const string next = "<w:r><w:br w:type=\"page\"/></w:r>", heading = "<w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr>";
        string Row(string code) => Paragraph(Text("h: "), Field($" {code} "), Text(" ."));
        var pages = Row("PAGEREF cell") + Row("PAGEREF deeper") + Row("PAGEREF boxed") + Row("PAGEREF cell \\p") + Table(Row("PAGE") + Row("SECTIONPAGES") + Row("PAGEREF cell \\p")) + Paragraph(next)
            + Table(Paragraph(Marked("cell", "a mark")) + Row("PAGE") + Row("PAGEREF cell \\p"), Table(Paragraph(Marked("deeper", "a mark")) + Row("PAGE")) + Paragraph()) + Paragraph(next)
            + Paragraph(Box(Paragraph(Marked("boxed", "Figure 1")))) + Paragraph(Text("end"));
        Is("Page numbers in cells and those of marks in cells and boxes are those of the pages they stand on", "2 .|2 .|3 .|Seite 2 .|1 .|3 .|Seite 2 .|2 .|oben .|2 .", Lines(folder, "h", pages, "", ""));
        var rows = Table([Paragraph(Text("h: head "), Field(" PAGE ")), .. Enumerable.Range(0, 100).Select(_ => Paragraph(Text("h: "), Field(" PAGE ")))]);
        Is("A table over several pages names each of them, a head row repeated the first", "head 1|1|2|3|4", string.Join('|', Lines(folder, "h", rows[..rows.IndexOf("<w:tc>", StringComparison.Ordinal)] + "<w:trPr><w:tblHeader/></w:trPr>"
            + rows[rows.IndexOf("<w:tc>", StringComparison.Ordinal)..], "", "").Split('|').Distinct()));
        Is("Links find what stands in cells and boxes", "2 3 3", string.Join(' ', new[] { "cell", "deeper", "boxed" }.Select(name => Pages(folder, Table(Paragraph(Text("x"))) + Paragraph(next) + Table(Paragraph(Marked("cell", "a"))) + Paragraph(next)
            + Table(Table(Paragraph(Marked("deeper", "b"))) + Paragraph(Box(Paragraph(Marked("boxed", "c"))))) + Paragraph(), "", "").FindIndex(p => All<BookmarkItem>(p.Items).Any(b => b.Name == name)) + 1)));
        Is("Headers name the headings in cells and their section", "One|Two|Two|Three|1|1|1|1", string.Join('|', new[] { "STYLEREF 1", "SECTION" }.Select(code => Lines(folder, "h", Table(Paragraph(heading, Text("One"))) + Paragraph(next) + Paragraph(heading, Text("Two")) + Paragraph(next) + Paragraph(next)
            + Table(Paragraph(Text("x")), Paragraph(heading, Text("Three"))), Paragraph(Text("h: "), Field($" {code} ")), ""))));
        // The columns of a table that fits itself: where the second begins, from the first's text.
        static string Second(List<PageScene> scenes) => string.Join(' ', All<TextItem>(scenes[0].Items).Where(t => t.Text.StartsWith("second", StringComparison.Ordinal)).OrderBy(t => t.Y).Select(t => Math.Round(t.X)));
        const string longer = "a very long saved result";
        string[] late = ["TITLE", "MERGEFIELD s", "REF bm", "DOCPROPERTY Title", "QUOTE \"w\"", "PRINTDATE \\@ \"dd\""], soon = ["PAGE", "NUMPAGES", "SECTION", "DATE \\@ \"d\"", "= 1 + 1", "IF 1 = 1 \"y\" \"n\"", "QUOTE {PAGE|7}"];
        string Columns(string header) => Second(Pages(folder, "", header, says));
        string Cells(IEnumerable<string> codes, string saved) => string.Concat(codes.Select(c => Fitting(Field($" {c} ", saved), Text("second"))));
        Is("The columns of a header's table hold what fields told as saved, and page numbers, dates and formulas as they print", "True True",
            $"{Columns(Cells(late, longer)) == Columns(string.Concat(late.Select(_ => Fitting(Text(longer), Text("second")))))} {Columns(Cells(soon, longer)) == Columns(Cells(soon, "1"))}");
        // A day alone, a year of two digits, capitals, further letters; in German no AM or PM.
        string[] pictures = ["d", "M", "h", "H", "m", "s", "y", "D", "YYYY", "DD.MM.YYYY", "ddddd", "hhh", "MMMMM", "d. t", "d/M", "HH:mm 'Uhr'", "h:mm am/pm"];
        Is("Dates and times in every picture", "29|12|10|10|20|30|26|29|2026|29.12.2026|Dienstag29|1010|Dezember12|29. t|29/12|10:20 Uhr|10:20", Lines(folder, "h", string.Concat(pictures.Select(p => Paragraph(Text("h: "), Field($" DATE \\@ \"{p}\" ")))), "", ""));
        var afternoon = new DateTime(2026, 12, 29, 16, 6, 5);
        string Times(string code) => Lines(folder, "h", string.Concat(new[] { "de-DE", "en-US", "en-IE", "de-CH", "sv-SE", "fi-FI", "hu-HU", "da-DK", "ja-JP" }.Select(language => Paragraph(Text("h: "), Field(code)
            .Replace("<w:r>", $"<w:r><w:rPr><w:lang w:val=\"{language}\"/></w:rPr>", StringComparison.Ordinal)))), "", "", afternoon);
        Is("Times without a picture are of twelve hours in every language", "4:06|4:06 PM|4:06 pm|4:06 PM|4.06|4.06 ip.|du. 4:06|4:06|午後4時6分", Times(" TIME "));
    }
}
