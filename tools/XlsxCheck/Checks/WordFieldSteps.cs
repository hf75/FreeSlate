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
                + "<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/></Types>");
            Part("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + $"<Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/>"
                + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/></Relationships>");
            Part("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + $"<Relationship Id=\"rId1\" Type=\"{relations}header\" Target=\"header1.xml\"/></Relationships>");
            Part("docProps/core.xml", $"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\">{says}</cp:coreProperties>");
            Part("word/header1.xml", $"<w:hdr {W}>{header}</w:hdr>");
            Part("word/document.xml", $"<w:document {W}><w:body>{Paragraph("<w:bookmarkStart w:id=\"1\" w:name=\"bm\"/>", Text("marked text"), "<w:bookmarkEnd w:id=\"1\"/>")}{body}<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId1\"/>"
                + "<w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"360\" w:footer=\"360\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }
        return file.ToArray();
    }

    /// <summary>The lines of a document's only page that begin with a word and a colon, without these.</summary>
    static string Lines(string folder, string word, string body, string header, string says)
    {
        var path = Path.Combine(folder, "fields.docx");
        File.WriteAllBytes(path, Document(body, header, says));
        static IEnumerable<TextItem> All(IEnumerable<SceneItem> items) => items.SelectMany(i => i is IHoldsItems holder ? All(holder.Items) : i is TextItem text ? [text] : []);
        return string.Join('|', DocxConverter.ToScenes(path, culture: CultureInfo.GetCultureInfo("de-DE"), printed: When).SelectMany(s => All(s.Items)).GroupBy(t => Math.Round(t.Y)).OrderBy(g => g.Key)
            .Select(g => string.Concat(g.OrderBy(t => t.X).Select(t => t.Text)).Trim()).Where(l => l.StartsWith(word + ":", StringComparison.Ordinal)).Select(l => l[(word.Length + 1)..].Trim()));
    }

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
    }
}
