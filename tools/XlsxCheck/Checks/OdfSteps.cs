using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Queries;

namespace XlsxCheck.Checks;

/// <summary>
/// The formats of OpenDocument beside spreadsheets: what is read of files made by hand, what comes back of texts, presentations,
/// drawings, charts, formulas and databases that were saved, the ways they are encrypted, and what is refused.
/// </summary>
public sealed class OdfSteps : SmallSteps
{
    public override string Name => "odf";

    static readonly string corpus = Path.Combine(Repo.Root, "tests", "corpus");

    public override void Run(string folder)
    {
        Ciphers();
        Flat();
        Links();
        Twice();
        Texts(folder);
        Decks(folder);
        Kept(folder);
        Alone(folder);
        Formulas();
        Deep();
        Sheets(folder);
        Rows();
        Backup();
        Bases(folder);
    }

    // ---------------------------------------------------------------- ciphers

    static byte[] Hex(string text) => Convert.FromHexString(text);

    /// <summary>What the ciphers make of published examples.</summary>
    void Ciphers()
    {
        var (password, salt) = ("password"u8.ToArray(), "somesalt"u8.ToArray());
        Is("Argon2id, 256 KiB", "9dfeb910e80bad0311fee20f9c0e2b12c17987b4cac90c2ef54d5b3021c68bfe", Convert.ToHexStringLower(Argon2.Id(password, salt, 2, 256, 1, 32)));
        Is("Argon2id, 64 MiB", "09316115d5cf24ed5a15a31a3ba326e5cf32edc24702987c02b6566f61913cf7", Convert.ToHexStringLower(Argon2.Id(password, salt, 2, 65536, 1, 32)));
        Is("BLAKE2b", "ba80a53f981c4d0d6a2797b69f12f6e94c212f14685ac4b74b12bb6fdbffa2d17d87c5392aab792dc252d5de4533cc9518d38aa8dbf1925ab92386edd4009923", Convert.ToHexStringLower(Argon2.Blake2b("abc"u8.ToArray(), 64)));
        Is("AES-256 in GCM", new string('0', 32), Convert.ToHexString(AesGcmMode.Decrypt(new byte[32], new byte[12], Hex("cea7403d4d606b6e074ec5d3baf39d18d0d1c8a799996bf0265b98b5d48ab919")) ?? []));
        Is("AES in GCM, changed", null, AesGcmMode.Decrypt(new byte[32], new byte[12], Hex("cea7403d4d606b6e074ec5d3baf39d18d0d1c8a799996bf0265b98b5d48ab918")));
    }

    // ---------------------------------------------------------------- files made by hand

    const string Declared = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\""
        + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\""
        + " xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" office:version=\"1.3\"";

    static byte[] Flat(string kind, string inside) =>
        Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document {Declared} office:mimetype=\"application/vnd.oasis.opendocument.{kind}\">{inside}</office:document>");

    static string Said(WordDocument document)
    {
        var paragraphs = new List<string>();
        for (var at = document.Beginning; at is { } paragraph; at = document.Next(paragraph))
            paragraphs.Add(document.ListLabel(paragraph) is { Length: > 0 } label ? $"{label} {document.Text(paragraph)}" : document.Text(paragraph));
        return string.Join("|", paragraphs);
    }

    static string Said(PresentationDocument deck) =>
        string.Join("||", deck.Slides.Select(s => (s.Hidden ? "(hidden) " : "") + string.Join("|", s.Bodies.SelectMany(b => b.Paragraphs).Select(deck.Text))));

    void Flat()
    {
        const string Outline = "<text:list-level-style-number text:level=\"1\" style:num-format=\"1\" style:num-suffix=\".\"/><text:list-level-style-number text:level=\"2\" style:num-format=\"a\" style:num-prefix=\"(\" style:num-suffix=\")\"/>";
        var text = Flat("text", $"<office:automatic-styles><text:list-style style:name=\"L1\">{Outline}</text:list-style></office:automatic-styles><office:body><office:text>"
            + "<text:h text:outline-level=\"1\">Title</text:h><text:p>One<text:s text:c=\"3\"/>two<text:tab/>three   four</text:p>"
            + "<text:list text:style-name=\"L1\"><text:list-item><text:p>first</text:p><text:list><text:list-item><text:p>inner</text:p></text:list-item></text:list></text:list-item><text:list-item><text:p>second</text:p></text:list-item></text:list>"
            + "<table:table><table:table-column table:number-columns-repeated=\"2\"/><table:table-row><table:table-cell><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row></table:table>"
            + "<text:p text:style-name=\"Hidden\">end</text:p></office:text></office:body>");
        using (var document = WordDocument.Open(text))
            Is("a flat text", "Title|One   two\tthree four|1. first|(a) inner|2. second|a|b|end", Said(document));
        var slides = Flat("presentation", "<office:master-styles><style:master-page style:name=\"M\" style:page-layout-name=\"P\"/></office:master-styles>"
            + "<office:body><office:presentation><draw:page draw:name=\"p1\" draw:master-page-name=\"M\"><draw:frame svg:x=\"1cm\" svg:y=\"2cm\" svg:width=\"10cm\" svg:height=\"3cm\"><draw:text-box><text:p>Hello</text:p><text:p>there</text:p></draw:text-box></draw:frame>"
            + "<draw:rect svg:x=\"0in\" svg:y=\"1in\" svg:width=\"2in\" svg:height=\"72pt\"><text:p>box</text:p></draw:rect></draw:page></office:presentation></office:body>");
        using (var deck = PresentationDocument.Open(slides))
        {
            Is("a flat presentation", "Hello|there|box", Said(deck));
            var places = deck.Shapes(deck.Slides[0].Id).Select(s => s.Place!.Value).Select(p => string.Create(CultureInfo.InvariantCulture, $"{p.X:0.0} {p.Y:0.0} {p.Width:0.0} {p.Height:0.0}"));
            Is("where its shapes are", "28.3 56.7 283.5 85.0|0.0 72.0 144.0 72.0", string.Join("|", places));
        }
        var cells = Workbook.Open(Flat("spreadsheet", "<office:body><office:spreadsheet><table:table table:name=\"Numbers\"><table:table-column/><table:table-row><table:table-cell office:value-type=\"float\" office:value=\"2.5\"><text:p>2.5</text:p></table:table-cell>"
            + "<table:table-cell table:formula=\"of:=[.A1]*2\" office:value-type=\"float\" office:value=\"5\"><text:p>5</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body>"));
        Is("a flat spreadsheet", ("Numbers", 2.5, "=A1*2", 5.0), (cells.Sheets[0].Name, cells.Sheets[0]["A1"].Number, cells.Sheets[0].Formula(0, 1), cells.Sheets[0]["B1"].Number));
        Refused<InvalidDataException>("a text as a workbook", () => Workbook.Open(text));
        Refused<InvalidDataException>("a workbook's markup cut short", () => Workbook.Open(text[..^20]));
    }

    /// <summary>
    /// LibreOffice shows of a link in a shape or a comment only the letters that stand right in it: links are written within the spans there, and
    /// blanks, tabs and breaks beside them. In a text itself they stand round the spans.
    /// </summary>
    void Links()
    {
        const string Styles = "<office:automatic-styles><style:style style:name=\"T1\" style:family=\"text\"><style:text-properties fo:color=\"#ff0000\"/></style:style></office:automatic-styles>";
        static string Link(string inside) => $"<text:a xmlns:xlink=\"http://www.w3.org/1999/xlink\" xlink:type=\"simple\" xlink:href=\"https://example.org/\">{inside}</text:a>";
        static string Shape(string text, string more = "") => $"<draw:custom-shape {more} svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"10cm\" svg:height=\"3cm\">{text}<draw:enhanced-geometry svg:viewBox=\"0 0 21600 21600\" "
            + "draw:type=\"rectangle\" draw:enhanced-path=\"M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N\"/></draw:custom-shape>";
        static string Links(byte[] file, string within = "p")
        {
            using var package = OdfPackage.Open(file);
            return string.Join('|', OdfPackage.Xml(package.Read("content.xml")).Descendants(OdfNs.Text + "a").Where(a => a.Ancestors().Any(e => e.Name.LocalName == within))
                .Select(a => $"{a.Parent!.Name.LocalName}>{(a.HasElements ? string.Concat(a.Elements().Select(e => e.Name.LocalName + ">")) : "")}{a.Value}"));
        }

        var slides = Flat("presentation", $"{Styles}<office:body><office:presentation><draw:page draw:name=\"p1\">"
            + Shape($"<text:p>See {Link("<text:span text:style-name=\"T1\">one<text:s text:c=\"3\"/>two<text:tab/>three</text:span>")}.</text:p><text:p>Or <text:span text:style-name=\"T1\">{Link("four")}<text:s text:c=\"2\"/>{Link("five")}</text:span></text:p>")
            + "</draw:page></office:presentation></office:body>");
        using (var deck = PresentationDocument.Open(slides))
        {
            Is("words of links on slides", "See one   two\tthree.|Or four  five", Said(deck));
            using var office = PresentationDocument.Open(deck.ToArray(PresentationFormat.OpenXml));
            var written = office.ToArray(PresentationFormat.OpenDocument);
            Is("links on slides as they are written", "span>one |span>two|span>three|span>four |span>five", Links(written));
            using var again = PresentationDocument.Open(written);
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            using var zip = new ZipArchive(new MemoryStream(again.ToArray(PresentationFormat.OpenXml)));
            using var slide = zip.GetEntry("ppt/slides/slide1.xml")!.Open();
            Is("what a click on them leads from", "one   two\tthree|four  five",
                string.Join('|', XElement.Load(slide).Descendants(a + "p").Select(p => string.Concat(p.Elements(a + "r").Where(r => r.Descendants(a + "hlinkClick").Any()).Select(r => (string?)r.Element(a + "t"))))));
            // Both forms are the one LibreOffice shows where the paragraph was changed.
            foreach (var paragraph in deck.Slides[0].Bodies.SelectMany(b => b.Paragraphs).ToList())
                deck.Format(paragraph, 0, deck.Text(paragraph).Length, new TextFormatting { Bold = true });
            Is("links of a file that was changed", "span>one|span>two|span>three|span>four|span>five", Links(deck.ToArray(PresentationFormat.OpenDocument)));
        }

        var text = Flat("text", $"{Styles}<office:body><office:text><text:p>Go {Link("<text:span text:style-name=\"T1\">there</text:span>")}"
            + $"<office:annotation office:name=\"1\"><text:p>or {Link("<text:span text:style-name=\"T1\">here</text:span>")}</text:p></office:annotation></text:p>"
            + $"<text:p>{Shape($"<text:p>{Link("<text:span text:style-name=\"T1\">in a shape</text:span>")}</text:p>", "text:anchor-type=\"paragraph\"")}</text:p></office:text></office:body>");
        using (var document = WordDocument.Open(text))
        {
            using var word = WordDocument.Open(document.ToArray(WordFormat.OpenXml));
            var written = word.ToArray(WordFormat.OpenDocument);
            Is("links of a text", ("a>span>there", "span>here", "p>span>in a shape"),
                ("a>" + string.Join('|', Links(written).Split('|').Where(l => l.EndsWith("there", StringComparison.Ordinal)).Select(l => l[(l.IndexOf('>') + 1)..])), Links(written, "annotation"), Links(written, "custom-shape")));
        }
    }

    /// <summary>LibreOffice shows an embedded object in one place only: one that a file saved again has in several has an entry for each, and a picture.</summary>
    void Twice()
    {
        static string Objects(byte[] file)
        {
            using var package = OdfPackage.Open(file);
            string Entry(XElement? e) => ((string?)e?.Attribute(OdfNs.XLink + "href") ?? "-")[2..] is var name && (package.TryRead(name) ?? package.TryRead(name + "/content.xml")) is { } bytes ? $"{name} ({bytes.Length}, {package.TypeOf(name)})" : "nothing";
            return string.Join('|', OdfPackage.Xml(package.Read("content.xml")).Descendants().Where(e => e.Name.LocalName is "object" or "object-ole").Select(e => Entry(e) + (e.Parent!.Element(OdfNs.Draw + "image") is { } shows ? " " + Entry(shows) : "")));
        }

        var writer = new OdfPackageWriter("application/vnd.oasis.opendocument.presentation");
        writer.Add("content.xml", "text/xml", Encoding.UTF8.GetBytes($"<office:document-content {Declared} xmlns:xlink=\"http://www.w3.org/1999/xlink\"><office:body><office:presentation><draw:page draw:name=\"p1\">"
            + "<draw:frame svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"5cm\" svg:height=\"5cm\"><draw:object-ole xlink:type=\"simple\" xlink:href=\"./Object 1\"/><draw:image xlink:type=\"simple\" xlink:href=\"./ObjectReplacements/Object 1\"/></draw:frame>"
            + "</draw:page></office:presentation></office:body></office:document-content>"));
        writer.Add("Object 1", "application/vnd.sun.star.oleobject", new byte[700]);
        writer.Add("ObjectReplacements/Object 1", "image/png", Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
        using (var deck = PresentationDocument.Open(writer.ToArray()))
        {
            deck.DuplicateSlide(deck.Slides[0].Id);
            const string First = "Object 1 (700, application/vnd.sun.star.oleobject) ObjectReplacements/Object 1 (70, image/png)";
            Is("an object on a slide that was duplicated", First + "|" + First.Replace("Object 1", "Object 2", StringComparison.Ordinal), Objects(deck.ToArray(PresentationFormat.OpenDocument)));
        }

        var book = Workbook.Create("Data", "Chart");
        for (var i = 0; i < 3; i++)
            book.Sheets[0][i, 0] = i + 1.0;
        book.Sheets[1].AddChart(ChartKind.Column, "Data!A1:A3", 10, 10, 200, 100);
        book = Workbook.Open(book.ToOds());
        book.CopySheet(book.Sheets[1], after: book.Sheets[1]);
        var charts = Objects(book.ToOds()).Split('|');
        Is("the chart of a sheet that was copied", (2, 2), (charts.Length, charts.Where(c => c != "nothing").Select(c => c.Split(' ')[1]).Distinct().Count()));
    }

    // ---------------------------------------------------------------- what comes back

    void Texts(string folder)
    {
        foreach (var name in new[] { "text-basic", "lists", "tables", "headers-footers", "notes", "revisions", "equations", "charts" })
        {
            using var document = WordDocument.Open(Path.Combine(corpus, "docx", "generated", name + ".docx"));
            var said = Said(document);
            var path = Path.Combine(folder, name + ".odt");
            document.Save(path);
            using (var again = WordDocument.Open(path))
                Is(name + " as .odt", said, Said(again));
            if (name != "lists")
                continue;
            foreach (var (ending, password) in new[] { (".ott", null), (".fodt", null), (".odm", null), (".odt", "a secret") })
            {
                path = Path.Combine(folder, "again" + ending);
                document.Save(path, password);
                using (var again = WordDocument.Open(path, password))
                    Is($"{name} as {ending} {password}", said, Said(again));
                if (password == null)
                    continue;
                Refused<PasswordException>("a text without its password", () => WordDocument.Open(path).Dispose());
                Refused<PasswordException>("a text with a wrong password", () => WordDocument.Open(path, "another").Dispose());
            }
            Refused<NotSupportedException>("a flat text with a password", () => document.Save(Path.Combine(folder, "secret.fodt"), "a secret"));
            Refused<NotSupportedException>("a text as a formula", () => document.Save(Path.Combine(folder, "text.odf")));
        }
    }

    /// <summary>What a slide does by itself, by the words of its markup: how it comes, and how many steps of what its shapes do.</summary>
    static string Moving(byte[] deck)
    {
        using var zip = new ZipArchive(new MemoryStream(deck));
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main", mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        return string.Join("|", zip.Entries.Where(e => e.FullName.StartsWith("ppt/slides/slide", StringComparison.Ordinal)).OrderBy(e => e.FullName.Length).ThenBy(e => e.FullName, StringComparer.Ordinal).Select(e =>
        {
            using var stream = e.Open();
            var slide = XDocument.Load(stream).Root!;
            slide.Descendants(mc + "Fallback").Remove();
            // A plain cut is what a slide without a transition does.
            var comes = slide.Descendants(p + "transition").FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name != p + "cut" || e.HasAttributes)?.Name.LocalName ?? "-";
            return comes + " " + string.Join(",", slide.Descendants(p + "cTn").Select(t => (string?)t.Attribute("presetClass")).Where(c => c != null));
        }));
    }

    void Decks(string folder)
    {
        foreach (var name in new[] { "text-basic", "lists", "tables", "fills", "lines", "pictures", "comments", "slideshow", "transitions-classic", "animations-text" })
        {
            var file = File.ReadAllBytes(Path.Combine(corpus, "pptx", "generated", name + ".pptx"));
            using var deck = PresentationDocument.Open(file);
            var path = Path.Combine(folder, name + ".odp");
            deck.Save(path);
            using (var again = PresentationDocument.Open(path))
            {
                Is(name + " as .odp", Said(deck), Said(again));
                var far = 0.0;
                foreach (var (slide, other) in deck.Slides.Zip(again.Slides))
                {
                    foreach (var (shape, there) in deck.Shapes(slide.Id).Zip(again.Shapes(other.Id)))
                    {
                        // A table is written as high as its rows are, whatever its frame says.
                        if (shape.Place is var (x, y, w, h) && there.Place is var (x2, y2, w2, h2))
                            far = Math.Max(far, Math.Max(Math.Max(Math.Abs(x - x2), Math.Abs(y - y2)), Math.Max(Math.Abs(w - w2), shape.Kind == "graphicFrame" ? 0 : Math.Abs(h - h2))));
                    }
                }
                Is($"{name}: its shapes are where they were ({far.ToString("0.000", CultureInfo.InvariantCulture)} points off)", true, far < 0.05);
            }
            if (name.StartsWith("transitions", StringComparison.Ordinal) || name.StartsWith("animations", StringComparison.Ordinal))
                Is(name + ": how it moves", Moving(file), Moving(OdfReader.Package(File.ReadAllBytes(path), null)!));
            if (name != "lists")
                continue;
            foreach (var (ending, password) in new[] { (".otp", null), (".fodp", null), (".odg", null), (".otg", null), (".fodg", null), (".odp", "a secret") })
            {
                path = Path.Combine(folder, "again" + ending);
                deck.Save(path, password);
                using (var again = PresentationDocument.Open(path, password))
                    Is($"{name} as {ending} {password}", Said(deck), Said(again));
                if (password != null)
                    Refused<PasswordException>("a presentation without its password", () => PresentationDocument.Open(path).Dispose());
            }
            Refused<NotSupportedException>("a deck of texts as a chart", () => deck.Save(Path.Combine(folder, "deck.odc")));
        }
    }

    // ---------------------------------------------------------------- saving into the file that was read

    /// <summary>A file with much in it the engine knows nothing of: scripts, settings, styles nobody uses, entries of its own.</summary>
    static byte[] Rich(string kind, string styles, string body)
    {
        var writer = new OdfPackageWriter("application/vnd.oasis.opendocument." + kind);
        void Part(string name, string root, string inside) =>
            writer.Add(name, "text/xml", Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<office:{root} {Declared} xmlns:own=\"urn:some:program\" own:mark=\"7\">{inside}</office:{root}>"));
        Part("content.xml", "document-content", "<office:scripts><office:script own:language=\"none\">do nothing</office:script></office:scripts>"
            + $"<office:automatic-styles><style:style style:name=\"Nobody\" style:family=\"paragraph\"><style:paragraph-properties own:odd=\"yes\" fo:margin-left=\"3mm\"/></style:style>{styles}</office:automatic-styles>"
            + $"<office:body><office:{kind}>{body}</office:{kind}></office:body>");
        Part("styles.xml", "document-styles", "<office:styles><style:style style:name=\"Standard\" style:family=\"paragraph\"/><style:style style:name=\"Unused\" style:family=\"paragraph\"><style:text-properties fo:color=\"#123456\"/></style:style></office:styles>"
            + "<office:automatic-styles><style:page-layout style:name=\"P\"><style:page-layout-properties fo:page-width=\"20cm\" fo:page-height=\"15cm\" fo:margin-left=\"1cm\" fo:margin-right=\"1cm\" fo:margin-top=\"1cm\" fo:margin-bottom=\"1cm\"/></style:page-layout></office:automatic-styles>"
            + "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"P\"/></office:master-styles>");
        writer.Add("Basic/Standard/Module1.xml", "text/xml", "<module>Sub Main : End Sub</module>"u8.ToArray());
        writer.Add("Thumbnails/thumbnail.png", "image/png", [1, 2, 3, 4, 5]);
        writer.Add("Something/else.bin", "", [.. Enumerable.Range(0, 200).Select(i => (byte)i)]);
        return writer.ToArray();
    }

    /// <summary>What two packages hold otherwise: the names of the entries, and of content.xml the pieces between the letters that are the same before and behind.</summary>
    static string Otherwise(byte[] before, byte[] after)
    {
        static Dictionary<string, byte[]> Entries(byte[] file)
        {
            using var zip = new ZipArchive(new MemoryStream(file));
            return zip.Entries.ToDictionary(e => e.FullName, e =>
            {
                using var stream = e.Open();
                var copy = new MemoryStream();
                stream.CopyTo(copy);
                return copy.ToArray();
            });
        }
        var (old, now) = (Entries(before), Entries(after));
        // The small picture of the first page shows what was: it goes, and out of the list of the entries.
        var said = old.Keys.Union(now.Keys).Where(n => n is not ("Thumbnails/thumbnail.png" or "META-INF/manifest.xml") && (!old.TryGetValue(n, out var a) || !now.TryGetValue(n, out var b) || !a.AsSpan().SequenceEqual(b))).ToList();
        if (!said.Contains("content.xml"))
            return string.Join(",", said);
        // The root may declare more prefixes than it did.
        string Inside(Dictionary<string, byte[]> entries) =>
            string.Concat(XDocument.Parse(Encoding.UTF8.GetString(entries["content.xml"]), LoadOptions.PreserveWhitespace).Root!.Nodes().Select(n => n.ToString(SaveOptions.DisableFormatting)));
        var (one, other) = (Inside(old), Inside(now));
        var start = one.AsSpan().CommonPrefixLength(other);
        var end = 0;
        while (end < Math.Min(one.Length, other.Length) - start && one[^(end + 1)] == other[^(end + 1)])
            end++;
        return $"{string.Join(",", said)}: {one[start..^end]} -> {other[start..^end]}";
    }

    /// <summary>A file that was read and saved again: the same bytes where nothing was changed, and else only what was changed.</summary>
    void Kept(string folder)
    {
        string To(string name) => Path.Combine(folder, "kept-" + name);
        var file = Rich("text", "", "<text:p text:style-name=\"Standard\" own:id=\"a\">One <text:span own:why=\"so\">two</text:span> three</text:p><own:thing own:size=\"9\"/><text:p>four five</text:p><text:p>six</text:p>");
        using (var document = WordDocument.Open(file))
        {
            document.Save(To("same.odt"));
            Is("a text saved as it was", true, file.AsSpan().SequenceEqual(File.ReadAllBytes(To("same.odt"))));
            var second = document.Next(document.Beginning!.Value)!.Value;
            document.Replace(second, 5, 4, "changed");
            document.Save(To("word.odt"));
            Is("a word of a text changed", "content.xml: five -> changed", Otherwise(file, File.ReadAllBytes(To("word.odt"))));
            document.Replace(document.Beginning!.Value, 0, 3, "The first");
            document.Save(To("words.fodt"));
            using var flat = WordDocument.Open(To("words.fodt"));
            Is("saved as a flat file", "The first two three|four changed|six", Said(flat));
            Is("the scripts are in it", true, File.ReadAllText(To("words.fodt")).Contains("do nothing", StringComparison.Ordinal));
            // LibreOffice takes a package for a broken one whose manifest names another version than its content.
            using (var older = WordDocument.Open(Encoding.UTF8.GetBytes(Regex.Replace(File.ReadAllText(To("words.fodt")), "office:version=\"[^\"]*\"", "office:version=\"1.2\""))))
            {
                older.Replace(older.Beginning!.Value, 0, 3, "All");
                older.Save(To("older.odt"));
                using var package = ZipFile.OpenRead(To("older.odt"));
                Is("the version a package names", "1.2", string.Join(" ", new[] { "META-INF/manifest.xml", "content.xml", "styles.xml" }.SelectMany(name =>
                {
                    using var reader = new StreamReader(package.GetEntry(name)!.Open());
                    return Regex.Matches(reader.ReadToEnd(), "(?:manifest|office):version=\"([^\"]*)\"").Select(m => m.Groups[1].Value);
                }).Distinct()));
            }
            document.Save(To("secret.odt"), "a secret");
            using var secret = WordDocument.Open(To("secret.odt"), "a secret");
            Is("saved with a password", "The first two three|four changed|six", Said(secret));
        }
        file = Rich("presentation", "", "<draw:page draw:name=\"p1\" draw:master-page-name=\"Standard\" own:id=\"b\"><draw:rect svg:x=\"1cm\" svg:y=\"1cm\" svg:width=\"5cm\" svg:height=\"2cm\" own:kind=\"box\"><text:p>One two</text:p></draw:rect>"
            + "<draw:rect svg:x=\"1cm\" svg:y=\"5cm\" svg:width=\"5cm\" svg:height=\"2cm\"><text:p>three</text:p></draw:rect></draw:page>");
        using (var deck = PresentationDocument.Open(file))
        {
            deck.Save(To("same.odp"));
            Is("a presentation saved as it was", true, file.AsSpan().SequenceEqual(File.ReadAllBytes(To("same.odp"))));
            deck.Replace(deck.Slides[0].Bodies[0].Paragraphs[0], 4, 3, "changed");
            deck.Save(To("word.odp"));
            Is("a word of a slide changed", "content.xml: two -> changed", Otherwise(file, File.ReadAllBytes(To("word.odp"))));
        }
        file = Rich("spreadsheet", "", "<table:table table:name=\"One\" own:id=\"c\"><table:table-column table:number-columns-repeated=\"3\"/>"
            + "<table:table-row><table:table-cell office:value-type=\"float\" office:value=\"1\" own:why=\"so\"><text:p>1</text:p></table:table-cell><table:table-cell office:value-type=\"string\"><text:p>two</text:p></table:table-cell><table:table-cell/></table:table-row>"
            + "<table:table-row table:number-rows-repeated=\"4\"><table:table-cell office:value-type=\"float\" office:value=\"3\"><text:p>3</text:p></table:table-cell><table:table-cell table:number-columns-repeated=\"2\"/></table:table-row></table:table><own:thing/>");
        var book = Workbook.Open(file);
        book.Save(To("same.ods"));
        Is("a workbook saved as it was", true, file.AsSpan().SequenceEqual(File.ReadAllBytes(To("same.ods"))));
        book.Sheets[0].SetValue(0, 1, CellValue.From("changed"));
        book.Save(To("word.ods"));
        Is("a word in a cell changed", "content.xml: two -> changed", Otherwise(file, File.ReadAllBytes(To("word.ods"))));
        book.Sheets[0].SetValue(3, 0, CellValue.From(30.0));
        book.Save(To("row.ods"));
        var again = Workbook.Open(To("row.ods"));
        Is("one of repeated rows changed", "1,changed|3,|3,|30,|3,", Shown(again.Sheets[0]));
        Is("the others are repeated still", "content.xml", Otherwise(file, File.ReadAllBytes(To("row.ods"))).Split(':')[0]);
    }

    // ---------------------------------------------------------------- a chart, a picture, a formula alone

    void Alone(string folder)
    {
        // A flat drawing of one page with nothing on it but a picture.
        var pixel = Convert.ToBase64String(Hex("89504e470d0a1a0a0000000d4948445200000001000000010802000000907753de0000000c4944415408d763f8cfc0000003010100c9fe92ef0000000049454e44ae426082"));
        var drawing = Flat("graphics", $"<office:body><office:drawing><draw:page draw:name=\"p\"><draw:frame svg:x=\"0cm\" svg:y=\"0cm\" svg:width=\"4cm\" svg:height=\"2cm\"><draw:image><office:binary-data>{pixel}</office:binary-data></draw:image></draw:frame></draw:page></office:drawing></office:body>");
        var path = Path.Combine(folder, "picture.odi");
        using (var deck = PresentationDocument.Open(drawing))
            deck.Save(path);
        using (var package = OdfPackage.Open(File.ReadAllBytes(path)))
            Is("a picture by itself", (OdfKind.Image, "image"), (OdfPackage.KindOf(package.MediaType), OdfPackage.Xml(package.Read("content.xml")).Descendants(OdfNs.Office + "body").Single().Elements().Single().Name.LocalName));
        using (var again = PresentationDocument.Open(path))
        {
            var shape = again.Shapes(again.Slides.Single().Id).Single();
            Is("the picture as a drawing of its size", (113.4, 56.7), (Math.Round(shape.Place!.Value.Width, 1), Math.Round(shape.Place!.Value.Height, 1)));
        }

        const string M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        using var text = WordDocument.New("Arial");
        text.InsertMarkup(text.Beginning!.Value, 0, $"<m:oMath xmlns:m=\"{M}\"><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b+2</m:t></m:r></m:den></m:f></m:oMath>");
        path = Path.Combine(folder, "formula.odf");
        text.Save(path, "a secret");
        using (var package = OdfPackage.Open(File.ReadAllBytes(path), "a secret"))
            Is("a formula by itself", (OdfKind.Formula, "a b + 2"), (OdfPackage.KindOf(package.MediaType), string.Join(' ', OdfPackage.Xml(package.Read("content.xml")).Descendants().Where(e => e.Name.LocalName is "mi" or "mo" or "mn").Select(e => e.Value.Trim()))));
        using (var again = WordDocument.Open(path, "a secret"))
            Is("the formula in a text", 1, again.Blocks.OfType<FreeSlate.Docx.ParagraphBlock>().Sum(b => b.Element.Descendants(XName.Get("f", M)).Count()));
    }

    void Formulas()
    {
        XNamespace m = "http://www.w3.org/1998/Math/MathML";
        XElement Row(params object[] inside) => new(m + "math", new XElement(m + "mrow", inside));
        static XElement Run(string? color) => new(XName.Get("rPr", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"));
        foreach (var (what, math, wanted) in new (string, XElement, string)[]
        {
            ("a root", Row(new XElement(m + "msqrt", new XElement(m + "mi", "x"))), "rad"),
            ("a sum with bounds", Row(new XElement(m + "munderover", new XElement(m + "mo", "\u2211"), new XElement(m + "mi", "i"), new XElement(m + "mn", "3")), new XElement(m + "mi", "x")), "nary"),
            ("a power", Row(new XElement(m + "msup", new XElement(m + "mi", "x"), new XElement(m + "mn", "2"))), "sSup"),
            ("a matrix", Row(new XElement(m + "mtable", new XElement(m + "mtr", new XElement(m + "mtd", new XElement(m + "mn", "1")), new XElement(m + "mtd", new XElement(m + "mn", "2"))))), "m"),
        })
        {
            var read = OdfMath.Read(math, Run, letters: false)!;
            Is(what, true, read.Descendants(OdfMath.M + wanted).Any());
            var back = OdfMath.Read(OdfMath.Write([read]).DescendantsAndSelf(m + "math").First(), Run, letters: false)!;
            Is(what + " written and read again", read.ToString(SaveOptions.DisableFormatting), back.ToString(SaveOptions.DisableFormatting));
        }
    }

    /// <summary>Files whose elements lie one within the other without end: they are read as far as documents go, and take no program down.</summary>
    void Deep()
    {
        static string Times(string text) => string.Concat(Enumerable.Repeat(text, 20_000));
        var roots = $"<text:p>a<draw:frame svg:width=\"1cm\" svg:height=\"1cm\"><draw:object><math xmlns=\"http://www.w3.org/1998/Math/MathML\">{Times("<msqrt>")}<mi>x</mi>{Times("</msqrt>")}</math></draw:object></draw:frame>b</text:p>";
        foreach (var (what, inside) in new[]
        {
            ("a formula", roots), ("lists", Times("<text:list><text:list-item>") + "<text:p>x</text:p>" + Times("</text:list-item></text:list>")),
            ("spans", "<text:p>" + Times("<text:span>") + "x" + Times("</text:span>") + "</text:p>"), ("sections", Times("<text:section>") + "<text:p>x</text:p>" + Times("</text:section>")),
        })
        {
            using var document = WordDocument.Open(Flat("text", $"<office:body><office:text><text:p>before</text:p>{inside}<text:p>after</text:p></office:text></office:body>"));
            var said = Said(document);
            Is($"{what} without end", (true, true), (said.StartsWith("before", StringComparison.Ordinal), said.EndsWith("after", StringComparison.Ordinal)));
        }
        using var deck = PresentationDocument.Open(Flat("presentation", $"<office:body><office:presentation><draw:page>{Times("<draw:g>")}<draw:rect svg:width=\"1cm\" svg:height=\"1cm\"/>{Times("</draw:g>")}<draw:rect svg:width=\"1cm\" svg:height=\"1cm\"><text:p>after</text:p></draw:rect></draw:page></office:presentation></office:body>"));
        Is("groups without end", "after", Said(deck));
        using var buffer = new MemoryStream();
        buffer.Write(File.ReadAllBytes(Path.Combine(corpus, "docx", "generated", "text-basic.docx")));
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = zip.GetEntry("word/document.xml")!;
            string text;
            using (var reader = new StreamReader(entry.Open()))
                text = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open());
            var at = text.IndexOf("<w:body>", StringComparison.Ordinal) + "<w:body>".Length;
            writer.Write(text[..at] + "<w:p><w:r><w:t>before</w:t></w:r></w:p>" + Times("<w:sdt><w:sdtContent>") + "<w:p/>" + Times("</w:sdtContent></w:sdt>") + text[at..]);
        }
        using (var word = WordDocument.Open(buffer.ToArray()))
            Is("content controls without end", "before", word.Text(word.Beginning!.Value));
    }

    void Sheets(string folder)
    {
        var book = Workbook.Create("Data", "More");
        book.Sheets[0]["A1"] = "word";
        book.Sheets[0]["B2"] = 42;
        book.Sheets[0].SetFormula("C3", "=B2*2");
        book.Sheets[1]["A1"] = true;
        book.Calculate();
        foreach (var (ending, password) in new[] { (".ods", null), (".ots", null), (".fods", null), (".ods", "a secret") })
        {
            var path = Path.Combine(folder, "book" + ending);
            book.Save(path, password);
            var again = Workbook.Open(path, password);
            Is($"a workbook as {ending} {password}", ("word", 42.0, "=B2*2", 84.0, true, "Data,More", WorkbookFormat.OpenDocument), (again.Sheets[0]["A1"].Text, again.Sheets[0]["B2"].Number, again.Sheets[0].Formula(2, 2), again.Sheets[0]["C3"].Number,
                again.Sheets[1]["A1"].Logical, string.Join(",", again.Sheets.Select(s => s.Name)), again.Format));
            if (password == null)
                continue;
            Refused<PasswordException>("a workbook without its password", () => Workbook.Open(path));
            Refused<PasswordException>("a workbook with a wrong password", () => Workbook.Open(path, "another"));
        }
        // Every format a workbook is saved in makes a PDF of the same pages, with the title it has.
        book.SetProperties(new DocumentProperties { Title = "Two sheets" });
        foreach (var ending in new[] { ".xlsx", ".xls", ".xlsb", ".ods", ".ots", ".fods", ".odb" })
        {
            var path = Path.Combine(folder, "printed" + ending);
            book.Save(path);
            using var pdf = new MemoryStream();
            FreeSlate.Skia.PdfExport.FromXlsx(path, pdf);
            pdf.Position = 0;
            using var document = PdfDocument.Open(pdf);
            // A database keeps its tables, not the file's title.
            Is("a PDF of a workbook as " + ending, (2, ending == ".odb" ? "" : "Two sheets"), (document.PageCount, document.Title));
        }
        // A file of another kind says what it is, and a name of another kind makes no file.
        void Another(string what, string file, Action<string> open)
        {
            try
            {
                open(Path.Combine(folder, file));
                Is(what, "refused", "opened");
            }
            catch (InvalidDataException e)
            {
                Is(what, "The file is no " + what, e.Message.TrimEnd('.'));
            }
        }
        Another("Word document but a workbook", "printed.xlsx", p => WordDocument.Open(p).Dispose());
        Another("Word document but an OpenDocument spreadsheet", "printed.ods", p => DocxConverter.ToHtml(p));
        Another("presentation but a workbook", "printed.xlsx", p => PptxConverter.ToHtml(p));
        Another("presentation but an OpenDocument database", "printed.odb", p => PresentationDocument.Open(p).Dispose());
        Refused<NotSupportedException>("a workbook as a text", () => book.Save(Path.Combine(folder, "book.odt")));
        Refused<NotSupportedException>("a flat workbook with a password", () => book.Save(Path.Combine(folder, "secret.fods"), "a secret"));
        Refused<NotSupportedException>("a database with a password", () => book.Save(Path.Combine(folder, "secret.odb"), "a secret"));
    }

    // ---------------------------------------------------------------- databases

    /// <summary>A database file of its parts.</summary>
    static byte[] Base(string content, params (string Name, byte[] Bytes)[] files)
    {
        var writer = new OdfPackageWriter("application/vnd.oasis.opendocument.base");
        writer.Add("content.xml", "text/xml", Encoding.UTF8.GetBytes($"<office:document-content {Declared} xmlns:db=\"urn:oasis:names:tc:opendocument:xmlns:database:1.0\" xmlns:xlink=\"http://www.w3.org/1999/xlink\"><office:body><office:database>{content}</office:database></office:body></office:document-content>"));
        foreach (var (name, bytes) in files)
            writer.Add(name, "", bytes);
        return writer.ToArray();
    }

    const string Properties = "#HSQL Database Engine 1.8.0.10\n#Thu Jan 22 17:20:56 CET 2015\nhsqldb.script_format=0\nhsqldb.cache_file_scale=1\nversion=1.8.0\n";

    static string Shown(Worksheet sheet) => sheet.UsedRange is { } used
        ? string.Join("|", Enumerable.Range(0, used.LastRow + 1).Select(r => string.Join(",", Enumerable.Range(0, used.LastColumn + 1).Select(c => sheet.Text(r, c))))) : "";

    /// <summary>A table whose rows lie in the file of rows: a tree of three rows by their key, the one in the middle first.</summary>
    void Rows()
    {
        var file = new List<byte>(new byte[32]);
        void Number(int value) => file.AddRange([(byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value]);
        void Long(long value)
        {
            Number((int)(value >> 32));
            Number((int)value);
        }
        static long Moment(DateTime utc) => (utc - DateTime.UnixEpoch).Ticks / TimeSpan.TicksPerMillisecond;
        var places = new[] { 32, 232, 432 };
        void Row(int at, int left, int right, int id, string name, byte[]? cents, DateTime day)
        {
            while (file.Count < places[at])
                file.Add(0);
            Number(200);
            Number(0);
            Number(left < 0 ? 0 : places[left]);
            Number(right < 0 ? 0 : places[right]);
            Number(0);
            file.Add(1);
            Number(id);
            file.Add(1);
            Number(Encoding.UTF8.GetByteCount(name));
            file.AddRange(Encoding.UTF8.GetBytes(name));
            file.Add((byte)(cents == null ? 0 : 1));
            if (cents != null)
            {
                Number(cents.Length);
                file.AddRange(cents);
                Number(2);
            }
            // Midnight in the middle of Europe is an hour before that of Greenwich in winter, two in summer.
            file.Add(1);
            Long(Moment(day));
            file.Add(1);
            Long(Moment(new DateTime(1970, 1, 1, 8, 30, 0)));
            file.Add(1);
            Long(Moment(day.AddHours(10)));
            Number(250_000_000);
            file.Add(1);
            file.Add((byte)(id % 2));
            file.Add(1);
            Long(BitConverter.DoubleToInt64Bits(id / 8.0));
        }
        Row(0, 1, 2, 2, "M\u00fcller", [0x02, 0xC9], new DateTime(2015, 1, 21, 23, 0, 0));
        Row(1, -1, -1, 1, "first", null, new DateTime(2015, 7, 1, 22, 0, 0));
        Row(2, -1, -1, 3, "last", [0xFF, 0x06], new DateTime(1899, 12, 31, 23, 0, 0));
        while (file.Count < 632)
            file.Add(0);
        const string Script = "CREATE SCHEMA PUBLIC AUTHORIZATION DBA\nCREATE CACHED TABLE \"Rows\"(\"ID\" INTEGER GENERATED BY DEFAULT AS IDENTITY(START WITH 0) NOT NULL PRIMARY KEY,\"Name\" VARCHAR(50),\"Price\" DECIMAL(10,2),\"Day\" DATE,\"At\" TIME,\"Seen\" TIMESTAMP,\"Odd\" BOOLEAN,\"Part\" DOUBLE)\n"
            + "CREATE MEMORY TABLE \"In \"\"script\"\"\"(\"A\" VARCHAR(10),\"B\" INTEGER,CONSTRAINT SYS_CT PRIMARY KEY(\"B\"))\nCREATE CACHED TABLE \"Empty\"(\"A\" INTEGER)\nSET TABLE \"Rows\" INDEX'32 4'\nCREATE USER SA PASSWORD \"\"\nGRANT DBA TO SA\nSET SCHEMA PUBLIC\n"
            + "INSERT INTO \"In \"\"script\"\"\" VALUES('gr\\u00fcn, it''s',1)\nINSERT INTO \"In \"\"script\"\"\" VALUES(NULL,2)\n";
        const string Log = "/*C1*/SET SCHEMA PUBLIC\nINSERT INTO \"In \"\"script\"\"\" VALUES('new',3)\nDELETE FROM \"In \"\"script\"\"\" WHERE \"B\"=2\nCOMMIT\n";
        var name = Base("<db:data-source><db:connection-data><db:connection-resource xlink:href=\"sdbc:embedded:hsqldb\" xlink:type=\"simple\"/></db:connection-data></db:data-source>"
            + "<db:queries><db:query db:name=\"Dear\" db:command=\"SELECT &quot;Name&quot; AS &quot;Who&quot;, &quot;Price&quot; * 2 AS &quot;Twice&quot; FROM &quot;Rows&quot; WHERE &quot;Price&quot; &gt; 1;\"/></db:queries>",
            ("database/properties", Encoding.ASCII.GetBytes(Properties)), ("database/script", Encoding.ASCII.GetBytes(Script)), ("database/data", file.ToArray()), ("database/log", Encoding.ASCII.GetBytes(Log)));
        var book = Workbook.Open(name);
        Is("a database's tables", "Rows,In \"script\",Empty", string.Join(",", book.Sheets.Select(s => s.Name)));
        Is("rows of the file", "ID,Name,Price,Day,At,Seen,Odd,Part|1,first,,7/2/2015,9:30:00 AM,7/2/2015 10:00,TRUE,0.125|2,M\u00fcller,7.13,1/22/2015,9:30:00 AM,1/22/2015 10:00,FALSE,0.25|3,last,-2.50,1/1/1900,9:30:00 AM,1/1/1900 10:00,TRUE,0.375", Shown(book.Sheets[0]));
        Is("rows of the script and its log", "A,B|gr\u00fcn, it's,1|new,3", Shown(book.Sheets[1]));
        Is("each a table", (WorkbookFormat.Database, 3, "Rows"), (book.Format, book.Tables.Count(), book.Sheets[0].Tables.Single().Name));
        var look = book.Queries["Dear"]!.Preview();
        Is("its query", (QueryResult.Table, "Who,Twice", "M\u00fcller 14.26"), (look.Kind, string.Join(",", look.Columns.Select(c => c.Name)), string.Join("|", look.Rows.Select(r => string.Join(" ", r.Select(c => c.Text))))));

        var saved = Workbook.Open(book.ToArray(WorkbookFormat.Database));
        Is("the tables saved and opened", string.Join("||", book.Sheets.Select(Shown)), string.Join("||", saved.Sheets.Select(Shown)));
        Is("the query too", book.Queries["Dear"]!.Formula, saved.Queries["Dear"]?.Formula);
        Refused<InvalidDataException>("a database elsewhere", () => Workbook.Open(Base("<db:data-source><db:connection-data><db:connection-resource xlink:href=\"sdbc:dbase:file:///opt/data\"/></db:connection-data></db:data-source>")));
        // Rows that name each other in a ring end.
        BinaryPrimitives.WriteInt32BigEndian(System.Runtime.InteropServices.CollectionsMarshal.AsSpan(file)[(232 + 8)..], 32);
        Is("a ring of rows", true, Workbook.Open(Base("<db:data-source/>", ("database/properties", Encoding.ASCII.GetBytes(Properties)), ("database/script", Encoding.ASCII.GetBytes(Script)), ("database/data", file.ToArray()))).Sheets[0].UsedRange!.Value.LastRow <= 3);
    }

    /// <summary>A backup of Firebird with a table of two rows.</summary>
    void Backup()
    {
        var file = new List<byte>();
        void Said(int number, params byte[] bytes) => file.AddRange([(byte)number, (byte)bytes.Length, .. bytes]);
        static byte[] Small(int value) => [(byte)value, (byte)(value >> 8), (byte)(value >> 16), (byte)(value >> 24)];
        static byte[] Large(int value) => [(byte)(value >> 24), (byte)(value >> 16), (byte)(value >> 8), (byte)value];
        void Column(string name, int type, int length, int scale, int place)
        {
            file.Add(4);
            Said(1, Encoding.UTF8.GetBytes(name));
            Said(8, Small(type));
            Said(10, Small(length));
            Said(9, Small(scale));
            Said(13, Small(place));
            file.Add(0);
        }
        void Row(params byte[][] values)
        {
            byte[] all = [.. values.SelectMany(v => v)];
            file.Add(6);
            Said(1, Small(all.Length));
            Said(17, Small(all.Length));
            file.Add(2);
            // Packed: runs of zeros by their number, the rest as it stands.
            for (var i = 0; i < all.Length;)
            {
                var zeros = 0;
                while (i + zeros < all.Length && all[i + zeros] == 0 && zeros < 100)
                    zeros++;
                if (zeros > 1)
                {
                    file.AddRange([(byte)(256 - zeros), 0]);
                    i += zeros;
                }
                else
                    file.AddRange([1, all[i++]]);
            }
        }
        file.Add(3);
        Said(1, "THINGS"u8.ToArray());
        file.Add(0);
        Column("PRICE", 8, 4, -2, 1);
        Column("NAME", 37, 20, 0, 0);
        Column("DAY", 12, 4, 0, 2);
        file.Add(9);
        file.Add(8);
        Said(1, "THINGS"u8.ToArray());
        file.Add(0);
        var none = Large(0);
        Row(Large(1995), Large(5), [.. "chair"u8, 0, 0, 0], Large(57000), none, none, none);
        Row(Large(0), Large(3), [.. "bed"u8, 0], Large(0), Large(-1), none, Large(-1));
        file.Add(9);
        file.Add(10);
        var book = Workbook.Open(Base("<db:data-source/>", ("database/firebird.fbk", file.ToArray())));
        Is("a backup of Firebird", "THINGS: NAME,PRICE,DAY|chair,19.95,12/9/2014|bed,,", book.Sheets[0].Name + ": " + Shown(book.Sheets[0]));
        Is("one cut short", true, Workbook.Open(Base("<db:data-source/>", ("database/firebird.fbk", file.ToArray()[..^40]))).Sheets.Count > 0);
    }

    /// <summary>What a workbook's tables become in a database.</summary>
    void Bases(string folder)
    {
        var book = Workbook.Create("People", "Plain", "Two tables", "Nothing");
        var people = book.Sheets[0];
        string[][] rows = [["Id", "Name", "Born", "Share", "Active", "At", "Name"], ["1", "Ann \"A\" O'Hara", "5/6/1990", "12.50%", "TRUE", "7:15", "x"], ["2", "\u00c5sa", "2/29/2000", "7.25%", "FALSE", "23:59", ""]];
        for (var r = 0; r < rows.Length; r++)
        {
            for (var c = 0; c < rows[r].Length; c++)
                people.Enter(r, c, rows[r][c]);
        }
        people.AddTable("A1:G3");
        var plain = book.Sheets[1];
        plain.Enter("B2", "=1/4");
        plain.Enter("C2", "word");
        plain.Enter("B3", "2.5");
        book.Sheets[2].Enter("A1", "k");
        book.Sheets[2].Enter("A2", "1");
        book.Sheets[2].AddTable("A1:A2", "One");
        book.Sheets[2].Enter("C1", "k");
        book.Sheets[2].Enter("C2", "10000000000");
        book.Sheets[2].AddTable("C1:C2", "Two");
        book.Calculate();
        var path = Path.Combine(folder, "book.odb");
        book.Save(path);
        using (var package = OdfPackage.Open(File.ReadAllBytes(path)))
        {
            var script = Encoding.ASCII.GetString(package.Read("database/script")).Split('\n');
            Is("the statements of its tables", "CREATE MEMORY TABLE \"People\"(\"Id\" INTEGER NOT NULL PRIMARY KEY,\"Name\" VARCHAR(50),\"Born\" DATE,\"Share\" DECIMAL(10,4),\"Active\" BOOLEAN,\"At\" TIME,\"Name2\" VARCHAR(50))"
                + "|CREATE MEMORY TABLE \"Plain\"(\"Column1\" DOUBLE,\"Column2\" VARCHAR(50))|CREATE MEMORY TABLE \"One\"(\"k\" INTEGER NOT NULL PRIMARY KEY)|CREATE MEMORY TABLE \"Two\"(\"k\" BIGINT NOT NULL PRIMARY KEY)", string.Join("|", script.Where(l => l.StartsWith("CREATE MEMORY", StringComparison.Ordinal))));
            Is("and of a row", "INSERT INTO \"People\" VALUES(2,'\\u00c5sa','2000-02-29',0.0725,FALSE,'23:59:00',NULL)", script.Where(l => l.Contains("People", StringComparison.Ordinal)).Last());
        }
        var again = Workbook.Open(path);
        Is("the sheets of the database", "People,Plain,One,Two", string.Join(",", again.Sheets.Select(s => s.Name)));
        Is("the people again", "Id,Name,Born,Share,Active,At,Name2|1,Ann \"A\" O'Hara,5/6/1990,0.1250,TRUE,7:15:00 AM,x|2,\u00c5sa,2/29/2000,0.0725,FALSE,11:59:00 PM,", Shown(again.Sheets[0]));
        Is("cells without names", "Column1,Column2|0.25,word|2.5,", Shown(again.Sheets[1]));
        Is("a number beyond 32 bits", 1e10, again.Sheets[3]["A2"].Number);
    }
}
