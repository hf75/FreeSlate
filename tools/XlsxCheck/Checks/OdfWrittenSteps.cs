using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>
/// What becomes of files of Word and PowerPoint that are saved as OpenDocument: small ones made by hand, each for a rule of its own. Checked are the words
/// of the file that tell LibreOffice what Office shows (each rule was measured with LibreOffice's drawings of such files), that the engine shows the file
/// as the document it was made of when it reads it again, that it stays byte for byte where nothing was changed, and that a change is saved within it.
/// </summary>
public sealed partial class OdfWrittenSteps : SmallSteps
{
    public override string Name => "odfwritten";

    /// <summary>How far a word may stand from its place in points: lengths are written with a hundredth of a point, and add up.</summary>
    const double Near = 0.3;

    const string Main = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const string Art = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    const string Spaces = $"xmlns:w=\"{Main}\" xmlns:r=\"{Relations}\" xmlns:a=\"{Art}\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" "
        + "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" "
        + "xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\"";

    static readonly Dictionary<string, XNamespace> Prefixes = new()
    {
        ["office"] = "urn:oasis:names:tc:opendocument:xmlns:office:1.0", ["style"] = "urn:oasis:names:tc:opendocument:xmlns:style:1.0", ["text"] = "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
        ["table"] = "urn:oasis:names:tc:opendocument:xmlns:table:1.0", ["draw"] = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0", ["fo"] = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
        ["svg"] = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0", ["config"] = "urn:oasis:names:tc:opendocument:xmlns:config:1.0", ["loext"] = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0",
        ["number"] = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0", ["presentation"] = "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0", ["w"] = Main, ["a"] = Art, ["fs"] = "urn:freeslate:layout",
    };

    readonly Dictionary<string, string> wanted = Told.Split('\n').Select(l => l.TrimEnd('\r').Split(" -> ")).ToDictionary(l => l[0], l => l[^1]);

    string at = "";
    int number;

    public override void Run(string folder)
    {
        at = folder;
        Notes();
        NumbersOfLists();
        CountedFields();
        ParagraphEnds();
        LinesAroundLetters();
        RunsFromTheRight();
        FramedParagraphs();
        FloatingTables();
        SectionsOnAPage();
        LinesOfTables();
        PlacesOfTables();
        TablesOfNotes();
        Compatibility();
        Drawings();
        FittedBoxes();
        Shadows();
        PageBeginnings();
        Styles();
        CellsOfSlides();
        DatesOfSlides();
        DigitsOfSlides();
        NumbersOfSlides();
        TextsOfSlides();
    }

    /// <summary>
    /// Compares what a file says with what it has to say (<see cref="Told"/>): that LibreOffice shows such files as Office was measured once with its drawings of them. Where the
    /// environment variable FREESLATE_WORDS names a file, what the files say is written into it instead.
    /// </summary>
    void Says(string what, params string[] said)
    {
        var all = string.Join(" | ", said);
        if (Environment.GetEnvironmentVariable("FREESLATE_WORDS") is { Length: > 0 } into)
            System.IO.File.AppendAllText(into, $"{what} -> {all}\n");
        else
            Is(what, wanted.GetValueOrDefault(what) ?? "", all);
    }

    /// <summary>What was made of a file: the parts of the OpenDocument file, to be asked for what they say.</summary>
    sealed class Written(XElement content, XElement styles, XElement settings)
    {
        static XName Named(string name) => name.Split(':') is [var prefix, var local] ? Prefixes[prefix] + local : name;

        IEnumerable<XElement> All => content.DescendantsAndSelf().Concat(styles.DescendantsAndSelf());

        static string Told(XElement? element, string[] names)
        {
            if (element == null)
                return "none";
            var said = names.Select(n => (Name: n.TrimEnd('!'), Value: n == "=" ? element.Value : (string?)element.Attribute(Named(n.TrimEnd('!'))), Needed: n.EndsWith('!'))).ToList();
            return said.Exists(s => s.Needed && s.Value == null) ? "" : string.Join(' ', said.Where(s => s.Value != null).Select(s => $"{s.Name[(s.Name.IndexOf(':') + 1)..]}={s.Value}"));
        }

        /// <summary>
        /// What the elements of a name say of the things asked for ("=": the text they hold): those that say nothing left out, and those that lack one with an exclamation mark;
        /// of lists the first level, and what several say once.
        /// </summary>
        public string Said(string element, params string[] names)
        {
            var found = All.Where(e => e.Name == Named(element) && new[] { e, e.Parent, e.Parent?.Parent }.All(p => p?.Attribute(Named("text:level"))?.Value is null or "1"));
            return string.Join("; ", found.Select(e => Told(e, names)).Where(s => s.Length > 0).Distinct());
        }

        /// <summary>What the style of the nearest element of a name around a word says of the things asked for, in one of its groups of properties ("" for the style itself).</summary>
        public string Looks(string word, string element, string group, params string[] names)
        {
            var around = All.Where(e => e.Name == Named(element) && e.Value.Contains(word, StringComparison.Ordinal)).LastOrDefault();
            var family = element.Split(':')[0];
            var style = (string?)around?.Attribute(Named((family == "text" ? "text" : family) + ":style-name"));
            var found = style == null ? null : All.FirstOrDefault(e => e.Name.LocalName is "style" or "list-style" && (string?)e.Attribute(Named("style:name")) == style);
            return Told(group.Length == 0 ? found : found?.Element(Named(group)), names);
        }

        /// <summary>What the nearest element of a name around a word says itself.</summary>
        public string Around(string word, string element, params string[] names) => Told(All.LastOrDefault(e => e.Name == Named(element) && e.Value.Contains(word, StringComparison.Ordinal)), names);

        /// <summary>The forms of dates or times: each its parts in order, a long one with a plus.</summary>
        public string Forms(string element) => string.Join("; ", All.Where(e => e.Name == Named(element)).Select(e => string.Concat(e.Elements().Select(p => p.Name.LocalName == "text" ? p.Value
            : p.Name.LocalName + ((string?)p.Attribute(Named("number:style")) == "long" ? "+" : "") + ((string?)p.Attribute(Named("number:textual")) == "true" ? "*" : "")))).Distinct());

        /// <summary>What the file says of a setting of the program.</summary>
        public string Setting(string name) => (string?)settings.Descendants(Named("config:config-item")).FirstOrDefault(e => (string?)e.Attribute(Named("config:name")) == name) ?? "none";
    }

    /// <summary>A word on the pages and where it stands.</summary>
    record struct Shown(int Page, string Word, double X, double Y);

    static List<Shown> Words(IReadOnlyList<PageScene> pages, double unit)
    {
        var result = new List<Shown>();
        foreach (var (page, text, _, place) in OdfPlaceSteps.Pieces([.. pages], unit))
        {
            for (var k = 0; k < text.Length; k++)
            {
                if (char.IsWhiteSpace(text[k]) || k > 0 && !char.IsWhiteSpace(text[k - 1]))
                    continue;
                var end = k;
                while (end < text.Length && !char.IsWhiteSpace(text[end]))
                    end++;
                var (x, y) = place(k);
                result.Add(new(page, text[k..end], x, y));
            }
        }
        return [.. result.OrderBy(w => w.Page).ThenBy(w => w.Word, StringComparer.Ordinal).ThenBy(w => Math.Round(w.Y / 2)).ThenBy(w => w.X)];
    }

    /// <summary>"alike", or the first word that stands elsewhere.</summary>
    static string Difference(IReadOnlyList<PageScene> wanted, IReadOnlyList<PageScene> got, double unit = 1)
    {
        static string Of(Shown w) => FormattableString.Invariant($"\"{w.Word}\" on page {w.Page} at {w.X:0.00} {w.Y:0.00}");
        var (a, b) = (Words(wanted, unit), Words(got, unit));
        for (var k = 0; k < Math.Min(a.Count, b.Count); k++)
        {
            if (a[k].Page != b[k].Page || a[k].Word != b[k].Word || Math.Abs(a[k].X - b[k].X) > Near || Math.Abs(a[k].Y - b[k].Y) > Near)
                return $"{Of(b[k])} for {Of(a[k])}";
        }
        return a.Count != b.Count ? $"{b.Count} words for {a.Count}" : wanted.Count != got.Count ? $"{got.Count} pages for {wanted.Count}" : a.Count == 0 ? "no words" : "alike";
    }

    static List<PageScene> Drawn(WordDocument document) => [.. Enumerable.Range(0, document.Scenes().Count).Select(document.Scene)];

    /// <summary>Saves a document of Word as OpenDocument text, checks that it is read again as what it was, stays as it is, and holds a change, and gives its parts.</summary>
    Written Text(string what, byte[] file, Action<WordDocument>? change = null)
    {
        var (word, text, again) = (Path.Combine(at, $"{++number}.docx"), Path.Combine(at, $"{number}.odt"), Path.Combine(at, $"{number}-again.odt"));
        System.IO.File.WriteAllBytes(word, file);
        using (var document = WordDocument.Open(word))
            document.Save(text);
        Is(what + ", read again", "alike", Difference(DocxConverter.ToScenes(word), DocxConverter.ToScenes(text)));
        using (var document = WordDocument.Open(text))
        {
            document.Save(again);
            Is(what + ", saved without a change", true, System.IO.File.ReadAllBytes(text).AsSpan().SequenceEqual(System.IO.File.ReadAllBytes(again)));
            if (change != null)
                change(document);
            else
                document.Insert(document.Beginning!.Value, 0, "x");
            document.Save(again);
            using var opened = WordDocument.Open(again);
            Is(what + ", changed", "alike", Difference(Drawn(document), Drawn(opened)));
        }
        using var package = ZipFile.OpenRead(text);
        XElement Part(string name)
        {
            using var stream = package.GetEntry(name)!.Open();
            return XDocument.Load(stream, LoadOptions.PreserveWhitespace).Root!;
        }
        return new(Part("content.xml"), Part("styles.xml"), Part("settings.xml"));
    }

    /// <summary>A document of Word: its body, its styles (behind the usual ones), its settings, the version of Word whose layout it asks for, and its other parts by their names.</summary>
    static byte[] Word(string body, string styles = "", string settings = "", int mode = 15, params (string Name, string Content)[] parts)
    {
        static string Kind(string name) => name.TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9');
        static string Root(string kind) => kind switch { "header" => "hdr", "footer" => "ftr", "fontTable" => "fonts", _ => kind };
        const string head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>", types = "http://schemas.openxmlformats.org/package/2006/content-types", links = "http://schemas.openxmlformats.org/package/2006/relationships";
        (string Name, string Content)[] all =
        [
            ("styles", "<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\" w:eastAsia=\"Times New Roman\" w:cs=\"Times New Roman\"/><w:sz w:val=\"24\"/><w:lang w:val=\"en-US\"/></w:rPr></w:rPrDefault>"
                + "<w:pPrDefault/></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" + styles),
            ("settings", settings + $"<w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{mode}\"/></w:compat>"),
            .. parts,
        ];
        using var bytes = new MemoryStream();
        using (var package = new ZipArchive(bytes, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Put(string name, byte[] content)
            {
                using var into = package.CreateEntry(name).Open();
                into.Write(content);
            }
            void Say(string name, string content) => Put(name, Encoding.UTF8.GetBytes(head + content));
            Say("[Content_Types].xml", $"<Types xmlns=\"{types}\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                + string.Concat(all.Select(p => $"<Override PartName=\"/word/{p.Name}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.{Kind(p.Name)}+xml\"/>")) + "</Types>");
            Say("_rels/.rels", $"<Relationships xmlns=\"{links}\"><Relationship Id=\"r1\" Type=\"{Relations}/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Say("word/_rels/document.xml.rels", $"<Relationships xmlns=\"{links}\">" + string.Concat(all.Select(p => $"<Relationship Id=\"{p.Name}\" Type=\"{Relations}/{Kind(p.Name)}\" Target=\"{p.Name}.xml\"/>"))
                + $"<Relationship Id=\"dot\" Type=\"{Relations}/image\" Target=\"dot.png\"/></Relationships>");
            Put("word/dot.png", Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="));
            Say("word/document.xml", $"<w:document {Spaces}><w:body>{body}{(body.EndsWith("</w:sectPr>", StringComparison.Ordinal) ? "" : Section())}</w:body></w:document>");
            foreach (var (name, content) in all)
                Say($"word/{name}.xml", $"<w:{Root(Kind(name))} {Spaces}>{content}</w:{Root(Kind(name))}>");
        }
        return bytes.ToArray();
    }

    /// <summary>The end of a section: pages of 21 × 29.7 cm with 2 cm around, or what else is said; what stands before the page's size and what stands behind its margins.</summary>
    static string Section(string before = "", string behind = "", string size = "w:w=\"11906\" w:h=\"16838\"", string margins = "w:top=\"1134\" w:bottom=\"1134\"") =>
        $"<w:sectPr>{before}<w:pgSz {size}/><w:pgMar {margins} w:left=\"1134\" w:right=\"1134\" w:header=\"567\" w:footer=\"567\" w:gutter=\"0\"/>{behind}</w:sectPr>";

    /// <summary>A paragraph of letters that look alike.</summary>
    static string P(string text, string looks = "", string letters = "") => Around(text.Length == 0 ? "" : R(text, letters), looks);

    /// <summary>A paragraph around the runs given.</summary>
    static string Around(string runs, string looks = "") => $"<w:p><w:pPr>{looks}</w:pPr>{runs}</w:p>";

    static string R(string text, string letters = "") => $"<w:r><w:rPr>{letters}</w:rPr><w:t xml:space=\"preserve\">{text}</w:t></w:r>";

    static string Style(string id, string looks = "", string letters = "", string kind = "paragraph", string? name = null, string on = "Normal") =>
        $"<w:style w:type=\"{kind}\" w:customStyle=\"1\" w:styleId=\"{id}\"><w:name w:val=\"{name ?? id}\"/>{(kind == "paragraph" && on.Length > 0 ? $"<w:basedOn w:val=\"{on}\"/>" : "")}{(kind == "paragraph" ? $"<w:pPr>{looks}</w:pPr>" : "")}<w:rPr>{letters}</w:rPr></w:style>";

    static string Sized(int halves) => $"<w:sz w:val=\"{halves}\"/>";

    static string Lines(string word, int count, string looks = "") => string.Concat(Enumerable.Range(1, count).Select(i => P(word + i.ToString(CultureInfo.InvariantCulture), looks)));

    const string PageBreak = "<w:r><w:br w:type=\"page\"/></w:r>";
    const string Break = "<w:r><w:br/></w:r>";
    const string Tab = "<w:r><w:tab/></w:r>";

    /// <summary>A field whose result was saved, or none.</summary>
    static string Field(string code, string? shown = null) => $"<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> {code} </w:instrText></w:r>"
        + (shown == null ? "" : "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>" + R(shown)) + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>";
}
