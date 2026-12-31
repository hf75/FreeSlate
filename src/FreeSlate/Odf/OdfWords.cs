using System.Collections.Immutable;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

/// <summary>
/// A text of OpenDocument (.odt, its templates, master documents and flat files) as a document of Word: its named styles become
/// styles, its automatic ones what a paragraph or run says itself, its page styles sections. The meaning is the standard's,
/// as the programs that write these files show them; files Word wrote are read as it means them.
/// </summary>
sealed partial class OdfWords
{
    static readonly XNamespace W = Wml.W, A = Ns.A, R = Ns.R;

    const string Kind = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
    const string Main = "/word/document.xml";

    readonly OdfDocument document;
    readonly OdfStyles styles;
    readonly OfficeParts parts = new("/word");
    readonly OdfPresentation shapes;
    readonly bool byOffice;

    /// <summary>Whether letters are kerned where nothing is said of it: in files of one piece, not in packages (measured with LibreOffice).</summary>
    readonly bool kerned;

    /// <summary>Whether a paragraph's own indent of its first line counts for nothing where it has a label, as in older files, and boxes take no room from its lines.</summary>
    readonly bool formerIndents;

    /// <summary>Whether what cells keep above and below their text, and their lines, come on top of the least height of a row.</summary>
    readonly bool heightsBare;

    /// <summary>Whether lines run from right to left where nothing is said of it: the first page's do.</summary>
    readonly bool backwards;

    OdfWords(OdfDocument document)
    {
        (this.document, styles, byOffice, listing) = (document, document.Styles, document.ByOffice, new Listing(document.Elder));
        tabsFromIndent = !byOffice && document.Setting("TabsRelativeToIndent") != "false";
        // Files that say how they are laid out but not this are as old as that.
        formerIndents = !byOffice && (document.Setting("IgnoreFirstLineIndentInNumbering") is { } ignored ? ignored == "true" : document.Configured);
        hiddenCounts = !byOffice && !document.Ours && document.Configured && document.Setting("IgnoreHiddenCharsForLineCalculation") != "true";
        linesOutside = !byOffice && !document.Ours && document.Setting("InvertBorderSpacing") == "true";
        heightsBare = !byOffice && !document.Ours && document.Setting("MinRowHeightInclBorder") == "true";
        kerned = !byOffice && document.Package is { Flat: true };
        compatibility = document.Ours ? document.Setting(Compatibility)?.Split(' ', StringSplitOptions.RemoveEmptyEntries).Where(w => char.IsAsciiLetter(w[0]) && w.All(c => char.IsAsciiLetterOrDigit(c) || c is '=' or '-' or '.')).ToArray() ?? [] : [];
        older = compatibility.FirstOrDefault(w => w.StartsWith("compatibilityMode=", StringComparison.Ordinal)) is { } mode && OdfUnits.Whole(mode[18..]) is < 15;
        unturned = older && compatibility.Any(w => w is "compatibilityMode=11" or "compatibilityMode=12");
        shapes = OdfPresentation.Within(document, parts);
        backwards = PageLook(FirstPage)[Style("writing-mode")] is "rl-tb" or "rl";
    }

    /// <summary>The document as the bytes of a .docx file.</summary>
    public static byte[] Translate(OdfDocument document) => new OdfWords(document).Make();

    /// <summary>Where a text stands: the part that holds it, which automatic styles it names, and how much room it has.</summary>
    sealed record Place
    {
        public required string Part { get; init; }

        /// <summary>Whether its automatic styles are those of the master pages.</summary>
        public bool Master { get; init; }

        /// <summary>How wide the text may run, in points.</summary>
        public double Width { get; init; } = 481.9;

        /// <summary>What the sections around it take from its lines at their left and right.</summary>
        public double Left { get; init; }
        public double Right { get; init; }

        /// <summary>
        /// The room the sections around it stand in, before what they take of it: a section within another one has its own margins and
        /// columns only, as if it stood between two parts of the outer one (measured with LibreOffice). Null outside of sections.
        /// </summary>
        public (double Left, double Right, double Width)? Area { get; init; }

        /// <summary>Whether it stands in the columns of a section.</summary>
        public bool Columned { get; init; }

        /// <summary>Whether it is the flow of the document itself, in which pages and sections begin.</summary>
        public bool Flows { get; init; }

        /// <summary>Whether nobody is to see it: a section that is hidden.</summary>
        public bool Hidden { get; init; }

        /// <summary>Whether what it holds begins and ends no pages: a section that is hidden, not so a paragraph that is (measured with LibreOffice).</summary>
        public bool Unseen { get; init; }

        /// <summary>Whether its text runs from the right where its paragraphs do not say: as the section or cell around it says.</summary>
        public bool? Backwards { get; init; }

        /// <summary>The color of the section around it, for paragraphs that have none of their own.</summary>
        public string? Ground { get; init; }

        /// <summary>Whether it is a cell of a table whose cells have lines of their own, which hold for the table that fills it too.</summary>
        public bool Apart { get; init; }

        /// <summary>How deep it lies in frames: text in a frame's frame.</summary>
        public int Framed { get; init; }

        /// <summary>What stands in the text of a frame and has to become the frame's neighbour in a group; null where nothing can.</summary>
        public List<Lifted>? Lifts { get; init; }

        /// <summary>Whether it stands in a table's cell.</summary>
        public bool Celled { get; init; }

        /// <summary>How far the cell it stands in reaches beyond its text at the left and right.</summary>
        public (double Left, double Right) Rim { get; init; }

        /// <summary>What holds it, from the outermost in, as styles that depend on it say that: "section()", "table()", "footnote()" and the like.</summary>
        public ImmutableStack<string> Holders { get; init; } = [];

        /// <summary>What paragraphs without a named style look like, where it is not the standard one: the words of a drawn shape.</summary>
        public (OdfLook Paragraph, OdfLook Text)? Below { get; init; }
    }

    byte[] Make()
    {
        parts.Relate("/", "officeDocument", Main);
        OdfMarks.Put(document.Roots);
        ReadStyles();
        ReadChanges();
        var body = Flow(document.Body);
        var root = Root("document", PageColor(), new XElement(W + "body", body));
        parts.Add(Main, Kind + "document.main+xml", root);
        AddStyles();
        AddNumbering();
        AddNotes();
        AddComments();
        AddFonts();
        parts.Relate(Main, "theme", "/word/theme/theme1.xml");
        parts.Add("/word/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml", Theme());
        AddSettings();
        AddSources();
        SpareStyles();
        OdfProperties.Add(document, parts, "Pages", null);
        return parts.ToArray();
    }

    static readonly (string Name, XNamespace Space)[] Spaces =
    [
        ("w", Wml.W), ("r", Ns.R), ("wp", Drawings.Wp), ("a", Ns.A), ("pic", Drawings.Pic), ("wps", Drawings.Wps), ("wpg", Drawings.Wpg), ("m", OdfMath.M), ("mc", Opc.MarkupCompatibility.Mc), ("w14", Wml.W14),
        ("w15", "http://schemas.microsoft.com/office/word/2012/wordml"), ("v", Vml.V), ("o", Vml.O), ("w10", Vml.W10), ("wp14", Drawings.Wp14), ("fs", Wml.Own),
    ];

    /// <summary>A part's root with the names Word's parts declare.</summary>
    static XElement Root(string name, params object?[] content) => new(W + name, Spaces.Select(s => new XAttribute(XNamespace.Xmlns + s.Name, s.Space.NamespaceName)),
        new XAttribute(Opc.MarkupCompatibility.Mc + "Ignorable", "w14 w15 wp14 fs"), content);

    // Styles.

    /// <summary>The names OpenOffice's own styles have in Word.</summary>
    internal static readonly Dictionary<string, string> Usual = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Standard"] = "Normal", ["Default Paragraph Style"] = "Normal", ["Default Style"] = "Normal", ["Text body"] = "Body Text", ["Title"] = "Title", ["Subtitle"] = "Subtitle", ["Header"] = "header", ["Footer"] = "footer",
        ["Caption"] = "caption", ["Footnote"] = "footnote text", ["Endnote"] = "endnote text", ["Contents Heading"] = "TOC Heading", ["Index Heading"] = "index heading", ["List"] = "List", ["Signature"] = "Signature",
        ["Salutation"] = "Salutation", ["Text body indent"] = "Body Text Indent", ["First line indent"] = "Body Text First Indent", ["Addressee"] = "envelope address", ["Sender"] = "envelope return", ["Comment"] = "annotation text",
        ["Illustration Index 1"] = "table of figures", ["Bibliography 1"] = "Bibliography", ["Table of Authorities"] = "table of authorities",
    };

    internal static readonly Dictionary<string, string> UsualLetters = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Internet link"] = "Hyperlink", ["Visited Internet Link"] = "FollowedHyperlink", ["Footnote anchor"] = "footnote reference", ["Endnote anchor"] = "endnote reference", ["Page Number"] = "page number",
        ["Emphasis"] = "Emphasis", ["Strong Emphasis"] = "Strong", ["Line numbering"] = "line number", ["Placeholder"] = "Placeholder Text", ["Citation"] = "HTML Cite", ["Source Text"] = "HTML Code",
        ["Definition"] = "HTML Definition", ["Example"] = "HTML Sample", ["Variable"] = "HTML Variable", ["User Entry"] = "HTML Keyboard", ["Teletype"] = "HTML Typewriter",
    };

    /// <summary>A named style: what Word calls it, and all it says of paragraphs and letters.</summary>
    sealed class Named
    {
        public required string Id { get; init; }
        public required string Name { get; init; }
        public required OdfStyle? Source { get; init; }
        public required OdfLook Paragraph { get; init; }
        public required OdfLook Text { get; init; }

        /// <summary>All of its properties as Word reckons them, or only its own for a style of letters.</summary>
        public required XElement Lines { get; init; }
        public required XElement Letters { get; init; }

        /// <summary>The level of the outline its paragraphs are headings of, from 1.</summary>
        public int? Outline { get; init; }
    }

    readonly Dictionary<string, Named> paragraphs = new(StringComparer.Ordinal), letters = new(StringComparer.Ordinal);
    readonly HashSet<string> ids = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What Word's paragraphs and letters look like where nothing is said.</summary>
    static readonly XElement PlainLines = new(W + "pPr", Flag("keepNext", false), Flag("keepLines", false), Flag("pageBreakBefore", false), Flag("widowControl", true), Flag("suppressLineNumbers", false), new XElement(W + "tabs"),
        Shading("auto"), new XElement(W + "pBdr", new[] { "top", "left", "bottom", "right" }.Select(s => new XElement(W + s, Val("nil")))), Flag("suppressAutoHyphens", false), Flag("kinsoku", true), Flag("overflowPunct", true),
        Flag("autoSpaceDE", true), Flag("autoSpaceDN", true), Flag("bidi", false), Flag("snapToGrid", true),
        new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "auto")), Indent((0, 0, 0)), Flag("contextualSpacing", false),
        Said("jc", "left"), Said("textAlignment", "auto"));

    /// <summary>The properties a character style turns over rather than sets: said by the paragraph's style and by the character's, they are off.</summary>
    static readonly HashSet<string> Toggles = ["b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish"];

    static readonly XElement PlainLetters = new(W + "rPr", Toggles.Select(t => Flag(t, false)), Said("color", "auto"), Said("spacing", "0"), Said("w", "100"), Said("kern", "0"), Said("position", "0"), Said("u", "none"), Said("effect", "none"),
        new XElement(W + "bdr", Val("none"), new XAttribute(W + "sz", 0), new XAttribute(W + "space", 0), new XAttribute(W + "color", "auto")), Shading("auto"), Said("vertAlign", "baseline"), Said("em", "none"));

    XElement usualLines = PlainLines, usualLetters = PlainLetters;
    Named standard = null!;

    /// <summary>An id for a style by Word's name for it, one no other style has.</summary>
    string Id(string name)
    {
        var words = string.Concat(name.Split([' ', '-', '_', '(', ')', ',', '.', '/', '\\', ':', '\''], StringSplitOptions.RemoveEmptyEntries).Select(w => char.ToUpperInvariant(w[0]) + w[1..]));
        words = new string([.. words.Where(char.IsLetterOrDigit)]);
        if (words.StartsWith("Toc", StringComparison.Ordinal) && name.StartsWith("toc ", StringComparison.Ordinal))
            words = "TOC" + words[3..];
        if (words.Length == 0)
            words = "Style";
        var result = words;
        for (var i = 1; !ids.Add(result); i++)
            result = words + i.ToString(CultureInfo.InvariantCulture);
        return result;
    }

    /// <summary>What Word calls a style: its own name for one OpenOffice brings along, else the name people see.</summary>
    string Called(OdfStyle style, int? outline, Dictionary<string, string> usual)
    {
        var display = style.Display;
        if (usual.TryGetValue(display, out var known) || usual.TryGetValue(OdfStyles.Decode(style.Name), out known))
            return known;
        var plain = OdfStyles.Decode(style.Name);
        foreach (var (theirs, word) in new[] { ("Heading ", "heading "), ("Contents ", "toc "), ("Index ", "index ") })
        {
            if (plain.StartsWith(theirs, StringComparison.OrdinalIgnoreCase) && plain.Length == theirs.Length + 1 && plain[^1] is >= '1' and <= '9')
                return word + plain[^1];
        }
        // Word writes its headings under the names they have in its own language.
        if (byOffice && outline is { } level and <= 9 && display.EndsWith(level.ToString(CultureInfo.InvariantCulture), StringComparison.Ordinal))
            return "heading " + level.ToString(CultureInfo.InvariantCulture);
        return display.Length > 0 ? display : style.Name;
    }

    /// <summary>The level of the headings a style is for, 10 for one that says it is for none.</summary>
    static int? Outlined(OdfStyle? style) => style?.Attribute(Style("default-outline-level")) is not { } said ? null : said.Length == 0 ? 10 : OdfUnits.Whole(said) is >= 1 and <= 10 and var level ? level : null;

    void ReadStyles()
    {
        if (!byOffice && !document.Ours)
        {
            styles.Usual = OdfStyles.OtherScripts;
            OdfBuiltInStyles.Complete(document);
        }
        usualLines = Paragraph(styles.DefaultLook("paragraph", "paragraph"), styles.DefaultLook("paragraph", "text"));
        usualLetters = Letters(styles.DefaultLook("paragraph", "text"));
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        string Sole(string name)
        {
            var result = name;
            for (var i = 2; !names.Add(result); i++)
                result = name + " " + i.ToString(CultureInfo.InvariantCulture);
            return result;
        }
        Named Lines(OdfStyle? style)
        {
            var (p, t) = style != null ? (styles.Look(style, "paragraph"), styles.Look(style, "text")) : (styles.DefaultLook("paragraph", "paragraph"), styles.DefaultLook("paragraph", "text"));
            var name = Sole(style != null ? Called(style, Outlined(style) is <= 9 and var level ? level : null, Usual) : "Normal");
            return new Named { Id = Id(name), Name = name, Source = style, Paragraph = p, Text = t, Lines = Paragraph(p.InLetters(t), t), Letters = Letters(t), Outline = Outlined(style) ?? OdfBuiltInStyles.LevelOf(style) };
        }
        // The style of paragraphs that name none goes first: no other may take its name.
        var usual = styles.Find("paragraph", "Standard") is { Automatic: false } known ? known : null;
        standard = Lines(usual);
        if (usual != null)
            paragraphs[usual.Name] = standard;
        foreach (var style in styles.Common.ToList())
        {
            if (style.Family == "paragraph" && style != usual && style.Name.Length > 0)
                paragraphs[style.Name] = Lines(style);
        }
        foreach (var style in styles.Common.ToList())
        {
            // The style our writer gives the numbers before notes alone is none of Word's.
            if (style.Family != "text" || style.Name.Length == 0 || style.Element.Attribute(Wml.Own + "sign") != null)
                continue;
            var look = styles.Over(OdfLook.Empty, style, "text", withParents: true);
            var called = Called(style, null, UsualLetters);
            var name = Sole(names.Contains(called) ? called + " Char" : called);
            letters[style.Name] = new Named { Id = Id(name), Name = name, Source = style, Paragraph = OdfLook.Empty, Text = look, Lines = PlainLines, Letters = Letters(look, partial: true) };
        }
        // Styles whose paragraphs stand in lists have the indents they get there.
        foreach (var style in paragraphs.Values)
        {
            if (LevelOf(style) is { } level)
                style.Lines.Element(W + "ind")!.ReplaceWith(Indent(Indents(style.Source, style.Paragraph, level, true)));
        }
    }

    Named? ParentOf(OdfStyle? style, Dictionary<string, Named> among) => (styles.Linked || style is { BuiltIn: true }) && style?.Parent is { } parent && among.TryGetValue(parent, out var named) && named.Source != style ? named : null;

    void AddStyles()
    {
        XElement Defined(string type, Named style, Named? parent, XElement? lines, XElement? letters)
        {
            var source = style.Source;
            var next = source?.Attribute(Style("next-style-name")) is { } follows && paragraphs.TryGetValue(follows, out var after) && after != style ? after.Id : null;
            var linked = source?.Attribute(OdfNs.Loext + "linked-style-name") is { } other && (type == "paragraph" ? this.letters : paragraphs).TryGetValue(other, out var twin) ? twin.Id : null;
            if (lines != null)
                Order(lines, ParagraphOrder);
            if (letters != null)
                Order(letters, LetterOrder);
            return new XElement(W + "style", new XAttribute(W + "type", type), style == standard ? new XAttribute(W + "default", 1) : null, new XAttribute(W + "styleId", style.Id),
                new XAttribute(OdfMarks.Called, source?.Name ?? ""), Said("name", style.Name), parent != null ? Said("basedOn", parent.Id) : null, next != null ? Said("next", next) : null, linked != null ? Said("link", linked) : null,
                source?.Attribute(Style("hidden")) == "true" || source?.Attribute(OdfNs.Loext + "hidden") == "true" ? new XElement(W + "semiHidden") : null, new XElement(W + "qFormat"),
                lines is { HasElements: true } or { HasAttributes: true } ? lines : null, letters is { HasElements: true } ? letters : null);
        }
        var defaults = new XElement(W + "docDefaults");
        var (allLetters, allLines) = (Less(new XElement(usualLetters), PlainLetters), LessParagraph(new XElement(usualLines), PlainLines));
        Order(allLetters, LetterOrder);
        Order(allLines, ParagraphOrder);
        defaults.Add(new XElement(W + "rPrDefault", allLetters), new XElement(W + "pPrDefault", allLines.HasElements || allLines.HasAttributes ? allLines : null));
        var root = Root("styles", defaults);
        foreach (var style in paragraphs.Values.Prepend(standard).Distinct())
        {
            var parent = ParentOf(style.Source, paragraphs);
            var below = parent?.Lines ?? usualLines;
            var numbers = Numbered(style);
            if (numbers != null && ListOf(style) is var (_, at))
            {
                // The level's indents stand over those of the styles below.
                below = new XElement(below);
                below.Element(W + "ind")!.ReplaceWith(new XElement(NumberingOf(ListedBy(style)!, SizeOf(style.Text)).Indents[at] ?? Indent((0, 0, 0))));
            }
            var lines = LessParagraph(new XElement(style.Lines), below);
            if (style.Outline is { } level && (parent?.Outline != level))
                lines.Add(Said("outlineLvl", (Math.Min(level, 9) - 1).ToString(CultureInfo.InvariantCulture)));
            if (numbers != null)
                lines.Add(numbers);
            root.Add(Defined("paragraph", style, parent, lines, Less(new XElement(style.Letters), parent?.Letters ?? usualLetters)));
        }
        root.Add(new XElement(W + "style", new XAttribute(W + "type", "character"), new XAttribute(W + "default", 1), new XAttribute(W + "styleId", Id("Default Paragraph Font")), Said("name", "Default Paragraph Font"),
            Said("uiPriority", "1"), new XElement(W + "semiHidden"), new XElement(W + "unhideWhenUsed")));
        root.Add(new XElement(W + "style", new XAttribute(W + "type", "table"), new XAttribute(W + "default", 1), new XAttribute(W + "styleId", Id("Table Normal")), Said("name", "Normal Table"), Said("uiPriority", "99"),
            new XElement(W + "semiHidden"), new XElement(W + "unhideWhenUsed"), new XElement(W + "tblPr", new XElement(W + "tblInd", new XAttribute(W + "w", 0), new XAttribute(W + "type", "dxa")),
                new XElement(W + "tblCellMar", new[] { "top", "left", "bottom", "right" }.Select(s => new XElement(W + s, new XAttribute(W + "w", 0), new XAttribute(W + "type", "dxa")))))));
        foreach (var style in letters.Values)
        {
            var parent = ParentOf(style.Source, letters);
            // What it says itself, not what its parent says for it: said twice, a property would be turned off again.
            root.Add(Defined("character", style, parent, null, Letters(styles.Over(OdfLook.Empty, style.Source!, "text", withParents: false), partial: true)));
        }
        parts.Relate(Main, "styles", StyleSheet);
        parts.Add(StyleSheet, Kind + "styles+xml", root);
        defined = root;
    }

    const string StyleSheet = "/word/styles.xml";
    XElement? defined;

    /// <summary>Word opens no document with more styles (measured with texts of 2,000 to 4,100).</summary>
    const int MostStyles = 4091;

    /// <summary>Leaves out styles where there are more than Word takes: the last ones of those that nothing is in and no other style in use stands on.</summary>
    void SpareStyles()
    {
        var all = defined!.Elements(W + "style").ToList();
        var over = all.Count - MostStyles;
        if (over <= 0)
            return;
        var known = all.GroupBy(s => (string)s.Attribute(W + "styleId")!, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
        var used = new HashSet<string>(StringComparer.Ordinal);
        void Use(string? id)
        {
            for (; id != null && used.Add(id) && known.TryGetValue(id, out var style); id = (string?)style.Element(W + "basedOn")?.Attribute(W + "val"))
                Use((string?)style.Element(W + "link")?.Attribute(W + "val"));
        }
        foreach (var style in all.Where(s => s.Attribute(W + "default") != null))
            Use((string?)style.Attribute(W + "styleId"));
        foreach (var part in parts.Names.Where(n => n != StyleSheet && n.StartsWith("/word/", StringComparison.Ordinal) && n.EndsWith(".xml", StringComparison.Ordinal)))
        {
            using var held = new MemoryStream(parts.Part(part).Bytes);
            foreach (var mark in XElement.Load(held).Descendants().Where(e => e.Name.Namespace == W && e.Name.LocalName is "pStyle" or "rStyle" or "tblStyle"))
                Use((string?)mark.Attribute(W + "val"));
        }
        for (var i = all.Count - 1; i >= 0 && over > 0; i--)
        {
            if (used.Contains((string)all[i].Attribute(W + "styleId")!))
                continue;
            all[i].Remove();
            known.Remove((string)all[i].Attribute(W + "styleId")!);
            over--;
        }
        foreach (var other in defined.Elements(W + "style").SelectMany(s => s.Elements()).Where(e => e.Name.LocalName is "basedOn" or "next" or "link" && !known.ContainsKey((string)e.Attribute(W + "val")!)).ToList())
            other.Remove();
    }

    // What the document as a whole says.

    XElement Theme()
    {
        var font = styles.Family(styles.DefaultLook("paragraph", "text")) ?? "Times New Roman";
        var theme = FreeSlate.Drawing.Theme.Part("Office", font, font);
        if (!byOffice)
        {
            var scheme = theme.Descendants(A + "clrScheme").First();
            foreach (var (link, color) in new[] { ("hlink", "000080"), ("folHlink", "800000") })
                scheme.Element(A + link)?.ReplaceNodes(new XElement(A + "srgbClr", new XAttribute("val", color)));
        }
        return theme;
    }

    void AddFonts()
    {
        const string Table = "/word/fontTable.xml";
        var root = Root("fonts", byOffice || document.Ours ? null : new XAttribute(Wml.Own + "alternatesFirst", 1));
        var known = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var font in byOffice || document.Ours ? styles.Fonts.Values : styles.Named)
        {
            if (font.Family.Length == 0)
                continue;
            if (!known.TryGetValue(font.Family, out var entry))
            {
                string? Own(string name) => document.Ours ? (string?)font.Element.Attribute(W + name) : null;
                // A font nothing was known of stays one.
                if (document.Ours && (Own("unlisted") != null || font is { Generic: null, Pitch: null, Charset: null }) && !font.Element.HasElements && Own("charset") == null)
                    continue;
                var panose = ((string?)font.Element.Attribute(OdfNs.Svg + "panose-1"))?.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(n => byte.TryParse(n, NumberStyles.Integer, CultureInfo.InvariantCulture, out var b) ? b : (byte)0).ToArray();
                var instead = byOffice || document.Ours ? Own("altName") : string.Join(',', OdfFonts.StandIns(font));
                known[font.Family] = entry = new XElement(W + "font", new XAttribute(W + "name", font.Family), instead is { Length: > 0 } ? Said("altName", instead) : null,
                    panose is { Length: 10 } ? Said("panose1", Convert.ToHexString(panose)) : null, Said("charset", Own("charset") ?? (font.Charset == "x-symbol" ? "02" : "00")),
                    Said("family", font.Generic is "roman" or "swiss" or "modern" or "script" or "decorative" ? font.Generic : "auto"), Said("pitch", font.Pitch is "fixed" or "variable" ? font.Pitch : "default"),
                    (Own("usb0") ?? Own("csb0")) != null ? new XElement(W + "sig", new[] { "usb0", "usb1", "usb2", "usb3", "csb0", "csb1" }.Select(n => new XAttribute(W + n, Own(n) ?? "00000000"))) : null);
                root.Add(entry);
            }
            foreach (var uri in font.Element.Descendants(OdfNs.Svg + "font-face-uri"))
            {
                if (document.Bytes(uri) is not { Length: > 32 } bytes)
                    continue;
                var (bold, italic) = ((string?)uri.Attribute(OdfNs.Loext + "font-weight") is "bold" or "700", (string?)uri.Attribute(OdfNs.Loext + "font-style") is "italic" or "oblique");
                var name = (bold, italic) switch { (true, true) => "embedBoldItalic", (true, _) => "embedBold", (_, true) => "embedItalic", _ => "embedRegular" };
                if (entry.Element(W + name) != null)
                    continue;
                // Word hides the first bytes of a font behind a key; one of zeros leaves them as they are.
                var part = parts.Media(bytes, "font", "odttf", "application/vnd.openxmlformats-officedocument.obfuscatedFont");
                entry.Add(new XElement(W + name, new XAttribute(R + "id", parts.Relate(Table, "font", part)), new XAttribute(W + "fontKey", "{00000000-0000-0000-0000-000000000000}")));
            }
            string[] order = ["embedRegular", "embedBold", "embedItalic", "embedBoldItalic"];
            var embedded = entry.Elements().Where(e => e.Name.LocalName.StartsWith("embed", StringComparison.Ordinal)).OrderBy(e => Array.IndexOf(order, e.Name.LocalName)).ToList();
            foreach (var element in embedded)
                element.Remove();
            entry.Add(embedded);
        }
        parts.Relate(Main, "fontTable", Table);
        parts.Add(Table, Kind + "fontTable+xml", root);
    }

    /// <summary>The setting that keeps how Word lays a document out for this engine's own reading.</summary>
    internal const string Compatibility = "WordCompatibility";

    /// <summary>What a document of Word that is read from OpenDocument says of it.</summary>
    internal static readonly string[] UsualCompatibility =
    [
        "compatibilityMode=15", "overrideTableStyleFontSizeAndJustification=1", "enableOpenTypeFeatures=1", "doNotFlipMirrorIndents=1", "differentiateMultirowTableHeaders=1", "useWord2013TrackBottomHyphenation=0",
    ];

    /// <summary>The settings outside of w:compat that are kept with those words, in the order they stand in.</summary>
    internal static readonly string[] OwnSettings = ["noPunctuationKerning", "characterSpacingControl", "strictFirstAndLastChars"];

    readonly string[] compatibility;

    /// <summary>Whether Word lays the document out as it did before Word 2013.</summary>
    readonly bool older;

    /// <summary>Whether it does so as before Word 2010, where drawings turned across their line keep the sides of their box.</summary>
    readonly bool unturned;

    /// <summary>Whether anything in the document may be hyphenated.</summary>
    bool Hyphenating => hyphenating ??= document.Roots.Any(p => p.Descendants(Style("text-properties")).Any(t => (string?)t.Attribute(Fo("hyphenate")) == "true"));
    bool? hyphenating;

    /// <summary>Whether the distance below a paragraph and the one above the next add up; else the wider of the two counts.</summary>
    bool Sums => !byOffice && document.Setting("AddParaTableSpacing") != "false";

    /// <summary>Whether the distance above a paragraph also counts where nothing stands before it on its page, in its cell or frame.</summary>
    bool SpacesStart => byOffice || document.Setting("AddParaTableSpacingAtStart") != "false";

    /// <summary>
    /// Whether nothing of the space above a paragraph counts at the top of the page a break leads to, as in Word since its version of
    /// 2013; and whether what is more than the paragraph before has below it counts there, as in Word before: LibreOffice goes by these
    /// rules in texts that came from Word, which it tells by how they treat tabs beyond the margin (measured with its version 26.8).
    /// </summary>
    bool BreaksDrop => !byOffice && document.Setting("TabOverSpacing") == "true" && document.Setting("TabOverMargin") != "true";
    bool BreaksOverlap => !byOffice && document.Setting("TabOverMargin") == "true" && !Sums;

    /// <summary>Whether a first line that a drawing pushes down has its paragraph's distance above once more below that (measured with LibreOffice).</summary>
    bool Pushes => !byOffice && !document.Ours && document.Setting("AddVerticalFrameOffsets") == "true";

    /// <summary>Whether large letters over several lines reach from the first line's top down to the last one's baseline with all of their ink, below their own baseline too.</summary>
    bool CapitalsReach => !byOffice && document.Configured && document.Setting("DropCapPunctuation") != "true";

    /// <summary>The direction a section, cell or frame gives its text; null where it leaves that to what stands around it.</summary>
    static bool? Runs(OdfLook look) => look[Style("writing-mode")] switch { "rl-tb" or "rl" => true, "lr-tb" or "lr" => false, _ => null };

    void AddSettings()
    {
        var root = Root("settings");
        void On(string name, bool on)
        {
            if (on)
                root.Add(new XElement(W + name));
        }
        On("displayBackgroundShape", pageColor != null);
        On("mirrorMargins", mirrored);
        On("trackRevisions", (string?)document.Body.Element(Text("tracked-changes"))?.Attribute(Text("track-changes")) is not (null or "false") || document.Body.Element(Text("tracked-changes")) is { } said && said.Attribute(Text("track-changes")) == null && said.HasElements);
        var usual = styles.DefaultLook("paragraph", "paragraph");
        // Where nothing is said the default tab stops of packages stand two centimeters apart, those of files of one piece 1.25 (measured with LibreOffice).
        root.Add(Said("defaultTabStop", Twips(OdfUnits.Points(usual[Style("tab-stop-distance")]) is > 1 and var stop ? stop : byOffice || document.Package is not { Flat: false } ? 35.45 : 56.7)));
        On("autoHyphenation", !byOffice && styles.Common.Any(s => s.Family == "paragraph" && styles.Look(s, "text")[Fo("hyphenate")] == "true") || hyphenates);
        var hyphenation = styles.Common.FirstOrDefault(s => s.Family == "paragraph" && s.Name == "Standard") is { } common ? styles.Look(common, "text") : styles.DefaultLook("paragraph", "text");
        if (!byOffice)
        {
            var lines = !document.Ours && styles.Common.FirstOrDefault(s => s.Family == "paragraph" && s.Name == "Standard") is { } first ? styles.Look(first, "paragraph") : usual;
            if (OdfUnits.Whole(lines[Fo("hyphenation-ladder-count")]) is > 0 and < 100 and var most)
                root.Add(Said("consecutiveHyphenLimit", most.ToString(CultureInfo.InvariantCulture)));
            var near = OdfUnits.Whole(hyphenation[OdfNs.Loext + "hyphenation-zone"]) is > 0 and < 10_000 and var zone ? zone : 0;
            if (near > 0 || !document.Ours)
                root.Add(Said("hyphenationZone", near.ToString(CultureInfo.InvariantCulture)));
            On("doNotHyphenateCaps", hyphenation[OdfNs.Loext + "hyphenation-no-caps"] == "true");
        }
        On("evenAndOddHeaders", evenHeaders);
        foreach (var name in OwnSettings)
        {
            var word = compatibility.FirstOrDefault(w => w == name || w.StartsWith(name + "=", StringComparison.Ordinal));
            if (name == "characterSpacingControl")
                root.Add(Said(name, word?.Split('=') is [_, var kind] ? kind : "doNotCompress"));
            else
                On(name, word != null);
        }
        if (NoteSettings("footnote") is { } footnotes)
            root.Add(footnotes);
        if (NoteSettings("endnote") is { } endnotes)
            root.Add(endnotes);
        var compat = new XElement(W + "compat");
        XElement Set(string name, string value) => new(W + "compatSetting", new XAttribute(W + "name", name), new XAttribute(W + "uri", "http://schemas.microsoft.com/office/word"), Val(value));
        if (compatibility.Length > 0)
        {
            // The words of the document this file was made of.
            foreach (var word in compatibility.Where(w => !OwnSettings.Contains(w.Split('=')[0])))
                compat.Add(word.Split('=', 2) is [var name, var value] ? Set(name, value) : new XElement(W + word));
        }
        else
        {
            if (Sums)
                compat.Add(new XElement(W + "doNotUseHTMLParagraphAutoSpacing"));
            if (document.Setting("DoNotJustifyLinesWithManualBreak") == "true" || !byOffice && document.Configured && document.Setting("DoNotJustifyLinesWithManualBreak") == null)
                compat.Add(new XElement(W + "doNotExpandShiftReturn"));
            foreach (var (name, value) in new[] { ("compatibilityMode", "15"), ("overrideTableStyleFontSizeAndJustification", "1"), ("enableOpenTypeFeatures", byOffice ? "0" : "1"), ("doNotFlipMirrorIndents", "1"), ("differentiateMultirowTableHeaders", "1") })
                compat.Add(Set(name, value));
            if (document.Ours)
                compat.Add(Set("useWord2013TrackBottomHyphenation", "0"));
            // How the lines run and break is measured with the program these texts are made with (see LayoutProfile.OpenDocument).
            if (!byOffice && !document.Ours)
            {
                var rules = new List<string> { "1" };
                if (tabsFromIndent)
                    rules.Add("stopsFromIndent");
                // Settings that say much but not this are those of old files, which the programs read as they were meant then.
                if (document.Configured)
                {
                    if (document.Setting("AddExternalLeading") != "true")
                        rules.Add("noLeading");
                    if (document.Setting("PrinterIndependentLayout") is "low-resolution" or "enabled")
                        rules.Add("coarse");
                    if (document.Setting("SmallCapsPercentage66") != "false")
                        rules.Add("smallCaps66");
                    if (document.Setting("UseFormerLineSpacing") != "false")
                        rules.Add("former");
                    if (document.Setting("UseFormerTextWrapping") != "false" && document.Setting("ConsiderTextWrapOnObjPos") != "true")
                        rules.Add("formerWrap");
                    if (document.Setting("IgnoreTabsAndBlanksForLineCalculation") == "true")
                        rules.Add("passBlanks");
                    if (hiddenCounts)
                        rules.Add("hiddenCounts");
                    if (document.Setting("PropLineSpacingShrinksFirstLine") != "true")
                        rules.Add("wholeFirst");
                    if (document.Setting("AddParaSpacingToTableCells") != "true")
                        rules.Add("cellsDropSpace");
                    if (document.Setting("AddParaLineSpacingToTableCells") != "true")
                        rules.Add("cellsDropExtra");
                    if (!SpacesStart)
                        rules.Add("cellsBeginBare");
                    if (document.Setting("CollapseEmptyCellPara") != "true")
                        rules.Add("cellsKeepEnds");
                }
                if (document.Setting("JustifyLinesWithShrinking") == "true")
                    rules.Add("shrink");
                if (BreaksDrop)
                    rules.Add("breaksDrop");
                if (Pushes)
                    rules.Add("pushedKeeps");
                if (document.Setting("TableRowKeep") == "true")
                    rules.Add("rowsKeep");
                if (document.Setting("AdjustTableLineHeightsToGridHeight") == "false")
                    rules.Add("cellsOffGrid");
                if (document.Setting("UseFormerObjectPositioning") == "true")
                    rules.Add("fromBefore");
                if (CapitalsReach)
                    rules.Add("capitalsReach");
                if (document.Setting("ListLabelAlignmentIgnoresDirection") is { } sides ? sides == "true" : document.Configured && document.Former)
                    rules.Add("labelsKeepSides");
                if (document.Setting("TabOverMargin") == "true")
                    rules.Add("tabsPast");
                else if (document.Setting("TabOverSpacing") == "true")
                    rules.Add("tabsReach");
                else if (document.Setting("TabOverflow") == "true" || !document.Configured)
                    rules.Add("tabsFill");
                if (document.Setting("UnbreakableNumberings") == "true")
                    rules.Add("labelsWhole");
                if (document.Setting("MsWordCompTrailingBlanks") == "true")
                    rules.Add("blanksHang");
                if (document.Setting("TabAtLeftIndentForParagraphsInList") != "true")
                    rules.Add("skipIndent");
                if (Notice(forward: false) != null)
                    rules.Add("backward");
                if (document.Body.Elements().Any(OfPage))
                    rules.Add("paged");
                compat.Add(Set("openDocument", string.Join('.', rules)));
            }
        }
        root.Add(compat);
        if (variables.Count > 0)
            root.Add(new XElement(W + "docVars", variables.Select(v => new XElement(W + "docVar", new XAttribute(W + "name", v.Key), Val(v.Value)))));
        root.Add(new XElement(W + "decimalSymbol", Val(".")), new XElement(W + "listSeparator", Val(",")));
        parts.Relate(Main, "settings", "/word/settings.xml");
        parts.Add("/word/settings.xml", Kind + "settings+xml", root);
    }

    /// <summary>The variables of the document that fields show (text:user-field-decl).</summary>
    readonly Dictionary<string, string> variables = new(StringComparer.Ordinal);

    /// <summary>Whether a paragraph of its own accord asks for words to be broken.</summary>
    bool hyphenates;
}
