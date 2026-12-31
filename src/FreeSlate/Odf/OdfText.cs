using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Bidi = FreeSlate.Text.Bidi;

namespace FreeSlate.Odf;

/// <summary>Where a text of a shape stands: whose styles it names, what lies below its own looks, and which part its links belong to.</summary>
sealed class TextPlace
{
    /// <summary>The part of the package that holds the text.</summary>
    public required string Part { get; init; }

    /// <summary>Whether its automatic styles are those of the master pages.</summary>
    public bool Master { get; init; }

    /// <summary>What a paragraph looks like before anything of its own, by the level of its list (0 for one in no list).</summary>
    public required Func<int, (OdfLook Paragraph, OdfLook Text)> Below { get; init; }

    /// <summary>The list style of a text whose lists name none.</summary>
    public XElement? List { get; init; }

    /// <summary>What the text's place says already, by DrawingML's level (0 to 8): the paragraph's and the run's properties.</summary>
    public Func<int, (XElement Paragraph, XElement Run)>? Known { get; init; }

    /// <summary>The color behind the text, which decides the automatic color of its letters.</summary>
    public string? Ground { get; init; }

    /// <summary>What a field of a page says that stands on it: the footer's text, the page's name; null for one the text itself says.</summary>
    public Func<XElement, IEnumerable<XNode>?>? Field { get; init; }

    /// <summary>Whether what no style of the text says of its letters is left unsaid: the table that holds it has a style that decides it.</summary>
    public bool Styled { get; init; }

    /// <summary>The page's number, for the fields that say it.</summary>
    public int Page { get; init; }

    /// <summary>Whether each paragraph stands for a level of its own, as in the texts of masters: no distance to one before it counts.</summary>
    public bool Apart { get; init; }
}

/// <summary>
/// The text of shapes: OpenDocument's paragraphs and lists as DrawingML's paragraphs with levels and bullets. What a paragraph
/// or run looks like is put together from all styles it stands on, and what its place says already is left out.
/// </summary>
sealed class OdfText(OdfDocument document, OfficeParts parts, Func<string, string, XElement?> link)
{
    static readonly XNamespace A = Ns.A, R = Ns.R;

    readonly OdfStyles styles = document.Styles;
    readonly Func<string, string, XElement?> link = link;
    readonly bool byOffice = document.ByOffice;

    /// <summary>Whether neither Office nor this engine wrote the file.</summary>
    readonly bool foreign = !document.ByOffice && !document.Ours;

    /// <summary>Whether the file is one of our own.</summary>
    readonly bool ours = document.Ours;

    /// <summary>
    /// Whether letters are kerned where nothing is said of it: in the drawings and slides of other programs only where the file has no common
    /// style "standard" of its own, so that LibreOffice's counts (measured).
    /// </summary>
    readonly bool kerned = document.ByOffice || document.Ours
        || document.Kind is OdfKind.Presentation or OdfKind.Drawing && document.Styles.Find("graphic", "standard") == null;

    /// <summary>Whether the distances below a paragraph and above the next add up: in Office's files, and where the settings say so. Else the wider one counts.</summary>
    readonly bool sums = document.ByOffice || document.Ours
        || document.Kind == OdfKind.Presentation && (document.Setting("ParagraphSummation") ?? document.Setting("IsSummationOfParagraphs")) == "true";

    /// <summary>
    /// Whether a line break behind a link or field of several lines counts for nothing: LibreOffice reads that from the first view of a package's
    /// settings, where it writes it beside the others.
    /// </summary>
    readonly bool swallows = document.Setting("IgnoreBreakAfterMultilineField") == "true" && document.Package is not { Flat: true };

    /// <summary>What an object that stands in a line becomes there; null for none. It is given a maker of the look the letters around it have.</summary>
    public Func<XElement, Func<XElement>, XElement?>? Held { get; set; }

    /// <summary>Whether paragraphs say which ones of the file they were made of (see <see cref="OdfMarks"/>).</summary>
    public bool Marking { get; set; }

    static XName Fo(string name) => OdfNs.Fo + name;
    static XName Style(string name) => OdfNs.Style + name;
    static XName Text(string name) => OdfNs.Text + name;

    static string Whole(double value) => ((long)Math.Round(value)).ToString(CultureInfo.InvariantCulture);

    /// <summary>The paragraphs of a holder (a text box, a shape, a table cell), at least one.</summary>
    public List<XElement> Paragraphs(XElement holder, TextPlace place)
    {
        var work = new Work(this, place);
        work.Walk(holder);
        if (work.Result.Count == 0)
            work.Paragraph(new XElement(OdfNs.Text + "p"), 0, null, null);
        return work.Result;
    }

    /// <summary>One level of a list style: its element and where the label and the text stand.</summary>
    internal sealed class ListLevel
    {
        public ListLevel(XElement element)
        {
            Element = element;
            var properties = element.Element(Style("list-level-properties"));
            Space = OdfUnits.Points((string?)properties?.Attribute(Text("space-before"))) ?? 0;
            Width = OdfUnits.Points((string?)properties?.Attribute(Text("min-label-width"))) ?? 0;
            Height = OdfUnits.Points((string?)properties?.Attribute(Fo("height")));
            if ((string?)properties?.Attribute(Text("list-level-position-and-space-mode")) == "label-alignment" && properties?.Element(Style("list-level-label-alignment")) is { } alignment)
            {
                Margin = OdfUnits.Points((string?)alignment.Attribute(Fo("margin-left"))) ?? 0;
                Indent = OdfUnits.Points((string?)alignment.Attribute(Fo("text-indent"))) ?? 0;
            }
            Look = OdfLook.Empty.With(element.Element(Style("text-properties")));
        }

        public XElement Element { get; }
        public double Space { get; }
        public double Width { get; }
        public double? Height { get; }

        /// <summary>Where the text and its first line stand, by the newer way of saying it.</summary>
        public double? Margin { get; }
        public double Indent { get; }

        /// <summary>How the label's letters look: the font, size and color.</summary>
        public OdfLook Look { get; }
    }

    static ListLevel? Level(XElement? list, int level) =>
        list?.Elements().FirstOrDefault(l => l.Name.LocalName.StartsWith("list-level-style", StringComparison.Ordinal) && OdfUnits.Whole((string?)l.Attribute(Text("level"))) == level) is { } element ? new ListLevel(element) : null;

    /// <summary>A paragraph's properties with every one of them said (a:pPr, or a level of a list style).</summary>
    /// <param name="level">The level of its list; null where it is in none.</param>
    /// <param name="labelled">Whether the paragraph has the list's label itself: the later ones of an item have none.</param>
    /// <param name="ground">The color behind the text, null where nothing says it.</param>
    XElement Properties(XName name, OdfLook paragraph, OdfLook text, ListLevel? level, bool labelled, int number, string part, double above = 0, string? ground = null)
    {
        var rtl = paragraph[Style("writing-mode")] is "rl-tb" or "rl";
        var (left, first) = (OdfUnits.Points(paragraph[Fo("margin-left")]) ?? 0, OdfUnits.Points(paragraph[Fo("text-indent")]) ?? 0);
        var own = first;
        var strict = !byOffice && !document.Ours;
        // Tab stops are counted from the indent, in a list from the paragraph's own without the list's (measured with LibreOffice).
        var edge = Math.Max(0, left);
        // Where the room for the label begins, and where the words of the first line do unless the label is wider than its room.
        (double Label, double Words)? begins = null;
        if (level != null)
        {
            if (level.Margin is { } margin)
            {
                if (paragraph[Fo("margin-left")] == null || Math.Abs(left) < 0.01)
                    left = margin;
                if (paragraph[Fo("text-indent")] == null || Math.Abs(first) < 0.01)
                    first = level.Indent;
            }
            // The paragraph's places and the list's add up, and the words of the first line stand behind the label, not at the margin
            // of the lines that follow (measured with LibreOffice: fifteen kinds of labels, six indents, two sizes, in boxes and cells; 756 paragraphs).
            else if (strict)
            {
                var start = left + first + level.Space;
                begins = (Math.Max(0, start), start + level.Width);
                (left, first) = (left + level.Space + level.Width, first - level.Width);
            }
            // Office writes the places both ways, and old files say them in the paragraph's style once more: they count once.
            else if (!byOffice && !(Math.Abs(left - level.Space - level.Width) < 0.3 && Math.Abs(first + level.Width) < 0.3 && left > 0.3))
                (left, first) = (left + level.Space + level.Width, first - level.Width);
            // The words begin behind the room of the label where there is none, also where a number is of no kind (measured with LibreOffice).
            if (!labelled && !byOffice || strict && level.Element.Name.LocalName == "list-level-style-number" && Scheme(level.Element) == null)
                first = own;
            else if (!labelled || Faint(level))
                first = 0;
        }
        if (!strict)
            edge = Math.Max(0, left);
        // The first line cannot begin before the text's box; the numbers PowerPoint writes are its own.
        if (left + first < 0 && !byOffice && !document.Ours)
            first = -left;
        var result = new XElement(name, new XAttribute("marL", OdfUnits.Emu(Math.Max(0, left))), new XAttribute("marR", OdfUnits.Emu(Math.Max(0, OdfUnits.Points(paragraph[Fo("margin-right")]) ?? 0))),
            new XAttribute("indent", OdfUnits.Emu(first)),
            new XAttribute("algn", paragraph[Fo("text-align")] switch
            {
                "center" => "ctr",
                "end" => rtl && !document.StartIsLeft ? "l" : "r",
                "start" when document.StartIsLeft => "l",
                "right" => "r",
                "left" => "l",
                "justify" => paragraph[Fo("text-align-last")] == "justify" ? "dist" : "just",
                _ => rtl ? "r" : "l",
            }),
            // LibreOffice reads only a word of its own here, and has 1.25 cm else.
            new XAttribute("defTabSz", OdfUnits.Emu(OdfUnits.Points(paragraph[OdfNs.Loext + "tab-stop-distance"]) is > 0 and var stop ? stop
                : !byOffice && !document.Ours ? 1.25 * 72 / 2.54 : OdfUnits.Points(paragraph[Style("tab-stop-distance")]) is > 0 and var tab ? tab : 72)),
            new XAttribute("rtl", rtl ? 1 : 0));
        if (Math.Abs(edge - Math.Max(0, left)) > 0.01)
            result.Add(new XAttribute(Docx.Wml.Own + "stops", OdfUnits.Emu(edge)));
        // A label no paragraph of its list shows takes its room all the same.
        var unseen = begins != null && !labelled && name == A + "pPr" ? Label(level, true, number, text, part, ground).ToList() : [];
        if (unseen.Exists(e => e.Name.LocalName == "buNone"))
            unseen.Clear();
        if (name == A + "pPr" && begins is var (label, words) && (unseen.Count > 0 || Math.Abs(own) > 0.01))
            result.Add(new XAttribute(Docx.Wml.Own + "label", OdfUnits.Emu(label)), new XAttribute(Docx.Wml.Own + "words", OdfUnits.Emu(words)));
        // Where a label stands in the room it has, which DrawingML has no word for (measured with LibreOffice).
        if (strict && labelled && (string?)level?.Element.Element(Style("list-level-properties"))?.Attribute(Fo("text-align")) switch { "center" => "ctr", "end" or "right" => "r", _ => null } is { } side)
            result.Add(new XAttribute(Docx.Wml.Own + "signAlign", side));
        if (paragraph[Style("vertical-align")] is { } vertical && vertical switch { "top" => "t", "middle" => "ctr", "bottom" => "b", "baseline" => "base", _ => null } is { } align)
            result.Add(new XAttribute("fontAlgn", align));
        if (paragraph[Style("punctuation-wrap")] is { } hanging)
            result.Add(new XAttribute("hangingPunct", hanging == "hanging" ? 1 : 0));
        if (paragraph[Style("line-break")] == "normal")
            result.Add(new XAttribute("eaLnBrk", 0));

        XElement Spacing(string which, string? value) => new(A + which, OdfUnits.Percent(value) is { } share
            ? new XElement(A + "spcPct", new XAttribute("val", Whole(share * 100000))) : new XElement(A + "spcPts", new XAttribute("val", Whole(Math.Clamp(OdfUnits.Points(value) ?? 0, 0, 1584) * 100))));
        var height = paragraph[Fo("line-height")];
        var size = OdfUnits.Points(text[Fo("font-size")]) ?? 18;
        if (height is null or "normal" && OdfUnits.Points(paragraph[Style("line-height-at-least")]) is { } least && least > size * 1.2)
            height = OdfUnits.PointText(least);
        else if (height is null or "normal" && OdfUnits.Points(paragraph[Style("line-spacing")]) is > 0 and var lead)
            height = OdfUnits.PointText(size * 1.17 + lead);
        result.Add(Spacing("lnSpc", height is null or "normal" ? "100%" : height));
        result.Add(Spacing("spcBef", document.Ours && paragraph[A + "spcBef"] is { } before ? before : OdfUnits.PointText(Math.Max(0, (OdfUnits.Points(paragraph[Fo("margin-top")]) ?? 0) - above))));
        result.Add(Spacing("spcAft", document.Ours && paragraph[A + "spcAft"] is { } after ? after : OdfUnits.PointText(OdfUnits.Points(paragraph[Fo("margin-bottom")]) ?? 0)));
        result.Add(Label(level, labelled && paragraph[Text("enable-numbering")] != "false", number, text, part, ground));
        var stops = paragraph.Child(Style("tab-stops"))?.Elements(Style("tab-stop")).ToList();
        if (stops is { Count: > 0 })
        {
            result.Add(new XElement(A + "tabLst", stops.Take(32).Select(s => new XElement(A + "tab", new XAttribute("pos", OdfUnits.Emu(Math.Max(0, (OdfUnits.Points((string?)s.Attribute(Style("position"))) ?? 0) + edge))),
                new XAttribute("algn", (string?)s.Attribute(Style("type")) switch { "center" => "ctr", "right" => "r", "char" => "dec", _ => "l" })))));
        }
        if (unseen.Count > 0)
        {
            result.Add(new XElement(A + "extLst", new XElement(A + "ext", new XAttribute("uri", Pptx.TextRenderer.UnseenLabel),
                new XElement(Docx.Wml.Own + "label", new XAttribute(XNamespace.Xmlns + "fs", Docx.Wml.Own.NamespaceName), unseen))));
        }
        return result;
    }

    /// <summary>Whether a list's label is set so small that nobody sees it: DrawingML has none below a quarter of the text's size.</summary>
    static bool Faint(ListLevel level) => OdfUnits.Percent((string?)level.Element.Element(Style("text-properties"))?.Attribute(Fo("font-size"))) is < 0.1;

    /// <summary>
    /// What an empty paragraph in a list of another program's file has to know of the list's sign, which its line is as high as, also where it is not
    /// shown: the share of the letters' size and the font. Numbers have the letters' own font (measured with LibreOffice).
    /// </summary>
    IEnumerable<XAttribute> Sign(ListLevel level)
    {
        if (level.Element.Name.LocalName == "list-level-style-image" || level.Element.Name.LocalName == "list-level-style-number" && Scheme(level.Element) == null)
            yield break;
        yield return new XAttribute(Docx.Wml.Own + "signSize", Whole((OdfUnits.Percent((string?)level.Element.Element(Style("text-properties"))?.Attribute(Fo("font-size"))) ?? 0.45) * 100000));
        if (level.Element.Name.LocalName == "list-level-style-bullet" && Font(level) is { Length: > 0 } font)
            yield return new XAttribute(Docx.Wml.Own + "signFont", font);
    }

    /// <summary>The font a bullet's list level names, by itself or by its letters' style.</summary>
    string? Font(ListLevel level) => styles.Family(level.Look) ?? ((string?)level.Element.Attribute(Text("style-name")) is { } named ? styles.Family(styles.Look("text", named, "text")) : null);

    /// <summary>The label of a paragraph in a list: its color, size and font, and the bullet, number or picture itself.</summary>
    IEnumerable<XElement> Label(ListLevel? level, bool labelled, int number, OdfLook text, string part, string? ground)
    {
        if (level == null || !labelled || Faint(level))
        {
            yield return new XElement(A + "buNone");
            yield break;
        }
        var look = level.Look;
        var element = level.Element;
        XElement? sign = null;
        string? font = null;
        var scale = 1.0;
        switch (element.Name.LocalName)
        {
            case "list-level-style-bullet":
                var bullet = (string?)element.Attribute(Text("bullet-char")) ?? "";
                font = Font(level);
                if (OdfSymbols.Bullet(bullet, font) is var (common, other, larger) && other != null)
                    (bullet, font, scale) = (common, other.Length == 0 ? null : other, larger);
                if (bullet.Trim().Length > 0 || bullet.Length > 0 && bullet[0] >= 0xE000)
                    sign = new XElement(A + "buChar", new XAttribute("char", bullet));
                break;
            case "list-level-style-number":
                var scheme = Scheme(element);
                if (scheme != null)
                    sign = new XElement(A + "buAutoNum", new XAttribute("type", scheme), number > 1 ? new XAttribute("startAt", Math.Clamp(number, 1, 32767)) : null);
                // The numbers of other programs' files have the letters' font whatever the level says (measured with LibreOffice).
                font = !foreign && (look[Fo("font-family")] != null || look[Style("font-name")] != null) ? styles.Family(look) : null;
                break;
            case "list-level-style-image":
                if (document.Bytes(element) is { } bytes && OdfPictures.Blip(parts, part, bytes) is { } blip)
                    sign = new XElement(A + "buBlip", blip);
                break;
        }
        if (sign == null)
        {
            yield return new XElement(A + "buNone");
            yield break;
        }
        // A label without a color of its own is black or white by its ground, whatever color the letters have, but in the files of Office, where it is
        // colored as they are (measured with LibreOffice: bullets and numbers beside letters colored by paragraphs, spans and both, on light and dark shapes).
        var color = look[Style("use-window-font-color")] == "true" ? null : OdfUnits.Color(look[Fo("color")]);
        yield return color == null && (byOffice || document.Ours || sign.Name.LocalName == "buBlip") ? new XElement(A + "buClrTx") : new XElement(A + "buClr", OdfPaint.Color(color ?? Automatic(ground)));
        var size = element.Element(Style("text-properties"))?.Attribute(Fo("font-size"))?.Value;
        // Only a share counts for other programs' shapes, and none said means 45 % (measured with LibreOffice).
        if (!byOffice && !document.Ours && OdfUnits.Percent(size) == null)
            size = "45%";
        if (sign.Name.LocalName == "buBlip" && level.Height is { } height)
            size = OdfUnits.PercentText(Pictured(height, OdfUnits.Points(text[Fo("font-size")]) ?? 18));
        yield return OdfUnits.Percent(size) is { } share ? new XElement(A + "buSzPct", new XAttribute("val", Whole(Math.Clamp(share * scale, 0.25, 4) * 100000)))
            : OdfUnits.Points(size) is { } points ? new XElement(A + "buSzPts", new XAttribute("val", Whole(Math.Clamp(points * scale, 1, 4000) * 100))) : new XElement(A + "buSzPct", new XAttribute("val", Whole(scale * 100000)));
        yield return font is { Length: > 0 } ? new XElement(A + "buFont", new XAttribute("typeface", font), look[Style("font-charset")] == "x-symbol" ? new XAttribute("charset", 2) : null) : new XElement(A + "buFontTx");
        yield return sign;
    }

    /// <summary>The share of the letters' size at which a picture that stands for a bullet is so high: at all of it, it is as high as 0.7 of them.</summary>
    static double Pictured(double height, double letters) => Math.Clamp(height / (0.7 * letters), 0.25, 4);

    /// <summary>DrawingML's name for a way of numbering, the next like it where it has none; null for no number.</summary>
    static string? Scheme(XElement level)
    {
        var (before, after) = (((string?)level.Attribute(Style("num-prefix")) ?? "").Trim(), ((string?)level.Attribute(Style("num-suffix")) ?? "").Trim());
        var frame = before.EndsWith('(') && after.StartsWith(')') ? "ParenBoth" : after.StartsWith(')') ? "ParenR" : after.StartsWith('.') || after.Length > 0 ? "Period" : "Plain";
        var framed = frame == "Plain" ? "Period" : frame;
        var format = (string?)level.Attribute(Style("num-format")) ?? "";
        // The kinds without a letter of their own are named by their first numbers ("一, 二, 三, ...").
        return format switch
        {
            "" => null,
            "a" => "alphaLc" + framed,
            "A" => "alphaUc" + framed,
            "i" => "romanLc" + framed,
            "I" => "romanUc" + framed,
            ['①', ..] => "circleNumDbPlain",
            ['⒈', ..] => "arabicDbPeriod",
            ['１', ..] => frame == "Period" ? "arabicDbPeriod" : "arabicDbPlain",
            ['一', ..] => after == "．" ? "ea1JpnChsDbPeriod" : frame == "Period" ? "ea1JpnKorPeriod" : "ea1JpnKorPlain",
            ['א', ..] => "hebrew2Minus",
            ['أ' or 'ا', ..] => format.Contains('ت', StringComparison.Ordinal) ? "arabic1Minus" : "arabic2Minus",
            ['ก', ..] => "thaiAlpha" + framed,
            ['๑', ..] => "thaiNum" + framed,
            ['अ', ..] => "hindiAlphaPeriod",
            ['क', ..] => "hindiAlpha1Period",
            ['१', ..] => frame == "ParenR" ? "hindiNumParenR" : "hindiNumPeriod",
            _ => "arabic" + frame,
        };
    }

    /// <summary>A run's properties with every one of them said.</summary>
    /// <param name="script">"" for the Latin side of the look, "-asian" or "-complex" for letters of those scripts.</param>
    public XElement Run(XName name, OdfLook look, string? ground, string script = "")
    {
        string? Scripted(string property) => script.Length == 0 ? look[Fo(property)] : look[Style(property + script)] ?? look[Fo(property)];
        var size = OdfUnits.Points(Scripted("font-size")) ?? 18;
        var result = new XElement(name);
        var (language, country) = (Scripted("language"), Scripted("country"));
        if (language is { Length: > 0 } and not ("none" or "zxx"))
            result.Add(new XAttribute("lang", country is { Length: > 0 } and not "none" ? language + "-" + country : language));
        result.Add(new XAttribute("sz", Whole(Math.Clamp(size, 1, 4000) * 100)));
        result.Add(new XAttribute("b", Bold(Scripted("font-weight")) ? 1 : 0));
        result.Add(new XAttribute("i", Scripted("font-style") is "italic" or "oblique" ? 1 : 0));
        result.Add(new XAttribute("u", Underline(look)));
        result.Add(new XAttribute("strike", look[Style("text-line-through-style")] is { } through && through != "none" || look[Style("text-line-through-type")] is "single" or "double"
            ? look[Style("text-line-through-type")] == "double" ? "dblStrike" : "sngStrike" : "noStrike"));
        // Kerning is that of letters of every size there (measured with LibreOffice).
        var kerning = look[Style("letter-kerning")];
        result.Add(new XAttribute("kern", !(kerning != null ? kerning == "true" : kerned) ? 0 : byOffice || document.Ours && (kerning == null || size >= 12) ? 1200 : 100));
        result.Add(new XAttribute("cap", look[Fo("font-variant")] == "small-caps" ? "small" : look[Fo("text-transform")] == "uppercase" ? "all" : "none"));
        result.Add(new XAttribute("spc", Whole(Math.Clamp(OdfUnits.Points(look[Fo("letter-spacing")]) ?? 0, -4000, 4000) * 100)));
        var raised = look[Style("text-position")];
        if (byOffice || document.Ours || Script(raised) is not var (rise, share, even))
            result.Add(new XAttribute("baseline", Whole(Raised(raised) * 100000)));
        else
        {
            // PowerPoint has one size for raised letters; how large these are and whether they reach as high or deep as the others stands beside it.
            result.Add(new XAttribute("baseline", Whole(rise * 100000)));
            if (Math.Abs(share - (rise == 0 ? 1 : 2 / 3.0)) > 0.001)
                result.Add(new XAttribute(Pptx.TextRenderer.RaisedSize, Whole(share * 100000)));
            if (even)
                result.Add(new XAttribute(Pptx.TextRenderer.RaisedEvenly, 1));
        }

        var automatic = look[Style("use-window-font-color")] == "true" || OdfUnits.Color(look[Fo("color")]) == null;
        var color = !automatic ? OdfUnits.Color(look[Fo("color")])! : Automatic(ground);
        var opacity = automatic ? 1 : OdfUnits.Percent(look[OdfNs.Loext + "opacity"]) ?? 1;
        if (look[Style("text-outline")] == "true")
        {
            // Hollow letters: their outline alone in the text's color.
            result.Add(new XElement(A + "ln", new XAttribute("w", OdfUnits.Emu(Math.Max(0.25, size / 40))), new XElement(A + "solidFill", OdfPaint.Color(color, opacity))));
            result.Add(new XElement(A + "solidFill", OdfPaint.Color("FFFFFF")));
        }
        else
            result.Add(new XElement(A + "solidFill", OdfPaint.Color(color, opacity)));
        if (Shadow(look[Fo("text-shadow")]) is { } shadow)
            result.Add(new XElement(A + "effectLst", shadow));
        else if (OdfUnits.Points(look[OdfNs.Loext + "glow-text-radius"]) is > 0 and var glow)
        {
            result.Add(new XElement(A + "effectLst", new XElement(A + "glow", new XAttribute("rad", OdfUnits.Emu(glow)),
                OdfPaint.Color(OdfUnits.Color(look[OdfNs.Loext + "glow-text-color"]) ?? "000000", 1 - (OdfUnits.Percent(look[OdfNs.Loext + "glow-text-transparency"]) ?? 0)))));
        }
        if (OdfUnits.Color(look[Fo("background-color")]) is { } behind)
            result.Add(new XElement(A + "highlight", OdfPaint.Color(behind)));
        result.Add(OdfUnits.Color(look[Style("text-underline-color")]) is { } line ? new XElement(A + "uFill", new XElement(A + "solidFill", OdfPaint.Color(line))) : new XElement(A + "uFillTx"));
        foreach (var (element, side) in new[] { ("latin", ""), ("ea", "-asian"), ("cs", "-complex") })
        {
            if (styles.Family(look, side) is { Length: > 0 } family)
                result.Add(new XElement(A + element, new XAttribute("typeface", family), element == "latin" && look[Style("font-charset")] == "x-symbol" ? new XAttribute("charset", 2) : null));
        }
        return result;
    }

    /// <summary>The properties of a run at a place.</summary>
    XElement Run(XName name, OdfLook look, TextPlace place, string script)
    {
        var result = Run(name, look, place.Ground, script);
        if (!place.Styled)
            return result;
        void Left(string attribute, params ReadOnlySpan<string> properties)
        {
            foreach (var property in properties)
            {
                if (look[Fo(property)] != null || look[Style(property)] != null)
                    return;
            }
            result.Attribute(attribute)?.Remove();
            result.Element(A + attribute)?.Remove();
        }
        Left("sz", "font-size");
        Left("b", "font-weight");
        Left("i", "font-style");
        Left("u", "text-underline-style", "text-underline-type");
        Left("strike", "text-line-through-style", "text-line-through-type");
        Left("kern", "letter-kerning");
        Left("cap", "font-variant", "text-transform");
        Left("spc", "letter-spacing");
        Left("baseline", "text-position");
        Left("solidFill", "color", "use-window-font-color");
        Left("uFillTx", "text-underline-color");
        return result;
    }

    static bool Bold(string? weight) => weight == "bold" || OdfUnits.Number(weight) is >= 600;

    static string Underline(OdfLook look)
    {
        var (style, type) = (look[Style("text-underline-style")], look[Style("text-underline-type")]);
        if (style is null or "none" && type is null or "none")
            return "none";
        var heavy = look[Style("text-underline-width")] is "bold" or "thick" or "medium" || OdfUnits.Points(look[Style("text-underline-width")]) is > 1.5;
        var both = type == "double";
        return style switch
        {
            "dotted" => heavy ? "dottedHeavy" : "dotted",
            "dash" => heavy ? "dashHeavy" : "dash",
            "long-dash" => heavy ? "dashLongHeavy" : "dashLong",
            "dot-dash" => heavy ? "dotDashHeavy" : "dotDash",
            "dot-dot-dash" => heavy ? "dotDotDashHeavy" : "dotDotDash",
            "wave" => both ? "wavyDbl" : heavy ? "wavyHeavy" : "wavy",
            _ => both ? "dbl" : heavy ? "heavy" : look[Style("text-underline-mode")] == "skip-white-space" ? "words" : "sng",
        };
    }

    /// <summary>
    /// How far letters are raised or lowered and how large they are, as shares of the size around them, in the shapes of other programs;
    /// whether they reach as high as those, or as deep, which their font decides. Without a size of their own they have 58 % (measured
    /// with LibreOffice).
    /// </summary>
    static (double Rise, double Size, bool Evenly)? Script(string? position)
    {
        if (position?.Split(' ', StringSplitOptions.RemoveEmptyEntries) is not { Length: > 0 } said)
            return null;
        var size = said.Length > 1 && OdfUnits.Percent(said[1]) is > 0 and var own ? own : 0.58;
        var rise = said[0] switch { "super" => 1, "sub" => -1, _ => OdfUnits.Percent(said[0]) ?? 0 };
        if (said[0] is "super" or "sub" || Math.Abs(rise) > 1)
            return ((rise > 0 ? 0.8 : -0.2) * (1 - size), size, true);
        return rise == 0 && said.Length < 2 ? null : (rise, size, false);
    }

    /// <summary>How far a text is raised or lowered, as a share of its size.</summary>
    static double Raised(string? position)
    {
        var first = position?.Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault();
        return first switch { null => 0, "super" => 0.3, "sub" => -0.25, _ => OdfUnits.Percent(first) ?? 0 };
    }

    static XElement? Shadow(string? shadow)
    {
        if (shadow is null or "none" or "")
            return null;
        var said = shadow.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var lengths = said.Select(s => OdfUnits.Points(s)).Where(p => p != null).Select(p => p!.Value).ToList();
        var color = said.Select(s => OdfUnits.Color(s)).FirstOrDefault(c => c != null);
        var (x, y) = lengths.Count >= 2 ? (lengths[0], lengths[1]) : (1, 1);
        // Letters with a shadow and nothing said of it but that they have one: the one Office's button gives.
        return color == null ? new XElement(A + "outerShdw", new XAttribute("blurRad", 38100), new XAttribute("dist", 38100), new XAttribute("dir", 2700000), new XAttribute("algn", "tl"), OdfPaint.Color("000000", 0.43137))
            : new XElement(A + "outerShdw", new XAttribute("blurRad", OdfUnits.Emu(lengths.Count > 2 ? lengths[2] : 0)), new XAttribute("dist", OdfUnits.Emu(Math.Sqrt(x * x + y * y))),
                new XAttribute("dir", (long)Math.Round((Math.Atan2(y, x) * 180 / Math.PI + 360) % 360 * 60000)), new XAttribute("algn", "tl"), OdfPaint.Color(color));
    }

    /// <summary>The automatic color of letters and labels: black, or white on a dark ground, which is another one in the files of Office.</summary>
    string Automatic(string? ground) => byOffice || document.Ours ? Contrast(ground)
        : ground is { Length: 6 } && Docx.Layout.ParagraphLayout.DarkAsOpenDocument(FreeSlate.Drawing.RgbColor.FromHex(ground)) ? "FFFFFF" : "000000";

    /// <summary>The automatic color of letters in the files of Office: black, or white on a dark ground.</summary>
    static string Contrast(string? ground)
    {
        if (ground is not { Length: 6 })
            return "000000";
        int Part(int at) => int.Parse(ground.AsSpan(at, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        return (Part(4) * 29 + Part(2) * 151 + Part(0) * 76) >> 8 <= 60 ? "FFFFFF" : "000000";
    }

    /// <summary>A level of a master's or a presentation's text styles (a:lvl1pPr …), every property said.</summary>
    /// <param name="list">The list style of the level's look, where it has one: the text's own lists name theirs.</param>
    public XElement Styled(int level, OdfLook paragraph, OdfLook text, XElement? list, string part)
    {
        var name = A + $"lvl{level.ToString(CultureInfo.InvariantCulture)}pPr";
        var result = Properties(name, paragraph, text, Level(list, level), labelled: true, 1, part);
        result.Add(Run(A + "defRPr", text, null));
        result.Element(A + "defRPr")!.Attribute("lang")?.Remove();
        return result;
    }

    static readonly Dictionary<string, string> Groups = new(StringComparer.Ordinal)
    {
        ["buClr"] = "bullet color", ["buClrTx"] = "bullet color", ["buSzPct"] = "bullet size", ["buSzPts"] = "bullet size", ["buSzTx"] = "bullet size", ["buFont"] = "bullet font", ["buFontTx"] = "bullet font",
        ["buNone"] = "bullet", ["buChar"] = "bullet", ["buAutoNum"] = "bullet", ["buBlip"] = "bullet",
        ["noFill"] = "fill", ["solidFill"] = "fill", ["gradFill"] = "fill", ["uFill"] = "underline fill", ["uFillTx"] = "underline fill",
    };

    static string Group(XElement element) => Groups.GetValueOrDefault(element.Name.LocalName, element.Name.LocalName);

    /// <summary>What properties say beyond what their place says already.</summary>
    public static XElement Less(XElement all, XElement? known)
    {
        if (known == null)
            return all;
        foreach (var attribute in all.Attributes().ToList())
        {
            if (known.Attribute(attribute.Name)?.Value == attribute.Value)
                attribute.Remove();
        }
        // An attribute only the place says would shine through: the value it stands for when nobody says it.
        foreach (var child in all.Elements().ToList())
        {
            if (known.Elements().FirstOrDefault(k => Group(k) == Group(child)) is { } same && XNode.DeepEquals(same, child))
                child.Remove();
        }
        return all;
    }

    /// <summary>
    /// The script a letter belongs to, as OpenDocument tells them apart; null for blanks, signs and symbols that go with the letters before them.
    /// Digits and the signs of ASCII and Latin 1 are Latin wherever they stand (measured with LibreOffice).
    /// </summary>
    internal static string? Script(Rune rune) => rune.Value switch
    {
        <= ' ' or 0xA0 or 0xB2 or 0xB3 or 0xB9 or >= 0x0300 and <= 0x036F => null,
        < 0x0590 => "",
        <= 0x109F or >= 0x1200 and <= 0x139F or >= 0x1780 and <= 0x18AF or >= 0x1900 and <= 0x1CFF or >= 0x2D30 and <= 0x2D7F or >= 0xA4D0 and <= 0xA4FF
            or >= 0xFB1D and <= 0xFDFF or >= 0xFE70 and <= 0xFEFE or >= 0x10800 and <= 0x10FFF or >= 0x1E800 and <= 0x1EFFF => "-complex",
        >= 0x1100 and <= 0x11FF or >= 0x2E80 and <= 0x4DBF or >= 0x4E00 and <= 0xA4CF or >= 0xA960 and <= 0xA97F or >= 0xAC00 and <= 0xD7FF or >= 0xF900 and <= 0xFAFF
            or >= 0xFE30 and <= 0xFE4F or >= 0xFF00 and <= 0xFFEF or >= 0x1F200 and <= 0x1F2FF or >= 0x20000 and <= 0x3FFFF => "-asian",
        // Letters that look like signs: raised and lowered ones, those of units and Braille.
        0x2071 or 0x207F or >= 0x2090 and <= 0x209C or 0x2126 or 0x212A or 0x212B or 0x2132 or 0x214E or >= 0x2800 and <= 0x28FF => "",
        >= 0x2000 and <= 0x2BFF or >= 0x2E00 and <= 0x2E7F or >= 0x4DC0 and <= 0x4DFF or >= 0xA700 and <= 0xA71F or >= 0xE000 and <= 0xF8FF or >= 0xFE00 and <= 0xFE6F
            or >= 0xFEFF and <= 0xFFFF or >= 0x1D000 and <= 0x1D7FF or >= 0x1F000 and <= 0x1FBFF => null,
        _ => "",
    };

    /// <summary>
    /// Which letters of a text of this engine's own files stand in a run from right to left where the file does not say it: those whose script
    /// runs so, and the blanks, digits and signs beside them; between letters of both ways these run with the paragraph. Blanks in a row part
    /// the text, as they do in the file, and run with what stands before them.
    /// </summary>
    internal static bool[] Turned(string text, bool backwards)
    {
        var result = new bool[text.Length];
        bool? before = null;
        var (open, at) = (0, 0);
        foreach (var rune in text.EnumerateRunes())
        {
            var end = at + rune.Utf16SequenceLength;
            if (rune.Value == ' ' && at > 0 && text[at - 1] == ' ')
            {
                if (at > open)
                    Array.Fill(result, before ?? (open > 0 && text.AsSpan(open, at - open).Trim(' ').IsEmpty ? result[open - 1] : backwards), open, at - open);
                result[at] = result[at - 1];
                (before, open, at) = (null, end, end);
                continue;
            }
            if (WayOf(rune) is { } turns)
            {
                Array.Fill(result, (before ?? turns) == turns ? turns : backwards, open, at - open);
                Array.Fill(result, turns, at, end - at);
                (before, open) = (turns, end);
            }
            at = end;
        }
        Array.Fill(result, before ?? backwards, open, text.Length - open);
        return result;
    }

    /// <summary>Whether a letter runs from right to left whatever stands beside it (true) or from left to right (false); null for blanks, digits and signs.</summary>
    internal static bool? WayOf(Rune rune) => rune.Value is >= 0x0590 and <= 0x08FF or >= 0xFB1D and <= 0xFEFF ? true : rune.Value < 0x80 && !Rune.IsLetter(rune) || Script(rune) == null ? null : false;

    /// <summary>How a letter of a paragraph with letters that run from the right stands: as its style says, with the letters that run from the right, as one of Asia among these, or as a sign behind them.</summary>
    internal const char Forward = ' ', Backward = 'r', AsianBackward = 'a', Behind = 'b';

    /// <summary>
    /// How the letters of a paragraph stand: what runs from the right (UAX #9) is written in the font of complex scripts, digits too, but for the letters of
    /// Asia, and so are the blanks and signs that stand behind such letters or before the first of them (measured with LibreOffice).
    /// </summary>
    /// <param name="shown">
    /// What fields show, where it begins and ends: it stands for one sign and is a text of its own, from right to left where the paragraph or its place is.
    /// </param>
    internal static char[] Ways(string text, bool backwards, IReadOnlyCollection<KeyValuePair<int, int>>? shown = null)
    {
        if (shown is { Count: > 0 })
        {
            var signs = text.ToCharArray();
            foreach (var (from, to) in shown)
                signs.AsSpan(from..to).Fill('\uFFFC');
            var around = Ways(new string(signs), backwards);
            foreach (var (from, to) in shown)
                Ways(text[from..to], backwards || around[from] == Backward).CopyTo(around, from);
            return around;
        }
        var levels = Bidi.LevelsOfLines(text, backwards, []);
        var ways = new char[text.Length];
        for (var i = 0; i < text.Length;)
        {
            // Digits run with the letters right beside them.
            var (end, latin) = (i, false);
            for (; end < text.Length && levels[end] == levels[i]; end++)
                latin |= Bidi.Classify(char.IsHighSurrogate(text[end]) && end + 1 < text.Length && char.IsLowSurrogate(text[end + 1]) ? char.ConvertToUtf32(text[end], text[end + 1]) : text[end]) == Bidi.Type.L;
            Array.Fill(ways, levels[i] % 2 == 1 || levels[i] == 2 && !latin ? Backward : Forward, i, end - i);
            i = end;
        }
        var (before, first) = (Forward, text.Length);
        for (var i = 0; i < text.Length;)
        {
            var sign = Rune.TryGetRuneAt(text, i, out var rune) && Script(rune) == null && text[i] >= ' ';
            var end = i + Math.Max(1, rune.Utf16SequenceLength);
            if (!sign)
                first = Math.Min(first, i);
            else if (ways[i] == Forward && before is Backward or Behind)
                ways.AsSpan(i, end - i).Fill(Behind);
            if (ways[i] == Backward && !sign && Script(rune) == "-asian")
                ways.AsSpan(i, end - i).Fill(AsianBackward);
            before = ways[i];
            i = end;
        }
        // Those that begin the text go with the first letters behind them.
        if (first < text.Length && ways[first] == Backward)
            ways.AsSpan(0, first).Replace(Forward, Behind);
        return ways;
    }

    /// <summary>The paragraphs of one text, one after the other: the numbers of its lists run through it.</summary>
    sealed class Work(OdfText text, TextPlace place)
    {
        public List<XElement> Result { get; } = [];

        readonly Dictionary<string, int[]> lists = new(StringComparer.Ordinal);
        int[] counters = new int[11];
        string? running;

        /// <summary>What DrawingML itself would count to at each level: the scheme and the last number.</summary>
        readonly (string? Scheme, int Start, int Count)[] counted = new (string?, int, int)[10];
        double below;

        public void Walk(XElement holder)
        {
            foreach (var child in holder.Elements())
            {
                if (child.Name == Text("p") || child.Name == Text("h"))
                    Paragraph(child, 0, null, null);
                else if (child.Name == Text("list"))
                    List(child, 1, null);
                else if (child.Name == Text("section") || child.Name == Text("numbered-paragraph"))
                    Walk(child);
            }
        }

        void List(XElement list, int depth, XElement? outer)
        {
            var style = text.styles.List((string?)list.Attribute(Text("style-name")), place.Master) ?? outer ?? place.List;
            if (depth == 1)
            {
                var name = (string?)list.Attribute(Text("style-name"));
                if ((string?)list.Attribute(Text("continue-list")) is { } before && lists.TryGetValue(before, out var kept))
                    counters = kept;
                else if ((string?)list.Attribute(Text("continue-numbering")) != "true" && !(text.byOffice && Same(running, name)))
                    counters = new int[11];
                running = name;
                if ((string?)list.Attribute(OdfNs.Xml + "id") is { } id)
                    lists[id] = counters;
            }
            foreach (var item in list.Elements())
            {
                var header = item.Name == Text("list-header");
                if (!header && item.Name != Text("list-item"))
                    continue;
                var first = !header;
                foreach (var child in item.Elements())
                {
                    if (child.Name == Text("p") || child.Name == Text("h"))
                    {
                        Paragraph(child, Math.Min(depth, 9), style, first ? item : null);
                        first = false;
                    }
                    else if (child.Name == Text("list"))
                        List(child, depth + 1, style);
                }
            }
        }

        /// <summary>Whether two lists of a file by Office, which writes each paragraph as a list of its own, are one list.</summary>
        bool Same(string? a, string? b)
        {
            if (a == b)
                return true;
            string? Said(string? name) => text.styles.List(name, place.Master) is { } list ? string.Concat(list.Elements().Select(e => e.ToString(SaveOptions.DisableFormatting))) : null;
            return Said(a) is { } one && one == Said(b);
        }

        /// <param name="depth">The level of its list, from 1; 0 for one in no list.</param>
        /// <param name="item">The list's item whose label the paragraph has; null for none.</param>
        public void Paragraph(XElement p, int depth, XElement? list, XElement? item)
        {
            var styles = text.styles;
            var (paragraph, look) = place.Below(depth);
            var style = styles.Find("paragraph", (string?)p.Attribute(Text("style-name")), place.Master);
            if (style != null)
            {
                paragraph = styles.Over(paragraph, style, "paragraph", withParents: true);
                look = styles.Over(look, style, "text", withParents: true);
            }
            var level = depth > 0 ? Level(list, depth) : null;
            var number = 1;
            if (item != null && level != null)
            {
                if (OdfUnits.Whole((string?)item.Attribute(Text("start-value"))) is { } set)
                    counters[depth] = set;
                else if (counters[depth] == 0)
                    counters[depth] = OdfUnits.Whole((string?)level.Element.Attribute(Text("start-value"))) ?? 1;
                else
                    counters[depth]++;
                number = counters[depth];
                for (var i = depth + 1; i < counters.Length; i++)
                    counters[i] = 0;
            }
            var pPr = text.Properties(A + "pPr", paragraph, look, level, item != null || depth == 0, number, place.Part, below, place.Ground);
            below = text.sums || place.Apart ? 0 : OdfUnits.Points(paragraph[Fo("margin-bottom")]) ?? 0;
            Count(pPr, Math.Max(0, depth - 1), number);
            var ground = place.Ground;
            var runs = new Runs(text, place, look);
            runs.Inline(p, look, null);
            if (text.foreign)
                runs.Settle((string?)pPr.Attribute("rtl") == "1");
            // The size of a picture before the text is one of its own here, and a share of the first letters' in DrawingML.
            if (pPr.Element(A + "buBlip") != null && level?.Height is { } high && runs.First is > 0 and var letters)
                pPr.Element(A + "buSzPct")?.SetAttributeValue("val", Whole(Pictured(high, letters) * 100000));
            var at = Math.Max(0, depth - 1);
            var known = place.Known?.Invoke(at);
            pPr = Less(pPr, known?.Paragraph);
            if (at > 0)
                pPr.SetAttributeValue("lvl", at);
            if (text.foreign && level != null && runs.Empty)
                pPr.Add(text.Sign(level));
            var result = new XElement(A + "p", pPr.HasAttributes || pPr.HasElements ? pPr : null);
            var made = runs.Finish(known?.Run).ToList();
            // An equation alone in its paragraph takes lines of its own.
            if (made is [{ Name.LocalName: "m" } alone] && alone.Element(OdfMath.M + "oMath") is { } equation)
                equation.ReplaceWith(new XElement(OdfMath.M + "oMathPara", equation));
            result.Add(made);
            result.Add(Less(text.Run(A + "endParaRPr", runs.Rest ?? look, place, runs.Last), known?.Run));
            Result.Add(text.Marking ? OdfMarks.Hand(p, result) : result);
        }

        /// <summary>
        /// DrawingML counts paragraphs of one numbering itself, from the number the first of them starts at: that one is said
        /// where it would count otherwise.
        /// </summary>
        void Count(XElement pPr, int level, int number)
        {
            for (var i = level + 1; i < counted.Length; i++)
                counted[i] = default;
            if (pPr.Element(A + "buAutoNum") is not { } sign)
            {
                // A paragraph without a number ends the counting, unless it is one of a deeper level.
                counted[level] = default;
                return;
            }
            var scheme = (string?)sign.Attribute("type");
            sign.Attribute("startAt")?.Remove();
            var (before, start, count) = counted[level];
            if (before == scheme && start + count == number)
                counted[level] = (scheme, start, count + 1);
            else
                counted[level] = (scheme, start = number, 1);
            if (start != 1)
                sign.SetAttributeValue("startAt", Math.Clamp(start, 1, 32767));
        }
    }

    /// <summary>The runs of one paragraph.</summary>
    sealed class Runs(OdfText text, TextPlace place, OdfLook own)
    {
        readonly List<XElement> result = [];
        bool space = true;

        /// <summary>The number of the link or field of another program's file the runs belong to, 0 for none: its lines do not end within one (see Text.TextRun.Field).</summary>
        int field;

        int fields;

        /// <summary>What a run was made of: its look and the link it belongs to.</summary>
        sealed record Made(OdfLook Look, XElement? Click);

        /// <summary>Whether the paragraph holds nothing at all.</summary>
        public bool Empty => result.Count == 0;

        /// <summary>The script of the last letters.</summary>
        public string Last { get; private set; } = "";

        /// <summary>The look of an empty span after all else: the height of a paragraph without letters, or of the empty line at its end.</summary>
        public OdfLook? Rest { get; private set; }

        /// <summary>The size of the first letters in points; 0 for no text.</summary>
        public double First => result.Count > 0 && (double?)(result[0].Element(A + "rPr") ?? result[0]).Attribute("sz") is { } size ? size / 100 : 0;

        public void Inline(XElement holder, OdfLook look, XElement? click)
        {
            foreach (var node in holder.Nodes())
                Node(node, look, click ?? Between(node));
        }

        /// <summary>The link of blanks, tabs and breaks that stand between two links to the same place: a link itself holds only letters in the shapes of LibreOffice.</summary>
        XElement? Between(XNode node) => node is XElement { Name.LocalName: "s" or "tab" or "line-break", PreviousNode: XElement before, NextNode: XElement behind } && before.Name == Text("a") && behind.Name == Text("a")
            && (string?)before.Attribute(OdfNs.XLink + "href") is { Length: > 0 } href && (string?)behind.Attribute(OdfNs.XLink + "href") == href ? text.link(place.Part, href) : null;

        void Node(XNode node, OdfLook look, XElement? click)
        {
            switch (node)
            {
                case XText characters:
                    Write(Collapsed(characters.Value), look, click);
                    break;
                case XElement element when element.Name.Namespace == OdfNs.Text:
                    Element(element, look, click);
                    break;
                case XElement element when element.Name.Namespace == OdfNs.Presentation:
                    Field(element, look, click);
                    break;
                case XElement element when element.Name.Namespace == OdfNs.Draw:
                    // An object that stands in the line as a letter does.
                    if (text.Held?.Invoke(element, () => text.Run(A + "rPr", look, place, Last)) is { } held)
                    {
                        result.Add(held);
                        space = false;
                    }
                    break;
                case XElement element when OdfNs.Foreign(element.Name) || element.Name == OdfNs.Loext + "content-control" || element.Name == OdfNs.Field + "fieldmark" || element.Name.Namespace == OdfNs.Loext && element.HasElements:
                    Inline(element, look, click);
                    break;
            }
        }

        /// <summary>White space as OpenDocument counts it: a run of it is one space, and none stands at a paragraph's start; behind a line break it does (measured).</summary>
        string Collapsed(string value)
        {
            var result = new StringBuilder(value.Length);
            foreach (var c in value)
            {
                if (c is ' ' or '\t' or '\r' or '\n')
                {
                    if (!space)
                        result.Append(' ');
                    space = true;
                }
                else
                {
                    result.Append(c);
                    space = false;
                }
            }
            return result.ToString();
        }

        void Element(XElement element, OdfLook look, XElement? click)
        {
            switch (element.Name.LocalName)
            {
                case "span":
                    var (inner, before) = (text.styles.Over(look, text.styles.Find("text", (string?)element.Attribute(Text("style-name")), place.Master), "text", withParents: true), result.Count);
                    Rest = null;
                    Inline(element, inner, click);
                    Rest = result.Count > before ? null : Rest ?? inner;
                    break;
                case "s":
                    Write(new string(' ', Math.Clamp(OdfUnits.Whole((string?)element.Attribute(Text("c"))) ?? 1, 0, 10_000)), look, click);
                    space = false;
                    break;
                case "tab":
                    Write("\t", look, click);
                    space = false;
                    break;
                case "line-break":
                    result.Add(new XElement(A + "br", text.foreign && text.swallows && result.Count > 0 && (result[^1].Name == A + "fld" || result[^1].Attribute(Docx.Wml.Own + "field") != null)
                        ? new XAttribute(Docx.Wml.Own + "swallowed", 1) : null, text.Run(A + "rPr", look, place, Last)));
                    space = false;
                    break;
                case "a":
                    var href = (string?)element.Attribute(OdfNs.XLink + "href") is { Length: > 0 } leads ? leads : null;
                    var styled = !text.foreign ? text.styles.Over(look, text.styles.Find("text", (string?)element.Attribute(Text("style-name")), place.Master), "text", withParents: true)
                        : href == null || text.styles.Colored(element, place.Master) ? look : look.With(new XElement(Style("text-properties"), new XAttribute(Fo("color"), "#000080")));
                    if (href != null)
                        Whole(element.Nodes(), styled, text.link(place.Part, href) ?? click);
                    else
                        Inline(element, styled, click);
                    break;
                case "ruby":
                    if (element.Element(Text("ruby-base")) is { } ruby)
                        Inline(ruby, look, click);
                    break;
                case "page-number" or "date" or "time":
                    Field(element, look, click);
                    break;
                // What is no text of the paragraph itself.
                case "soft-page-break" or "bookmark" or "bookmark-start" or "bookmark-end" or "reference-mark" or "reference-mark-start" or "reference-mark-end"
                    or "note" or "alphabetical-index-mark" or "toc-mark" or "user-index-mark" or "change" or "change-start" or "change-end":
                    break;
                default:
                    if (place.Field?.Invoke(element) is { } said)
                        Whole(said, look, click);
                    else if (element.Name.LocalName is "page-count" or "page-name" or "file-name" or "author-name" or "author-initials" or "title" or "sheet-name")
                        Whole(element.Nodes(), look, click);
                    else
                        Inline(element, look, click);
                    break;
            }
        }

        /// <summary>Writes what a link or field holds, whose runs belong together.</summary>
        void Whole(IEnumerable<XNode> held, OdfLook look, XElement? click)
        {
            var around = field;
            field = text.foreign ? ++fields : 0;
            foreach (var node in held)
                Node(node, look, click);
            field = around;
        }

        void Field(XElement element, OdfLook look, XElement? click)
        {
            if (place.Field?.Invoke(element) is { } said)
            {
                Whole(said, look, click);
                return;
            }
            var type = element.Name.LocalName switch
            {
                "page-number" when (string?)element.Attribute(Text("select-page")) is null or "current" => "slidenum",
                "date" or "time" when (string?)element.Attribute(Text("fixed")) != "true" => (text.ours ? (string?)element.Attribute(A + "type") : null) ?? DateField(text.styles.Data((string?)element.Attribute(OdfNs.Style + "data-style-name"), place.Master), element.Name.LocalName == "time"),
                "date-time" => "datetime1",
                _ => null,
            };
            if (type == null)
            {
                Whole(element.Nodes(), look, click);
                return;
            }
            var shown = type == "slidenum" && place.Page > 0 ? place.Page.ToString(CultureInfo.InvariantCulture) : element.Value;
            var properties = text.Run(A + "rPr", look, place, "");
            if (click != null)
                Place(properties, click);
            var made = new XElement(A + "fld", new XAttribute("id", Guid(type, result.Count)), new XAttribute("type", type), properties, new XElement(A + "t", shown.Length > 0 ? shown : "‹#›"));
            made.AddAnnotation(new Made(look, click));
            result.Add(made);
            space = false;
        }

        /// <summary>A field's id, made of what it is and where: the same file reads the same each time.</summary>
        string Guid(string type, int index)
        {
            var hash = System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(place.Part + type + index.ToString(CultureInfo.InvariantCulture)));
            return new Guid(hash.AsSpan(0, 16)).ToString("B").ToUpperInvariant();
        }

        void Write(string value, OdfLook look, XElement? click)
        {
            if (value.Length == 0 || look[Text("display")] == "none")
                return;
            value = look[Fo("text-transform")] switch
            {
                "lowercase" => value.ToLowerInvariant(),
                "capitalize" => CultureInfo.InvariantCulture.TextInfo.ToTitleCase(value),
                _ => value,
            };
            // Letters the file's program keeps in its own symbol font are written as those everybody has.
            if (value.AsSpan().ContainsAnyInRange('\uE000', '\uEFFF') && text.styles.Family(look) is { } family)
                value = string.Concat(value.Select(c => OdfSymbols.Common(c.ToString(), family) is (var common, not null) ? common : c.ToString()));
            foreach (var (part, script) in Parts(value, look))
            {
                Add(part, new Made(look, click), script, field, null, !text.foreign);
                Last = script;
            }
        }

        /// <param name="signs">Whose font the signs among the letters have (see Pptx.TextRenderer.Signs); null for what PowerPoint does.</param>
        /// <param name="joins">Whether the letters go into the run before them where that looks alike.</param>
        void Add(string letters, Made made, string script, int field, string? signs, bool joins)
        {
            var properties = text.Run(A + "rPr", made.Look, place, script);
            if (signs != null)
                properties.SetAttributeValue(Pptx.TextRenderer.Signs, signs);
            if (made.Click != null)
                Place(properties, made.Click);
            if (joins && result.Count > 0 && result[^1] is { } last && last.Name == A + "r" && ((int?)last.Attribute(Docx.Wml.Own + "field") ?? 0) == field && XNode.DeepEquals(last.Element(A + "rPr"), properties))
            {
                last.Element(A + "t")!.Value += letters;
                return;
            }
            var run = new XElement(A + "r", field > 0 ? new XAttribute(Docx.Wml.Own + "field", field) : null, properties, new XElement(A + "t", letters));
            run.AddAnnotation(made);
            result.Add(run);
        }

        /// <summary>
        /// Gives blanks, digits and signs the letters they stand with, as LibreOffice does: those that run from the right are complex ones, others those before them;
        /// digits and the signs of ASCII are Latin ones else.
        /// </summary>
        public void Settle(bool backwards)
        {
            var said = string.Concat(result.Select(e => e.Name.LocalName switch { "r" or "fld" => (string?)e.Element(A + "t") ?? "", "br" => "\n", _ => "\uFFFC" }));
            var plain = !backwards && !said.AsSpan().ContainsAnyExceptInRange('\0', '\u058F');
            if (said.Length == 0 || plain && result.Count == 1)
                return;
            var scripts = new string[said.Length];
            var ways = plain ? null : Ways(said, backwards);
            string? before = null;
            var first = 0;
            for (var i = 0; i < said.Length;)
            {
                var known = Rune.TryGetRuneAt(said, i, out var rune) ? Script(rune) : null;
                var script = ways == null ? "" : ways[i] switch { Backward or Behind => "-complex", AsianBackward => "-asian", _ => known ?? before };
                if (script != null && before == null)
                    Array.Fill(scripts, script, first, i - first);
                before = script ?? before;
                for (var end = i + Math.Max(1, rune.Utf16SequenceLength); i < end; i++)
                    scripts[i] = script ?? "";
            }
            var made = result.ToList();
            result.Clear();
            var at = 0;
            foreach (var element in made)
            {
                var letters = element.Name.LocalName is "r" or "fld" ? (string?)element.Element(A + "t") ?? "" : ".";
                if (element.Annotation<Made>() is not { } of)
                    result.Add(element);
                else if (element.Name.LocalName == "fld")
                {
                    if (letters.Length > 0 && scripts[at].Length > 0)
                    {
                        var properties = text.Run(A + "rPr", of.Look, place, scripts[at]);
                        properties.SetAttributeValue(Pptx.TextRenderer.Signs, scripts[at] == "-complex" ? "cs" : "ea");
                        if (of.Click != null)
                            Place(properties, of.Click);
                        element.Element(A + "rPr")!.ReplaceWith(properties);
                    }
                    result.Add(element);
                }
                else
                {
                    for (var from = 0; from < letters.Length;)
                    {
                        var to = from + 1;
                        while (to < letters.Length && scripts[at + to] == scripts[at + from])
                            to++;
                        Add(letters[from..to], of, scripts[at + from], (int?)element.Attribute(Docx.Wml.Own + "field") ?? 0, plain ? null : scripts[at + from] switch { "-complex" => "cs", "-asian" => "ea", _ => "latin" }, true);
                        from = to;
                    }
                }
                at += letters.Length;
            }
        }

        /// <summary>A text in its parts by script, where the look has another size or weight for them: DrawingML's runs have one.</summary>
        IEnumerable<(string Text, string Script)> Parts(string value, OdfLook look)
        {
            string Said(string script) => script.Length == 0 ? look[Fo("font-size")] + "|" + look[Fo("font-weight")] + "|" + look[Fo("font-style")]
                : (look[Style("font-size" + script)] ?? look[Fo("font-size")]) + "|" + (look[Style("font-weight" + script)] ?? look[Fo("font-weight")]) + "|" + (look[Style("font-style" + script)] ?? look[Fo("font-style")]);
            var plain = true;
            foreach (var c in value)
            {
                if (c >= 0x590)
                {
                    plain = false;
                    break;
                }
            }
            if (plain)
            {
                yield return (value, value.AsSpan().Trim().Length > 0 ? "" : Last);
                yield break;
            }
            var start = 0;
            var at = 0;
            string? running = null;
            foreach (var rune in value.EnumerateRunes())
            {
                // In files of Office and of this engine digits and signs have the language and looks of the letters before them.
                var script = !text.foreign && rune.Value < 0x80 && !Rune.IsLetter(rune) ? null : Script(rune);
                if (script != null && script != running)
                {
                    if (running != null && Said(script) != Said(running))
                    {
                        yield return (value[start..at], running);
                        start = at;
                    }
                    running = script;
                }
                at += rune.Utf16SequenceLength;
            }
            if (start < value.Length)
                yield return (value[start..], running ?? Last);
        }

        static void Place(XElement properties, XElement click)
        {
            // Links stand after the fonts, before what is an extension.
            properties.Add(new XElement(click));
        }

        /// <summary>The runs without what their place says already.</summary>
        public IEnumerable<XElement> Finish(XElement? known)
        {
            foreach (var run in result)
            {
                if (run.Element(A + "rPr") is { } properties)
                {
                    var line = (string?)properties.Attribute("u");
                    Less(properties, known);
                    // PowerPoint draws a line below each link that does not say that it has none; other programs have none there (measured with LibreOffice).
                    if (text.foreign && properties.Element(A + "hlinkClick") != null)
                        properties.SetAttributeValue("u", line ?? "none");
                }
                yield return run;
            }
            _ = own;
        }
    }

    /// <summary>PowerPoint's kind of date field that shows a date as a data style does.</summary>
    static string DateField(XElement? style, bool time)
    {
        if (style == null)
            return time ? "datetime10" : "datetime1";
        bool Has(string name) => style.Elements(OdfNs.Number + name).Any();
        bool Long(string name) => style.Elements(OdfNs.Number + name).Any(e => (string?)e.Attribute(OdfNs.Number + "style") == "long");
        var written = style.Elements(OdfNs.Number + "month").Any(e => (string?)e.Attribute(OdfNs.Number + "textual") == "true");
        if (!Has("day") && !Has("month") && !Has("year"))
            return Has("am-pm") ? Has("seconds") ? "datetime13" : "datetime12" : Has("seconds") ? "datetime11" : "datetime10";
        if (Has("hours"))
            return Has("seconds") ? "datetime9" : "datetime8";
        if (Has("day-of-week"))
            return "datetime2";
        if (!Has("day"))
            return Long("month") ? "datetime6" : "datetime7";
        if (!written)
            return "datetime1";
        if (!Long("month"))
            return "datetime5";
        return style.Elements().First(e => e.Name.LocalName is "day" or "month").Name.LocalName == "day" ? "datetime3" : "datetime4";
    }
}
