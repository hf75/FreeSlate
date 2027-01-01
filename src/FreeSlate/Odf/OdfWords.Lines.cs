using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

/// <summary>What stands in the lines of the text: letters, links, marks, notes, comments, changes.</summary>
sealed partial class OdfWords
{
    /// <summary>A change somebody made and others may accept (text:changed-region).</summary>
    sealed record Change(string Id, string Kind, string Author, string? Date, XElement? Gone, Change? Within)
    {
        public XElement Markup(string name, int id) => new(W + name, new XAttribute(W + "id", id), new XAttribute(OdfMarks.Called, Id), new XAttribute(W + "author", Author.Length > 0 ? Author : "Unknown"), Date != null ? new XAttribute(W + "date", Date + "Z") : null);
    }

    readonly Dictionary<string, Change> changes = new(StringComparer.Ordinal);

    /// <summary>What links lead to and has no name in the text itself: the paragraph and the name it gets.</summary>
    readonly Dictionary<XElement, string> targets = [];

    void ReadChanges()
    {
        foreach (var region in document.Body.Descendants(Text("changed-region")))
        {
            if (((string?)region.Attribute(Text("id")) ?? (string?)region.Attribute(OdfNs.Xml + "id")) is not { } id)
                continue;
            Change? made = null;
            // What was inserted and taken away again says both, the last one first.
            foreach (var kind in region.Elements().Reverse())
            {
                var said = kind.Element(OdfNs.Office + "change-info");
                var author = (string?)said?.Element(OdfNs.Dc + "creator") ?? (string?)said?.Attribute(OdfNs.Office + "chg-author") ?? "";
                var date = OdfProperties.Date((string?)said?.Element(OdfNs.Dc + "date") ?? (string?)said?.Attribute(OdfNs.Office + "chg-date-time"));
                made = new Change(id, kind.Name.LocalName, author, date == OdfProperties.NoDate ? null : date, kind.Name.LocalName == "deletion" ? kind : null, made);
            }
            if (made != null)
                changes[id] = made;
        }
        foreach (var declared in document.Body.Descendants(Text("user-field-decl")))
        {
            if ((string?)declared.Attribute(Text("name")) is { Length: > 0 } name)
                variables[name] = ((string?)declared.Attribute(OdfNs.Office + "string-value") ?? (string?)declared.Attribute(OdfNs.Office + "value") ?? (string?)declared.Attribute(OdfNs.Office + "date-value") ?? (string?)declared.Attribute(OdfNs.Office + "boolean-value") ?? "");
        }
        foreach (var reference in document.Body.Descendants(Text("sequence-ref")))
        {
            if ((string?)reference.Attribute(Text("reference-format")) == "category-and-value")
                asked.Add("all:" + (string?)reference.Attribute(Text("ref-name")));
        }
        ReadTargets();
    }

    /// <summary>Finds what links lead to by the words of a heading or the name of a table or frame ("#1.Title|outline").</summary>
    void ReadTargets()
    {
        foreach (var link in document.Body.DescendantsAndSelf().Attributes(OdfNs.XLink + "href"))
        {
            if (Aim(link.Value) is not var (name, kind) || kind.Length == 0)
                continue;
            XElement? found = null;
            switch (kind)
            {
                case "outline":
                    found = document.Body.Descendants(Text("h")).FirstOrDefault(h => string.Concat(h.DescendantNodes().OfType<XText>().Select(t => t.Value)).Trim() is { Length: > 0 } words && name.EndsWith(words, StringComparison.Ordinal));
                    break;
                case "table":
                    found = document.Body.Descendants(OdfNs.Table + "table").FirstOrDefault(t => (string?)t.Attribute(OdfNs.Table + "name") == name)?.Descendants(Text("p")).FirstOrDefault();
                    break;
                case "region":
                    found = document.Body.Descendants(Text("section")).FirstOrDefault(t => (string?)t.Attribute(Text("name")) == name)?.Descendants().FirstOrDefault(e => e.Name == Text("p") || e.Name == Text("h"));
                    break;
                case "frame" or "graphic" or "ole":
                    found = document.Body.Descendants().FirstOrDefault(f => f.Name.Namespace == OdfNs.Draw && (string?)f.Attribute(OdfNs.Draw + "name") == name)?.Ancestors().FirstOrDefault(e => e.Name == Text("p") || e.Name == Text("h"));
                    break;
            }
            if (found != null)
                targets.TryAdd(found, link.Value);
        }
        // The tables formulas name the cells of.
        foreach (var formula in document.Body.Descendants().Attributes().Where(a => a.Name.LocalName == "formula"))
        {
            foreach (var table in OdfCalc.Tables(formula.Value))
            {
                if (document.Body.Descendants(OdfNs.Table + "table").FirstOrDefault(t => (string?)t.Attribute(OdfNs.Table + "name") == table) is { } named && named.Descendants(Text("p")).FirstOrDefault() is { } first)
                    targets.TryAdd(first, calculated[table] = "#" + table + "|table");
            }
        }
    }

    /// <summary>What the tables that formulas name are aimed at by.</summary>
    readonly Dictionary<string, string> calculated = new(StringComparer.Ordinal);

    /// <summary>What a link within the document aims at: its name and its kind, "" for a mark; null for a link that leads out.</summary>
    static (string Name, string Kind)? Aim(string href)
    {
        if (!href.StartsWith('#'))
            return null;
        var name = Uri.UnescapeDataString(href[1..]);
        var bar = name.LastIndexOf('|');
        return bar > 0 ? (name[..bar], name[(bar + 1)..]) : (name, "");
    }

    readonly Dictionary<string, string> markNames = new(StringComparer.Ordinal);
    readonly HashSet<string> markTaken = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, int> openMarks = new(StringComparer.Ordinal);

    /// <summary>A mark's name as Word allows it: letters, digits and "_", at most 40, a letter first.</summary>
    string MarkName(string name)
    {
        if (markNames.TryGetValue(name, out var known))
            return known;
        var said = new string([.. name.TrimStart('#').Select(c => char.IsLetterOrDigit(c) || c == '_' ? c : '_')]);
        if (said.Length == 0 || !char.IsLetter(said[0]) && said[0] != '_')
            said = "_" + said;
        var result = said.Length > 40 ? said[..40] : said;
        for (var i = 1; !markTaken.Add(result); i++)
        {
            var number = "_" + i.ToString(CultureInfo.InvariantCulture);
            result = (said.Length + number.Length > 40 ? said[..(40 - number.Length)] : said) + number;
        }
        return markNames[name] = result;
    }

    // Notes and comments.

    readonly List<XElement> footnotes = [], endnotes = [], comments = [];
    readonly List<(string Paragraph, string? Parent, bool Done)> threads = [];
    readonly Dictionary<string, (int Id, string Paragraph)> commentNames = new(StringComparer.Ordinal);

    const string Footnotes = "/word/footnotes.xml", Endnotes = "/word/endnotes.xml", Comments = "/word/comments.xml";

    XElement? Notes(string kind) => styles.Settings.TryGetValue(Text("notes-configuration"), out var list) ? list.FirstOrDefault(n => ((string?)n.Attribute(Text("note-class")) ?? "footnote") == kind) : null;

    /// <summary>What the document's settings say of a kind of notes: which are no notes but the lines and the words between them and the text.</summary>
    XElement? NoteSettings(string kind)
    {
        var result = new XElement(W + (kind + "Pr"));
        if ((kind == "footnote" ? footnotes : endnotes).Count > 0 || NoteLine(kind) != null)
            result.Add(new XElement(W + kind, new XAttribute(W + "id", -1)), new XElement(W + kind, new XAttribute(W + "id", 0)), kind == "footnote" && Notice(forward: true) != null ? new XElement(W + kind, new XAttribute(W + "id", -2)) : null);
        return result.HasElements ? result : null;
    }

    /// <summary>
    /// How a section counts a kind of notes and where they stand, as far as it is not the usual way; null where it is. Word looks for it in
    /// the sections alone (see Docx.NoteNumbers).
    /// </summary>
    XElement? NoteCounting(string kind)
    {
        if (Notes(kind) is not { } said)
            return null;
        var result = new XElement(W + (kind + "Pr"));
        if (kind == "footnote" && (string?)said.Attribute(Text("footnotes-position")) == "document")
            result.Add(Said("pos", "beneathText"));
        var format = new XElement(W + "numFmt", Format("val", (string?)said.Attribute(Style("num-format")) ?? (kind == "endnote" ? "i" : "1"), (string?)said.Attribute(Style("num-letter-sync")), NumberName((string?)said.Attribute(W + "numFmt"))));
        if (format.Attributes().Count() > 1 || format.Val() != (kind == "endnote" ? "lowerRoman" : "decimal"))
            result.Add(format);
        // OpenOffice counts from nought here.
        if (OdfUnits.Whole((string?)said.Attribute(Text("start-value"))) is > 0 and var start)
            result.Add(Said("numStart", (start + 1).ToString(CultureInfo.InvariantCulture)));
        if ((string?)said.Attribute(Text("start-numbering-at")) is ("page" or "chapter") and var at)
            result.Add(Said("numRestart", at == "page" && kind != "endnote" ? "eachPage" : "eachSect"));
        return result.HasElements ? result : null;
    }

    /// <summary>
    /// What stands below a footnote that goes on on the next page, or above the rest of it there, with the number of the other page right behind it, as
    /// LibreOffice shows it (at the end of the note's last line there, in a line of its own in Word); null where the file has no words for it.
    /// </summary>
    XElement? Notice(bool forward)
    {
        // The names of the standard, which has nothing but words here, are not those the programs use.
        var way = forward ? "forward" : "backward";
        if (Notes("footnote") is not { } notes || (notes.Element(Text("footnote-continuation-notice-" + way)) ?? notes.Element(Text("note-continuation-notice-" + way))) is not { Value: { Length: > 0 } words } said)
            return null;
        var content = said.Name.LocalName.StartsWith("note", StringComparison.Ordinal) ? words : (string?)said.Attribute(Wml.Own + "code")
            ?? string.Concat(words, "\u2983 = \u2983 PAGE \u29991\u2984", forward ? " + 1 \u29992\u2984" : " - 1 \u29990\u2984");
        return new XElement(W + "p", new XElement(W + "pPr", Said("pStyle", NamedOf(styles.Find("paragraph", (string?)notes.Attribute(Text("default-style-name")))).Id)),
            (Unfolded(content, coded: false, out _) ?? [Spelled(words)]).Select(e => new XElement(W + "r", e)));
    }

    /// <summary>
    /// What the page style of the first pages, or that of the endnotes' own ones, says of the line over the notes; null where that is Word's
    /// own. Where it says nothing there is a thin one over a quarter of the text (measured with LibreOffice), none on pages of endnotes alone.
    /// </summary>
    XElement? NoteLine(string kind)
    {
        var some = (kind == "footnote" ? footnotes : endnotes).Count > 0;
        var apart = kind == "endnote" && some && EndnotesApart;
        var master = apart ? EndnotePage : sections[0].Master;
        var line = (string?)master?.Attribute(Style("page-layout-name")) is { } name && styles.PageLayouts.TryGetValue(name, out var layout) ? layout.Descendants(Style("footnote-sep")).FirstOrDefault() : null;
        if (byOffice || document.Ours)
            return byOffice || line?.Attribute(W + "line") == null ? null : line;
        static XElement Made(string width, string before, string after) => new(Style("footnote-sep"), new XAttribute(Style("width"), width), new XAttribute(Style("rel-width"), "25%"),
            new XAttribute(Style("distance-before-sep"), before), new XAttribute(Style("distance-after-sep"), after));
        // With endnotes right behind the text the lines over all notes are Word's, two inches long and as far from them as the text's lines
        // are high, whatever the page style says; the room stays where it says that there is none (measured).
        if (document.Setting("ContinuousEndnotes") == "true")
            return line == null || Drawn(line) ? null : Made("0pt", "14pt", "0pt");
        return line ?? (apart ? Made("0pt", "0pt", "0pt") : some ? Made("0.018cm", "0.1cm", "0.1cm") : null);
    }

    static bool Drawn(XElement line) => OdfUnits.Points((string?)line.Attribute(Style("width"))) > 0 && (string?)line.Attribute(Style("line-style")) != "none";

    void AddNotes()
    {
        foreach (var (kind, part, notes) in new[] { ("footnote", Footnotes, footnotes), ("endnote", Endnotes, endnotes) })
        {
            // Also where the text has no notes yet: those to come stand below the line the file has for them.
            var line = NoteLine(kind);
            if (notes.Count == 0 && line == null)
                continue;
            // The line over the notes: as wide, thick and far from them as the page style says, drawn as the border of a paragraph without letters.
            var page = kind == "endnote" && EndnotesApart ? EndnotePage : sections[0].Master;
            var separator = new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "spacing", byOffice || document.Ours ? null : new XAttribute(W + "before", 0), new XAttribute(W + "after", 0), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "auto"))), new XElement(W + "r", new XElement(W + "separator")));
            if (line != null && document.Ours)
                separator.Element(W + "pPr")!.Element(W + "spacing")!.ReplaceAttributes(line.Attributes().Where(a => a.Name.Namespace == W));
            else if (line != null)
            {
                double Length(string said) => OdfUnits.Points((string?)line.Attribute(Style(said))) ?? 0;
                var width = PageOf(page) is var p ? p.Width - p.Left - p.Right : 0;
                if (kind == "endnote" && EndnotesApart || sections[0].Columns == null)
                    width = ColumnOf(PageLook(page).Child(Style("columns")), width);
                var free = width * (1 - Math.Clamp(OdfUnits.Percent((string?)line.Attribute(Style("rel-width"))) ?? 0.25, 0, 1));
                var (left, right) = (string?)line.Attribute(Style("adjustment")) switch { "center" => (free / 2, free / 2), "right" => (free, 0.0), _ => (0.0, free) };
                var thick = Length("width");
                var drawn = Drawn(line);
                // The paragraph that draws it takes a point for its own line, one of no height at all next to nothing.
                var (before, after) = (Length("distance-before-sep"), Length("distance-after-sep"));
                var own = drawn || before + after > 1 ? 20 : 2;
                (before, after) = (Math.Max(0, before - 1), Math.Max(0, after - Math.Max(0, 1 - before)));
                separator = new XElement(W + "p", new XElement(W + "pPr",
                    drawn ? new XElement(W + "pBdr", new Edge(thick, (string?)line.Attribute(Style("line-style")) switch { "dotted" => "dotted", "dash" => "dashed", _ => "solid" }, OdfUnits.Color((string?)line.Attribute(Style("color"))) ?? "000000").Word("bottom", 0)) : null,
                    new XElement(W + "spacing", new XAttribute(W + "before", Twips(before)), new XAttribute(W + "after", Twips(after)), new XAttribute(W + "line", own), new XAttribute(W + "lineRule", "exact")),
                    Indent((left, right, 0)), new XElement(W + "rPr", Said("sz", "2"))));
            }
            XElement Rule(int id, string type, params XElement?[] content) => new(W + kind, new XAttribute(W + "type", type), new XAttribute(W + "id", id), content);
            var plain = new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "after", 0), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "auto"))), new XElement(W + "r", new XElement(W + "continuationSeparator")));
            parts.Relate(Main, kind + "s", part);
            parts.Add(part, Kind + kind + "s+xml", Root(kind + "s", Rule(-1, "separator", separator), Rule(0, "continuationSeparator", line != null && !separator.Descendants(W + "separator").Any() ? new XElement(separator) : plain, kind == "footnote" ? Notice(forward: false) : null),
                kind == "footnote" && Notice(forward: true) is { } notice ? Rule(-2, "continuationNotice", notice) : null, notes));
        }
    }

    void AddComments()
    {
        if (comments.Count == 0)
            return;
        parts.Relate(Main, "comments", Comments);
        parts.Add(Comments, Kind + "comments+xml", Root("comments", comments));
        if (threads.All(t => t.Parent == null && !t.Done))
            return;
        XNamespace w15 = "http://schemas.microsoft.com/office/word/2012/wordml";
        parts.Relate(Main, "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", "/word/commentsExtended.xml");
        parts.Add("/word/commentsExtended.xml", Kind + "commentsExtended+xml", new XElement(w15 + "commentsEx", new XAttribute(XNamespace.Xmlns + "w15", w15.NamespaceName),
            threads.Select(t => new XElement(w15 + "commentEx", new XAttribute(w15 + "paraId", t.Paragraph), t.Parent != null ? new XAttribute(w15 + "paraIdParent", t.Parent) : null, new XAttribute(w15 + "done", t.Done ? 1 : 0)))));
    }

    /// <summary>The style a note's sign has in the text or before the note.</summary>
    Tone Noted(string kind, string attribute, Tone tone)
    {
        var style = styles.Find("text", (string?)Notes(kind)?.Attribute(Text(attribute))) ?? (attribute == "citation-body-style-name" && !byOffice && !document.Ours ? OdfBuiltInStyles.Sign(document, kind) : null);
        return style == null ? tone : new Tone(styles.Over(tone.Look, style, "text", withParents: true),
            styles.Chain(style).Select(s => letters.GetValueOrDefault(s.Name)).FirstOrDefault(s => s != null) ?? tone.Style, tone.Key + "|" + style.Name);
    }

    sealed partial class Story
    {
        /// <summary>
        /// What was taken away, where it stood: the paragraphs of it that end are ended here, their marks gone too. Between
        /// paragraphs it stands for itself.
        /// </summary>
        void Removed(Change change, Place place)
        {
            var before = gone;
            gone = change;
            var at = Result.Count;
            Walk(change.Gone?.Elements().Where(e => e.Name.Namespace != OdfNs.Office) ?? [], place with { Flows = false });
            gone = before;
            foreach (var paragraph in Result.Skip(at).Where(r => r.Name == W + "p"))
                MarkGone(paragraph, change);
        }

        void MarkGone(XElement paragraph, Change change)
        {
            var properties = paragraph.Element(W + "pPr");
            if (properties == null)
                paragraph.AddFirst(properties = new XElement(W + "pPr"));
            var mark = properties.Element(W + "rPr");
            if (mark == null)
            {
                properties.Add(mark = new XElement(W + "rPr"));
                Order(properties, ParagraphOrder);
            }
            if (mark.Element(W + "del") == null)
                mark.AddFirst(change.Markup("del", ++words.revisions));
        }

        /// <summary>The deletion the text being written belongs to.</summary>
        Change? gone;

        /// <summary>The runs of one paragraph.</summary>
        sealed partial class Line
        {
            readonly Story story;
            readonly OdfWords words;
            readonly Place place;
            readonly Named named;
            readonly string? ground;
            readonly XElement root = new("line");
            XElement holder;
            bool space = true;

            /// <summary>Whether the paragraph runs from right to left.</summary>
            public bool Backwards { get; init; }

            /// <summary>In this engine's own files: whether the letters before the place now stand in a run from right to left; null where there are none yet.</summary>
            bool? turned;

            /// <summary>
            /// The script of the letters before the place now, by which blanks and signs go; null where there are none yet. Tabs and breaks end it
            /// (measured with LibreOffice).
            /// </summary>
            string? last;
            bool linked;

            /// <summary>How many letters the drop cap before the paragraph has taken.</summary>
            public int Skip { get; set; }

            public Line(Story story, Place place, Named named, string? ground)
            {
                (this.story, words, this.place, this.named, this.ground) = (story, story.words, place, named, ground);
                holder = root;
            }

            /// <summary>What was put into it so far does not stand in the paragraph itself: blanks at its start still count for nothing.</summary>
            public void Begin() => space = true;

            /// <summary>The paragraph's content.</summary>
            public List<XElement> Finish()
            {
                var result = root.Elements().ToList();
                root.RemoveNodes();
                return result;
            }

            /// <summary>The properties of the paragraph being written: a deletion within it may have ended the one before.</summary>
            public XElement? Properties => paragraph;
            XElement? paragraph;

            public void Inline(XElement p, Tone tone, XElement properties)
            {
                paragraph = properties;
                foreach (var node in p.Nodes())
                    Node(node, tone);
            }

            void Inline(XElement within, Tone tone)
            {
                foreach (var node in within.Nodes())
                    Node(node, tone);
            }

            void Node(XNode node, Tone tone)
            {
                switch (node)
                {
                    case XText characters:
                        Write(Collapsed(characters.Value), tone);
                        break;
                    case XElement element when element.Name.Namespace == OdfNs.Text:
                        Element(element, tone);
                        break;
                    case XElement element when element.Name.Namespace == OdfNs.Draw || element.Name.Namespace == OdfNs.Dr3d:
                        Stand(element, tone);
                        break;
                    case XElement element when element.Name.Namespace == OdfNs.Office:
                        if (element.Name.LocalName == "annotation")
                            Comment(element, tone);
                        else if (element.Name.LocalName == "annotation-end" && words.commentNames.TryGetValue((string?)element.Attribute(OdfNs.Office + "name") ?? "", out var said))
                            EndComment(said.Id, tone);
                        break;
                    case XElement element when element.Name == OdfNs.Loext + "content-control":
                        Control(element, tone);
                        break;
                    case XElement element when element.Name.Namespace == OdfNs.Field:
                        FieldMark(element, tone);
                        break;
                    case XElement element when element.Name.Namespace == OdfNs.Loext:
                        Element(element, tone);
                        break;
                    case XElement element when element.Name.Namespace == OdfNs.Presentation || OdfNs.Foreign(element.Name):
                        Inline(element, tone);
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

            /// <summary>Whether it stands in a shape another program drew, whose words know no common styles.</summary>
            bool Drawn => place.Below != null && !words.byOffice && !words.document.Ours;

            Tone Spanned(Tone tone, string? name)
            {
                if (words.styles.Find("text", name, place.Master) is not { } style)
                    return tone;
                // In drawn shapes a common style of letters counts for nothing, what one of the span's own says itself does (measured with LibreOffice).
                if (Drawn)
                    return style.Automatic ? tone with { Look = words.styles.Over(tone.Look, style, "text"), Key = tone.Key + "|" + name } : tone;
                var common = words.styles.Chain(style).FirstOrDefault(s => !s.Automatic);
                var look = words.styles.Over(tone.Look, common != null && tone.Link != null ? common : style, "text", withParents: true);
                if (common != null && tone.Link != null)
                {
                    // Within a link its own style stands over what common ones say, and under what the span says itself (measured with LibreOffice).
                    look = words.styles.Over(look, tone.Link, "text", withParents: true);
                    foreach (var own in words.styles.Chain(style).TakeWhile(s => s.Automatic).Reverse())
                        look = words.styles.Over(look, own, "text");
                }
                return new Tone(look, common != null && words.letters.TryGetValue(common.Name, out var letters) ? letters : tone.Style, tone.Key + "|" + name, tone.Link);
            }

            /// <summary>
            /// How a link looks (measured with LibreOffice): as the style it names, or as the one of all links where the file has none of that name; one
            /// that leads nowhere as the text around it. In a drawn shape it has the color of all links alone, and that only where nothing around it says one.
            /// </summary>
            Tone Linked(XElement link, string? name, Tone tone)
            {
                if ((string?)link.Attribute(OdfNs.XLink + "href") is not { Length: > 0 })
                    return tone;
                var usual = OdfBuiltInStyles.Linked(words.document);
                if (Drawn)
                {
                    var color = usual == null ? null : words.styles.Over(OdfLook.Empty, usual, "text", withParents: true)[Fo("color")];
                    return color == null || words.styles.Colored(link, place.Master) ? tone
                        : tone with { Look = tone.Look.With(new XElement(Style("text-properties"), new XAttribute(Fo("color"), color))), Key = tone.Key + "|link" };
                }
                var style = words.styles.Find("text", name, place.Master) ?? usual;
                return style == null ? tone : Spanned(tone, style.Name) with { Link = style };
            }

            /// <summary>
            /// How a paragraph's end looks: in a paragraph without a letter as the last span in it, whose size the empty line has then
            /// (measured with LibreOffice); else as the paragraph's own letters, which are those of a span that covers all of its text.
            /// </summary>
            /// <returns>The looks of the end, and of the label before the paragraph, which an empty span does not change and which goes by
            /// what the file says of the end alone where its settings ask for that.</returns>
            public (Tone End, Tone Label) EndOf(XElement paragraph, Tone tone)
            {
                var (own, marker) = (words.document.Ours, (string?)paragraph.Attribute(OdfNs.Loext + "marker-style-name"));
                // In our own files the paragraph says all of its end, and the marker only what other programs would show otherwise.
                var end = !own ? Covered(paragraph, tone) : tone.Look[W + "shading"] is not { } shade ? tone
                    : tone with { Look = tone.Look.With(new XElement(Style("text-properties"), new XAttribute(Fo("background-color"), shade))), Key = tone.Key + "|shaded" };
                var said = !own && marker != null ? Spanned(tone, marker) : end;
                // A hidden end joins the paragraph with the next one.
                if (said.Look[Text("display")] == "none")
                    end = said;
                // Only a style without a name counts there, and one that says something: it keeps a span over the whole text off the label, which has its looks
                // itself where the settings ask for that (measured with LibreOffice).
                var counts = !own && marker != null && words.styles.Find("text", marker) is { Automatic: true } style && style.Element.Element(Style("text-properties")) is { HasAttributes: true };
                var label = !counts ? end : words.document.Setting("ApplyParagraphMarkFormatToNumbering") == "true" ? said : tone;
                // The empty line behind a last line break is as high as the letters before it, or as what the file says of the end alone, where its settings
                // ask for that; what it says of the end keeps a span over the whole text off it in any case (measured with LibreOffice).
                if (!own && LastBreak(paragraph) is { } broken)
                {
                    if (words.document.Setting("ApplyTextAttrToEmptyLineAtEndOfParagraph") == "true")
                        end = broken.Ancestors(Text("span")).Where(s => s.Ancestors().Contains(paragraph)).Reverse().Aggregate(tone, (all, s) => Spanned(all, (string?)s.Attribute(Text("style-name"))));
                    else if (counts)
                        end = words.document.Setting("ApplyParagraphMarkFormatToEmptyLineAtEndOfParagraph") == "true" ? said : tone;
                }
                if (own && marker != null || paragraph.Descendants(Text("span")).LastOrDefault() is not { } last || !string.IsNullOrWhiteSpace(paragraph.Value)
                    || paragraph.Descendants().Any(e => e.Name != Text("span") && e.Name != Text("a") && !Marks(e) && e.Name != Text("soft-page-break")))
                    return (end, label);
                // The empty line goes by the innermost of them alone.
                foreach (var span in own ? last.AncestorsAndSelf(Text("span")).Where(s => s.Ancestors().Contains(paragraph)).Reverse() : [last])
                    end = Spanned(own ? end : tone, (string?)span.Attribute(Text("style-name")));
                return (end, own ? end : label);
            }

            /// <summary>The line break a paragraph ends with, if nothing stands behind it.</summary>
            static XElement? LastBreak(XElement paragraph) => paragraph.DescendantNodes().LastOrDefault(n => n is XText { Value.Length: > 0 } || n is XElement e && e.Name != Text("span") && e.Name != Text("a") && !Marks(e))
                is XElement last && last.Name == Text("line-break") ? last : null;

            /// <summary>What stands in a paragraph without being a part of its text.</summary>
            static bool Marks(XElement element) => element.Name.Namespace == OdfNs.Text
                && (element.Name.LocalName is "bookmark" or "change-start" or "change-end" || element.Name.LocalName.EndsWith("mark-start", StringComparison.Ordinal) || element.Name.LocalName.EndsWith("mark-end", StringComparison.Ordinal));

            /// <summary>
            /// The letters a paragraph has of its own by a span that covers all of its text: LibreOffice takes a style without a name over to
            /// the paragraph then, and with it to its label (measured: 45 paragraphs of a list in three styles, and 39 more). Anything beside
            /// the span or a drawing within it keeps the letters to the span; marks and a space in front of it, which goes, do not.
            /// </summary>
            Tone Covered(XElement paragraph, Tone tone)
            {
                if (paragraph.Descendants().Any(e => e.Name == Text("soft-page-break") || e.Name.Namespace == OdfNs.Draw && e.Ancestors(Text("note-body")).FirstOrDefault() == null))
                    return tone;
                for (var holder = paragraph; ;)
                {
                    XElement? only = null;
                    foreach (var node in holder.Nodes())
                    {
                        if (node is XElement element ? Marks(element) : node is not XText text || only == null && holder == paragraph && string.IsNullOrWhiteSpace(text.Value))
                            continue;
                        if (only != null || node is not XElement span || span.Name != Text("span"))
                            return tone;
                        only = span;
                    }
                    if (only == null || string.IsNullOrWhiteSpace(only.Value) && !only.Descendants().Any(e => e.Name != Text("span") && !Marks(e))
                        || words.styles.Find("text", (string?)only.Attribute(Text("style-name")), place.Master) is not { Automatic: true })
                        return tone;
                    tone = Spanned(tone, (string?)only.Attribute(Text("style-name")));
                    holder = only;
                }
            }

            void Element(XElement element, Tone tone)
            {
                switch (element.Name.LocalName)
                {
                    case "span":
                        Inline(element, Spanned(tone, (string?)element.Attribute(Text("style-name"))));
                        break;
                    case "s":
                        Write(new string(' ', Math.Clamp(OdfUnits.Whole((string?)element.Attribute(Text("c"))) ?? 1, 0, 10_000)), tone);
                        space = false;
                        break;
                    case "tab":
                        Put(new XElement(W + "tab"), tone);
                        (space, last) = (false, last == null ? null : "");
                        break;
                    case "line-break":
                        var clear = (string?)element.Attribute(OdfNs.Loext + "clear");
                        Put(new XElement(W + "br", clear is "left" or "right" or "all" ? [new XAttribute(W + "type", "textWrapping"), new XAttribute(W + "clear", clear)] : []), tone);
                        (space, last) = (false, last == null ? null : "");
                        break;
                    case "a":
                        Link(element, tone);
                        break;
                    case "ruby":
                        Ruby(element, tone);
                        break;
                    case "note":
                        Note(element, tone);
                        break;
                    case "bookmark" or "reference-mark":
                        if ((string?)element.Attribute(Text("name")) is { } name)
                            Mark((element.Name.LocalName == "bookmark" ? "" : "ref:") + name, []);
                        break;
                    case "bookmark-start" or "reference-mark-start":
                        if ((string?)element.Attribute(Text("name")) is { } begins)
                            Begin((element.Name.LocalName == "bookmark-start" ? "" : "ref:") + begins);
                        break;
                    case "bookmark-end" or "reference-mark-end":
                        if ((string?)element.Attribute(Text("name")) is { } ends)
                            End((element.Name.LocalName == "bookmark-end" ? "" : "ref:") + ends);
                        break;
                    case "change-start":
                        if (words.changes.TryGetValue((string?)element.Attribute(Text("change-id")) ?? "", out var change))
                            story.open.Add(change);
                        break;
                    case "change-end":
                        story.open.RemoveAll(c => c.Id == (string?)element.Attribute(Text("change-id")));
                        break;
                    case "change":
                        if (words.changes.TryGetValue((string?)element.Attribute(Text("change-id")) ?? "", out var removed) && removed.Gone != null)
                            Removed(removed, tone);
                        break;
                    case "soft-page-break" or "hidden-paragraph" or "script":
                        break;
                    default:
                        // What it shows does not say how blanks and signs behind it look.
                        var before = last;
                        Field(element, tone);
                        if (!words.byOffice && !words.document.Ours)
                            last = before;
                        break;
                }
            }

            // Letters.

            void Write(string value, Tone tone)
            {
                if (Skip > 0 && value.Length > 0)
                {
                    var less = Math.Min(Skip, value.Length);
                    Skip -= less;
                    value = value[less..];
                }
                if (value.Length == 0)
                    return;
                value = tone.Look[Fo("text-transform")] switch
                {
                    "lowercase" => value.ToLowerInvariant(),
                    "capitalize" => CultureInfo.InvariantCulture.TextInfo.ToTitleCase(value),
                    _ => value,
                };
                // Letters the file's program keeps in its own symbol font are written as those everybody has.
                if (value.AsSpan().ContainsAnyInRange('\uE000', '\uEFFF') && words.styles.Family(tone.Look) is { } family)
                    value = string.Concat(value.Select(c => OdfSymbols.Common(c.ToString(), family) is (var common, not null) ? common : c.ToString()));
                foreach (var (part, script, rtl) in Parts(value, tone.Look))
                {
                    var from = 0;
                    for (var i = 0; i <= part.Length; i++)
                    {
                        if (i < part.Length && part[i] is not ('\u00AD' or '\u2011'))
                            continue;
                        if (i > from)
                            Add(Spelled(part[from..i]), tone, script, rtl);
                        if (i < part.Length)
                            Add(new XElement(W + (part[i] == '\u00AD' ? "softHyphen" : "noBreakHyphen")), tone, script, rtl);
                        from = i + 1;
                    }
                    last = script;
                }
            }

            /// <summary>A text in its parts by script: complex letters say that they are, and those of Asia may have a size and weight of their own.</summary>
            IEnumerable<(string Text, string Script, bool Rtl)> Parts(string value, OdfLook look)
            {
                if (words.document.Ours && look[W + "rtl"] is { } said)
                {
                    turned = said != "0";
                    yield return (value, said == "0" ? "" : "-complex", said != "0");
                    yield break;
                }
                // Blanks alone run with what stands before them.
                if (words.document.Ours && string.IsNullOrWhiteSpace(value))
                {
                    turned ??= Backwards;
                    yield return (value, turned.Value ? "-complex" : "", turned.Value);
                    yield break;
                }
                if (words.document.Ours && (Backwards || FreeSlate.Text.Bidi.HasRightToLeft(value)))
                {
                    var ways = OdfText.Turned(value, Backwards);
                    turned = ways.LastOrDefault();
                    for (int from = 0, to; from < value.Length; from = to)
                    {
                        to = from + 1;
                        while (to < value.Length && ways[to] == ways[from])
                            to++;
                        if (ways[from])
                            yield return (value[from..to], "-complex", true);
                        else
                        {
                            foreach (var part in Scripts(value[from..to], look))
                                yield return part;
                        }
                    }
                    yield break;
                }
                if (value.Length > 0)
                    turned = false;
                foreach (var part in Scripts(value, look))
                    yield return part;
            }

            IEnumerable<(string Text, string Script, bool Rtl)> Scripts(string value, OdfLook look)
            {
                var foreign = !words.byOffice && !words.document.Ours;
                if (!value.AsSpan().ContainsAnyExceptInRange('\0', '\u058F') && !(foreign && last == "-asian"))
                {
                    // Blanks of their own have the letters before them.
                    yield return (value, foreign && string.IsNullOrWhiteSpace(value) ? last ?? "" : "", false);
                    yield break;
                }
                // In files of Office the digits and signs beside letters that run from the right run with them.
                var along = !foreign && FreeSlate.Text.Bidi.HasRightToLeft(value);
                string? ScriptOf(Rune rune) => along && rune.Value < 0x80 && !Rune.IsLetter(rune) ? null : OdfText.Script(rune);
                string Said(string script) => script == "-asian" ? (look[Style("font-size-asian")] ?? look[Fo("font-size")]) + "|" + (Bold(look[Style("font-weight-asian")] ?? look[Fo("font-weight")]) ? "b" : "") + "|" + (look[Style("font-style-asian")] ?? look[Fo("font-style")])
                    : look[Fo("font-size")] + "|" + (Bold(look[Fo("font-weight")]) ? "b" : "") + "|" + look[Fo("font-style")];
                static string Kind(Rune rune, string script) => script != "-complex" ? script : rune.Value is >= 0x0590 and <= 0x08FF or >= 0xFB1D and <= 0xFEFF ? "rtl" : "-complex";
                var (start, at) = (0, 0);
                var running = foreign ? last : null;
                var signs = foreign && Signs(value, running);
                foreach (var rune in value.EnumerateRunes())
                {
                    if (ScriptOf(rune) is { } script && Kind(rune, script) is var kind && kind != running)
                    {
                        if (running != null && at > start && (kind is "rtl" or "-complex" || running is "rtl" or "-complex" || signs || Said(kind) != Said(running)))
                        {
                            yield return (value[start..at], running == "rtl" ? "-complex" : running, running == "rtl");
                            start = at;
                        }
                        running = kind;
                    }
                    at += rune.Utf16SequenceLength;
                }
                if (start < value.Length)
                    yield return (value[start..], running == "rtl" ? "-complex" : running ?? last ?? "", running == "rtl");

                // Whether blanks or signs stand behind letters of Asia: they have the font of these.
                static bool Signs(string value, string? script)
                {
                    foreach (var rune in value.EnumerateRunes())
                    {
                        if (OdfText.Script(rune) is { } next)
                            script = next;
                        else if (script == "-asian")
                            return true;
                    }
                    return false;
                }
            }

            /// <summary>Puts something that is no letter in the line.</summary>
            public void Put(XElement content, Tone tone)
            {
                if (words.hiddenCounts && content.Name.LocalName is "br" or "tab" && tone.Look[Text("display")] == "none")
                    content.SetAttributeValue(Docx.Wml.Own + "counts", 1);
                Add(content, tone, "", false);
            }

            XElement Run(Tone tone, string script, bool rtl)
            {
                var look = words.RunLook(named, tone, script, rtl);
                if (place.Hidden && look.Element(W + "vanish") == null)
                {
                    look.Add(new XElement(W + "vanish"));
                    Order(look, LetterOrder);
                }
                if (story.open.LastOrDefault(c => c.Kind == "format-change") is { } changed)
                {
                    var markup = changed.Markup("rPrChange", ++words.revisions);
                    markup.Add(new XElement(W + "rPr"));
                    look.Add(markup);
                }
                return new XElement(W + "r", look.HasElements ? look : null);
            }

            void Add(XElement content, Tone tone, string script, bool rtl)
            {
                var run = Run(tone, script, rtl);
                run.Add(content);
                if (story.gone != null)
                {
                    foreach (var text in run.Elements(W + "t").ToList())
                        text.Name = W + "delText";
                    foreach (var code in run.Elements(W + "instrText").ToList())
                        code.Name = W + "delInstrText";
                }
                Add(run);
            }

            void Add(XElement run)
            {
                var within = holder;
                // What was inserted and what was taken away of it lie within one another.
                var stack = new List<(Change Change, string Name)>();
                if (story.gone is { } gone)
                {
                    for (var inner = gone.Within; inner != null; inner = inner.Within)
                    {
                        if (inner.Kind == "insertion")
                            stack.Add((inner, "ins"));
                    }
                }
                if (stack.Count == 0 && story.open.LastOrDefault(c => c.Kind == "insertion") is { } inserted)
                    stack.Add((inserted, "ins"));
                if (story.gone != null)
                    stack.Add((story.gone, "del"));
                foreach (var (change, name) in stack)
                {
                    if (within.LastNode is XElement same && same.Name == W + name && same.Annotation<Change>() == change)
                        within = same;
                    else
                    {
                        var markup = change.Markup(name, ++words.revisions);
                        markup.AddAnnotation(change);
                        within.Add(markup);
                        within = markup;
                    }
                }
                // Letters that look alike stand together.
                if (within.LastNode is XElement before && before.Name == W + "r" && run.Elements().Count(e => e.Name != W + "rPr") == 1 && run.LastNode is XElement text && (text.Name == W + "t" || text.Name == W + "delText")
                    && before.LastNode is XElement also && also.Name == text.Name && XNode.DeepEquals(before.Element(W + "rPr"), run.Element(W + "rPr")))
                {
                    also.Value += text.Value;
                    return;
                }
                within.Add(run);
            }

            // Marks and links.

            public void Mark(string name, IEnumerable<XElement> content)
            {
                var id = ++words.marks;
                holder.Add(new XElement(W + "bookmarkStart", new XAttribute(W + "id", id), new XAttribute(W + "name", words.MarkName(name)), new XAttribute(OdfMarks.Called, name)), content, new XElement(W + "bookmarkEnd", new XAttribute(W + "id", id)));
            }

            void Begin(string name)
            {
                if (words.openMarks.ContainsKey(name))
                    return;
                var id = words.openMarks[name] = ++words.marks;
                holder.Add(new XElement(W + "bookmarkStart", new XAttribute(W + "id", id), new XAttribute(W + "name", words.MarkName(name)), new XAttribute(OdfMarks.Called, name)));
            }

            void End(string name)
            {
                if (words.openMarks.Remove(name, out var id))
                    holder.Add(new XElement(W + "bookmarkEnd", new XAttribute(W + "id", id)));
            }

            /// <summary>Lets what is written stand within an element.</summary>
            void Within(XElement element, Action write)
            {
                var before = holder;
                holder.Add(element);
                holder = element;
                write();
                holder = before;
                // Nothing within: nothing at all.
                if (!element.HasElements)
                    element.Remove();
            }

            void Link(XElement element, Tone tone)
            {
                var name = (string?)element.Attribute(Text("style-name"));
                var styled = words.byOffice || words.document.Ours ? Spanned(tone, name ?? (words.byOffice ? null : "Internet_20_link")) : Linked(element, name, tone);
                // Word leaves out how its links look in a table of contents: there the letters say it themselves.
                if (!words.byOffice && !words.document.Ours && styled != tone && element.Ancestors(Text("index-body")).Any())
                    styled = styled with { Style = tone.Style, Key = styled.Key + "#" };
                if (linked || (string?)element.Attribute(OdfNs.XLink + "href") is not { Length: > 0 } href || Target(href) is not { } target)
                {
                    Inline(element, styled);
                    return;
                }
                linked = true;
                Within(new XElement(W + "hyperlink", target, (string?)element.Attribute(OdfNs.Office + "title") is { Length: > 0 } title ? new XAttribute(W + "tooltip", title) : null,
                    (string?)element.Attribute(OdfNs.Office + "target-frame-name") is { Length: > 0 } frame ? new XAttribute(W + "tgtFrame", frame) : null, new XAttribute(W + "history", 1)), () => Inline(element, styled));
                linked = false;
            }

            XAttribute? Target(string href)
            {
                if (Aim(href) is var (name, kind))
                    return new XAttribute(W + "anchor", words.MarkName(kind.Length == 0 ? name : href));
                // Files beside the document stand beside its package, not within it.
                if (href.StartsWith("../", StringComparison.Ordinal))
                    href = href[3..];
                return Uri.TryCreate(href, UriKind.RelativeOrAbsolute, out _) ? new XAttribute(R + "id", words.parts.Relate(place.Part, "hyperlink", href, external: true)) : null;
            }

            void Ruby(XElement element, Tone tone)
            {
                if (element.Element(Text("ruby-base")) is not { } below || element.Element(Text("ruby-text")) is not { } above)
                    return;
                var size = SizeOf(tone.Look);
                var letters = Spanned(tone, (string?)above.Attribute(Text("style-name")));
                var small = letters == tone ? size / 2 : SizeOf(letters.Look);
                var look = words.styles.Look("ruby", (string?)element.Attribute(Text("style-name")), "ruby", place.Master);
                List<XElement> Written(XElement holder, Tone tone)
                {
                    // What it stands over are letters of the paragraph like the others.
                    var line = new Line(story, place, named, ground) { linked = true, Backwards = Backwards, last = holder == below ? last : null };
                    line.Inline(holder, tone);
                    if (holder == below)
                        last = line.last;
                    return line.Finish();
                }
                var text = Written(above, letters);
                foreach (var run in text.Where(t => t.Name == W + "r"))
                {
                    var properties = run.Element(W + "rPr");
                    if (properties == null)
                        run.AddFirst(properties = new XElement(W + "rPr"));
                    properties.Elements(W + "sz").Remove();
                    properties.Add(Said("sz", Whole(small * 2)));
                    Order(properties, LetterOrder);
                }

                // Beside the letters it runs down as Word's does; what stands below them only our own layout knows.
                var beside = look[OdfNs.Loext + "ruby-position"] == "inter-character";
                Put(new XElement(W + "ruby",
                    new XElement(W + "rubyPr", look[Style("ruby-position")] == "below" && !beside ? new XAttribute(Wml.Own + "below", "1") : null, Said("rubyAlign", beside ? "rightVertical" : look[Style("ruby-align")] switch { "left" => "left", "right" => "right", "distribute-letter" => "distributeLetter", "distribute-space" => "distributeSpace", _ => "center" }),
                        Said("hps", Whole(small * 2)), Said("hpsRaise", words.document.Ours && OdfUnits.Whole((string?)element.Attribute(W + "hpsRaise")) is > 0 and var raised ? Whole(raised) : Whole(Math.Max(2, size * 2 * 0.9))), Said("hpsBaseText", Whole(size * 2)), Said("lid", tone.Look[Style("language-asian")] is { Length: > 0 } language and not "none" ? language + "-" + tone.Look[Style("country-asian")] : "ja-JP")),
                    new XElement(W + "rt", text), new XElement(W + "rubyBase", Written(below, tone))), tone);
                space = false;
            }

            // Notes and comments.

            void Note(XElement note, Tone tone)
            {
                var kind = (string?)note.Attribute(Text("note-class")) == "endnote" ? "endnote" : "footnote";
                var notes = kind == "footnote" ? words.footnotes : words.endnotes;
                var label = (string?)note.Element(Text("note-citation"))?.Attribute(Text("label"));
                var made = OdfMarks.Hand(note, new XElement(W + kind));
                notes.Add(made);
                var id = notes.Count;
                made.SetAttributeValue(W + "id", id);
                var sign = words.Noted(kind, "citation-body-style-name", tone);
                if ((string?)note.Attribute(Text("id")) is { } name)
                    Begin("note:" + name);
                var reference = Run(sign, "", false);
                reference.Add(new XElement(W + (kind + "Reference"), label != null ? new XAttribute(W + "customMarkFollows", 1) : null, new XAttribute(W + "id", id)), label != null ? Spelled(label) : null);
                Add(reference);
                if ((string?)note.Attribute(Text("id")) is { } same)
                    End("note:" + same);
                space = false;

                var part = kind == "footnote" ? Footnotes : Endnotes;
                var page = words.PageOf(kind == "endnote" && words.EndnotesApart ? words.EndnotePage : words.sections[^1].Master);
                var inner = new Story(words, new Place { Part = part, Width = page.Width - page.Left - page.Right, Hidden = place.Hidden, Holders = [kind + "()"] });
                var body = note.Element(Text("note-body"));
                if (body != null)
                    inner.Walk(body);
                // A note without a paragraph has an empty one in the looks of notes (measured with LibreOffice).
                var others = !words.byOffice && !words.document.Ours;
                if (others && inner.Result.Count == 0)
                    inner.Walk(body = new XElement(Text("note-body"), new XElement(Text("p"))));
                // The note's number stands before its first letters, in our own files those of the table it begins with; OpenOffice sets it where the
                // paragraph begins, and the letters at its indent.
                var first = inner.Result.FirstOrDefault();
                if (first?.Name == W + "tbl" && words.document.Ours && first.Descendants(W + "p").FirstOrDefault() is { } within)
                    first = within;
                else if (first?.Name != W + "p")
                    inner.Result.Insert(0, first = Tiny());
                made.Add(inner.Result);
                var before = body?.Elements().FirstOrDefault();
                if (words.document.Ours && (before?.Name == OdfNs.Table + "table" || before?.Attribute(W + "holder") != null))
                    before = before.Descendants().FirstOrDefault(e => e.Name == Text("p") && e.Attribute(W + "holder") == null || e.Name == Text("h")) ?? before;
                var style = words.styles.Find("paragraph", (string?)before?.Attribute(Text("style-name")), place.Master);
                if (before?.Name == Text("p") || before?.Name == Text("h"))
                    style = words.Placed(style, before, inner.start);
                var (lines, letters) = words.LooksOf(style);
                var look = words.RunLook(words.NamedOf(style), words.Noted(kind, "citation-style-name", new Tone(letters, null, "note:" + (style?.Name ?? ""))), "", false);
                XElement Signed(params object?[] content) => new(W + "r", look.HasElements ? new XElement(look) : null, content);
                var settings = words.Notes(kind);
                var number = new List<XElement>();
                if ((string?)settings?.Attribute(Style("num-prefix")) is { Length: > 0 } prefix && label == null)
                    number.Add(Signed(Spelled(prefix)));
                number.Add(label != null ? Signed(Spelled(label)) : Signed(new XElement(W + (kind + "Ref"))));
                if ((string?)settings?.Attribute(Style("num-suffix")) is { Length: > 0 } suffix && label == null)
                    number.Add(Signed(Spelled(suffix)));
                // LibreOffice gives the sign the room of the hanging indent, and has the text right behind it where it takes more (measured).
                if (!words.byOffice && words.Indents(lines).First < (others ? 0 : -2) && (others ? words.document.Setting("NoGapAfterNoteNumber") != "true" : (string?)note.Element(Text("note-body"))?.Attribute(W + "tab") != "0"))
                    number.Add(Signed(new XElement(W + "tab", others ? new XAttribute(Docx.Wml.Own + "sign", "1") : null)));
                if (first.Element(W + "pPr") is { } properties)
                    properties.AddAfterSelf(number);
                else
                    first.AddFirst(number);
            }

            void Comment(XElement note, Tone tone)
            {
                if (place.Part is Footnotes or Endnotes or Comments || place.Part != Main)
                    return;
                var id = words.comments.Count;
                var name = (string?)note.Attribute(OdfNs.Office + "name") ?? "";
                var paragraph = (0x10000000 + id).ToString("X8", CultureInfo.InvariantCulture);
                var author = ((string?)note.Element(OdfNs.Dc + "creator") ?? "").Trim();
                var initials = (string?)note.Element(OdfNs.Meta + "creator-initials") ?? (string?)note.Element(OdfNs.Loext + "sender-initials") ?? string.Concat(author.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(n => n[0]));
                var said = new Story(words, new Place { Part = Comments, Width = 200 });
                said.Walk(new XElement("note", note.Elements().Where(e => e.Name.Namespace == OdfNs.Text)));
                said.Finish();
                // Answers and what is settled go by the last paragraph of a comment.
                said.Result[^1].SetAttributeValue(Wml.W14 + "paraId", paragraph);
                var date = OdfProperties.Date((string?)note.Element(OdfNs.Dc + "date"));
                words.comments.Add(new XElement(W + "comment", note.Attributes(OdfMarks.Number), new XAttribute(W + "id", id), new XAttribute(W + "author", author), date != null ? new XAttribute(W + "date", date + "Z") : null, new XAttribute(W + "initials", initials), said.Result));
                var parent = (string?)note.Attribute(OdfNs.Loext + "parent-name") is { } answered && words.commentNames.TryGetValue(answered, out var thread) ? thread.Paragraph : null;
                words.threads.Add((paragraph, parent, (string?)note.Attribute(OdfNs.Loext + "resolved") == "true"));
                holder.Add(new XElement(W + "commentRangeStart", new XAttribute(W + "id", id)));
                if (name.Length > 0)
                    words.commentNames[name] = (id, paragraph);
                if (name.Length == 0 || !note.Ancestors().Last().Descendants(OdfNs.Office + "annotation-end").Any(e => (string?)e.Attribute(OdfNs.Office + "name") == name))
                    EndComment(id, tone);
            }

            void EndComment(int id, Tone tone)
            {
                holder.Add(new XElement(W + "commentRangeEnd", new XAttribute(W + "id", id)));
                Put(new XElement(W + "commentReference", new XAttribute(W + "id", id)), tone);
            }

            /// <summary>What was taken away within the paragraph: the paragraphs that ended there end here, their marks gone too.</summary>
            void Removed(Change change, Tone tone)
            {
                var (before, all) = (story.gone, change.Gone!.Elements().Where(e => e.Name.Namespace != OdfNs.Office).ToList());
                story.gone = change;
                for (var i = 0; i < all.Count; i++)
                {
                    var block = all[i];
                    var plain = block.Name == Text("p") || block.Name == Text("h");
                    if (!plain)
                    {
                        if (block.Name == Text("change-start") || block.Name == Text("change-end"))
                            continue;
                        // A table or list stands between paragraphs: the one before it ends.
                        Close(tone, change);
                        var at = story.Result.Count;
                        story.Walk([block], place with { Flows = false });
                        foreach (var paragraph in story.Result.Skip(at).Where(r => r.Name == W + "p"))
                            story.MarkGone(paragraph, change);
                        continue;
                    }
                    var style = words.styles.Find("paragraph", (string?)block.Attribute(Text("style-name")), place.Master);
                    Inline(block, new Tone(words.LooksOf(style).Text, null, "c:" + (style?.Name ?? "")));
                    if (i + 1 < all.Count)
                        Close(tone, change);
                }
                story.gone = before;
            }

            /// <summary>Ends the paragraph being written, its mark taken away, and goes on in one more like it.</summary>
            void Close(Tone tone, Change change)
            {
                holder = root;
                story.Result.Add(story.Closed(this, paragraph ?? new XElement(W + "pPr"), named, tone, place, change));
                // Only the first of them begins a page or has a number.
                if (paragraph != null)
                {
                    paragraph = new XElement(paragraph);
                    paragraph.Elements(W + "pageBreakBefore").Remove();
                }
            }
        }
    }
}
