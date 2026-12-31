using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Equations;
using Bidi = FreeSlate.Text.Bidi;
using ListLevel = FreeSlate.Odf.OdfText.ListLevel;

namespace FreeSlate.Odf;

/// <summary>The text itself: its blocks and what stands in their lines.</summary>
sealed partial class OdfWords
{
    /// <summary>How the letters look where they stand.</summary>
    /// <param name="Look">Everything said of them.</param>
    /// <param name="Style">The named style of letters they have, where they have one.</param>
    /// <param name="Key">What tells this look from others.</param>
    /// <param name="Link">The style of the link around them, which stands over the common styles within it.</param>
    sealed record Tone(OdfLook Look, Named? Style, string Key, OdfStyle? Link = null);

    readonly Dictionary<string, XElement> known = new(StringComparer.Ordinal);

    /// <summary>What a run says of its letters beyond its paragraph's style.</summary>
    XElement RunLook(Named paragraph, Tone tone, string script, bool rtl)
    {
        var key = string.Join('\n', paragraph.Id, tone.Key, script, rtl);
        if (!known.TryGetValue(key, out var result))
        {
            var below = tone.Style != null ? Upon(paragraph.Letters, tone.Style.Letters) : paragraph.Letters;
            result = Less(Letters(tone.Look, script), below);
            if (tone.Style != null)
                result.Add(Said("rStyle", tone.Style.Id));
            if (script == "-complex")
                result.Add(new XElement(W + (rtl ? "rtl" : "cs")));
            Order(result, LetterOrder);
            known[key] = result;
        }
        return new XElement(result);
    }

    /// <param name="below">What stands below a paragraph of a drawn shape that has no named style.</param>
    (OdfLook Paragraph, OdfLook Text) LooksOf(OdfStyle? style, (OdfLook Paragraph, OdfLook Text)? below = null)
    {
        if (below is var (lines, letters) && !byOffice && styles.Chain(style).All(s => s.Automatic))
        {
            foreach (var step in styles.Chain(style).Reverse())
                (lines, letters) = (styles.Over(lines, step, "paragraph"), styles.Over(letters, step, "text"));
            return (lines.InLetters(letters), letters);
        }
        if (style == null)
            return (standard.Paragraph.InLetters(standard.Text), standard.Text);
        // A style of its own that names none it is built on is built on the standard one; so it is where the file has none of that name (measured with LibreOffice).
        if (style.Automatic && (style.Parent == null || !byOffice && !document.Ours && styles.Find("paragraph", style.Parent) is not { Automatic: false }))
            (lines, letters) = (styles.Over(standard.Paragraph, style, "paragraph"), styles.Over(standard.Text, style, "text"));
        else
            (lines, letters) = (styles.Look(style, "paragraph"), styles.Look(style, "text"));
        return (lines.InLetters(letters), letters);
    }

    Named NamedOf(OdfStyle? style) => styles.Chain(style).FirstOrDefault(s => !s.Automatic) is { } common && paragraphs.TryGetValue(common.Name, out var named) ? named : standard;

    /// <summary>
    /// The style a paragraph has where it stands: one with conditions gives way to others in what holds the paragraph (tables, text boxes, notes, sections, headers),
    /// the innermost first, then for the level of a heading and that of a list; what the paragraph itself says goes over these, too.
    /// </summary>
    OdfStyle? StyleIn(OdfStyle? style, Place place, int? outline, int? list)
    {
        if (styles.Chain(style).FirstOrDefault(s => !s.Automatic) is not { } common || common.Element.Element(Style("map")) == null)
            return style;
        static string Level(string kind, int level) => kind + "-level()=" + level.ToString(CultureInfo.InvariantCulture);
        var maps = common.Element.Elements(Style("map")).Select(m => (Condition: string.Concat((((string?)m.Attribute(Style("condition"))) ?? "").Where(c => !char.IsWhiteSpace(c))), Style: (string?)m.Attribute(Style("apply-style-name")))).ToList();
        foreach (var holds in place.Holders.Concat([outline is { } heading ? Level("outline", heading) : "", list is { } item ? Level("list", item) : ""]))
        {
            if (holds.Length == 0 || maps.Find(m => m.Condition == holds || m.Condition.EndsWith(":" + holds, StringComparison.Ordinal)).Style is not { } name
                || styles.Find("paragraph", name, ofMaster: true) is not { Automatic: false } other || other == common)
                continue;
            return style == common ? other : Given(style!, other);
        }
        return style;
    }

    /// <summary>An automatic style that stands on another common one than it says.</summary>
    OdfStyle Given(OdfStyle style, OdfStyle other)
    {
        if (!given.TryGetValue((style, other), out var made))
        {
            var element = new XElement(style.Element);
            element.SetAttributeValue(Style("parent-style-name"), other.Name);
            given[(style, other)] = made = new OdfStyle(style.Name, style.Family, element, style.Automatic, style.Master);
        }
        return made;
    }

    /// <summary>What a paragraph's own style says without the common one it stands on, which counts for nothing in drawn shapes (measured with LibreOffice); null for a common one.</summary>
    OdfStyle? Bare(OdfStyle? style)
    {
        if (style is not { Automatic: true })
            return null;
        if (!bare.TryGetValue(style, out var made))
        {
            var element = new XElement(style.Element);
            element.SetAttributeValue(Style("parent-style-name"), null);
            // Boxes, grounds and shadows of paragraphs are unknown there; what such a style says of a filling is the shape's.
            element.Elements().Where(e => e.Name.LocalName == "graphic-properties").Remove();
            var lines = element.Element(Style("paragraph-properties"));
            lines?.Attributes().Where(a => a.Name == Fo("background-color") || a.Name == Style("shadow")
                || a.Name.LocalName.StartsWith("border", StringComparison.Ordinal) || a.Name.LocalName.StartsWith("padding", StringComparison.Ordinal)).Remove();
            lines?.Elements(Style("background-image")).Remove();
            bare[style] = made = new OdfStyle(style.Name, style.Family, element, style.Automatic, style.Master);
        }
        return made;
    }

    /// <summary>What tells the looks of letters at a place from those elsewhere: those of drawn shapes stand on what is said of their shape.</summary>
    string Scope(Place place)
    {
        if (byOffice || place.Below is not var (_, letters))
            return place.Master ? "m:" : "c:";
        if (!scopes.TryGetValue(letters, out var number))
            scopes[letters] = number = scopes.Count;
        return "d" + number.ToString(CultureInfo.InvariantCulture) + (place.Master ? "m:" : "c:");
    }

    readonly Dictionary<OdfStyle, OdfStyle> bare = [];
    readonly Dictionary<OdfLook, int> scopes = [];

    /// <summary>
    /// The style of a paragraph: where it names none the file has, or one of its own that stands on none, by what holds the paragraph (see
    /// OdfBuiltInStyles.Placed); in drawn shapes only what its own one says.
    /// </summary>
    OdfStyle? Placed(OdfStyle? style, XElement p, Place place) =>
        !byOffice && !document.Ours && place.Below != null ? Bare(style) : byOffice || document.Ours || style is { Automatic: false } || style?.Parent is { } parent && styles.Find("paragraph", parent) is { Automatic: false } || OdfBuiltInStyles.Placed(document, p) is not { } usual ? style
            : style == null ? usual : Given(style, usual);

    /// <summary>What lists look like that name no style the file has.</summary>
    readonly XElement usualList = OdfBuiltInStyles.List();

    /// <summary>The styles of paragraphs whose own style gives way to another one.</summary>
    readonly Dictionary<(OdfStyle, OdfStyle), OdfStyle> given = [];

    int drawings, marks, revisions;

    static XElement Spelled(string text) => new(W + "t", new XAttribute(OdfNs.Xml + "space", "preserve"), text);

    static XElement Instruction(string code) => new(W + "instrText", new XAttribute(OdfNs.Xml + "space", "preserve"), code);

    static XElement Sign(string type) => new(W + "fldChar", new XAttribute(W + "fldCharType", type));

    /// <summary>The words, codes and signs of a text with fields in it (see <see cref="OdtWriter.NestedCode"/>); null where its brackets do not go together.</summary>
    /// <param name="coded">Whether it is the code of a field itself.</param>
    /// <param name="flat">The text with nothing but what the fields show.</param>
    static List<XElement>? Unfolded(string text, bool coded, out string flat)
    {
        flat = "";
        var (result, seen, showing) = (new List<XElement>(), new StringBuilder(), new Stack<bool>());
        for (int at = 0, end; at < text.Length; at = end)
        {
            if (text[at] is OdtWriter.FieldOpens or OdtWriter.FieldShows or OdtWriter.FieldCloses)
            {
                end = at + 1;
                if (text[at] != OdtWriter.FieldOpens && (!showing.TryPop(out var shown) || shown && text[at] == OdtWriter.FieldShows))
                    return null;
                if (text[at] != OdtWriter.FieldCloses)
                    showing.Push(text[at] == OdtWriter.FieldShows);
                result.Add(Sign(text[at] switch { OdtWriter.FieldOpens => "begin", OdtWriter.FieldShows => "separate", _ => "end" }));
                continue;
            }
            end = text.IndexOfAny([OdtWriter.FieldOpens, OdtWriter.FieldShows, OdtWriter.FieldCloses], at) is >= 0 and var next ? next : text.Length;
            if (showing.All(s => s))
                seen.Append(text, at, end - at);
            result.Add((showing.TryPeek(out var shows) ? shows : !coded) ? Spelled(text[at..end]) : Instruction(text[at..end]));
        }
        flat = seen.ToString();
        return showing.Count == 0 ? result : null;
    }

    /// <summary>
    /// The lists of a text of another program than Word. One that goes on with the list before it goes on with the one that stands last
    /// in the file, whether in a cell, a frame, a note or the text, where that has the same style; in files of the time before
    /// OpenOffice.org 3 with the last one of its style, whatever lists stand between them. The items in the text, in the notes
    /// and in frames, headers and footers are counted each for themselves (measured with LibreOffice).
    /// </summary>
    sealed class Listing(bool elder)
    {
        readonly Dictionary<string, int[][]> known = new(StringComparer.Ordinal), styled = new(StringComparer.Ordinal);
        (int[][] Numbers, string? Style)? last;

        /// <summary>The numbers of a list by where its items stand (see <see cref="Area"/>) and their level.</summary>
        /// <param name="before">The id of the list it says to go on with, or "".</param>
        /// <param name="goes">Whether it goes on with the last list.</param>
        /// <param name="outline">For a list of the headings' numbering, how these count: the first such list counts with them (measured with LibreOffice).</param>
        public int[][] Of(string id, string before, bool goes, string? style, int area, int[]? outline)
        {
            if (!known.TryGetValue(before, out var numbers) && !(goes && elder && id.Length == 0 && styled.TryGetValue(style ?? "", out numbers)))
            {
                numbers = goes && last is { } list && list.Style == style ? list.Numbers : [new int[11], new int[11], new int[11]];
                if (outline != null && !styled.ContainsKey(style ?? ""))
                    numbers[area] = outline;
            }
            last = (numbers, style);
            styled[style ?? ""] = numbers;
            if (id.Length > 0)
                known[id] = numbers;
            return numbers;
        }

        public static int Area(Place place) => place.Framed > 0 ? 2 : place.Part switch { Main => 0, Footnotes or Endnotes => 1, _ => 2 };
    }

    readonly Listing listing;

    /// <summary>A story of the document: the body, a header, a note, the text of a frame or a cell.</summary>
    sealed partial class Story
    {
        readonly OdfWords words;
        readonly Place start;
        readonly OdfStyles styles;

        public Story(OdfWords words, Place start)
        {
            (this.words, this.start, styles) = (words, start, words.styles);
            counter = new Counter(words, start.Framed > 0 && !words.byOffice && !words.document.Ours);
        }

        public List<XElement> Result { get; } = [];

        /// <summary>The numbers of the story's lists: those of its cells and what stands around them count on together.</summary>
        Counter counter;
        Dictionary<string, int[]> lists = new(StringComparer.Ordinal), byStyle = new(StringComparer.Ordinal);
        int[] counters = new int[11], outline = new int[11];

        /// <summary>Whether anything stands in the section yet, and in the document.</summary>
        bool any;

        /// <summary>Whether something of it is to be seen: hidden text alone begins no page.</summary>
        bool shown;

        /// <summary>Whether something to be seen stands on the page before a section that has begun on it and holds nothing yet.</summary>
        bool goes;
        string? breaks;
        string? later;

        /// <summary>Which page the text has come to, by the breaks the file says.</summary>
        int page = 1;

        /// <summary>The frames that stand on a page rather than at a paragraph, until a paragraph of that page comes.</summary>
        readonly List<(int Page, XElement Frame)> waiting = [];

        /// <summary>The insertions the text runs through.</summary>
        List<Change> open = [];

        /// <summary>A story within this one, whose lists count on with it.</summary>
        Story Within(Place place) => new(words, place) { counter = counter, lists = lists, byStyle = byStyle, counters = counters, outline = outline, open = open };

        public void Walk(XElement holder) => Walk(holder.Elements(), start);

        /// <summary>Ends the story: what still waits for a paragraph gets the last one, and a paragraph stands at the end.</summary>
        public void Finish()
        {
            // Behind a table that ends the text LibreOffice has an empty paragraph, behind one that ends a header, a frame or a cell nothing (measured):
            // what Word needs there takes no height.
            var last = Result.LastOrDefault();
            var isTable = last?.Name == W + "tbl";
            if (isTable && start.Flows && !words.byOffice && !words.document.Ours)
                Walk([new XElement(Text("p"), new XAttribute(OdfMarks.Number, 0), new XAttribute(Text("style-name"), "Standard"))], start);
            else if (last == null || isTable || last.Element(W + "pPr")?.Element(W + "sectPr") != null)
                Result.Add(Tiny(isTable ? 0 : 1));
            if (waiting.Count > 0)
            {
                foreach (var (_, frame) in waiting)
                    Stand(frame, Result.LastOrDefault(r => r.Name == W + "p") ?? Result[^1]);
                waiting.Clear();
            }
        }

        /// <summary>Has a frame of the page stand at a paragraph.</summary>
        void Stand(XElement frame, XElement paragraph)
        {
            if (words.Drawing(frame, start, null, standing: true) is not { } drawing)
                return;
            if (drawing.Annotation<Floater>() is { } floater)
            {
                // It stands at the frame itself, not in its text.
                Move(floater.Shape, floater.Stands?.Across ?? 0, floater.Stands?.Down ?? 0);
                start.Lifts!.Add(new Lifted(floater.Shape, floater.Stands is { Behind: true }, OfFrame: true));
            }
            else
                paragraph.Add(new XElement(W + "r", drawing));
        }

        /// <summary>
        /// A text without a flow of its own (text:page-sequence, as desktop publishing has it): as many pages as it names, each of the
        /// page style it names, with nothing on them but the frames that stand there.
        /// </summary>
        void Pages(XElement sequence)
        {
            var frames = sequence.ElementsAfterSelf().Where(e => e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Dr3d).ToLookup(PageOf);
            foreach (var sheet in sequence.Elements(Text("page")))
            {
                var master = styles.MasterPage((string?)sheet.Attribute(Text("master-page-name")) ?? "") ?? words.sections[^1].Master;
                words.Begin(new Section { Master = master }, Result, any: placed > 0);
                var paragraph = Tiny();
                Result.Add(paragraph);
                foreach (var frame in frames[++placed])
                    Stand(frame, paragraph);
            }
            page = Math.Max(1, placed);
            any = true;
        }

        /// <summary>How many pages such a text has got, whose frames stand already.</summary>
        int placed;

        static int PageOf(XElement frame) => (string?)frame.Attribute(Text("anchor-type")) == "page" ? Math.Max(1, OdfUnits.Whole((string?)frame.Attribute(Text("anchor-page-number"))) ?? 1) : 1;

        void Walk(IEnumerable<XElement> elements, Place place)
        {
            foreach (var element in elements)
            {
                switch (element.Name.LocalName)
                {
                    case "p" or "h" when element.Name.Namespace == OdfNs.Text:
                        Paragraph(element, place, null);
                        break;
                    case "list" when element.Name.Namespace == OdfNs.Text:
                        List(element, 1, null, place);
                        break;
                    case "numbered-paragraph":
                        NumberedParagraph(element, place);
                        break;
                    case "table" when element.Name.Namespace == OdfNs.Table:
                        Table(element, place);
                        stretch.Empty &= !place.Flows;
                        break;
                    case "section" when element.Name.Namespace == OdfNs.Text:
                        if (Included(element) is { } source)
                            Part(element, place, inner => Within(source, inner, () => Walk(element.Elements(), inner)));
                        else
                            Part(element, place);
                        break;
                    case "table-of-content" or "illustration-index" or "table-index" or "object-index" or "user-index" or "alphabetical-index" or "bibliography" when element.Name.Namespace == OdfNs.Text:
                        Index(element, place);
                        break;
                    case "index-title" when element.Name.Namespace == OdfNs.Text:
                        Apart(place, () => Walk(element.Elements(), place));
                        break;
                    case "index-body" when element.Name.Namespace == OdfNs.Text:
                        Walk(element.Elements(), place);
                        break;
                    case "soft-page-break":
                        page++;
                        break;
                    case "page-sequence" when place.Flows:
                        Pages(element);
                        break;
                    case "change-start" when words.changes.TryGetValue((string?)element.Attribute(Text("change-id")) ?? "", out var change):
                        open.Add(change);
                        break;
                    case "change-end":
                        open.RemoveAll(c => c.Id == (string?)element.Attribute(Text("change-id")));
                        break;
                    case "change" when words.changes.TryGetValue((string?)element.Attribute(Text("change-id")) ?? "", out var gone):
                        Removed(gone, place);
                        break;
                    default:
                        if ((element.Name.Namespace == OdfNs.Draw || element.Name.Namespace == OdfNs.Dr3d) && !(place.Flows && PageOf(element) <= placed))
                            waiting.Add((PageOf(element), element));
                        break;
                }
            }
        }

        // Lists.

        /// <summary>Where a paragraph stands in a list.</summary>
        /// <param name="Level">The level's place, from 0.</param>
        /// <param name="Wanted">The numbers it and the levels above have.</param>
        sealed record Item(XElement List, ListLevel Said, int Level, bool Labelled, int[] Wanted);

        void List(XElement list, int depth, XElement? outer, Place place)
        {
            var name = (string?)list.Attribute(Text("style-name"));
            var style = words.ListStyle(name, place.Master) ?? outer;
            // One without a style has the usual signs, whatever its paragraphs' styles say; in a drawn shape it has none (measured with LibreOffice).
            if (depth == 1 && place.Below == null && !words.byOffice && !words.document.Ours)
                style ??= words.usualList;
            if (depth == 1)
            {
                var goes = (string?)list.Attribute(Text("continue-numbering")) == "true";
                var (id, before) = ((string?)list.Attribute(OdfNs.Xml + "id") ?? "", (string?)list.Attribute(Text("continue-list")) ?? "");
                if (words.byOffice)
                {
                    // Word goes on with each of its lists wherever it comes back to it.
                    if (!lists.TryGetValue(before, out var same) && (!byStyle.TryGetValue(name ?? "", out same) || !goes))
                        byStyle[name ?? ""] = same = new int[11];
                    counters = same;
                    if (id.Length > 0)
                        lists[id] = counters;
                }
                else
                {
                    var area = Listing.Area(place);
                    var headings = style != null && style == words.Outline && !words.document.Ours;
                    counters = words.listing.Of(id, before, goes, name, area, headings ? outline : null)[area];
                    // In files of old programs the headings outside of lists go on with the last such list (measured with LibreOffice).
                    if (headings && words.document.Elder)
                        outline = counters;
                }
            }
            foreach (var item in list.Elements())
            {
                var header = item.Name == Text("list-header");
                if (!header && item.Name != Text("list-item"))
                {
                    // Changes and page breaks stand between items too.
                    Walk([item], place);
                    continue;
                }
                var first = !header;
                foreach (var child in item.Elements())
                {
                    if (child.Name == Text("p") || child.Name == Text("h"))
                    {
                        Listed(child, depth, style, first ? item : null, place);
                        first = false;
                    }
                    else if (child.Name == Text("list"))
                        List(child, depth + 1, style, place);
                    else
                        Walk([child], place);
                }
            }
        }

        void Listed(XElement p, int depth, XElement? style, XElement? item, Place place)
        {
            depth = Math.Min(depth, 10);
            // A list without a style of its own has the one its paragraphs' style names.
            var chain = styles.Chain(styles.Find("paragraph", (string?)p.Attribute(Text("style-name")), place.Master)).ToList();
            style ??= chain.Select(s => words.ListStyle(s.Attribute(Style("list-style-name")), place.Master)).FirstOrDefault(l => l != null);
            // In a list of the headings' numbering a heading counts at its own level (measured with LibreOffice).
            if (style != null && style == words.Outline && !words.byOffice && !words.document.Ours)
                depth = chain.Select(words.Heads).FirstOrDefault(l => l != null) ?? (p.Name == Text("h") ? Math.Clamp(OdfUnits.Whole((string?)p.Attribute(Text("outline-level"))) ?? 1, 1, 10) : depth);
            if (words.ShownAt(style, depth) is not { } level)
            {
                Paragraph(p, place, null, depth);
                return;
            }
            if (style != words.Outline && ByOutline(p, place))
            {
                // It counts at its own level then, whatever that of the list around it is.
                var own = Math.Clamp(OdfUnits.Whole((string?)p.Attribute(Text("outline-level"))) ?? 1, 1, 10);
                if (item != null)
                    Count(style, item, own);
                Paragraph(p, place, own <= 9 && LevelOf(words.Outline, own) is { } look ? new Item(words.Outline!, look, own - 1, item != null, Numbers(counters)) : null, depth);
                return;
            }
            if (item != null)
            {
                Count(style, item, depth);
                // An item may have another list's look: its own.
                if (words.ListStyle((string?)item.Attribute(Text("style-override")), place.Master) is { } other && words.ShownAt(other, depth) is { } different)
                    (style, level) = (other, different);
            }
            Paragraph(p, place, new Item(style!, level, Math.Min(depth, 9) - 1, item != null, Numbers(counters)));
        }

        void Count(XElement? style, XElement item, int depth)
        {
            if (OdfUnits.Whole((string?)item.Attribute(Text("start-value"))) is { } set)
                counters[depth] = set;
            else if (counters[depth] == 0 || counters[depth] == int.MinValue)
                counters[depth] = StartOf(style, depth);
            else
                counters[depth]++;
            Follow(style, counters, depth);
        }

        /// <summary>
        /// Whether a heading in a list looks as the outline says of its level: none of the styles it stands on is that of a level or of a list (measured with LibreOffice).
        /// </summary>
        bool ByOutline(XElement p, Place place) =>
            p.Name == Text("h") && place.Below == null && !words.byOffice && !words.document.Ours && styles.Find("paragraph", (string?)p.Attribute(Text("style-name")), place.Master) is { } style
            && styles.Chain(style).All(s => words.Heads(s) == null && s.Attribute(Style("list-style-name")) == null);

        /// <summary>
        /// The level at which the outline counts a paragraph that stands in no list; null for none. In the files of other programs it is that of the common
        /// style, where this is the style of a level, for paragraphs as for headings; else a heading's own, but not where the style stands on that of a level, where it
        /// says that it has no list or another one, nor where the file does not have it (measured with LibreOffice).
        /// </summary>
        int? Counted(XElement p, OdfStyle? style, bool known, Place place)
        {
            var own = p.Name == Text("h") ? Math.Clamp(OdfUnits.Whole((string?)p.Attribute(Text("outline-level"))) ?? 1, 1, 10) : (int?)null;
            var chain = styles.Chain(style).ToList();
            if (words.byOffice || words.document.Ours)
                return chain.Exists(s => s.Attribute(Style("list-style-name")) is { Length: > 0 } list && (list != "Outline" || styles.List(list, place.Master) != null)) ? null : own;
            if (!known || place.Below != null)
                return null;
            var common = chain.Find(s => !s.Automatic);
            foreach (var step in chain)
            {
                if (step.Attribute(Style("list-style-name")) is { } list && (list.Length == 0 || words.ListStyle(list, place.Master) != null))
                    return list != "Outline" ? null : (common != null ? words.Heads(common) : null) ?? own ?? Outlined(step) ?? 1;
                if (words.Heads(step) is { } level)
                    return step == common ? level : null;
            }
            return own;
        }

        static int StartOf(XElement? style, int depth) => OdfUnits.Whole((string?)LevelOf(style, depth)?.Element.Attribute(Text("start-value"))) ?? 1;

        /// <summary>Lets the levels below begin anew, and those above that have not begun yet begin.</summary>
        static void Follow(XElement? style, int[] counters, int depth)
        {
            for (var i = depth + 1; i < counters.Length; i++)
                counters[i] = 0;
            for (var i = 1; i < depth; i++)
            {
                if (counters[i] == 0)
                    counters[i] = StartOf(style, i);
            }
        }

        static int[] Numbers(int[] counters) => counters[1..10];

        void NumberedParagraph(XElement element, Place place)
        {
            var style = words.ListStyle((string?)element.Attribute(Text("style-name")), place.Master);
            var depth = Math.Clamp(OdfUnits.Whole((string?)element.Attribute(Text("level"))) ?? 1, 1, 10);
            var id = (string?)element.Attribute(Text("list-id")) ?? (string?)element.Attribute(Text("style-name")) ?? "";
            if (!lists.TryGetValue(id, out var count) || (string?)element.Attribute(Text("continue-numbering")) == "false")
                lists[id] = count = new int[11];
            counters = count;
            foreach (var p in element.Elements())
                Listed(p, depth, style, element, place);
        }

        // Paragraphs.

        /// <summary>The empty paragraph our own writer has left out before a paragraph or table that begins a page: the end of a section stood in it.</summary>
        void Ended(XElement block, Place place)
        {
            if (words.document.Ours && (string?)block.Attribute(W + "ended") is { } style)
                Paragraph(new XElement(Text("p"), new XAttribute(Text("style-name"), style), new XAttribute(OdfMarks.Number, 0)), place, null);
        }

        /// <param name="depth">The level of the list it stands in, from 1; null where that has no look and for one outside of lists.</param>
        void Paragraph(XElement p, Place place, Item? item, int? depth = null)
        {
            Ended(p, place);
            if (words.document.Ours && p.Attribute(W + "holder") != null && p.Elements().ToList() is [var only] && only.Attribute(W + "tbl") != null && only.Element(OdfNs.Draw + "text-box")?.Element(OdfNs.Table + "table") is { } lined)
            {
                // A table our own writer has put into a frame, because other programs have none where it stands.
                Table(lined, place);
                return;
            }
            var from = Result.Count;
            var heading = p.Name == Text("h");
            var called = (string?)p.Attribute(Text("style-name"));
            var known = called == null && heading && !words.byOffice && !words.document.Ours ? OdfBuiltInStyles.Heading(words.document, p) : styles.Find("paragraph", called, place.Master);
            var style = words.StyleIn(words.Placed(known, p, place), place, heading ? OdfUnits.Whole((string?)p.Attribute(Text("outline-level"))) ?? 1 : null, item?.Level + 1 ?? depth);
            var named = words.NamedOf(style);
            var (look, text) = words.LooksOf(style, place.Below);
            var outlined = heading ? Math.Clamp(OdfUnits.Whole((string?)p.Attribute(Text("outline-level"))) ?? 1, 1, 10) : (int?)null;
            // Headings are numbered by the outline where no list holds them. LibreOffice counts those too whose level shows no numbers (measured).
            if (item == null && (depth == null || words.byOffice || words.document.Ours) && Counted(p, style, called == null || known != null, place) is <= 9 and { } level && words.Outline is { } headings && (words.Numbers(level) || !words.byOffice && !words.document.Ours))
            {
                var counts = (string?)p.Attribute(Text("is-list-header")) != "true";
                if (counts)
                {
                    if (OdfUnits.Whole((string?)p.Attribute(Text("start-value"))) is { } set && (string?)p.Attribute(Text("restart-numbering")) != "false")
                        outline[level] = set;
                    else
                        outline[level] = outline[level] == 0 || (string?)p.Attribute(Text("restart-numbering")) == "true" ? StartOf(headings, level) : outline[level] + 1;
                    Follow(headings, outline, level);
                }
                if (words.Seen(level) && LevelOf(headings, level) is { } said)
                    item = new Item(headings, said, level - 1, counts, Numbers(outline));
            }
            var hidden = place.Hidden || p.Descendants(Text("hidden-paragraph")).Any(h => (string?)h.Attribute(Text("is-hidden")) == "true" && h.Ancestors().First(a => a.Name == Text("p") || a.Name == Text("h")) == p);
            hidden |= !words.byOffice && !words.document.Ours && text[Text("display")] == "none";
            if (hidden != place.Hidden)
                place = place with { Hidden = hidden };

            var (parted, lower) = (words.sections.Count, Result.LastOrDefault()?.Annotation<Room>()?.After ?? 0);
            var (broken, restyled) = (Break(style, look, place), styled);
            place = Now(place);
            parted = words.sections.Count - parted;
            var (left, right, _) = words.Indents(look);
            // What stands beside a paragraph from right to left counts its margins and places from there (measured with LibreOffice).
            var against = !words.byOffice && !words.document.Ours && (look[Style("writing-mode")] is "rl-tb" or "rl" || look[Style("writing-mode")] is null or "page" && (place.Backwards ?? words.backwards));
            var inset = ((against ? right : left) + place.Left, (against ? left : right) + place.Right, !words.SpacesStart && (broken || !any) ? 0 : words.Above(look), against);
            var column = (breaks == "column" || place.Flows && look[Fo("break-before")] == "column") && (words.byOffice || words.document.Ours || Columned(place));
            var frames = p.Descendants(OdfNs.Draw + "frame").Where(f => f.Ancestors().First(a => a.Name == Text("p") || a.Name == Text("h")) == p).ToList();
            if (words.document.Ours && frames.Exists(f => words.Framing(f, place) != null))
            {
                // Paragraphs in a frame of Word's own stand before the paragraph the frame belongs to, behind the break that ended the one before them.
                if ((broken || column) && look[W + "br"] == "last" && Result.LastOrDefault() is { } parting && parting.Name == W + "p")
                {
                    parting.Add(new XElement(W + "r", new XElement(W + "br", new XAttribute(W + "type", column ? "column" : "page"))));
                    broken = column = false;
                }
                foreach (var frame in frames)
                {
                    if (words.Framing(frame, place) is { } framing)
                        Framed(frame, framing, place);
                }
            }
            // Tables that float stand before the paragraph they belong to.
            foreach (var frame in frames)
            {
                if (Floating(frame, place) is not { } table)
                    continue;
                var wide = OdfUnits.Percent((string?)frame.Attribute(Style("rel-width"))) is > 0 and var share ? place.Width * share : OdfPlace.Of(frame).Width;
                Table(table, place with { Width = Math.Max(5, wide), Left = 0, Right = 0, Backwards = words.byOffice || words.document.Ours ? place.Backwards : Runs(words.shapes.Look(frame, place.Master)) ?? against }, words.Floats(frame, place, inset), broken);
                broken = false;
            }
            // A paragraph our own writer has put there for frames alone is none of the text.
            if (words.document.Ours && p.Attribute(W + "holder") != null && !broken && !column && p.Elements().All(e => Floating(e, place) != null || words.Framing(e, place) != null))
                return;
            var properties = Lines(place, style, named, look, text, item);
            // Programs but Word keep what stands above a paragraph where a page begins with it: so does Word where the break stands in the text,
            // which leaves an empty box where there is one around the paragraph.
            var keeps = !words.byOffice && !words.document.Ours && words.SpacesStart && words.Above(look) > 0.05;
            var kept = keeps && broken && (!words.BreaksDrop || restyled || stretch.Around > 0);
            var how = !broken && !column ? null : words.document.Ours ? look[W + "br"] : kept && !words.Boxed(look) ? "first" : null;
            var begins = broken && how == null;
            properties.Elements(W + "pageBreakBefore").Remove();
            if (begins != (named.Lines.Element(W + "pageBreakBefore") is { } always && On(always)))
                properties.Add(Flag("pageBreakBefore", begins));
            var levels = styles.Chain(style).Select(Outlined).FirstOrDefault(l => l != null);
            if (outlined is { } own ? named.Outline != own && levels != own : (named.Outline ?? levels) is <= 9 && p.Name == Text("p") && !words.byOffice && place.Flows)
                properties.Add(Said("outlineLvl", outlined is <= 9 and { } deep ? (deep - 1).ToString(CultureInfo.InvariantCulture) : "9"));

            if (stretch.Count > 0 && !place.Hidden)
            {
                if (words.Boxed(look))
                    properties.Add(new XAttribute(Wml.Own + "stretch", place.Flows && stretch.Around > 0 ? stretch.Count : -stretch.Count), place.Flows && stretch.Empty ? new XAttribute(Wml.Own + "first", 1) : null);
                stretch.Empty &= !place.Flows;
            }
            var paint = words.Ground(look) ?? place.Ground;
            var tone = new Tone(text, null, words.Scope(place) + (style?.Name ?? ""));
            var line = new Line(this, place, named, paint) { Backwards = look[Style("writing-mode")] is "rl-tb" or "rl" };
            if (how != null || column)
            {
                var stop = new XElement(W + "br", new XAttribute(W + "type", column ? "column" : "page"));
                if (how == "last" && Result.LastOrDefault() is { } ended && ended.Name == W + "p")
                    ended.Add(new XElement(W + "r", stop));
                else
                    line.Put(stop, tone);
            }
            breaks = later;
            later = null;
            if (place is { Flows: true, Hidden: false } && waiting.Count > 0)
            {
                foreach (var (_, frame) in waiting.Where(w => w.Page <= page))
                    line.Stand(frame, tone);
                line.Begin();
                waiting.RemoveAll(w => w.Page <= page);
            }
            if (words.targets.TryGetValue(p, out var target))
                line.Mark(target, []);
            var large = look.Child(Style("drop-cap"));
            var foreign = !words.byOffice && !words.document.Ours;
            line.Skip = large != null && !foreign && (words.document.Ours || item is not { Labelled: true }) ? DropCap(p, large, look, text, named, properties, place, item != null) : 0;
            line.Inset = inset;
            line.Aligned = look[Fo("text-align")];
            line.Inline(p, tone, properties);

            var (end, label) = words.byOffice ? (tone, tone) : line.EndOf(p, tone);
            var holder = Closed(line, line.Properties ?? properties, named, end, place);
            if (item != null && label.Key != end.Key)
            {
                // The label before the paragraph has letters of its own.
                var letters = words.RunLook(named, label, "", false);
                Order(letters, LetterOrder);
                var held = holder.Element(W + "pPr");
                if (held == null)
                    holder.AddFirst(held = new XElement(W + "pPr"));
                held.Add(new XElement(Wml.Own + "label", letters));
            }
            var before = words.Above(look);
            if (keeps && lower > 0.05 && !words.Sums && !words.BreaksDrop && !words.BreaksOverlap && (how != null || parted > 0 || kept))
                Distance([holder], after: false, lower);
            holder.AddAnnotation(new Room(before, OdfUnits.Points(look[Fo("margin-bottom")]) ?? 0));
            if (before > 0 && (!words.SpacesStart && (broken || !any) || column && words.BreaksDrop && !words.document.Ours))
            {
                Distance([holder], after: false, -before);
                before = 0;
            }
            if (line.Heads.Count > 0)
            {
                // The distance above the paragraph lies beside the pictures over it, or above them. Some files want it once more below what
                // pushed the first line down (see LayoutProfile.PushedKeepsSpace).
                Result.AddRange(line.Heads);
                if (!words.Pushes)
                    Distance([holder], after: false, -before);
            }
            if (line.Above > 0.05)
                Distance([holder], after: false, line.Above + (words.Pushes ? before : 0));
            if (large != null && foreign && Capital(holder, large, look, text, named, tone, place) is { } capital)
                Result.Add(capital);
            Result.Add(holder);
            // A table before it has its distance below: Word's tables have none, so the paragraph takes it where no break parts them.
            if (under > 0.05 && (!broken && !column || words.byOffice || words.document.Ours) && holder.Annotation<Room>() is { } room && (words.Sums ? under : under - room.Before) is > 0.05 and var more)
                Distance([holder], after: false, more);
            under = 0;
            any = true;
            shown |= !place.Hidden;
            page += p.Descendants(Text("soft-page-break")).Count();
            if (place is { Flows: true, Unseen: false } && look[Fo("break-after")] is "page" or "column")
                breaks = look[Fo("break-after")];
            OdfMarks.Hand(p, Result, from);
        }

        /// <summary>The paragraphs of a frame of Word's own, each of which says of the frame what it is.</summary>
        void Framed(XElement frame, XElement framing, Place place)
        {
            var (since, begun, ends, then, below) = (Result.Count, any, breaks, later, under);
            (breaks, later, under) = (null, null, 0);
            var width = OdfPlace.Of(frame).Width;
            // Lines round the frame are its paragraphs' own to Word.
            var lines = SharedLines((string?)frame.Attribute(W + "pBdr"), "pBdr");
            Walk(frame.Element(OdfNs.Draw + "text-box")!.Elements(), place with { Flows = false, Area = null, Columned = false, Left = 0, Right = 0, Width = width > 0 ? width : place.Width });
            foreach (var paragraph in Result.Skip(since).Where(p => p.Name == W + "p"))
            {
                if (paragraph.Element(W + "pPr") is not { } properties)
                    paragraph.AddFirst(properties = new XElement(W + "pPr"));
                if (lines != null)
                    properties.Element(W + "pBdr")?.Remove();
                properties.Add(new XElement(framing), lines == null ? null : new XElement(lines), (string?)frame.Attribute(W + "textDirection") is { } direction ? Said("textDirection", direction) : null);
                Order(properties, ParagraphOrder);
            }
            (any, breaks, later, under) = (begun, ends, then, below);
        }

        /// <summary>A paragraph of the lines written so far, its mark looking as its own letters do.</summary>
        XElement Closed(Line line, XElement properties, Named named, Tone tone, Place place, Change? removed = null)
        {
            var mark = words.RunLook(named, tone, "", false);
            if (place.Hidden && mark.Element(W + "vanish") == null)
                mark.Add(new XElement(W + "vanish"));
            Order(mark, LetterOrder);
            // Whether the paragraph's end was inserted or taken away stands before all else.
            if (removed != null)
                mark.AddFirst(removed.Markup("del", ++words.revisions));
            if (open.LastOrDefault(c => c.Kind == "insertion") is { } inserted)
                mark.AddFirst(inserted.Markup("ins", ++words.revisions));
            properties = new XElement(properties);
            if (mark.HasElements)
                properties.Add(mark);
            Order(properties, ParagraphOrder);
            var content = line.Finish();
            if (!words.byOffice && !words.document.Ours)
                Turn(content, On(properties.Element(W + "bidi") ?? named.Lines.Element(W + "bidi") ?? new XElement(W + "bidi", Val("0"))));
            // A formula alone in its paragraph Word sets in the middle, wherever the paragraph's lines stand: it says itself where it does not.
            if (!words.byOffice && line.Aligned != "center" && content.FindIndex(e => e.Name == MathLayout.M + "oMath") is >= 0 and var at && content.All(e => e == content[at] || e.Name.LocalName is "bookmarkStart" or "bookmarkEnd"))
                content[at] = new XElement(MathLayout.M + "oMathPara", new XElement(MathLayout.M + "oMathParaPr", new XElement(MathLayout.M + "jc", new XAttribute(MathLayout.M + "val",
                    line.Aligned is "end" or "right" ? "right" : "left"))), content[at]);
            if (place.Area != null && words.PastMargin && content.DescendantsAndSelf(W + "tab").Any())
                properties.SetAttributeValue(Docx.Wml.Own + "bounded", 1);
            return new XElement(W + "p", properties.HasElements || properties.HasAttributes ? properties : null, content);
        }

        /// <summary>
        /// Whether what begins a page does so by naming the page style the text has already: what stands above it counts there even where it does not below other
        /// breaks, as in sections of the text (see <see cref="BreaksDrop"/>; measured with LibreOffice).
        /// </summary>
        bool styled;

        /// <summary>The page breaks before a paragraph or table: a new section where a page style is named; whether it begins a page itself.</summary>
        bool Break(OdfStyle? style, OdfLook look, Place place)
        {
            styled = false;
            if (!place.Flows || place.Unseen)
                return false;
            var stands = any ? shown : goes;
            // A break of columns is one of pages in texts that came from Word where there are no columns (measured with LibreOffice).
            var before = breaks == "page" || look[Fo("break-before")] is "page" or "even-page" or "odd-page" or "left" or "right" or "auto-page"
                || look[Fo("break-before")] == "column" && !words.byOffice && !words.document.Ours && words.document.Setting("TreatSingleColumnBreakAsPageBreak") == "true" && !Columned(place);
            var master = styles.Chain(style).Select(s => s.Attribute(Style("master-page-name"))).FirstOrDefault(m => m != null);
            var now = words.sections[^1].Master;
            if (master is { Length: > 0 } && styles.MasterPage(master) is { } next)
            {
                // Tables of older programs say zero where they mean none, a paragraph counts from it (measured with LibreOffice).
                var number = OdfUnits.Whole(look[Style("page-number")]) is >= 0 and var n && (n > 0 || !words.byOffice && style?.Family == "paragraph") ? n : (int?)null;
                // In our own files it is a section of Word's that begins there, unless a break is said beside the name.
                if (stands && next == now && Next(next) == next && number == null && (before || !words.document.Ours))
                {
                    page++;
                    return styled = true;
                }
                if (stands)
                    page++;
                words.Begin(new Section { Master = next, Number = number, Columns = words.sections[^1].Columns, Room = words.sections[^1].Room, Backwards = words.sections[^1].Backwards, Source = words.sections[^1].Source }, Result, any && shown);
                any = shown = goes = false;
                return false;
            }
            if (!before || !stands)
                return false;
            if (place.Hidden && !words.byOffice && !words.document.Ours)
            {
                // The page that a paragraph begins which nobody sees begins with what comes behind it.
                later = "page";
                return false;
            }
            page++;
            goes = false;
            if (words.Differs(now))
            {
                words.Begin(new Section { Master = Next(now), GoesOn = !words.byOffice && !words.document.Ours, Columns = words.sections[^1].Columns, Room = words.sections[^1].Room, Backwards = words.sections[^1].Backwards, Source = words.sections[^1].Source }, Result, any);
                any = shown = goes = false;
                return false;
            }
            return true;
        }

        XElement? Next(XElement? master) => words.Next(master);

        /// <summary>
        /// Whether a break of columns means anything in files of other programs: where the text has none it is passed over (Word begins a page there),
        /// so it is before the first paragraph of a part of the text with columns (measured with LibreOffice).
        /// </summary>
        bool Columned(Place place) => place.Columned ? any : OdfUnits.Whole((string?)words.PageLook(words.sections[^1].Master).Child(Style("columns"))?.Attribute(Fo("column-count"))) > 1;

        /// <summary>The place with the width its text has on the pages it has come to: those of another page style may be wider, have other margins or columns.</summary>
        Place Now(Place place)
        {
            // Columns of their own are as wide as the section around them was where it began.
            if (!place.Flows || place.Columned || words.sections[^1].Columns != null)
                return place;
            var master = words.sections[^1].Master;
            var page = words.PageOf(master);
            var wide = words.ColumnOf(words.PageLook(master).Child(Style("columns")), page.Width - page.Left - page.Right);
            return place.Area is var (left, right, _)
                ? place with { Area = (left, right, wide), Width = Math.Max(10, wide - (place.Left - left) - (place.Right - right)) } : place with { Width = Math.Max(10, wide - place.Left - place.Right) };
        }

        /// <summary>A paragraph's properties beyond its style's.</summary>
        XElement Lines(Place place, OdfStyle? style, Named named, OdfLook look, OdfLook text, Item? item)
        {
            if (place.Backwards is { } backwards && look[Style("writing-mode")] is null or "page")
                look = look.With(new XElement(Style("paragraph-properties"), new XAttribute(Style("writing-mode"), backwards ? "rl-tb" : "lr-tb")));
            var edges = item != null ? words.Indents(style, look, item.Said, item.Labelled) : words.Indents(look);
            // What a section takes from the lines at their beginning it takes from the tab stops too, whatever these count from.
            edges = edges with { Left = edges.Left + place.Left, Right = edges.Right + place.Right, Inside = edges.Inside + place.Left, Stops = edges.Stops is { } stops ? stops + place.Left : place.Left != 0 && !words.tabsFromIndent && !words.byOffice && !words.document.Ours ? place.Left : null };
            var first = edges.First;
            var result = words.Paragraph(look, text, edges, place.Below != null && !words.byOffice && !words.document.Ours);
            if (!place.Flows)
                result.Element(W + "pageBreakBefore")!.SetAttributeValue(W + "val", "0");
            else
                result.Element(W + "pageBreakBefore")!.ReplaceWith(Flag("pageBreakBefore", false));
            if (place.Ground != null && words.Ground(look) == null)
                result.Element(W + "shd")!.ReplaceWith(Shading(place.Ground));
            words.hyphenates |= !words.byOffice && text[Fo("hyphenate")] == "true";

            var below = named.Lines;
            XElement? number = null;
            var usual = words.ListOf(named);
            if (item is { Labelled: true })
            {
                var numbering = words.NumberingOf(item.List, SizeOf(text), hangs: place.Below != null && first < 0);
                var num = counter.Next(numbering, item.Level, item.Wanted);
                if (usual != (num, item.Level))
                {
                    number = NumPr(num, item.Level);
                    below = new XElement(below);
                    var indent = new XElement(numbering.Indents[item.Level] ?? Indent((0, 0, 0)));
                    indent.SetAttributeValue(W + "right", (string?)below.Element(W + "ind")!.Attribute(W + "right"));
                    below.Element(W + "ind")!.ReplaceWith(indent);
                }
            }
            else if (usual != null)
                number = NumPr("0", 0);
            result = LessParagraph(result, below);
            if (number != null)
                result.Add(number);
            if (named != words.standard)
                result.Add(Said("pStyle", named.Id));
            Order(result, ParagraphOrder);
            return result;
        }

        /// <summary>
        /// The large letters a paragraph begins with, as Word has them: a framed paragraph before it, so many lines high. Returns how many letters it took.
        /// </summary>
        /// <param name="listed">Whether the paragraph is one of a list: its number stands before the text, not before the large letters.</param>
        int DropCap(XElement p, XElement drop, OdfLook look, OdfLook text, Named named, XElement properties, Place place, bool listed)
        {
            var lines = Math.Clamp(OdfUnits.Whole((string?)drop.Attribute(Style("lines"))) ?? 1, 1, 10);
            if (lines < 2)
                return 0;
            var spoken = Spoken(p);
            var length = (string?)drop.Attribute(Style("length")) == "word" ? spoken.TakeWhile(c => !char.IsWhiteSpace(c)).Count() : Math.Min(spoken.Length, OdfUnits.Whole((string?)drop.Attribute(Style("length"))) ?? 1);
            if (length <= 0 || p.DescendantNodes().FirstOrDefault(n => n is XText || n is XElement e && e.Name.Namespace == OdfNs.Draw) is not XText)
                return 0;
            var size = SizeOf(text);
            var pitch = OdfUnits.Points(look[Fo("line-height")]) ?? size * 1.15 * (OdfUnits.Percent(look[Fo("line-height")]) ?? 1);
            var styled = styles.Find("text", (string?)drop.Attribute(Style("style-name")), place.Master);
            var tone = new Tone(styles.Over(text, styled, "text", withParents: true), styles.Chain(styled).FirstOrDefault(s => !s.Automatic) is { } common && words.letters.TryGetValue(common.Name, out var letters) ? letters : null, "cap" + (string?)p.Attribute(Text("style-name")));
            // Its capitals reach from those of the first line to the foot of the last.
            var (cap, high) = ((lines - 1) * pitch / 0.67 + size, lines * pitch);
            var lowered = (lines - 1) * pitch + 0.9 * size + (pitch - 1.15 * size) - 0.8 * high;
            var run = words.RunLook(named, tone, "", false);
            foreach (var name in new[] { "sz", "szCs", "position" })
                run.Element(W + name)?.Remove();
            // Our own files say how large the letters were and where they stood.
            if (words.document.Ours && drop.Attribute(W + "sz") is { } sized && drop.Attribute(W + "position") is { } sunk && OdfUnits.Whole((string?)drop.Attribute(W + "line")) is > 0 and var line)
                (cap, lowered, high) = ((OdfUnits.Whole(sized.Value) ?? 0) / 2.0, -(OdfUnits.Whole(sunk.Value) ?? 0) / 2.0, line / 20.0);
            run.Add(Said("position", Whole(-lowered * 2)), Said("sz", Whole(cap * 2)), Said("szCs", Whole(cap * 2)));
            Order(run, LetterOrder);
            var gap = OdfUnits.Points((string?)drop.Attribute(Style("distance"))) ?? 0;
            var framed = new XElement(W + "pPr", properties.Element(W + "pStyle") is { } style ? new XElement(style) : null, new XElement(W + "keepNext"),
                new XElement(W + "framePr", new XAttribute(W + "dropCap", "drop"), new XAttribute(W + "lines", lines), gap > 0 ? new XAttribute(W + "hSpace", Twips(gap)) : null, new XAttribute(W + "wrap", "around"),
                    new XAttribute(W + "vAnchor", "text"), new XAttribute(W + "hAnchor", "text")),
                listed ? new XElement(W + "numPr", new XElement(W + "ilvl", Val("0")), new XElement(W + "numId", Val("0"))) : null,
                new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0), new XAttribute(W + "line", Twips(high)), new XAttribute(W + "lineRule", "exact")), Indent((0, 0, 0)), Said("textAlignment", "baseline"));
            Order(framed, ParagraphOrder);
            Result.Add(new XElement(W + "p", framed, new XElement(W + "r", run, Spelled(spoken[..length]))));
            return length;
        }

        /// <summary>
        /// The large letters a finished paragraph begins with, taken out of it into a framed one as Word has them; null where it begins with none. How large they
        /// are and beside how many lines they stand the layout finds from these lines (see Docx.ParagraphBlock.Capital), where Word is told what comes near it.
        /// What stands at the paragraph is passed over; a field before them, or a line break behind them, leaves them letters like the others (measured with LibreOffice).
        /// </summary>
        XElement? Capital(XElement holder, XElement drop, OdfLook look, OdfLook text, Named named, Tone tone, Place place)
        {
            var lines = Math.Min(OdfUnits.Whole((string?)drop.Attribute(Style("lines"))) ?? 1, 10);
            if (lines < 2)
                return null;
            var word = (string?)drop.Attribute(Style("length")) == "word";
            var left = word ? int.MaxValue : Math.Max(1, OdfUnits.Whole((string?)drop.Attribute(Style("length"))) ?? 1);
            // Which letters they are.
            var taken = new List<(XElement Run, XElement Text, int Count)>();
            foreach (var part in holder.Descendants(W + "r").Where(r => !r.Ancestors(W + "txbxContent").Any() && !r.Ancestors(W + "del").Any()).SelectMany(r => r.Elements()).Where(e => e.Name != W + "rPr").ToList())
            {
                var pages = part.Name == W + "br" && part.Attr("type") is "page" or "column";
                if (part.Name == W + "br" && !pages && taken.Count > 0)
                    return null;
                if (taken.Count == 0 && (pages || Apart(part)))
                    continue;
                if (part.Name != W + "t")
                    break;
                var count = 0;
                while (count < part.Value.Length && left > 0 && !(word && char.IsWhiteSpace(part.Value[count])))
                {
                    count += char.IsHighSurrogate(part.Value[count]) && count + 1 < part.Value.Length ? 2 : 1;
                    left--;
                }
                if (count > 0)
                    taken.Add((part.Parent!, part, count));
                if (count < part.Value.Length)
                    break;
            }
            if (taken.Count == 0)
                return null;
            // What the file says of such letters counts where a common style says it, but for their size.
            var plain = words.RunLook(named, tone, "", false);
            Order(plain, LetterOrder);
            var styled = styles.Find("text", (string?)drop.Attribute(Style("style-name")), place.Master) is { Automatic: false } common
                ? words.RunLook(named, new Tone(styles.Over(text, common, "text", withParents: true), words.letters.GetValueOrDefault(common.Name), "large" + tone.Key + "|" + common.Name), "", false) : null;
            // For Word their capitals reach from those of the first line to the foot of the last.
            var size = SizeOf(text);
            var pitch = OdfUnits.Points(look[Fo("line-height")]) ?? size * 1.15 * (OdfUnits.Percent(look[Fo("line-height")]) ?? 1);
            var (cap, high) = ((lines - 1) * pitch / 0.67 + size, lines * pitch);
            var lowered = (lines - 1) * pitch + 0.9 * size + (pitch - 1.15 * size) - 0.8 * high;
            var usual = new XElement(W + "rPr", taken[0].Run.Element(W + "rPr")?.Elements().Where(e => e.Name.LocalName is "sz" or "szCs").Select(e => new XElement(e)));
            var runs = new List<XElement>();
            foreach (var (run, part, count) in taken)
            {
                var own = run.Element(W + "rPr") is { } said ? new XElement(said) : new XElement(W + "rPr");
                if (styled != null && XNode.DeepEquals(own, plain))
                    own = new XElement(styled);
                foreach (var name in new[] { "sz", "szCs", "position" })
                    own.Element(W + name)?.Remove();
                own.Add(Said("position", Whole(-lowered * 2)), Said("sz", Whole(cap * 2)), Said("szCs", Whole(cap * 2)));
                Order(own, LetterOrder);
                runs.Add(new XElement(W + "r", own, Spelled(part.Value[..count])));
                if (count < part.Value.Length)
                    part.ReplaceWith(Spelled(part.Value[count..]));
                else
                    part.Remove();
                if (run.Elements().All(e => e.Name == W + "rPr"))
                    run.Remove();
            }
            var gap = OdfUnits.Points((string?)drop.Attribute(Style("distance"))) ?? 0;
            var framed = new XElement(W + "pPr", holder.Element(W + "pPr")?.Element(W + "pStyle") is { } its ? new XElement(its) : null, new XElement(W + "keepNext"),
                new XElement(W + "framePr", new XAttribute(W + "dropCap", "drop"), new XAttribute(W + "lines", lines), gap > 0 ? new XAttribute(W + "hSpace", Twips(gap)) : null, new XAttribute(W + "wrap", "around"),
                    new XAttribute(W + "vAnchor", "text"), new XAttribute(W + "hAnchor", "text"), word && !words.CapitalsReach ? new XAttribute(Wml.Own + "foot", 1) : null),
                new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0), new XAttribute(W + "line", Twips(high)), new XAttribute(W + "lineRule", "exact")), Indent((0, 0, 0)), Said("textAlignment", "baseline"),
                usual.HasElements ? usual : null);
            Order(framed, ParagraphOrder);
            return new XElement(W + "p", framed, runs);

            // Whether a drawing stands at the paragraph, not in its line.
            static bool Apart(XElement part) => part.Name.LocalName is "drawing" or "pict" or "AlternateContent"
                && part.Descendants().Any(e => e.Name.LocalName == "anchor" || ((string?)e.Attribute("style"))?.Contains("position:absolute", StringComparison.Ordinal) == true);
        }

        static string Spoken(XElement p)
        {
            var result = new StringBuilder();
            foreach (var node in p.DescendantNodes().OfType<XText>())
            {
                if (node.Ancestors().TakeWhile(a => a != p).Any(a => a.Name == Text("note") || a.Name == OdfNs.Office + "annotation" || a.Name.Namespace == OdfNs.Draw))
                    continue;
                result.Append(node.Value);
                if (result.Length > 200)
                    break;
            }
            return result.ToString().TrimStart();
        }

        /// <summary>
        /// Lets every letter run as the paragraph around it says (UAX #9), and those between or behind letters that run from the right be
        /// written in the font of these (measured with LibreOffice). Word asks each run for its direction instead.
        /// </summary>
        static void Turn(List<XElement> content, bool backwards)
        {
            var (text, texts, notes) = (new StringBuilder(), new List<(XElement Run, XElement Text, int At)>(), new List<(XElement Run, int At)>());
            // What fields show, and where it begins in those that are open; nowhere where their code is still being told.
            var (shown, open, codes) = (new List<KeyValuePair<int, int>>(), new Stack<int?>(), new List<XElement>());
            foreach (var run in content.SelectMany(e => e.DescendantsAndSelf(W + "r")).Where(r => !r.Ancestors(W + "txbxContent").Any()))
            {
                foreach (var part in run.Elements().Where(e => e.Name != W + "rPr"))
                {
                    if (part.Name == W + "instrText")
                    {
                        codes.Add(run);
                        continue;
                    }
                    if (part.Name == W + "fldChar")
                    {
                        var kind = (string?)part.Attribute(W + "fldCharType");
                        if (kind != "begin" && open.TryPop(out var from) && kind == "end" && from is { } begins && open.Count == 0 && text.Length > begins)
                        {
                            shown.Add(new(begins, text.Length));
                            // What it shows when it is told anew looks as its code does.
                            notes.AddRange(codes.Select(c => (c, begins)));
                        }
                        if (kind is "begin" or "separate")
                            open.Push(kind == "begin" ? null : text.Length);
                        if (open.Count == 0)
                            codes.Clear();
                        continue;
                    }
                    if (open.Contains(null))
                        continue;
                    if (part.Name == W + "t" || part.Name == W + "delText")
                    {
                        texts.Add((run, part, text.Length));
                        text.Append(part.Value);
                    }
                    else
                    {
                        if (part.Name.LocalName is "footnoteReference" or "endnoteReference")
                            notes.Add((run, text.Length));
                        text.Append(part.Name.LocalName switch { "tab" => '\t', "br" or "cr" => '\n', "noBreakHyphen" => '-', _ => '\uFFFC' });
                    }
                }
            }
            var said = text.ToString();
            if (texts.Count == 0 && notes.Count == 0 || !backwards && !Bidi.HasRightToLeft(said))
                return;
            var ways = OdfText.Ways(said, backwards, shown);
            foreach (var (run, _) in notes.Where(n => ways[n.At] == OdfText.Backward))
            {
                if (run.Element(W + "rPr") is not { } look)
                    run.AddFirst(look = new XElement(W + "rPr"));
                if (look.Element(W + "rtl") == null)
                {
                    look.Add(new XElement(W + "rtl"));
                    Order(look, LetterOrder);
                }
            }
            foreach (var (run, part, at) in texts)
            {
                var length = part.Value.Length;
                var letters = run.Element(W + "rPr");
                var (turned, complex) = (letters?.Element(W + "rtl") != null, letters?.Element(W + "cs") != null);
                bool Fits(char way) => way switch { OdfText.Backward or OdfText.AsianBackward => turned, OdfText.Behind => complex, _ => !turned };
                if (length == 0 || ways.AsSpan(at, length).ToArray().All(Fits) || run.Elements().Any(e => e != part && e.Name != W + "rPr"))
                    continue;
                var pieces = new List<XElement>();
                for (var from = 0; from < length;)
                {
                    var to = from + 1;
                    while (to < length && ways[at + to] == ways[at + from])
                        to++;
                    var piece = new XElement(run.Name, run.Attributes(), run.Element(W + "rPr"), new XElement(part.Name, part.Attributes(), part.Value[from..to]));
                    if (!Fits(ways[at + from]))
                    {
                        var look = piece.Element(W + "rPr");
                        if (look == null)
                            piece.AddFirst(look = new XElement(W + "rPr"));
                        look.Elements().Where(e => e.Name == W + "rtl" || e.Name == W + "cs").Remove();
                        if (ways[at + from] != OdfText.Forward)
                        {
                            if (ways[at + from] != OdfText.AsianBackward)
                                look.Element(W + "rFonts")?.Attribute(W + "hint")?.Remove();
                            look.Add(new XElement(W + (ways[at + from] == OdfText.Behind ? "cs" : "rtl")));
                        }
                        Order(look, LetterOrder);
                    }
                    pieces.Add(piece);
                    from = to;
                }
                if (run.Parent != null)
                    run.ReplaceWith(pieces);
                else if (content.IndexOf(run) is >= 0 and var place)
                {
                    content.RemoveAt(place);
                    content.InsertRange(place, pieces);
                }
            }
        }

        // Parts of the text with columns, margins or a ground of their own.

        /// <summary>How many beginnings and ends of sections have been, how many are around the place now, and whether nothing stands there yet.</summary>
        (int Count, int Around, bool Empty) stretch;

        /// <summary>Goes through a section, whose paragraphs' boxes are none with those before and behind it (see ParagraphFormat.Stretch).</summary>
        void Apart(Place place, Action walk)
        {
            var counts = !words.byOffice && !words.document.Ours;
            var around = counts && place.Flows ? 1 : 0;
            if (counts)
                stretch = (stretch.Count + 1, stretch.Around + around, stretch.Empty || place.Flows);
            walk();
            if (counts)
                stretch = (stretch.Count + 1, stretch.Around - around, stretch.Empty || place.Flows);
        }

        /// <param name="walk">How to go through what it holds; as any text where nothing is said.</param>
        void Part(XElement section, Place place, Action<Place>? walk = null)
        {
            var read = walk ?? (inner => Walk(section.Elements(), inner));
            place = Now(place);
            var style = styles.Find("section", (string?)section.Attribute(Text("style-name")), place.Master);
            var look = style != null ? styles.Look(style, "section") : OdfLook.Empty;
            var hidden = (string?)section.Attribute(Text("display")) == "none" || (string?)section.Attribute(Text("is-hidden")) == "true";
            walk = hidden ? read : inner => Apart(inner, () => read(inner));
            double Beside(string side) => OdfUnits.Points(look[Fo("margin-" + side)]) ?? 0;
            var (left, right) = (Beside("left"), Beside("right"));
            var area = place.Area ?? (place.Left, place.Right, place.Width);
            var inner = place with { Holders = section.Name == Text("section") ? place.Holders.Push("section()") : place.Holders, Area = area, Left = area.Left + left, Right = area.Right + right, Width = Math.Max(10, area.Width - left - right), Hidden = place.Hidden || hidden, Unseen = place.Unseen || hidden && !words.byOffice && !words.document.Ours, Ground = words.Ground(look) ?? place.Ground, Backwards = Runs(look) ?? place.Backwards };
            var columns = look.Child(Style("columns"));
            var count = OdfUnits.Whole((string?)columns?.Attribute(Fo("column-count"))) ?? 1;
            // One of Word's that brings pages of its own from the next one on.
            var paged = words.document.Ours && place.Flows ? styles.MasterPage((string?)section.Attribute(OdtWriter.Paged)) : null;
            if (!place.Flows || count < 2 && !place.Columned && paged == null || hidden)
            {
                walk(inner);
                return;
            }
            // Columns make a section of Word's own, on the same page as what stands before; so does what stands within columns.
            var before = words.sections[^1];
            if (count < 2)
                columns = new XElement(Style("columns"), new XAttribute(Fo("column-count"), 1));
            // The first paragraph may begin a page: the columns begin on it.
            if (section.Elements().FirstOrDefault(e => e.Name.Namespace == OdfNs.Text && e.Name.LocalName is "p" or "h") is { } first && styles.Find("paragraph", (string?)first.Attribute(Text("style-name")), place.Master) is { } begins)
            {
                if (Break(begins, words.LooksOf(begins).Paragraph, place))
                    breaks = "page";
            }
            var type = breaks == "page" ? "nextPage" : "continuous";
            if (any || words.sections.Count > 1 || type == "nextPage")
                words.Begin(new Section { Master = paged ?? words.sections[^1].Master, Number = paged != null ? OdfUnits.Whole((string?)section.Attribute(W + "pageNumber")) : null, Type = any || words.sections[^1].Type == "continuous" ? type : "nextPage", Columns = columns, Room = (inner.Left, inner.Right), Backwards = inner.Backwards, Source = section }, Result, any);
            else
                words.sections[^1] = new Section { Master = paged ?? before.Master, Number = before.Number, Columns = columns, Room = (inner.Left, inner.Right), Backwards = inner.Backwards, Source = section };
            breaks = null;
            goes = type == "continuous" && (any ? shown : goes);
            any = shown = false;
            walk(inner with { Width = Math.Max(10, words.ColumnOf(columns, inner.Width)), Left = 0, Right = 0, Columned = count > 1 });
            // At the end of the text only columns that are to be of one height need something after them.
            if (section.Parent == words.document.Body && !section.ElementsAfterSelf().Any() && (words.byOffice || (string?)look.Values.GetValueOrDefault(Text("dont-balance-text-columns")) == "true"))
                return;
            words.Begin(new Section { Master = paged != null ? before.Master : words.sections[^1].Master, Type = "continuous", Columns = before.Columns, Room = before.Room, Backwards = before.Backwards, Source = before.Source }, Result, any);
            goes = any ? shown : goes;
            any = shown = false;
        }
    }
}
