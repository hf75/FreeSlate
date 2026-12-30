using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Drawing;

namespace FreeSlate.Odf;

// Flows of text: their paragraphs, the lists these stand in, and what else stands between them.
sealed partial class OdtWriter
{
    enum FlowKind { Body, Header, Note, Comment, Cell, Box, Frame }

    /// <summary>A text that runs on by itself: the body, a header, a note, the text of a box or a cell.</summary>
    sealed partial class Flow
    {
        readonly OdtWriter writer;
        readonly StyleSheet styles;
        readonly OdfOutput output;

        /// <summary>The numbers of its lists: those of the cells count on with the text round them.</summary>
        readonly Count count;

        /// <summary>What the style of the table it stands in says of its text.</summary>
        readonly ParagraphFormat? tableParagraph;
        readonly RunFormat? tableRun;

        public Flow(OdtWriter writer, string part, FlowKind kind, double width, Flow? around = null, (ParagraphFormat Paragraph, RunFormat Run)? table = null)
        {
            (this.writer, styles, output, Part, Kind, Width) = (writer, writer.styles, writer.output, part, kind, Math.Max(1, width));
            count = around != null && kind is FlowKind.Cell or FlowKind.Frame ? around!.count : kind == FlowKind.Header ? writer.stories ??= new Count(writer.context.Numbering) : new Count(writer.context.Numbering);
            (tableParagraph, tableRun) = (table?.Paragraph, table?.Run);
            // Changes are kept in the text itself; elsewhere what they come to stands.
            tracks = around != null ? around.tracks && kind != FlowKind.Box : kind == FlowKind.Body;
            Holder = Root;
        }

        /// <summary>The part of the package its relationships stand in.</summary>
        public string Part { get; }

        public FlowKind Kind { get; }

        /// <summary>How wide the room of its lines is, in points.</summary>
        public double Width { get; set; }

        /// <summary>Whether the lines round its paragraphs are those of the frame it stands in.</summary>
        public bool Unlined { get; init; }

        /// <summary>All it comes to.</summary>
        public XElement Root { get; } = new("flow");

        /// <summary>What its blocks are put into now: itself, a section or an index.</summary>
        XElement Holder { get; set; }

        /// <summary>The paragraphs whose end is hidden or taken away: they run on in the next one.</summary>
        readonly List<(XElement Paragraph, bool Hidden)> waiting = [];

        /// <summary>What stands beside the text and waits for the paragraph it belongs to.</summary>
        readonly List<XElement> beside = [];

        /// <summary>Whether any of that stands where the paragraph does.</summary>
        bool leaning;

        /// <summary>What the next paragraph or table begins: a page of a master page, with a number of its own, or a page or column.</summary>
        string? master, breaks;
        int? pageNumber;

        /// <summary>Whether anything stands in it yet.</summary>
        bool any;

        public void Walk(IEnumerable<XElement> elements)
        {
            foreach (var element in writer.reader.JoinedFields(writer.reader.SplitTables(elements)))
                Block(element);
        }

        /// <summary>Ends the flow: what still waits stands by itself.</summary>
        public Flow Finish()
        {
            EndFrame();
            Settle();
            LoneCapital();
            if (beside.Count > 0 || breaks != null || !any)
                Write(new XElement(W + "p", any && breaks == null ? new XAttribute(Holds, 1) : null, Kind == FlowKind.Body ? null : new XElement(W + "pPr")));
            CloseIndex(null);
            foreach (var field in fields)
                field.Marker?.Remove();
            CloseChanges();
            return this;
        }

        /// <summary>The paragraphs that would run on in the next stand by themselves where no paragraph follows.</summary>
        /// <param name="follows">Whether something does.</param>
        void Settle(bool follows = false)
        {
            if (waiting.Count == 0)
                return;
            if ((follows || any) && waiting.All(w => w.Hidden && !Shows(w.Paragraph)))
            {
                Hide();
                return;
            }
            var last = waiting[^1].Paragraph;
            waiting.RemoveAt(waiting.Count - 1);
            Write(last);
        }

        /// <summary>Paragraphs of which nothing is seen take no room: what they say is a hidden part of the text.</summary>
        void Hide()
        {
            var told = waiting.Select(w => w.Paragraph).Where(p => p.Descendants(W + "t").Any(t => t.Value.Length > 0)).Select(p => new XElement(p)).ToList();
            between.AddRange(waiting.Select(w => w.Paragraph).Where(p => !p.Descendants(W + "t").Any(t => t.Value.Length > 0)).SelectMany(p => p.Elements().Where(e => e.Name.LocalName is "bookmarkStart" or "bookmarkEnd")));
            waiting.Clear();
            if (told.Count == 0)
                return;
            foreach (var mark in told.Select(p => p.Child("pPr").Child("rPr")))
                mark?.Elements(W + "vanish").Remove();
            Hide(told);
        }

        void Hide(List<XElement> told)
        {
            var inner = new Flow(writer, Part, FlowKind.Frame, Width, this);
            inner.Walk(told);
            inner.Finish();
            Put(new XElement(Text("section"), new XAttribute(Text("name"), "Hidden " + (++writer.hidden).ToString(CultureInfo.InvariantCulture)), new XAttribute(Text("display"), "none"), inner.Root.Elements()));
        }

        void Block(XElement e)
        {
            if (e.Name.Namespace != W)
                return;
            switch (e.Name.LocalName)
            {
                case "p":
                    Paragraph(e);
                    break;
                case "tbl":
                    if (ModelReader.Gone(e, markup: false))
                        break;
                    EndFrame();
                    Settle(follows: true);
                    LoneCapital();
                    Table(e);
                    break;
                case "sdt" when e.Child("sdtContent") is { } content:
                    if (e.Child("sdtPr") is { } said && new DataBinding(writer.context).Text(said) is { } bound && content.Descendants(W + "p").FirstOrDefault() is { } first)
                    {
                        // A control bound to the document's data shows those.
                        var shown = new XElement(first);
                        var look = shown.Descendants(W + "r").FirstOrDefault().Child("rPr");
                        shown.Elements().Where(c => c.Name != W + "pPr").Remove();
                        shown.Add(new XElement(W + "r", look != null ? new XElement(look) : null, new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), bound)));
                        Paragraph(shown);
                        break;
                    }
                    Walk(content.Elements());
                    break;
                case "customXml" or "smartTag" or "ins" or "moveTo":
                    Walk(e.Elements());
                    break;
                case "br" or "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd":
                    between.Add(e);
                    break;
                case "altChunk" when e.Attr(Wml.R + "id") is { } id && writer.context.Package.Relationship(Part, id) is { External: false } chunk && writer.context.Package.Exists(chunk.Target):
                    Walk(Unsectioned(writer.reader.AltChunk(chunk.Target)));
                    break;
                case "subDoc" when e.Attr(Wml.R + "id") is { } id && writer.context.Package.Relationship(Part, id) is { } document:
                    Settle();
                    Write(new XElement(W + "p", new XElement(W + "hyperlink", new XAttribute(Target, document.Target), new XElement(W + "r", new XElement(W + "t", Uri.UnescapeDataString(document.Target))))));
                    break;
            }
        }

        /// <summary>
        /// The blocks of another document put in here: its sections are none of this one's, and those that begin a page begin one as a
        /// break does.
        /// </summary>
        static List<XElement> Unsectioned(XElement chunk)
        {
            var ends = chunk.Elements(W + "p").Where(p => p.Child("pPr").Child("sectPr") != null).ToList();
            var kinds = ends.Select(p => p.Child("pPr").Child("sectPr").Child("type").Val()).ToList();
            for (var i = 0; i < ends.Count; i++)
            {
                ends[i].Child("pPr")!.Elements(W + "sectPr").Remove();
                if (i + 1 < ends.Count && kinds[i + 1] != "continuous")
                    ends[i].Add(new XElement(W + "r", new XElement(W + "br", new XAttribute(W + "type", "page"))));
            }
            return [.. chunk.Elements()];
        }

        /// <summary>Where a link leads that no relationship of the document names.</summary>
        static readonly XName Target = "target";

        /// <summary>What stands between the paragraphs and belongs to the beginning of the next.</summary>
        readonly List<XElement> between = [];

        void Paragraph(XElement p)
        {
            var properties = p.Child("pPr");
            if (properties.Child("sectPr") == null)
            {
                var mark = properties.Child("rPr");
                if ((mark.Child("del") ?? mark.Child("moveFrom")) != null)
                {
                    waiting.Add((p, false));
                    return;
                }
                if (mark != null && MarkOf(p, StyleOf(p)).Format.Vanish == true)
                {
                    waiting.Add((p, true));
                    return;
                }
            }
            if (Framed(p))
                return;
            EndFrame();
            if (OnlyEnds(p))
                return;
            Write(p);
        }

        /// <summary>Whether text has stood in the section since it began.</summary>
        bool flowed;

        /// <summary>Whether page breaks in the paragraph it is at go unseen.</summary>
        bool unseen;

        /// <summary>How far the paragraphs before and after the end of a section stand from each other: what the one before and the end itself have below them.</summary>
        (double Lower, double End)? parted;

        /// <summary>
        /// An empty paragraph with the end of a section takes no room in Word where the text goes on on the page, nor where the break before
        /// it has begun a page already: it is left out. So is one behind which a page begins if nobody sees it: where a page is just full it would begin one of its
        /// own in LibreOffice, whose own reading of Word's files leaves it out too.
        /// </summary>
        bool OnlyEnds(XElement p)
        {
            if (Kind != FlowKind.Body || p.Child("pPr").Child("sectPr") == null || waiting.Count > 0 || beside.Count > 0 || capital != null || writer.section + 1 >= writer.Sections.Count
                || p.Elements().Any(e => e.Name != W + "pPr" && e.Name != W + "r" && e.Name.LocalName is not ("bookmarkStart" or "bookmarkEnd" or "permStart" or "permEnd" or "proofErr"))
                || writer.Set("trackRevisions") && p.Child("pPr").Child("rPr").Child("ins") != null)
                return false;
            var goesOn = !BeginsPage(writer.Sections[writer.section], writer.Sections[writer.section + 1]);
            // An index in columns begins in the paragraph that ends the section before them: it begins with its first line.
            var begins = p.Elements(W + "r").Any();
            if (begins && (!goesOn || index != null || fields.Count > 0 || !OnlyBegins(p)))
                return false;
            if (goesOn ? !flowed || breaks is not (null or "page") || master != null : breaks != "page" && !Unnoticed(p))
                return false;
            if (begins)
                opening = p;
            between.AddRange(p.Elements().Where(e => e.Name.LocalName is "bookmarkStart" or "bookmarkEnd"));
            if (!goesOn && breaks != "page")
            {
                var look = LookOf(p, false, false);
                ended = (Styled(look, look.Said), OdfUnits.Points((string?)look.Said.Said("below", Fo("margin-bottom"))) ?? 0);
            }
            if (goesOn)
            {
                var direct = Direct(p);
                parted = (lower, writer.Lines(styles.Paragraph(direct.Style, direct), false).Said("below", Fo("margin-bottom")) is { } end ? OdfUnits.Points(end.Value) ?? 0 : 0);
            }
            Leaving(p);
            return true;
        }

        /// <summary>
        /// What the format has no words for: the style of an empty paragraph with the end of a section that is left out before a new page. Our
        /// own reader puts it there again.
        /// </summary>
        static readonly XName LeftOut = W + "ended";

        (string Style, double Lower)? ended;

        /// <summary>Whether an empty paragraph at a page's end shows nothing, no line's number either, and moves nothing.</summary>
        bool Unnoticed(XElement p)
        {
            var section = writer.Sections[writer.section];
            var direct = Direct(p);
            var format = styles.Paragraph(direct.Style, direct);
            return !writer.marking && flowed && breaks == null && master == null && writer.plans[writer.section + 1] is { Master: not null, Part: null } && section.VerticalAlign == "top"
                && section.Element.Child("lnNumType") == null && format.Borders == null && format.Shading == null;
        }

        /// <summary>The paragraph left out in which an index begins.</summary>
        XElement? opening;

        /// <summary>Whether a paragraph has nothing but the beginning of a field that holds an index.</summary>
        bool OnlyBegins(XElement p)
        {
            var parts = p.Elements(W + "r").SelectMany(r => r.Elements()).Where(e => e.Name != W + "rPr").ToList();
            if (parts.Exists(e => e.Name != W + "fldChar" && e.Name != W + "instrText") || parts[0].Attr("fldCharType") != "begin" || parts[^1].Attr("fldCharType") != "separate" || parts.Count(e => e.Name == W + "fldChar") != 2)
                return false;
            var field = new Field(parts[0]);
            foreach (var said in parts.Where(e => e.Name == W + "instrText"))
                field.Code.Append(said.Value);
            return field.Type is "TOC" or "INDEX" or "BIBLIOGRAPHY";
        }

        string? StyleOf(XElement p) => styles.ParagraphStyleOf(p.Child("pPr").Child("pStyle").Val());

        (RunFormat Format, OdfSaid Said) MarkOf(XElement p, string? styleId) => writer.LooksOf(styleId, p.Child("pPr").Child("rPr"), tableRun);

        /// <summary>Whether a paragraph has anything to show.</summary>
        bool Shows(XElement p)
        {
            var style = StyleOf(p);
            return p.Descendants(W + "r").Any(r => r.Elements().Any(c => c.Name.LocalName is "t" or "tab" or "drawing" or "pict" or "object" or "sym" or "br" or "fldChar") && writer.LooksOf(style, r.Child("rPr"), tableRun).Format.Vanish != true);
        }

        /// <summary>A paragraph's format as the engine reckons it, and its place in a list.</summary>
        /// <param name="Said">All that is to be said of it.</param>
        /// <param name="Known">What its style says without it.</param>
        sealed record Look(ParagraphFormat Format, Named Style, string? StyleId, OdfSaid Said, OdfSaid Known, OdfSaid Mark, (string Num, int Level)? Listed);

        Look LookOf(XElement p, bool first, bool numbers)
        {
            var properties = p.Child("pPr");
            var direct = new ParagraphFormat();
            direct.Apply(properties);
            var styleId = styles.ParagraphStyleOf(direct.Style);
            var format = styles.Paragraph(direct.Style, direct, table: tableParagraph);
            // Numbering switched off in the paragraph itself leaves it the indents of its own alone.
            if (direct.NumberingId == "0")
                (format.Left, format.FirstLine, format.LeftChars, format.FirstLineChars) = (direct.Left, direct.FirstLine, direct.LeftChars, direct.FirstLineChars);
            var named = styleId != null && writer.paragraphs.TryGetValue(styleId, out var known) ? known : writer.standard;
            var listed = numbers && writer.LevelOf(format, null) is { } level ? (format.NumberingId!, level) : ((string Num, int Level)?)null;
            var below = named.Lines;
            if (listed is var (num, at))
            {
                format = styles.Paragraph(direct.Style, direct, writer.context.Numbering.Find(num)!.Levels[at]!.ParagraphProperties, tableParagraph, numberingUnderStyle: direct.NumberingId == null);
                // The level's indents stand over those of the style, unless the style is in a list itself and says its own.
                below = named.Indented && (named.Listed != null || named.Outlined) ? below.Where(part => part != Indent) : below.With(writer.IndentsOf(num, at));
            }
            writer.OwnUnits(format, direct.Style);
            if (Unlined)
                format.Borders = null;
            // A stop for numbers that the paragraph sets itself is one as others are: that of its list's level is said there.
            if (direct.Tabs?.Exists(t => t.Align == "num") == true)
                format.Tabs = format.Tabs?.ConvertAll(t => t.Align == "num" && direct.Tabs.Contains(t) ? t with { Align = "left" } : t);
            if (format.FirstLineChars is { } characters && characters != 0 && p.Descendants(W + "r").FirstOrDefault(r => r.Elements(W + "t").Any(t => t.Value.Length > 0)) is { } run
                && writer.LooksOf(styleId, run.Child("rPr"), tableRun).Format is { Size: { } size } letter)
                format.ApplyCharacterUnits(styles.Run(styles.DefaultParagraphStyle, null, null).Size ?? 10, size + (letter.Spacing ?? 0) * (writer.context.Profile.BalanceSpaces ? 2 : 1));
            if (writer.context.Divs.Chain(format.DivId) is { Count: > 0 } divisions)
            {
                format.Left = (format.Left ?? 0) + divisions.Sum(d => d.Left);
                format.Right = (format.Right ?? 0) + divisions.Sum(d => d.Right);
            }
            var said = writer.Lines(format, first);
            if (!writer.context.Profile.AddsSpacing && (format.BeforeAuto == true || format.AfterAuto == true))
            {
                // Distances of Word's own are none between the items of one list, nor at the end of a cell but below an item.
                static XElement? Beside(XNode? node, Func<XNode, XNode?> next)
                {
                    while (node is not null and not XElement { Name.LocalName: "p" or "tbl" or "sdt" or "sectPr" })
                        node = next(node);
                    return node as XElement;
                }
                var (own, above, below1) = (ItemOf(p), Beside(p.PreviousNode, n => n.PreviousNode), Beside(p.NextNode, n => n.NextNode));
                if (format.BeforeAuto == true && own != null && ItemOf(above) == own)
                    said = Without(said, "above", new XAttribute(Fo("margin-top"), "0pt"));
                if (format.AfterAuto == true && (own != null ? ItemOf(below1) == own : Kind == FlowKind.Cell && below1 == null))
                    said = Without(said, "below", new XAttribute(Fo("margin-bottom"), "0pt"));
            }
            // That its end is hidden says nothing of its letters.
            var mark = MarkOf(p, styleId).Said.Where(part => part != "hidden").With(named.Letters.Where(part => part == "hidden"));
            // Word leaves the end's shading out of the paragraph's label, LibreOffice does not: there a word of our own tells it.
            if (listed != null && !writer.context.Profile.OpenDocument && mark.Said("ground", W + "highlight") == null && mark.Said("ground", Fo("background-color"))?.Value is { } shade and not "transparent")
                mark = Without(mark, "ground", new XAttribute(Fo("background-color"), "transparent"), new XAttribute(W + "shading", shade));
            return new Look(format, named, styleId, said, below, mark, listed);
        }

        /// <summary>The list a paragraph is an item of, whatever numbers it.</summary>
        string? ItemOf(XElement? p)
        {
            if (p?.Name != W + "p")
                return null;
            var direct = Direct(p);
            var format = styles.Paragraph(direct.Style, direct, table: tableParagraph);
            return writer.LevelOf(format, null) != null ? writer.context.Numbering.Find(format.NumberingId)?.AbstractId : null;
        }

        /// <summary>Whether its first paragraph's other lines begin further in than the first.</summary>
        public bool Hangs { get; private set; }

        /// <summary>What the paragraph written last has below it, in points: Word takes it off what stands above the next at the top of a page.</summary>
        double lower;

        /// <summary>
        /// Whether the room below the last paragraph of a box is said as the box's own: LibreOffice leaves it out where the text stands in the middle or
        /// at the bottom, Word counts it (measured).
        /// </summary>
        public bool Settles { get; init; }

        /// <summary>The automatic style of a paragraph, or the name of its common one where that says it all.</summary>
        string Styled(Look look, OdfSaid said, params XObject?[] own)
        {
            var lines = said.Less(look.Known).Element(Style("paragraph-properties"));
            // Whether its end is hidden is a matter of the lines that run on, which are written so.
            var letters = look.Mark.Where(part => part != "hidden").Less(look.Style.Letters.Where(part => part != "hidden"));
            var hyphens = writer.Hyphens(look.Format);
            if (look.Style.Letters.Says("hyphens"))
            {
                var known = new OdfSaid();
                known.Say("hyphens", hyphens);
                letters = known.Alike(look.Style.Letters, "hyphens") ? letters : letters.With(known);
            }
            var attributes = own.Where(o => o != null).ToList();
            // A style in a list whose paragraph is in none says so.
            if (look.Style.Listed != null && look.Listed == null)
                attributes.Add(new XAttribute(Style("list-style-name"), ""));
            var text = letters.Element(Style("text-properties"));
            return lines == null && text == null && attributes.Count == 0 ? look.Style.Name
                : output.Styles.Style("paragraph", [new XAttribute(Style("parent-style-name"), look.Style.Name), .. attributes, lines, text]);
        }

        /// <summary>Says of a paragraph that it is only there for the frames that stand at it, for this engine's own reading: Word needs none for them.</summary>
        static readonly XName Holds = W + "holder";

        /// <summary>Writes a paragraph, with those before it that run on in it.</summary>
        void Write(XElement last)
        {
            var parts = waiting.Append((Paragraph: last, Hidden: false)).ToList();
            waiting.Clear();
            var formed = parts.FirstOrDefault(p => p.Hidden && Shows(p.Paragraph)).Paragraph ?? last;
            var properties = formed.Child("pPr");
            // A paragraph of nothing but the end of a section takes no number.
            var numbers = last.Child("pPr").Child("sectPr") == null || last.Elements().Where(e => e.Name != W + "pPr").SelectMany(e => e.DescendantsAndSelf())
                .Any(e => e.Name.LocalName is "t" or "tab" or "br" or "cr" or "drawing" or "pict" or "object" or "sym" or "ptab" or "fldChar" or "fldSimple" or "noBreakHyphen" or "softHyphen");
            var look = LookOf(formed, !any, numbers);
            var level = look.Format.OutlineLevel is >= 0 and <= 8 and var deep ? deep + 1 : (int?)null;
            XElement Begun() => level != null ? new XElement(Text("h"), new XAttribute(Text("outline-level"), level.Value)) : new XElement(Text("p"));
            OpenIndex(opening != null ? [(opening, false), .. parts] : parts);
            var line = new Line(this, look, Begun) { Turns = look.Format.Bidi == true || parts.Exists(p => p.Paragraph.Descendants(W + "rtl").Any()) };
            // Before Word 2013 nobody sees a page break in the paragraph that ends a section where the next one goes on on the page.
            unseen = Kind == FlowKind.Body && writer.context.Profile.ContinuousSectionsHidePageBreaks && last.Child("pPr").Child("sectPr") != null
                && writer.section + 1 < writer.Sections.Count && !BeginsPage(writer.Sections[writer.section], writer.Sections[writer.section + 1]);
            foreach (var frame in beside)
                line.Stand(frame);
            beside.Clear();
            leaning = false;
            Reopen(line);
            var dropped = capital;
            capital = null;
            foreach (var stray in between)
            {
                if (stray.Name.LocalName == "br")
                    Run(new XElement(W + "r", new XElement(stray)), line);
                else
                    Mark(stray, line);
            }
            between.Clear();
            if (dropped is var (letter, _))
                Dropped(letter, line);
            if (opening != null)
                Inlines(opening.Elements(W + "r"), line);
            opening = null;
            foreach (var (part, hidden) in parts)
            {
                line.StyleId = part == formed ? look.StyleId : styles.ParagraphStyleOf(Direct(part).Style);
                if (Equation(part, line))
                    continue;
                Inlines(part.Elements().Where(e => e.Name != W + "pPr"), line);
                if (part == last)
                    break;
                if (!hidden)
                    Joined(part, line);
            }
            Ended(last, line);

            // The paragraph itself, in as many pieces as pages or columns begin in it.
            var said = look.Said;
            if (!any)
                Hangs = OdfUnits.Points((string?)said.Said(Indent, Fo("text-indent"))) is < -2;
            if (look.Format.PageBreakBefore == true && Kind != FlowKind.Body)
                said = Broken(said, null);
            var begins = breaks ?? line.Begins;
            if (begins != null && Kind == FlowKind.Body)
                said = Without(said, "break", new XAttribute(Fo("break-before"), begins), new XAttribute(W + "br", breaks != null ? "last" : "first"));
            // What of the space above counts where a page begins with the paragraph, Word and LibreOffice each work out themselves, the latter
            // by the settings TabOverSpacing and TabOverMargin (measured with its version 26.8).
            var starts = Kind == FlowKind.Body && any && (begins != null || master != null || look.Format.PageBreakBefore == true);
            if (starts && master == null && (breaks != null || begins == null && !writer.context.Profile.PageBreakKeepsSpaceBefore) && OdfUnits.Points((string?)said.Said("above", Fo("margin-top"))) is > 0 and var before)
            {
                // Word leaves the space out below a break that ends the paragraph before, and since its version of 2013 where the paragraph itself begins the
                // page; LibreOffice has it there in the texts of older versions and within sections of the text.
                said = Without(said, "above", new XAttribute(Fo("margin-top"), "0pt"), new XAttribute(W + "before", (int)Math.Round(before * 20)));
            }
            else if (starts && ended is var (_, close) && Math.Abs(close - lower) > 0.01 && !writer.context.Profile.AddsSpacing && OdfUnits.Points((string?)said.Said("above", Fo("margin-top"))) is > 0 and var own2)
            {
                // It counts as far as it is more than what the paragraph before has below it, which is another one in the file.
                said = Without(said, "above", new XAttribute(Fo("margin-top"), Points(own2 > close ? own2 - close + lower : 0)), new XAttribute(W + "before", (int)Math.Round(own2 * 20)));
            }
            else if (!starts && parted is var (above, ending) && !writer.context.Profile.AddsSpacing && OdfUnits.Points((string?)said.Said("above", Fo("margin-top"))) is > 0 and var own1
                && above + Math.Max(0, own1 - ending) is var apart && Math.Abs(apart - Math.Max(above, own1)) > 0.01)
                said = Without(said, "above", new XAttribute(Fo("margin-top"), Points(apart)));
            (parted, flowed) = (null, true);
            // A break the paragraph itself begins with leaves the space above it, as far as it is more than the paragraph before has below it. In the texts of Word 2013 and later
            // LibreOffice has it where the paragraph names its page style, though it is the same one.
            var steady = starts && breaks == null && master == null && begins == "page" && !writer.marking && !writer.context.Profile.PageBreakKeepsSpaceBefore
                && OdfUnits.Points((string?)said.Said("above", Fo("margin-top"))) > (writer.context.Profile.AddsSpacing ? 0 : lower) + 0.05 ? writer.SteadyPage(writer.section) : null;
            lower = OdfUnits.Points((string?)said.Said("below", Fo("margin-bottom"))) ?? 0;
            if (Settles && lower > 0.01 && last.Parent?.Name == W + "txbxContent" && !last.ElementsAfterSelf().Any(e => e.Name.LocalName is "p" or "tbl" or "sdt"))
            {
                said = Without(said, "below", new XAttribute(Fo("margin-bottom"), "0pt"), new XAttribute(W + "after", (int)Math.Round(lower * 20)));
            }
            if (line.Stops is { } stops)
                said = Without(said, "tabs", writer.Stops(stops));
            var own = new List<XObject?>();
            if (Kind == FlowKind.Body && master != null)
            {
                own.Add(new XAttribute(Style("master-page-name"), master));
                if (pageNumber != null)
                    said = Without(said, "page number", new XAttribute(Style("page-number"), pageNumber.Value));
                if (breaks == null)
                    said = Broken(said, "auto");
            }
            if (steady != null)
                own.Add(new XAttribute(Style("master-page-name"), steady));
            (master, breaks, pageNumber) = (null, null, null);
            if (dropped is var (_, frame1) && CapitalOf(dropped.Value.Paragraph, frame1, line) is { } cap)
                said = Without(said, "capital", cap);
            if (line.Aligned is { } side)
                said = Without(said, "align", new XAttribute(Fo("text-align"), side));
            line.Paragraph.SetAttributeValue(Text("style-name"), null);
            line.Paragraph.SetAttributeValue(Holds, (string?)last.Attribute(Holds));
            var pieces = line.Pieces;
            // Of paragraphs that run on in one because their ends are hidden each has a number, though only the first that shows anything shows it.
            var counted = parts.Where(p => p.Hidden || p.Paragraph == last).Select(p => p.Paragraph).ToList();
            void Counted(XElement other)
            {
                var direct = Direct(other);
                var format = styles.Paragraph(direct.Style, direct, table: tableParagraph);
                if ((other != last || numbers) && writer.LevelOf(format, null) is { } deep)
                    count.Word.Values(format.NumberingId!, deep);
            }
            foreach (var other in counted.TakeWhile(p => p != formed))
                Counted(other);
            if (writer.marking)
                OdfMarks.Tell(pieces[0].Piece, [.. dropped is var (first, _) ? new[] { first } : [], .. parts.Select(p => p.Paragraph)]);
            for (var i = 0; i < pieces.Count; i++)
            {
                var (piece, kind) = pieces[i];
                var now = said;
                if (i > 0)
                {
                    // What goes on on another page goes on in the middle of the paragraph.
                    now = Broken(Without(said, "above", new XAttribute(Fo("margin-top"), "0pt")), kind);
                    var (left, _) = (look.Format.Left ?? 0, 0);
                    var whole = new OdfSaid();
                    SayIndents(whole, left, 0);
                    now = now.With(whole);
                }
                if (i + 1 < pieces.Count)
                    now = Without(now, "below", new XAttribute(Fo("margin-bottom"), "0pt"));
                var name = Styled(look, now, i == 0 ? [.. own] : []);
                piece.ReplaceAttributes(new XAttribute(Text("style-name"), name), i == 0 && Marker(look, formed, piece) is { } marker ? new XAttribute(Loext("marker-style-name"), marker) : null, piece.Attributes());
                piece.SetAttributeValue(LeftOut, ended?.Style);
                ended = null;
                if (i + 1 == pieces.Count)
                    SayEnd(piece, MarkOf(formed, look.StyleId).Format);
                if (i > 0 && level != null)
                    piece.SetAttributeValue(Text("is-list-header"), "true");
                Place(piece, look.Listed, labelled: i == 0);
            }
            foreach (var other in counted.SkipWhile(p => p != formed).Skip(1))
                Counted(other);
            // What was taken from it looks like it.
            foreach (var gone in plain)
                gone.SetAttributeValue(Text("style-name"), (string?)pieces[0].Piece.Attribute(Text("style-name")));
            plain.Clear();
            breaks = line.Left;
            any = true;
            CloseIndex(last);
            Leaving(last);
        }

        /// <summary>
        /// The style of the letters of a paragraph's label, where it is needed. LibreOffice sets a label in the letters the paragraph itself has, and in those of a span
        /// that covers all of its text; Word goes by the paragraph's end alone, of which the label takes neither shading nor small capitals. A bullet is bold or slanted in
        /// LibreOffice by this style only (measured with its version 26.8, whose setting ApplyParagraphMarkFormatToNumbering this asks for).
        /// </summary>
        string? Marker(Look look, XElement formed, XElement piece)
        {
            if (look.Listed is not var (num, at) || writer.context.Numbering.Find(num)!.Levels[at] is not { } level)
                return null;
            // In texts of OpenDocument a label may have letters of its own.
            var own = writer.context.Profile.OpenDocument;
            var end = formed.Child("pPr")?.Element(Wml.Own + "label")?.Child("rPr") is { } letters ? writer.LooksOf(look.StyleId, letters, tableRun).Said : look.Mark;
            var wanted = end;
            if (!own && end.Said("small caps", Fo("font-variant"))?.Value != "normal")
                wanted = Without(wanted, "small caps", new XAttribute(Fo("font-variant"), "normal"));
            var covering = Covering(piece);
            // The tab behind the label is struck through where the text after it is: LibreOffice goes by the label alone.
            if (level.Suffix != "nothing" && end.Said("strike", Style("text-line-through-type")) is { Value: not "none" } struck && Opening(piece) is { } opening && opening.Says("strike") && !opening.Alike(end, "strike"))
                wanted = Without(wanted, "strike", new XAttribute(Style("text-line-through-style"), "solid"), new XAttribute(struck), new XAttribute(Style("text-line-through-mode"), "skip-white-space"));
            if (writer.RaiseOf(level) is { } raise)
                wanted = Without(wanted, "position", new XAttribute(raise));
            bool Has(string part, string kind, string property, string value) => part.StartsWith(kind, StringComparison.Ordinal)
                && wanted.Said(part, part.Length == kind.Length ? Fo(property) : Style(property + part[kind.Length..]))?.Value == value;
            bool Needed(string part) => covering?.Says(part) == true || !wanted.Alike(look.Mark, part)
                || level.Format == "bullet" && (Has(part, "weight", "font-weight", "bold") || Has(part, "slant", "font-style", "italic"));
            return wanted.Where(part => part is not ("underline" or "hint" or "hyphens" or "combine") && !part.StartsWith("language", StringComparison.Ordinal) && Needed(part)).Element(Style("text-properties")) is { } said
                ? writer.output.Styles.Style("text", said) : null;
        }

        /// <summary>What the spans that cover all of a paragraph's text say; null where none does.</summary>
        OdfSaid? Covering(XElement paragraph) => paragraph.Nodes().Where(n => n is not XElement e || !Marks(e)).Take(2).ToList() is [XElement span] ? Spoken(span) : null;

        /// <summary>What the span says a paragraph's text begins with; null where it begins without one.</summary>
        OdfSaid? Opening(XElement paragraph) => paragraph.Nodes().FirstOrDefault(n => n is not XElement e || !Marks(e)) is XElement span ? Spoken(span) : null;

        OdfSaid? Spoken(XElement span) => span.Name == Text("span") ? writer.spoken.GetValueOrDefault(((string?)span.Attribute(Text("style-name")) ?? "", writer.output.OnMaster)) : null;

        /// <summary>Whether an element only marks a place in the text.</summary>
        static bool Marks(XElement e) => e.Name.Namespace == OdfNs.Text && (e.Name.LocalName is "bookmark" or "change-start" or "change-end" || e.Name.LocalName.EndsWith("mark-start", StringComparison.Ordinal)
            || e.Name.LocalName.EndsWith("mark-end", StringComparison.Ordinal));

        /// <summary>
        /// Says how large the empty line behind a paragraph's last line break is where LibreOffice would else take the looks of a span over the whole text for it (measured).
        /// </summary>
        void SayEnd(XElement piece, RunFormat mark)
        {
            static bool Counts(XNode node) => node is XText { Value.Length: > 0 } || node is XElement e && !Marks(e);
            if (piece.Attribute(Loext("marker-style-name")) != null || piece.Nodes().Where(Counts).Take(2).ToList() is not [XElement { Name: var name } span] || name != Text("span")
                || span.DescendantNodes().LastOrDefault(Counts) is not XElement { Name.LocalName: "line-break" })
                return;
            piece.SetAttributeValue(Loext("marker-style-name"), writer.output.Styles.Style("text", new XElement(Style("text-properties"), new XAttribute(Fo("font-size"), Points(mark.Size ?? 10)),
                new XAttribute(Style("font-size-asian"), Points(mark.Size ?? 10)), new XAttribute(Style("font-size-complex"), Points(mark.SizeComplex ?? mark.Size ?? 10)))));
        }

        static OdfSaid Without(OdfSaid said, string part, params XObject?[] instead)
        {
            var other = new OdfSaid();
            other.Say(part, instead);
            return said.With(other);
        }

        static OdfSaid Broken(OdfSaid said, string? kind) => Without(said, "break", new XAttribute(Fo("break-before"), kind ?? "auto"));

        // Lists.

        /// <summary>The lists the text stands in now, from the outer to the inner, each with its last item.</summary>
        readonly List<(XElement List, XElement? Item)> lists = [];

        /// <summary>The style of the outer one.</summary>
        string? listed;

        /// <summary>Puts a block that is in no list where the text has come to.</summary>
        void Put(XElement block)
        {
            lists.Clear();
            Holder.Add(block);
        }

        /// <summary>Puts a paragraph where the text has come to, into its list where it is in one.</summary>
        /// <param name="labelled">Whether it is an item of its own; else it goes on in the last one.</param>
        void Place(XElement paragraph, (string Num, int Level)? at, bool labelled)
        {
            if (at is not var (num, level) || writer.ListOf(num) is not { } style)
            {
                Put(paragraph);
                return;
            }
            if (!labelled && lists.Count > 0)
            {
                (lists[^1].Item ?? lists[^1].List).Add(paragraph);
                return;
            }
            var instance = writer.context.Numbering.Find(num)!;
            var counts = instance.Levels.Take(level + 1).Any(l => l is { Format: not "bullet" });
            var wanted = labelled ? count.Word.Values(num, level) : null;
            count.Lists.TryGetValue(instance.AbstractId, out var state);
            if (lists.Count == 0 || listed != style)
            {
                lists.Clear();
                var root = new XElement(Text("list"));
                if (counts)
                {
                    var id = "list" + (++writer.listIds).ToString(CultureInfo.InvariantCulture);
                    root.Add(new XAttribute(OdfNs.Xml + "id", id), new XAttribute(Text("style-name"), style), state.Id != null ? new XAttribute(Text("continue-list"), state.Id) : null);
                    count.Lists[instance.AbstractId] = state = (state.Numbers ?? new int[9], id);
                }
                else
                    root.Add(new XAttribute(Text("style-name"), style));
                Holder.Add(root);
                lists.Add((root, null));
                listed = style;
            }
            while (lists.Count > level + 1)
                lists.RemoveAt(lists.Count - 1);
            while (lists.Count < level + 1)
            {
                var (list, last) = lists[^1];
                if (last == null)
                {
                    list.Add(last = new XElement(Text("list-item")));
                    lists[^1] = (list, last);
                }
                var inner = new XElement(Text("list"));
                last.Add(inner);
                lists.Add((inner, null));
            }
            var item = new XElement(Text("list-item"), paragraph);
            if (counts && wanted != null && state.Numbers is { } numbers)
            {
                // A reader goes on by one, or begins where the level does.
                int Start(int l) => Math.Max(0, instance.Levels[l]?.Start ?? 1);
                var next = numbers[level] == 0 ? Start(level) : numbers[level] + 1;
                if (instance.Levels[level]!.Format != "bullet" && next != wanted[level] && wanted[level] >= 0)
                    item.Add(new XAttribute(Text("start-value"), next = wanted[level]));
                numbers[level] = next;
                Array.Clear(numbers, level + 1, 8 - level);
                for (var l = 0; l < level; l++)
                {
                    if (numbers[l] == 0)
                        numbers[l] = Start(l);
                }
            }
            lists[^1].List.Add(item);
            lists[^1] = (lists[^1].List, item);
        }
    }

    readonly Dictionary<(string? Style, RunFormat? Table, RgbColor? Ink), Dictionary<string, (RunFormat Format, OdfSaid Said)>> looks = [];

    /// <summary>How many hidden parts the text has.</summary>
    int hidden;

    /// <summary>The color letters have without one of their own, where the shape they stand in gives it; null for the text's.</summary>
    RgbColor? ink;

    /// <summary>The format of letters by their style and their own properties, and all that is to be said of it.</summary>
    (RunFormat Format, OdfSaid Said) LooksOf(string? styleId, XElement? properties, RunFormat? table)
    {
        if (!looks.TryGetValue((styleId, table, ink), out var known))
            looks[(styleId, table, ink)] = known = new(StringComparer.Ordinal);
        var key = properties == null ? "" : string.Concat(properties.Elements().Where(e => e.Name.LocalName is not ("rPrChange" or "ins" or "del" or "moveFrom" or "moveTo")).Select(e => e.ToString(SaveOptions.DisableFormatting)));
        if (known.TryGetValue(key, out var look))
            return look;
        var direct = new RunFormat();
        direct.Apply(properties);
        var format = styles.Run(styleId, direct.Style, direct, table);
        var said = Letters(format);
        if (ink is { } color && Plain(format) == null && TextEffects.Fill(format) == null && Shading.Color(format.ShadingPattern, format.ShadingColor, format.ShadingFill) == null)
            said.Say("color", new XAttribute(Fo("color"), Hex(color)), new XAttribute(Loext("opacity"), "100%"));
        return known[key] = (format, said);
    }
}
