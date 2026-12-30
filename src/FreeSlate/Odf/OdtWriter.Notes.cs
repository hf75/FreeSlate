using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

// What hangs on places of the text: footnotes and endnotes, comments, bookmarks, and what was changed by whom.
sealed partial class OdtWriter
{
    NoteNumbers Numbers => numbers ??= new NoteNumbers(context.Settings);
    NoteNumbers? numbers;

    /// <summary>The notes of a kind by their numbers, with the part they stand in.</summary>
    (string? Part, Dictionary<string, XElement> Notes) NotesOf(bool endnote)
    {
        ref var known = ref endnote ? ref endnotes : ref footnotes;
        if (known.Notes is { } read)
            return (known.Part, read);
        var kind = endnote ? "endnote" : "footnote";
        var notes = new Dictionary<string, XElement>(StringComparer.Ordinal);
        var part = context.Package.FirstRelationship(context.MainPart, kind + "s")?.Target;
        if (part != null && context.Package.Exists(part))
        {
            foreach (var note in context.Load(part).Root?.Elements(W + kind) ?? [])
            {
                if (note.Attr("id") is { } id)
                    notes.TryAdd(id, note);
            }
        }
        known = (part, notes);
        return (part, notes);
    }

    (string? Part, Dictionary<string, XElement>? Notes) footnotes, endnotes;

    /// <summary>How many notes whose lines are indented had a tab behind their sign, and how many had none.</summary>
    (int Tabbed, int Bare) hanging;

    /// <summary>What holds for all notes of a kind: the signs' styles, how they are counted and where they stand.</summary>
    void AddNotesSettings()
    {
        foreach (var endnote in new[] { false, true })
        {
            var kind = endnote ? "endnote" : "footnote";
            var (_, notes) = NotesOf(endnote);
            var settings = context.Settings.Child(kind + "Pr");
            // The section's own say stands over the document's; OpenDocument has one for all.
            var section = context.Document.Descendants(W + "sectPr").Select(s => s.Child(kind + "Pr")).FirstOrDefault(p => p != null);
            string? Value(string name) => section.Child(name).NumberFormat() ?? settings.Child(name).NumberFormat();
            string Letters(string? id) => id != null && letters.TryGetValue(id, out var named) ? named.Name : Neutral;
            // One look goes for the numbers of all notes: that of most.
            var first = notes.Values.Where(n => n.Attr("type") is null or "normal").Select(n => n.Descendants(W + "r").FirstOrDefault(r => r.Child(kind + "Ref") != null)).OfType<XElement>()
                .GroupBy(r => r.Child("rPr")?.ToString(SaveOptions.DisableFormatting) ?? "").MaxBy(g => g.Count())?.First();
            var refers = context.Document.Descendants(W + "r").FirstOrDefault(r => r.Child(kind + "Reference") != null);
            var usual = styles.IdByName(kind + " reference", "character");
            var paragraph = styles.IdByName(kind + " text", "paragraph") is { } id && paragraphs.TryGetValue(id, out var text) ? text.Name : null;
            var sign = first != null ? first.Child("rPr").Child("rStyle").Val() : usual;
            var (before, within) = (Letters(sign), Letters(refers != null ? refers.Child("rPr").Child("rStyle").Val() : usual));
            // LibreOffice sets the number before a note by chance without its look where the signs in the text have the same style (measured), so it has one of its own.
            var own = first != null ? OwnLook(first, sign) : null;
            if (own != null || before == within && before != Neutral)
            {
                var name = char.ToUpperInvariant(kind[0]) + kind[1..] + " Symbol";
                while (letters.Values.Any(l => l.Name == OdfStyles.Encode(name)))
                    name += " 2";
                output.Common.Add(new XElement(Style("style"), new XAttribute(Style("name"), OdfStyles.Encode(name)), new XAttribute(Style("display-name"), name), new XAttribute(Style("family"), "text"),
                    before != Neutral ? new XAttribute(Style("parent-style-name"), before) : null, new XAttribute(Wml.Own + "sign", kind), own));
                before = OdfStyles.Encode(name);
            }
            output.Common.Add(new XElement(Text("notes-configuration"), new XAttribute(Text("note-class"), kind),
                new XAttribute(Text("citation-style-name"), before),
                new XAttribute(Text("citation-body-style-name"), within),
                paragraph != null ? new XAttribute(Text("default-style-name"), paragraph) : null,
                new XAttribute(Text("start-value"), Math.Max(0, (OdfUnits.Whole(Value("numStart")) ?? 1) - 1)), new XAttribute(Style("num-format"), FormatOf(Value("numFmt") ?? (endnote ? "lowerRoman" : "decimal"))), Beside(Value("numFmt")),
                endnote ? null : new XAttribute(Text("start-numbering-at"), Value("numRestart") switch { "eachPage" => "page", "eachSect" => "chapter", _ => "document" }),
                endnote ? null : new XAttribute(Text("footnotes-position"), Value("pos") switch { "beneathText" => "text", "sectEnd" => "section", "docEnd" => "document", _ => "page" }),
                endnote ? null : Notices(notes.Values, settings)));
        }
    }

    /// <summary>What the number before a note says of its letters beyond its paragraph's style and its own.</summary>
    XElement? OwnLook(XElement run, string? style)
    {
        var below = run.Ancestors(W + "p").FirstOrDefault().Child("pPr").Child("pStyle").Val() ?? styles.DefaultParagraphStyle;
        var ground = below != null && paragraphs.TryGetValue(below, out var named) ? named.Letters : standard.Letters;
        if (style != null && letters.TryGetValue(style, out var sign))
            ground = ground.With(sign.Said);
        return LooksOf(below, run.Child("rPr"), null).Said.Where(part => part != "hyphens").Less(ground).Element(Style("text-properties"));
    }

    /// <summary>
    /// The words below a footnote that goes on on the next page and above its rest there, where Word shows them. LibreOffice sets the other page's number behind
    /// them and has names of its own for them, beside which stand those of the standard.
    /// </summary>
    IEnumerable<XElement> Notices(IEnumerable<XElement> notes, XElement? settings)
    {
        var made = new List<XElement>();
        foreach (var (type, way) in new[] { ("continuationNotice", "forward"), ("continuationSeparator", "backward") })
        {
            if (notes.FirstOrDefault(n => n.Attr("type") == type) is not { } note
                || !(type == "continuationNotice" ? settings?.Elements(W + "footnote").Any(n => n.Attr("id") == note.Attr("id")) == true : context.Profile.ContinuesUnderOwnSeparator))
                continue;
            var (words, whole, numbered) = Words(note);
            if (words.Trim().Length == 0)
                continue;
            made.Add(new XElement(Text("footnote-continuation-notice-" + way), numbered ? null : new XAttribute(Wml.Own + "code", whole), numbered || words[^1] == ' ' ? words : words + " "));
            made.Add(new XElement(Text("note-continuation-notice-" + way), words));
        }
        return made.OrderBy(n => n.Name.LocalName, StringComparer.Ordinal).OrderBy(n => n.Name.LocalName.EndsWith("backward", StringComparison.Ordinal));
    }

    /// <summary>What a note that is no note says.</summary>
    /// <param name="Said">Its words, without the numbers of pages, which would be right on one only.</param>
    /// <param name="Whole">All of it, with the fields in their brackets (see <see cref="NestedCode"/>).</param>
    /// <param name="Numbered">Whether it is these words and then the number of the page before or after.</param>
    static (string Said, string Whole, bool Numbered) Words(XElement note)
    {
        var (said, whole, code) = (new StringBuilder(), new StringBuilder(), new StringBuilder());
        // The fields that are open, and whether each shows already.
        var fields = new Stack<bool>();
        var (paged, numbered) = (false, -1);
        void Say(string text)
        {
            whole.Append(text);
            if (fields.Any(shows => !shows))
                code.Append(text);
            else if (!paged)
                said.Append(text);
        }
        foreach (var e in note.Descendants())
        {
            switch (e.Name.LocalName)
            {
                case "p" when whole.Length > 0:
                    Say(" ");
                    break;
                case "t" or "instrText":
                    Say(e.Value);
                    break;
                case "tab" or "br" when e.Parent?.Name == W + "r":
                    Say(" ");
                    break;
                case "fldChar" when e.Attr("fldCharType") == "begin":
                    if (fields.Count == 0)
                        code.Clear();
                    else
                        code.Append(FieldOpens);
                    whole.Append(FieldOpens);
                    fields.Push(false);
                    break;
                case "fldChar" when e.Attr("fldCharType") == "separate" && fields.Count > 0:
                    fields.Pop();
                    whole.Append(FieldShows);
                    if (fields.Any(shows => !shows))
                        code.Append(FieldShows);
                    fields.Push(true);
                    paged |= fields.Count == 1 && code.ToString().Contains("PAGE", StringComparison.OrdinalIgnoreCase);
                    break;
                case "fldChar" when fields.Count > 0:
                    fields.Pop();
                    whole.Append(FieldCloses);
                    if (fields.Count > 0)
                    {
                        code.Append(FieldCloses);
                        break;
                    }
                    paged = false;
                    if (PageAway().Match(code.ToString()) is { Success: true } away && away.Groups["by"].Value == "1" && note.Attr("type") == (away.Groups["way"].Value == "+" ? "continuationNotice" : "continuationSeparator"))
                        numbered = whole.Length;
                    break;
            }
        }
        return (said.ToString(), whole.ToString(), numbered > 0 && whole.ToString(numbered, whole.Length - numbered).Trim().Length == 0 && whole.ToString().StartsWith(said.ToString().TrimEnd(), StringComparison.Ordinal));
    }

    /// <summary>The comments of the text: each with its number in its thread, and whether it is settled.</summary>
    Dictionary<string, (XElement Comment, string? Parent, bool Done)> Comments => comments ??= ReadComments();
    Dictionary<string, (XElement Comment, string? Parent, bool Done)>? comments;
    string? commentsPart;

    Dictionary<string, (XElement, string?, bool)> ReadComments()
    {
        var result = new Dictionary<string, (XElement, string?, bool)>(StringComparer.Ordinal);
        if (context.Package.FirstRelationship(context.MainPart, "comments")?.Target is not { } part || !context.Package.Exists(part))
            return result;
        commentsPart = part;
        var threads = new Dictionary<string, (string? Parent, bool Done)>(StringComparer.OrdinalIgnoreCase);
        foreach (var thread in context.Related("commentsExtended")?.Root?.Elements().Where(e => e.Name.LocalName == "commentEx") ?? [])
        {
            string? Said(string name) => (string?)thread.Attributes().FirstOrDefault(a => a.Name.LocalName == name);
            if (Said("paraId") is { } id)
                threads.TryAdd(id, (Said("paraIdParent"), Said("done") is "1" or "true" or "on"));
        }
        static string? Last(XElement comment) => (string?)comment.Elements(W + "p").LastOrDefault()?.Attribute(W14 + "paraId");
        var all = context.Load(part).Root?.Elements(W + "comment").Where(c => c.Attr("id") != null).ToList() ?? [];
        var byParagraph = all.Where(c => Last(c) != null).GroupBy(c => Last(c)!, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First().Attr("id")!, StringComparer.OrdinalIgnoreCase);
        foreach (var comment in all)
        {
            var (parent, done) = Last(comment) is { } last && threads.TryGetValue(last, out var thread) ? thread : (null, false);
            result.TryAdd(comment.Attr("id")!, (comment, parent != null ? byParagraph.GetValueOrDefault(parent) : null, done));
        }
        return result;
    }

    /// <summary>What was changed, for the list before the text.</summary>
    readonly List<XElement> regions = [];

    /// <summary>The bookmarks that have begun and not ended, by the part they stand in and their numbers.</summary>
    readonly Dictionary<(string Part, string Id), string> marks = [];
    readonly HashSet<string> marked = new(StringComparer.Ordinal);
    readonly Dictionary<string, HashSet<string>> ends = new(StringComparer.Ordinal);

    /// <summary>Whether a bookmark that begins in a part also ends there.</summary>
    bool Ends(string part, XElement start, string id)
    {
        if (!ends.TryGetValue(part, out var known))
            ends[part] = known = [.. (start.Document?.Root ?? start.AncestorsAndSelf().Last()).Descendants(W + "bookmarkEnd").Select(e => e.Attr("id")).OfType<string>()];
        return known.Contains(id);
    }

    /// <summary>A date of Word without the "Z" it puts behind its local times.</summary>
    static string? DateOf(string? said) => OdfProperties.Date(said) is { } date ? date : said is { Length: > 0 } && DateTime.TryParse(said, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var time) ? time.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) : null;

    sealed partial class Flow
    {
        /// <summary>A change: what it did, by whom and when.</summary>
        sealed record Change(string Kind, string? Author, string? Date, string? Called);

        readonly bool tracks;

        /// <summary>What the text read now was changed by.</summary>
        Change? inserted, reformatted;

        /// <summary>The changes whose beginning is written and whose end is not.</summary>
        (Change Change, string Id)? open, openFormat;

        /// <summary>The last text taken away, while nothing stands behind it.</summary>
        (Change Change, Line Line, XElement Mark, XElement Region)? removal;

        /// <summary>The paragraphs of texts taken away that look like the one they were taken from.</summary>
        readonly List<XElement> plain = [];

        Change ChangeOf(string kind, XElement e) => new(kind, e.Attr("author"), DateOf(e.Attr("date")), writer.CalledOf(e)?.Value);

        static XElement Kinded(Change change, params object?[] content) => new(Text(change.Kind), new XElement(OdfNs.Office + "change-info", new XElement(OdfNs.Dc + "creator", change.Author ?? ""),
            new XElement(OdfNs.Dc + "date", change.Date ?? OdfProperties.NoDate)), content);

        string Region(string? called, params object?[] content)
        {
            var id = "ct" + (writer.regions.Count + 1).ToString(CultureInfo.InvariantCulture);
            writer.regions.Add(new XElement(Text("changed-region"), new XAttribute(OdfNs.Xml + "id", id), new XAttribute(Text("id"), id), called != null ? new XAttribute(OdfMarks.Called, called) : null, content));
            return id;
        }

        static XElement ChangeMark(string name, string id) => new(Text(name), new XAttribute(Text("change-id"), id));

        /// <summary>Ends the changes that do not go on in what comes next, and begins those that do.</summary>
        void Turn(Line line)
        {
            if (!tracks)
                return;
            void Switch(ref (Change Change, string Id)? open, Change? wanted)
            {
                if (open?.Change == wanted)
                    return;
                if (open is var (_, before))
                    line.Note(ChangeMark("change-end", before));
                open = null;
                if (wanted == null)
                    return;
                var id = Region(wanted.Called, Kinded(wanted));
                line.Note(ChangeMark("change-start", id));
                open = (wanted, id);
            }
            Switch(ref openFormat, reformatted);
            Switch(ref open, inserted);
        }

        /// <summary>Ends the changes that are still open with the last paragraph written.</summary>
        void CloseChanges()
        {
            foreach (var change in new[] { openFormat, open })
            {
                if (change is var (_, id))
                    Root.Descendants().LastOrDefault(e => e.Name == Text("p") || e.Name == Text("h"))?.Add(ChangeMark("change-end", id));
            }
            (open, openFormat) = (null, null);
        }

        /// <summary>Text that was taken away: it stands in the list of changes, and a mark where it stood.</summary>
        void Deleted(XElement e, Line line)
        {
            if (!tracks || Instructing)
            {
                // A note that is gone has still been counted.
                foreach (var gone in e.Descendants().Where(d => d.Name == W + "footnoteReference" || d.Name == W + "endnoteReference"))
                    writer.Numbers.Reference(new NoteStep(gone.Name.LocalName == "endnoteReference", null, writer.section, writer.SectionAt?.Element));
                return;
            }
            Inlines(e.Elements(), Removal(ChangeOf("deletion", e), line));
        }

        Line Removal(Change change, Line line)
        {
            if (line.Quiet)
                return line;
            if (removal is { } last && last.Change == change && line.Holder.LastNode == last.Mark)
                return last.Line;
            var quiet = new Line(this, line.Look, () => new XElement(Text("p")), quiet: true);
            plain.Add(quiet.Paragraph);
            var region = Kinded(change, quiet.Paragraph);
            // The last kind stands outermost: what was inserted first and taken away then.
            var mark = ChangeMark("change", Region(change.Called, region, inserted != null ? Kinded(inserted) : null));
            var before = inserted;
            inserted = null;
            line.Stand(mark);
            inserted = before;
            removal = (change, quiet, mark, region);
            return quiet;
        }

        /// <summary>The end of a paragraph that was taken away, so that the next one goes on in its line.</summary>
        void Joined(XElement part, Line line)
        {
            var mark = part.Child("pPr").Child("rPr");
            if (!tracks || (mark.Child("del") ?? mark.Child("moveFrom")) is not { } gone)
                return;
            var quiet = Removal(ChangeOf("deletion", gone), line);
            if (removal is not { } last)
                return;
            var look = LookOf(part, first: false, numbers: true);
            quiet.Paragraph.SetAttributeValue(Text("style-name"), Styled(look, look.Said));
            plain.Remove(quiet.Paragraph);
            plain.Add(quiet.Next());
            last.Region.Add(quiet.Paragraph);
        }

        /// <summary>The end of a paragraph: the fields and changes that go on in the next.</summary>
        void Ended(XElement p, Line line)
        {
            foreach (var field in fields)
            {
                if (field is { Marker: { } marker, Started: false })
                {
                    marker.ReplaceWith(MarkOf(field));
                    (field.Started, field.Marker) = (true, null);
                }
            }
            line.End();
            if (tracks && !line.Quiet)
            {
                var mark = p.Child("pPr").Child("rPr");
                var before = (inserted, reformatted);
                inserted = (mark.Child("ins") ?? mark.Child("moveTo")) is { } end ? ChangeOf("insertion", end) : null;
                reformatted = null;
                Turn(line);
                (inserted, reformatted) = before;
            }
        }

        // Notes.

        /// <summary>The runs that hold nothing but the sign of the note before them.</summary>
        readonly HashSet<XElement> signs = [];

        void Note(XElement reference, string id, Line line, string? style, XElement run)
        {
            var endnote = reference.Name.LocalName == "endnoteReference";
            var custom = reference.Attr("customMarkFollows") is "1" or "true" or "on";
            var (part, notes) = writer.NotesOf(endnote);
            var number = writer.Numbers.Reference(new NoteStep(endnote, custom ? null : id, writer.section, writer.SectionAt?.Element)) ?? "";
            string Sign(IEnumerable<XElement> elements) => string.Concat(elements.Select(e => e.Name.LocalName switch
            {
                "t" => e.Value,
                "sym" when int.TryParse(e.Attr("char"), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var c) && c is > 31 and < 0xD800 or >= 0xE000 and < 0xFFFE => ((char)c).ToString(),
                _ => "",
            }));
            var sign = custom ? Sign(run.Elements().SkipWhile(e => e != reference)) : null;
            // The sign may stand in a run of its own, in the same style.
            if (sign == "" && run.ElementsAfterSelf().FirstOrDefault(e => !e.Name.LocalName.StartsWith("bookmark", StringComparison.Ordinal)) is { Name.LocalName: "r" } next
                && next.Child("rPr").Child("rStyle").Val() is { } like && like == run.Child("rPr").Child("rStyle").Val() && Sign(next.Elements()) is { Length: > 0 and < 12 } apart)
            {
                sign = apart;
                signs.Add(next);
            }
            var flow = new Flow(writer, part ?? Part, FlowKind.Note, writer.SectionAt is { } at ? at.PageWidth - at.Left - at.Right : Width, this);
            if (notes.TryGetValue(id, out var note))
                flow.Walk(note.Elements());
            flow.Finish();
            // Where the first paragraph's other lines are indented, programs set its text at their indent of their own accord: the tab after the number that
            // does so in Word goes, and that there is none is said for this engine.
            var hanging = flow.Hangs;
            var tab = !hanging ? null : flow.Root.DescendantsAndSelf().FirstOrDefault(e => e.Name == Text("p") || e.Name == Text("h")) is { } first ? First(first) : null;
            if (tab?.Name == Text("tab"))
            {
                tab.Remove();
                writer.hanging.Tabbed++;
            }
            else if (hanging)
            {
                writer.hanging.Bare++;
            }
            line.Put(style, writer.Hand(note, new XElement(Text("note"), new XAttribute(Text("id"), NoteName(endnote, id)), new XAttribute(Text("note-class"), endnote ? "endnote" : "footnote"),
                new XElement(Text("note-citation"), sign != null ? new XAttribute(Text("label"), sign) : null, sign ?? number),
                new XElement(Text("note-body"), hanging && tab?.Name != Text("tab") ? new XAttribute(W + "tab", 0) : null, flow.Root.Nodes()))));

            // What its text begins with.
            static XNode? Begins(XElement within) => within.Nodes().FirstOrDefault(n => n is XText || n is XElement e && !e.Name.LocalName.StartsWith("bookmark", StringComparison.Ordinal));
            static XElement? First(XElement within)
            {
                var node = Begins(within);
                while (node is XElement { Name.LocalName: "span" } span)
                    node = Begins(span);
                return node as XElement;
            }
        }

        // Bookmarks and comments.

        void Mark(XElement e, Line line)
        {
            var id = e.Attr("id");
            if (id == null || line.Quiet)
                return;
            switch (e.Name.LocalName)
            {
                case "bookmarkStart" when e.Attr("name") is { Length: > 0 } name && !name.StartsWith("_GoBack", StringComparison.Ordinal) && writer.Ends(Part, e, id) && writer.marked.Add(name):
                    writer.marks[(Part, id)] = name;
                    line.Note(new XElement(Text("bookmark-start"), new XAttribute(Text("name"), name), writer.CalledOf(e)));
                    break;
                case "bookmarkEnd" when writer.marks.Remove((Part, id), out var name):
                    if (line.Holder.LastNode is XElement last && last.Name == Text("bookmark-start") && (string?)last.Attribute(Text("name")) == name)
                        last.Name = Text("bookmark");
                    else
                        line.Note(new XElement(Text("bookmark-end"), new XAttribute(Text("name"), name)));
                    break;
                case "commentRangeStart":
                    Comment(id, line, ranged: true);
                    break;
                case "commentRangeEnd" when commented.TryGetValue(id, out var ranged) && ranged:
                    commented[id] = false;
                    line.Note(new XElement(OdfNs.Office + "annotation-end", new XAttribute(OdfNs.Office + "name", id)));
                    break;
            }
        }

        /// <summary>The comments written already, with whether their ranges are open.</summary>
        Dictionary<string, bool> commented => writer.commented;

        void Referred(XElement e, Line line)
        {
            if (e.Attr("id") is { } id && !line.Quiet)
                Comment(id, line, ranged: false);
        }

        void Comment(string id, Line line, bool ranged)
        {
            if (commented.ContainsKey(id) || !writer.Comments.TryGetValue(id, out var said) || Kind is FlowKind.Comment or FlowKind.Header)
                return;
            commented[id] = ranged;
            var (comment, parent, done) = said;
            var flow = new Flow(writer, writer.commentsPart!, FlowKind.Comment, 200);
            flow.Walk(comment.Elements());
            flow.Finish();
            OdfTextWriter.Inward(flow.Root);
            line.Note(writer.Hand(comment, new XElement(OdfNs.Office + "annotation", new XAttribute(OdfNs.Office + "name", id), done ? new XAttribute(Loext("resolved"), "true") : null, parent != null ? new XAttribute(Loext("parent-name"), parent) : null,
                new XElement(OdfNs.Dc + "creator", comment.Attr("author") ?? ""), DateOf(comment.Attr("date")) is { } date ? new XElement(OdfNs.Dc + "date", date) : null,
                comment.Attr("initials") is { Length: > 0 } initials ? new XElement(OdfNs.Meta + "creator-initials", initials) : null, flow.Root.Nodes())));
        }
    }

    readonly Dictionary<string, bool> commented = new(StringComparer.Ordinal);
}
