using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Docx;

/// <summary>
/// A stretch of the body's XML as text (catalog: package.opc), for changing what was read from it (see WordDocument): its
/// elements parsed afresh within copies of the elements around them in the part (its root and body, which declare their
/// namespaces), each known by where it starts, the elements the model was read from found there again by where they
/// stand (which the document knows from their line info), and the elements changed written back into the text, every
/// other character as it was.
/// </summary>
sealed class Stretch
{
    readonly Dictionary<int, XElement> starts = [];
    readonly Func<XElement, int> where;
    readonly int head, tail;

    /// <summary>
    /// The stretch <paramref name="text"/> within <paramref name="head"/> and <paramref name="tail"/>, the start and end
    /// tags around it; <paramref name="where"/> tells where an element the model was read from starts in their text, or
    /// -1 for one not read from the stretch.
    /// </summary>
    public Stretch(string head, string text, string tail, Func<XElement, int> where)
    {
        Text = new PartText(head + text + tail);
        Xml = BoundedXml.Parse(Text.Text, LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo);
        foreach (var element in Xml.Descendants())
            starts.TryAdd(Text.Start(element), element);
        (this.where, this.head, this.tail) = (where, head.Length, tail.Length);
    }

    /// <summary>The stretch's text within the tags around it, and its XML parsed from it.</summary>
    public PartText Text { get; }
    public XDocument Xml { get; }

    /// <summary>Where the stretch's own text begins in Text.</summary>
    public int Head => head;

    /// <summary>The element a read element of the stretch is in its XML, or null where it was made after reading or read elsewhere.</summary>
    public XElement? Find(XElement? read) =>
        read != null && where(CopyOf.Source(read)) is var at and >= 0 && starts.TryGetValue(at, out var found) && found.Name.LocalName == read.Name.LocalName ? found : null;

    /// <summary>Another text of the stretch's own parsed within the tags around it.</summary>
    public XDocument Parsed(string own) => BoundedXml.Parse(Text.Text[..head] + own + Text.Text[^tail..]);

    /// <summary>The stretch's own text with the given elements (of Xml) written anew in their places, each with what follows it.</summary>
    public string Written(IEnumerable<(XElement Element, IEnumerable<XElement> Written)> elements) =>
        Spliced(elements.Select(e =>
        {
            var start = Text.Start(e.Element);
            return (start, Text.End(start), string.Concat(e.Written.Select(PartText.Xml)));
        }));

    /// <summary>The stretch's own text with stretches of Text (not overlapping) replaced.</summary>
    public string Spliced(IEnumerable<(int Start, int End, string Text)> changes)
    {
        var text = Text.Replaced(changes);
        return text[head..^tail];
    }
}

/// <summary>
/// Changes to paragraphs made in the XML they were read from (catalog: package.opc): in a stretch of the body's XML
/// parsed afresh (see Stretch), the elements the model was read from found there again by where they stand (see
/// Inline.Xml), the change made to them, and the paragraphs it touched written back into the stretch's text, every
/// other character as it was. Places are offsets in a paragraph's text (ParagraphText), over all the paragraphs it was
/// read from where the reader joined several (see ParagraphBlock.Parts). Text can change where the model has it as the
/// text of a w:t; tabs, breaks, symbols, hyphens and drawings can be taken away whole. What the reader made of other
/// things (a field's result, a list number, a content control's bound text) and what it shows from elsewhere (a
/// placeholder) cannot be changed so: that throws NotSupportedException, and nothing is changed.
/// </summary>
static partial class TextEdits
{
    static readonly XNamespace W14 = "http://schemas.microsoft.com/office/word/2010/wordml";

    /// <summary>The text the reader takes from a w:t: trimmed without xml:space preserve, its line breaks as spaces (see ModelReader).</summary>
    static string ReadText(XElement t)
    {
        var space = t.Attribute(XNamespace.Xml + "space")?.Value ?? t.Document?.Root?.Attribute(XNamespace.Xml + "space")?.Value;
        var text = space == "preserve" ? t.Value : t.Value.Trim(' ', '\t', '\r', '\n').Replace('\t', ' ');
        return text.Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ');
    }

    /// <summary>
    /// The w:t a text inline was read from, in the stretch afresh, where it stands in the paragraph (a content control
    /// showing its placeholder may show another control's text) and its text is the element's text, with
    /// <paramref name="cut"/> or its beginning (the rest cut off for markup put in after it, see InsertMarks); else null.
    /// </summary>
    static XElement? TextOf(Stretch stretch, Inline inline, List<XElement> parts, bool cut = false) =>
        inline is TextInline text && text.Xml is { Name.LocalName: "t" } read && stretch.Find(read) is { } t && In(t, parts)
        && (ReadText(t) == text.Text || cut && text.Text.StartsWith(ReadText(t), StringComparison.Ordinal)) ? t : null;

    /// <summary>The fields begun and not ended among some elements (begun counting one, ended minus one).</summary>
    internal static int OpenFields(IEnumerable<XElement> elements) =>
        elements.Where(e => e.Name.LocalName == "fldChar").Sum(c => c.Attribute(c.Name.Namespace + "fldCharType")?.Value switch { "begin" => 1, "end" => -1, _ => 0 });

    /// <summary>Sets a w:t's text, kept as it is (xml:space preserve) where spaces begin or end it or tabs are in it.</summary>
    static void SetText(XElement t, string text)
    {
        t.Value = text;
        if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]) || text.Contains('\t') || text.Contains("  ")))
            t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
    }

    /// <summary>
    /// Sets a w:t's text where it may hold tabs and breaks, as Word's keys write them: a tab ("\t") a w:tab, a line break
    /// ("\v", Shift+Enter) a w:br, a page break ("\f", Ctrl+Enter) and a column break ("\u000E") a w:br of their type,
    /// each of its own in the run, between w:t of the text around it (none where that is empty).
    /// </summary>
    static void SetContent(XElement t, string text)
    {
        if (text.IndexOfAny(['\t', '\v', '\f', '\u000E']) < 0)
        {
            SetText(t, text);
            return;
        }
        var w = t.Name.Namespace;
        var nodes = new List<XElement>();
        var start = 0;
        for (var i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] is not ('\t' or '\v' or '\f' or '\u000E'))
                continue;
            if (i > start)
            {
                var piece = new XElement(t.Name);
                SetText(piece, text[start..i]);
                nodes.Add(piece);
            }
            if (i < text.Length)
                nodes.Add(text[i] switch
                {
                    '\t' => new XElement(w + "tab"),
                    '\f' => new XElement(w + "br", new XAttribute(w + "type", "page")),
                    '\u000E' => new XElement(w + "br", new XAttribute(w + "type", "column")),
                    _ => new XElement(w + "br"),
                });
            start = i + 1;
        }
        t.ReplaceWith(nodes);
    }

    /// <summary>
    /// Whether an inline is taken away whole with the element it was read from (a tab, a break, a symbol, a drawing, an
    /// equation: its m:oMath, or the m:oMathPara of one shown on its own line, which leaves its paragraph empty).
    /// </summary>
    static bool Removable(Inline inline) =>
        inline is TabInline or BreakInline or DrawingInline or AnchorInline or MathInline or NoteReferenceInline
        || inline is TextInline { Xml.Name.LocalName: "sym" or "noBreakHyphen" or "softHyphen" };

    /// <summary>Whether an inline is all a field shows, which the document computes or keeps: a field the layout computes (see FieldInline), a list or automatic number, a form field's state.</summary>
    static bool IsField(Inline inline) => inline is FieldInline or CheckBoxInline || inline is TextInline { Xml.Name.LocalName: "fldChar" or "fldSimple" };

    /// <summary>A place of a paragraph's text within what a field computes (a list number, a form field's entry), where the cursor cannot stand in Word, brought behind it; another as it is.</summary>
    public static int Standing(ParagraphBlock paragraph, int offset)
    {
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var end = at + ParagraphText.Length(inline);
            if (at < offset && offset < end && (IsField(inline) || inline is TextInline { Xml.Name.LocalName: "noBreakHyphen" }))
                return end;
            at = end;
            if (at >= offset)
                break;
        }
        return offset;
    }

    /// <summary>Whether the character at a place of a paragraph's text is text of the paragraph's own: in no content control, link or field, not something else a run holds.</summary>
    public static bool PlainText(ParagraphBlock paragraph, int offset)
    {
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var end = at + ParagraphText.Length(inline);
            if (at <= offset && offset < end)
                return inline is TextInline { Xml: { Name.LocalName: "t" } text } && !Shown(paragraph, i => i.Xml).Any(f => f.Start <= offset && offset < f.End)
                    && text.Ancestors().TakeWhile(a => a.Name.LocalName != "p").All(a => a.Name.LocalName is "r" or "ins" or "moveTo" or "smartTag" or "customXml" or "bdo" or "dir");
            at = end;
        }
        return false;
    }

    /// <summary>The field that shows as the character at a place of a paragraph's text (a field the layout computes, see FieldInline), null where none does.</summary>
    public static FieldInline? FieldInlineAt(ParagraphBlock paragraph, int offset)
    {
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            if (at == offset && ParagraphText.Length(inline) > 0)
                return inline as FieldInline;
            at += ParagraphText.Length(inline);
        }
        return null;
    }

    /// <summary>
    /// The links and the fields of a paragraph that end in it where they begin, with the stretch of its text each shows and
    /// the element that stands for it: the link, the simple field, a complex field's beginning. Inline.Xml or <paramref name="found"/> of it
    /// tell where an inline stands, its elements or those of a stretch.
    /// </summary>
    static List<(int Start, int End, XElement Element)> Shown(ParagraphBlock paragraph, Func<Inline, XElement?> found)
    {
        // What was read need not stand in a document, nor in a paragraph (a lone equation), and reads as transitional where the part is Strict.
        static XElement? Holder(XElement element) => element.AncestorsAndSelf().FirstOrDefault(a => a.Name.LocalName == "p" && a.Name.NamespaceName.Contains("wordprocessingml", StringComparison.Ordinal));
        // The complex fields open at each element in a run, of those that end in the paragraph.
        var around = new Dictionary<XElement, List<XElement>>();
        var ended = new HashSet<XElement>();
        var seen = new HashSet<XElement>();
        void Scan(XElement p)
        {
            var open = new List<XElement>();
            foreach (var element in p.Descendants().Where(e => e.Parent is { Name.LocalName: "r" } && Holder(e) == p))
            {
                around[element] = [.. open];
                if (element.Name.LocalName != "fldChar")
                    continue;
                var type = (string?)element.Attribute(element.Name.Namespace + "fldCharType");
                if (type == "begin")
                    open.Add(element);
                else if (type == "end" && open.Count > 0)
                {
                    ended.Add(open[^1]);
                    open.RemoveAt(open.Count - 1);
                }
            }
        }
        var shown = new Dictionary<XElement, (int Start, int End, int Order)>();
        void Show(XElement element, int start, int end) =>
            shown[element] = shown.TryGetValue(element, out var had) ? (Math.Min(had.Start, start), Math.Max(had.End, end), had.Order) : (start, end, shown.Count);
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var (s, e) = (at, at + ParagraphText.Length(inline));
            at = e;
            if (e == s || found(inline) is not { } element)
                continue;
            if (Holder(element) is not { } p)
                continue;
            if (seen.Add(p))
                Scan(p);
            if (IsField(inline) && element.Name.LocalName is "fldChar" or "fldSimple")
                Show(element, s, e);
            foreach (var over in element.Ancestors().TakeWhile(a => a.Name.LocalName != "p").Where(a => a.Name.LocalName is "hyperlink" or "fldSimple"))
                Show(over, s, e);
            if (around.TryGetValue(element, out var fields))
            {
                foreach (var field in fields)
                    Show(field, s, e);
            }
        }
        return [.. shown.Where(f => f.Key.Name.LocalName != "fldChar" || (string?)f.Key.Attribute(f.Key.Name.Namespace + "fldCharType") != "begin" || ended.Contains(f.Key))
            .OrderBy(f => f.Value.Order).Select(f => (f.Value.Start, f.Value.End, f.Key))];
    }

    /// <summary>
    /// The links and fields of a paragraph that end in it where they begin (see Shown): the stretch of its text each shows and the element
    /// that stands for it (the w:hyperlink, the w:fldSimple, a complex field's beginning).
    /// </summary>
    public static List<(int Start, int End, XElement Element)> Stretches(ParagraphBlock paragraph) => Shown(paragraph, inline => inline.Xml);

    /// <summary>
    /// The stretch of a paragraph's text a link, a field or a note's reference or own mark shows that ends at a place
    /// (<paramref name="ending"/>) or begins at it, the widest; null where none does.
    /// </summary>
    public static (int Start, int End)? FieldAt(ParagraphBlock paragraph, int offset, bool ending)
    {
        var found = Shown(paragraph, inline => inline.Xml).Where(f => (ending ? f.End : f.Start) == offset).ToList();
        if (found.Count > 0)
            return found.MaxBy(f => f.End - f.Start) is var (start, end, _) ? (start, end) : null;
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var (s, e) = (at, at + ParagraphText.Length(inline));
            at = e;
            if (inline is NoteReferenceInline && e > s && (ending ? e : s) == offset)
                return (s, e);
        }
        return null;
    }

    /// <summary>
    /// The notes a stretch's text refers to, by whether they are endnotes and their ids; not those of references deleted as
    /// tracked changes.
    /// </summary>
    public static HashSet<(bool Endnote, string Id)> Referred(Stretch stretch, string text)
    {
        var referred = new HashSet<(bool, string)>();
        var parsed = stretch.Parsed(text);
        foreach (var e in parsed.Descendants().Where(e => e.Name.LocalName is "footnoteReference" or "endnoteReference"))
        {
            if (e.Attribute(e.Name.Namespace + "id") is { } id && !e.Ancestors().Any(a => a.Name.LocalName is "del" or "moveFrom"))
                referred.Add((e.Name.LocalName == "endnoteReference", id.Value));
        }
        // Those of versions kept beside the text, as text (see SectionPlan).
        foreach (var version in parsed.Descendants(MarkupCompatibility.Plan + "version"))
        {
            foreach (System.Text.RegularExpressions.Match m in ParkedNotes().Matches(version.Value))
                referred.Add((m.Groups[1].Value == "end", m.Groups[2].Value));
        }
        return referred;
    }

    [System.Text.RegularExpressions.GeneratedRegex(@"<[^<>]*(foot|end)noteReference\b[^<>]*\bid=[""']([^""']*)[""']")]
    private static partial System.Text.RegularExpressions.Regex ParkedNotes();

    /// <summary>
    /// A note deleted as a tracked change, as a tracked deletion of its reference leaves it (measured in Word 365 by COM,
    /// scratchpad b9/noteedit.vbs): its paragraphs' marks and their runs with its own mark.
    /// </summary>
    public static void NoteDeleted(XElement note, Tracking tracking)
    {
        var w = note.Name.Namespace;
        foreach (var p in note.Descendants(w + "p").ToList())
        {
            Marked(p, "del", tracking);
            foreach (var run in p.Descendants(w + "r").Where(r => r.Ancestors(w + "p").First() == p).ToList())
                Deleted(run, tracking);
        }
    }

    /// <summary>
    /// A selection of a paragraph's text brought out over the links and fields that end in the paragraph where they begin and of which it
    /// holds one end: selected from before one into its text to behind it, from its text out of it to before it; from or to
    /// its very edge it stays in it.
    /// </summary>
    public static (int From, int To) Over(ParagraphBlock paragraph, int from, int to)
    {
        var fields = Shown(paragraph, inline => inline.Xml);
        for (var changed = true; changed;)
        {
            changed = false;
            foreach (var (start, end, _) in fields)
            {
                if (start < from && from < end && to > end)
                    (from, changed) = (start, true);
                if (from < start && start < to && to < end)
                    (to, changed) = (end, true);
            }
        }
        return (from, to);
    }

    /// <summary>The beginnings and ends of the complex fields in a paragraph in their order, each with the place of its text it stands at.</summary>
    public static List<(XElement Mark, bool Begins, int At)> FieldMarks(ParagraphBlock paragraph)
    {
        var marks = new List<(XElement, bool, int)>();
        if (paragraph.Element is not { } read)
            return marks;
        var shown = new Dictionary<XElement, (int Start, int End)>();
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var end = at + ParagraphText.Length(inline);
            if (inline.Xml != null && end > at)
                shown.TryAdd(inline.Xml, (at, end));
            at = end;
        }
        var now = paragraph.TextOffset;
        foreach (var part in paragraph.Parts ?? [read])
        {
            foreach (var e in part.Descendants())
            {
                var has = shown.TryGetValue(e, out var span);
                if (has)
                    now = span.Start;
                if (e.Name.LocalName == "fldChar" && e.Parent is { Name.LocalName: "r" } && e.Ancestors(read.Name).First() == part
                    && (string?)e.Attribute(e.Name.Namespace + "fldCharType") is ("begin" or "end") and var type)
                    marks.Add((e, type == "begin", now));
                if (has)
                    now = span.End;
            }
        }
        return marks;
    }

    /// <summary>
    /// The results saved of fields set to texts (see WordDocument.RefreshFields): of a simple field its runs, of a complex field the
    /// runs between its separator and its end; the first keeps its format and takes the text, the others go. A complex field without a
    /// separator gets one before its end, and a run of the text in the format of its beginning. A field that does not end in its
    /// paragraph, or holds another in its result, stays as it is. Returns the stretch's new text.
    /// </summary>
    public static string Results(Stretch stretch, IReadOnlyList<(Inline Field, string Text)> results) =>
        Results(stretch, [.. results.Where(r => r.Field.Xml != null).Select(r => (r.Field.Xml!, r.Text))]);

    /// <summary>The results saved of fields, each by its element as read (a simple field, a complex field's beginning), set to texts (see above).</summary>
    public static string Results(Stretch stretch, IReadOnlyList<(XElement Field, string Text)> results)
    {
        var touched = new HashSet<XElement>();
        foreach (var (field, text) in results)
        {
            if (stretch.Find(field) is not { } element)
                continue;
            var w = element.Name.Namespace;
            var p = ParagraphOf(element);
            XElement Run(XElement? like) => new(w + "r", like?.Element(w + "rPr") is { } format ? new XElement(format) : null,
                new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
            if (element.Name.LocalName == "fldSimple")
            {
                var runs = element.Elements(w + "r").ToList();
                if (runs.Count == 0)
                    element.Add(Run(null));
                else
                {
                    runs[0].Elements().Where(e => e.Name != w + "rPr").Remove();
                    runs[0].Add(new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
                    foreach (var other in runs.Skip(1))
                        other.Remove();
                }
                touched.Add(p);
                continue;
            }
            if (FieldRuns(element, p) is not { Count: > 0 } all)
                continue;
            // The runs of its result: after its own separator (at depth 1), before its end.
            var (depth, separator, end, result, nested) = (0, (XElement?)null, (XElement?)null, new List<XElement>(), false);
            foreach (var run in all)
            {
                var marks = run.Elements(w + "fldChar").ToList();
                if (marks.Count == 0)
                {
                    if (separator != null && depth == 1)
                        result.Add(run);
                    continue;
                }
                foreach (var mark in marks)
                {
                    switch ((string?)mark.Attribute(w + "fldCharType"))
                    {
                        case "begin":
                            depth++;
                            nested |= separator != null;
                            break;
                        case "separate" when depth == 1:
                            separator = run;
                            break;
                        case "end":
                            if (--depth == 0)
                                end = run;
                            break;
                    }
                }
            }
            if (nested || end == null)
                continue;
            if (separator == null)
            {
                end.AddBeforeSelf(new XElement(w + "r", all[0].Element(w + "rPr") is { } format ? new XElement(format) : null,
                    new XElement(w + "fldChar", new XAttribute(w + "fldCharType", "separate"))));
                end.AddBeforeSelf(Run(all[0]));
            }
            else if (result.Count == 0)
                separator.AddAfterSelf(Run(separator));
            else
            {
                result[0].Elements().Where(e => e.Name != w + "rPr").Remove();
                result[0].Add(new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
                foreach (var other in result.Skip(1))
                    other.Remove();
            }
            touched.Add(p);
        }
        return stretch.Written(Outermost(touched).Select(p => (p, (IEnumerable<XElement>)[p])));
    }

    /// <summary>
    /// Fields over several paragraphs taken away, their results left as text: the runs from a beginning through its instruction to
    /// its separator and of its end, as tracked changes deleted. Returns the stretch's new text.
    /// </summary>
    public static string Unfield(Stretch stretch, List<(XElement Begin, XElement End)> fields, Tracking? tracking)
    {
        var touched = new HashSet<XElement>();
        foreach (var (readBegin, readEnd) in fields)
        {
            if (stretch.Find(readBegin) is not { } begin || stretch.Find(readEnd) is not { } end)
                throw new NotSupportedException("The field is not where it was read.");
            var w = begin.Name.Namespace;
            // Its separator, where it has one (fields in its instruction have theirs), else its end.
            var depth = 0;
            var last = end;
            foreach (var mark in stretch.Xml.Descendants(w + "fldChar").SkipWhile(c => c != begin))
            {
                var type = (string?)mark.Attribute(w + "fldCharType");
                if (type == "begin")
                    depth++;
                else if (type == "end")
                    depth--;
                else if (type == "separate" && depth == 1)
                {
                    last = mark;
                    break;
                }
                if (mark == end)
                    break;
            }
            SplitBefore(begin);
            if (last.ElementsAfterSelf().FirstOrDefault() is { } rest)
                SplitBefore(rest);
            var runs = begin.Parent!.Ancestors(w + "p").First().Document!.Descendants(w + "r").SkipWhile(r => r != begin.Parent).ToList();
            runs = [.. runs.Take(runs.IndexOf(last.Parent!) + 1)];
            if (last != end)
                runs.Add(SplitOut(end, end.Parent!));
            foreach (var run in runs)
            {
                touched.Add(ParagraphOf(run));
                if (tracking != null)
                    Deleted(run, tracking);
                else
                    run.Remove();
            }
        }
        return stretch.Written(Outermost(touched).Select(p => (p, (IEnumerable<XElement>)[p])));
    }

    /// <summary>Whether an element stands in what a link or a field of <see cref="Shown"/> stands for: in the link or the simple field, between a complex field's beginning and end.</summary>
    static bool Within(XElement element, XElement field, List<XElement> parts) =>
        field.Name.LocalName != "fldChar" ? element.Ancestors().Contains(field)
        : FieldRuns(field, PartOf(field, parts)) is { Count: > 0 } runs && XNode.CompareDocumentOrder(field, element) < 0 && XNode.CompareDocumentOrder(element, runs[^1]) < 0;

    /// <summary>
    /// What a field that shows as a character stands in, to take it away: a simple field, a page number, or the runs of a
    /// complex field, its beginning and end each beginning and ending theirs; null for one that does not end in the
    /// paragraph it begins in or is no field.
    /// </summary>
    static List<XElement>? FieldParts(Stretch stretch, Inline inline, List<XElement> parts)
    {
        if (!IsField(inline) || inline.Xml == null || stretch.Find(inline.Xml) is not { } element || !In(element, parts))
            return null;
        var w = element.Name.Namespace;
        if (element.Name.LocalName is "fldSimple")
            return [element];
        if (element.Name.LocalName != "fldChar")
            return element.Parent is { Name.LocalName: "r" } run ? [SplitOut(element, run)] : null;
        if (FieldRuns(element, PartOf(element, parts)) is not { Count: > 0 } runs)
            return null;
        SplitBefore(element);
        runs[0] = element.Parent!;
        if (runs[^1].Elements(w + "fldChar").LastOrDefault()?.ElementsAfterSelf().FirstOrDefault() is { } rest)
            SplitBefore(rest);
        return runs;
    }

    /// <summary>A child of a run in a run of its own, the run's other content in others around it.</summary>
    static XElement SplitOut(XElement child, XElement run)
    {
        SplitBefore(child);
        if (child.ElementsAfterSelf().FirstOrDefault() is { } rest)
            SplitBefore(rest);
        return child.Parent!;
    }

    /// <summary>The paragraph (w:p) an element stands in, nearest.</summary>
    static XElement ParagraphOf(XElement element) =>
        element.AncestorsAndSelf().FirstOrDefault(a => a.Name.LocalName == "p" && a.Name.Namespace == element.Document?.Root?.Name.Namespace)
        ?? throw new NotSupportedException("The text stands in no paragraph.");

    /// <summary>Checks that a place of a paragraph's text does not fall between the halves of a character (a surrogate pair).</summary>
    static void Between(ParagraphBlock paragraph, int offset)
    {
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var length = ParagraphText.Length(inline);
            if (inline is TextInline text && offset > at && offset < at + length && char.IsHighSurrogate(text.Text[offset - at - 1]) && char.IsLowSurrogate(text.Text[offset - at]))
                throw new ArgumentOutOfRangeException(nameof(offset), "The place is within a character (between the halves of a surrogate pair).");
            at += length;
        }
    }

    /// <summary>
    /// The elements a paragraph was read from, in the stretch afresh and in their order: its own, or the paragraphs the
    /// reader joined into it (see ParagraphBlock.Parts), which follow one another in one body, cell or text box.
    /// </summary>
    internal static List<XElement> Parts(Stretch stretch, ParagraphBlock paragraph) =>
        [.. (paragraph.Parts ?? [paragraph.Element]).Select(e => stretch.Find(e) ?? throw new NotSupportedException("The paragraph is not where it was read."))];

    /// <summary>Whether an element stands in a paragraph's parts (in their content, or in a text box there).</summary>
    static bool In(XElement element, List<XElement> parts) => element.Ancestors().Any(parts.Contains);

    /// <summary>The part of a paragraph an element stands in.</summary>
    static XElement PartOf(XElement element, List<XElement> parts) => element.Ancestors().First(parts.Contains);

    /// <summary>
    /// What stands in a run for an element of a paragraph's content: the alternate content it is a choice or the fallback
    /// of (mc:AlternateContent, which holds nothing else), else the element itself (found with docx/external/libreoffice/
    /// extras-ooxmlexport/dml-groupshape-relsize: a comment's range ending after a group put its end between the group's
    /// choice and its fallback, and Word took the document for damaged).
    /// </summary>
    static XElement RunChild(XElement element)
    {
        while (element.Parent is { } branch && branch.Name.Namespace == MarkupCompatibility.Mc && branch.Parent is { } alternate
            && alternate.Name == MarkupCompatibility.Mc + "AlternateContent")
            element = alternate;
        return element;
    }

    /// <summary>Whether a paragraph's mark is deleted or moved away (a tracked change).</summary>
    static bool MarkDeleted(XElement p) =>
        p.Element(p.Name.Namespace + "pPr")?.Element(p.Name.Namespace + "rPr") is { } mark && (mark.Element(p.Name.Namespace + "del") ?? mark.Element(p.Name.Namespace + "moveFrom")) != null;

    /// <summary>Whether a paragraph's mark is hidden of its own (w:vanish on it) and not deleted: it runs into the next paragraph.</summary>
    static bool MarkHidden(XElement p) =>
        !MarkDeleted(p) && p.Element(p.Name.Namespace + "pPr")?.Element(p.Name.Namespace + "rPr")?.Element(p.Name.Namespace + "vanish") is { } vanish
        && vanish.Attribute(p.Name.Namespace + "val")?.Value is null or "1" or "true" or "on";

    /// <summary>
    /// The text of a paragraph from <paramref name="offset"/>, so many characters, replaced by <paramref name="text"/>
    /// (its tabs and breaks, "\t", "\v", "\f" and "\u000E", as w:tab and w:br, see SetContent): the new text goes into the text it
    /// continues (the text before it, else after it, as typing takes the format before it), else into a run of its own
    /// where the place is, with the format of the run before it; within text the document computes (a date, a field's
    /// result) it goes nowhere. Returns the stretch's new text.
    /// </summary>
    public static string Replace(Stretch stretch, ParagraphBlock paragraph, int offset, int length, string text, Tracking? tracking = null, bool onward = false)
    {
        if (offset < paragraph.TextOffset || length < 0 || offset + length > ParagraphText.End(paragraph))
            throw new ArgumentOutOfRangeException(nameof(offset), "The range is not in the paragraph's text.");
        if (text.Any(c => char.IsControl(c) && c is not ('\t' or '\v' or '\f' or '\u000E')))
            throw new ArgumentException("The text holds control characters other than tabs and breaks; paragraphs are not text.", nameof(text));
        Between(paragraph, offset);
        Between(paragraph, offset + length);
        // Typing into what a content control shows as its placeholder replaces it, deleting there leaves it (see Placeholder).
        if (Placeholder(paragraph, offset, length, onward) is var (control, _, last))
        {
            if (offset + length > last)
                throw new NotSupportedException("The range reaches out of a content control's placeholder.");
            return text.Length == 0 ? stretch.Written([]) : ReplacePlaceholder(stretch, control, text, tracking);
        }
        var held = Held(paragraph, offset, length, onward).Select(c => stretch.Find(c) ?? throw new NotSupportedException("The content control is not where it was read.")).ToList();
        if (tracking != null)
            return ReplaceTracked(stretch, paragraph, offset, length, text, tracking, held);
        var parts = Parts(stretch, paragraph);
        var end = offset + length;
        var changed = new Dictionary<XElement, string>();
        var removed = new List<XElement>();
        (XElement T, int Index)? target = null;
        XElement? before = null, after = null;
        (XElement Node, bool After, XElement? Format)? beside = null;
        // Links and fields the range holds whole go with their text (see Gone), but one typed over alone, which keeps the new text as its
        // result: Word's selection then stands in it (see WordDocument.OverFields). New text at the beginning of one goes before it, in the format of its beginning (a link's has none).
        var whole = length > 0 ? Shown(paragraph, inline => stretch.Find(inline.Xml)).Where(f => f.Start >= offset && f.End <= end && (text.Length == 0 || f.End - f.Start < length)).ToList() : [];
        var gone = whole.Select(f => f.Element).ToList();
        if (text.Length > 0 && whole.Where(f => f.Start == offset).OrderByDescending(f => f.End).Select(f => f.Element).FirstOrDefault() is { } opening)
        {
            var w = opening.Name.Namespace;
            if (opening.Name.LocalName == "fldChar")
                SplitBefore(opening);
            beside = opening.Name.LocalName == "fldChar" ? (opening.Parent!, false, opening.Parent!.Element(w + "rPr"))
                : (opening, false, opening.Name.LocalName == "hyperlink" ? null : opening.Descendants(w + "r").FirstOrDefault()?.Element(w + "rPr"));
        }
        var seen = new HashSet<XElement>();
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var (s, e) = (at, at + ParagraphText.Length(inline));
            at = e;
            if (e == s)
                continue;
            // A placeholder the range reaches into from outside stays (see Placeholder), new text going before it.
            if (inline.Placeholder is { } shown)
            {
                if (s >= offset && after == null)
                    after = stretch.Find(shown);
                continue;
            }
            var t = TextOf(stretch, inline, parts);
            // Text shown a second time (a placeholder showing another's) is not where it stands.
            if (t != null && !seen.Add(t))
            {
                if (Math.Max(s, offset) < Math.Min(e, end) || text.Length > 0 && target == null && s <= offset && offset <= e)
                    throw new NotSupportedException("The range reaches into text shown twice (a placeholder showing another's).");
                continue;
            }
            // What was not read from the paragraph (a placeholder shown from elsewhere) stays as it is, and new text does
            // not continue it.
            if (t == null && Foreign(stretch, inline, parts))
            {
                if (Math.Max(s, offset) < Math.Min(e, end) || text.Length > 0 && s < offset && offset <= e)
                    throw new NotSupportedException("The range reaches into content shown from elsewhere (a placeholder).");
                // New text before it would belong to where it comes from.
                if (text.Length > 0 && s == offset && target == null)
                    throw new NotSupportedException("The place is before content shown from elsewhere (a placeholder).");
                continue;
            }
            if (t != null)
            {
                var current = changed.GetValueOrDefault(t, ((TextInline)inline).Text);
                if (Math.Max(s, offset) < Math.Min(e, end))
                    current = current[..(Math.Max(offset, s) - s)] + current[(Math.Min(end, e) - s)..];
                changed[t] = current;
                // The new text continues the text before the place, else the text after it, but for the edge of a link or of a
                // field's result: it goes beside that (see Outside).
                if (length == 0 && text.Length > 0 && target == null && beside == null && (s == offset || e == offset))
                    beside = Outside(t, atEnd: e == offset);
                // (Over a selection it takes the format of the first character selected, as Word's (measured in Word 365 by COM,
                // scratchpad b9/notefmt: of "plain ", "bold" and " italic", the word selected and typed over leaves X bold).)
                if (target == null && beside == null && s <= offset && (length > 0 ? offset < e : offset <= e))
                    target = (t, offset - s);
                if (e <= offset)
                    before = t;
                else if (after == null && s >= end)
                    after = t;
            }
            else if (text.Length > 0 && s < offset && offset < e)
                throw new NotSupportedException($"The place is within text the document computes ({inline.GetType().Name}).");
            else if (Math.Max(s, offset) < Math.Min(e, end))
            {
                List<XElement> gones;
                if (FieldParts(stretch, inline, parts) is { } field)
                    gones = field;
                else if (!Removable(inline) || stretch.Find(inline.Xml) is not { } element || !In(element, parts))
                    throw new NotSupportedException($"The range holds what cannot be taken away so ({inline.GetType().Name}).");
                else
                    gones = [RunChild(element)];
                removed.AddRange(gones);
                if (text.Length > 0 && target == null && beside == null)
                {
                    var holder = gones[0].Parent is { Name.LocalName: "r" } run ? SplitOut(gones[0], run) : gones[0];
                    var w = ParagraphOf(holder).Name.Namespace;
                    beside = (holder, false, (holder.Name.LocalName == "r" ? holder : holder.Descendants(w + "r").FirstOrDefault())?.Element(w + "rPr"));
                }
            }
            else if (s == offset && after == null)
            {
                after = stretch.Find(inline.Xml);
                if (inline is NoteReferenceInline && length == 0 && text.Length > 0 && target == null && beside == null && after is { Parent.Name.LocalName: "r" })
                    beside = BesideNote(SplitOut(after, after.Parent!), false);
            }
            else if (e == offset && length == 0 && text.Length > 0)
                beside = inline is NoteReferenceInline && stretch.Find(inline.Xml) is { Parent.Name.LocalName: "r" } note ? BesideNote(SplitOut(note, note.Parent!), true) : Behind(stretch, inline, parts);
        }
        foreach (var (t, value) in changed.ToList())
        {
            if (target is { } into && into.T == t)
                changed[t] = value[..into.Index] + text + value[into.Index..];
        }
        var paragraphs = new HashSet<XElement>();
        // (Beside what goes too: it stands there yet.)
        if (target == null && text.Length > 0 && beside is { } place)
            paragraphs.Add(Put(place, NewRun(place.Node, place.Format, text), null));
        foreach (var (t, value) in changed)
        {
            if (value == ReadText(t))
                continue;
            paragraphs.Add(ParagraphOf(t));
            // Text that goes whole takes its run along (see below), as Word's.
            if (value.Length == 0)
                removed.Add(t);
            else if (target?.T == t)
                SetContent(t, value);
            else
                SetText(t, value);
        }
        foreach (var element in removed)
        {
            // (What stood in a run that went above is gone with it.)
            if (element.Document == null)
                continue;
            paragraphs.Add(ParagraphOf(element));
            var run = element.Parent;
            element.Remove();
            // A run left with nothing but its properties goes too, then a link or an insertion with nothing in it.
            if (run is { Name.LocalName: "r" } && !run.Elements().Any(c => c.Name.LocalName != "rPr"))
            {
                var around = run.Parent;
                run.Remove();
                run = around;
            }
            if (run is { Name.LocalName: "hyperlink" or "ins" } && !run.Elements().Any())
                run.Remove();
        }
        foreach (var element in gone)
        {
            // Those that stood in what went above are gone with it.
            if (element.Document != null)
            {
                paragraphs.Add(ParagraphOf(element));
                Gone(element, parts);
            }
        }
        if (target == null && text.Length > 0 && beside == null)
            paragraphs.Add(NewRun(parts, before, after, text));
        foreach (var sdt in held)
        {
            paragraphs.Add(ParagraphOf(sdt));
            Gone(sdt, parts);
        }
        return stretch.Written(Outermost(paragraphs).Select(p => (p, (IEnumerable<XElement>)[p])));
    }

    /// <summary>
    /// The content control showing its placeholder (see Inline.Placeholder) a range of a paragraph's text goes into,
    /// with where its text begins and ends: typing anywhere in it replaces its content, Backspace and Delete there leave
    /// it as it is, a selection reaching into it from outside takes the text outside it alone (measured in Word 365 by
    /// COM, scratchpad b7/edge.vbs: of "City: " and a plain text control showing Word's default placeholder, X typed at
    /// its third character, at its start or its end, or over its characters from the third on, leaves "City: X", the X
    /// in the control; a character of it deleted, or a selection in it, leaves it as it was; X typed over the space before
    /// it and its first three characters leaves "City:X" and the placeholder). A range goes into it where it begins in it
    /// (from its start on, not from there past its end: see Held), an insertion where it stands after its first character up to
    /// its end, or at its start where no text before it goes on there (see Continued). Null where the range goes into none.
    /// </summary>
    internal static (XElement Control, int Start, int End)? Placeholder(ParagraphBlock paragraph, int offset, int length, bool onward = false)
    {
        foreach (var (control, s, e) in Placeholders(paragraph))
        {
            if (length > 0 ? s <= offset && offset < e && !(offset == s && (onward || offset + length > e)) : s < offset && offset <= e || offset == s && !Continued(paragraph, s))
                return (control, s, e);
        }
        return null;
    }

    /// <summary>
    /// The content controls showing placeholders that a range of a paragraph's text holds whole, which go with it: from before their
    /// beginning to their end or past it, from their beginning past their end; from their beginning to their end too where the selection
    /// goes on in other paragraphs (<paramref name="onward"/>). Measured in Word 365 by COM, scratchpad b9/ph: of "Aa ", a control and " bb cc", X typed
    /// over "a ", the control and " b" leaves "AXb cc" and no control, a selection from a control alone in its paragraph into
    /// the next likewise; with changes tracked the control stays emptied between the marks of its deletion (see ControlDeleted).
    /// Our places have one where Word has two, before a control and in it, at each of its edges: taken as before and behind it here. Not locked
    /// ones, nor a control around the paragraph.
    /// </summary>
    internal static List<XElement> Held(ParagraphBlock paragraph, int offset, int length, bool onward)
    {
        if (length == 0 || paragraph.Placeholder != null)
            return [];
        var end = offset + length;
        return [.. Placeholders(paragraph).Where(p => p.Start >= offset && (p.End < end || p.End == end && (onward || p.Start > offset))
            && p.Control.Element(p.Control.Name.Namespace + "sdtPr")?.Element(p.Control.Name.Namespace + "lock") == null).Select(p => p.Control)];
    }

    /// <summary>A content control showing its placeholder taken away as a tracked change, as Word leaves it (see Held): empty, between the marks of its deletion.</summary>
    static void ControlDeleted(XElement sdt, Tracking tracking)
    {
        var w = sdt.Name.Namespace;
        XElement End(XElement start) => new(w + "customXmlDelRangeEnd", new XAttribute(w + "id", start.Attribute(w + "id")!.Value));
        var (first, second) = (tracking.Mark(w, "customXmlDelRangeStart"), tracking.Mark(w, "customXmlDelRangeStart"));
        sdt.Element(w + "sdtPr")?.Element(w + "showingPlcHdr")?.Remove();
        sdt.AddBeforeSelf(first);
        sdt.AddAfterSelf(End(second));
        sdt.Element(w + "sdtContent")?.ReplaceNodes(End(first), second);
    }

    /// <summary>
    /// The stretches of a paragraph's text that content controls show as their placeholders (see Inline.Placeholder),
    /// each with its control: the whole text of a paragraph a block control holds.
    /// </summary>
    static List<(XElement Control, int Start, int End)> Placeholders(ParagraphBlock paragraph)
    {
        if (paragraph.Placeholder is { } block)
            return [(block, paragraph.TextOffset, ParagraphText.End(paragraph))];
        var shown = new List<(XElement Control, int Start, int End)>();
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var (s, e) = (at, at + ParagraphText.Length(inline));
            at = e;
            if (e == s || inline.Placeholder is not { } control)
                continue;
            if (shown.Count > 0 && shown[^1].Control == control && shown[^1].End == s)
                shown[^1] = (control, shown[^1].Start, e);
            else
                shown.Add((control, s, e));
        }
        return shown;
    }

    /// <summary>Whether text typed at a place of a paragraph goes on with text before it there (of a run of the paragraph's own: see Replace).</summary>
    static bool Continued(ParagraphBlock paragraph, int offset)
    {
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            at += ParagraphText.Length(inline);
            if (at == offset && ParagraphText.Length(inline) > 0)
                return inline is TextInline { Xml.Name.LocalName: "t", Placeholder: null };
            if (at > offset)
                break;
        }
        return false;
    }

    /// <summary>The stretch of the first placeholder a range of a paragraph's text reaches into (see Placeholders), or null.</summary>
    internal static (int Start, int End)? Reached(ParagraphBlock paragraph, int offset, int length) =>
        Placeholders(paragraph).FirstOrDefault(p => Math.Max(p.Start, offset) < Math.Min(p.End, offset + length)) is { Control: not null } reached
            ? (reached.Start, reached.End) : null;

    /// <summary>The text of the placeholders a range of a paragraph's text reaches into from outside, which replacing the range leaves (see Replace), not those it holds whole (see Held).</summary>
    internal static string Kept(ParagraphBlock paragraph, int offset, int length, bool onward = false)
    {
        var text = ParagraphText.Of(paragraph);
        var kept = new System.Text.StringBuilder();
        var held = Held(paragraph, offset, length, onward);
        foreach (var (control, s, e) in Placeholders(paragraph))
        {
            if (Math.Max(s, offset) < Math.Min(e, offset + length) && !held.Contains(control))
                kept.Append(text, Math.Max(s, offset) - paragraph.TextOffset, Math.Min(e, offset + length) - Math.Max(s, offset));
        }
        return kept.ToString();
    }

    /// <summary>
    /// A content control's placeholder replaced by text typed into it (see Placeholder), as Word replaces it (measured in
    /// Word 365 by COM, scratchpad b6/sphprobe.vbs, b7/edge.vbs, b7/track.vbs): the text in a run of its own in place of
    /// the control's content (a block control's in its first paragraph, the others gone), in the format the control gives
    /// what is put into it (w:sdtPr/w:rPr, of DefaultTextStyle), else in none; the control no longer shows its placeholder
    /// (w:showingPlcHdr gone), a temporary one (w:temporary) goes, the text standing in its place; as a tracked change the
    /// run stands in a w:ins, the placeholder not marked deleted. Marks of ranges in it stay. Returns the stretch's new text.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// The control takes no text typed (a drop-down list, a picture, a check box, a building block's gallery, a group),
    /// its content is locked, or it is bound to data (which the text would go into too); nothing changes.
    /// </exception>
    static string ReplacePlaceholder(Stretch stretch, XElement control, string text, Tracking? tracking)
    {
        var sdt = stretch.Find(control) ?? throw new NotSupportedException("The content control is not where it was read.");
        var w = sdt.Name.Namespace;
        var properties = sdt.Element(w + "sdtPr");
        var content = sdt.Element(w + "sdtContent") ?? throw new NotSupportedException("The content control has no content.");
        if (properties?.Elements().Any(e => e.Name.LocalName is "dropDownList" or "picture" or "checkbox" or "docPartObj" or "docPartList" or "citation"
                or "bibliography" or "equation" or "group") == true)
            throw new NotSupportedException("The content control takes no text typed into it.");
        if (properties?.Element(w + "lock")?.Attribute(w + "val")?.Value is "contentLocked" or "sdtContentLocked")
            throw new NotSupportedException("The content control's content is locked.");
        if (properties?.Element(w + "dataBinding") != null)
            throw new NotSupportedException("The content control's text is bound to data (w:dataBinding).");
        var t = new XElement(w + "t");
        XElement put = new(w + "r", properties?.Element(w + "rPr") is { } format ? new XElement(format) : null, t);
        SetContent(t, text);
        if (tracking != null)
        {
            var ins = tracking.Mark(w, "ins");
            ins.Add(put);
            put = ins;
        }
        var temporary = properties?.Element(w + "temporary") is { } once && once.Attribute(w + "val")?.Value is null or "1" or "true" or "on";
        properties?.Element(w + "showingPlcHdr")?.Remove();
        if (content.Elements().Any(e => e.Name.LocalName is "p" or "tbl"))
        {
            var first = content.Elements(w + "p").FirstOrDefault();
            if (content.Elements().Where(e => e != first).Any(e => e.DescendantsAndSelf(w + "sectPr").Any()))
                throw new NotSupportedException("The content control's placeholder ends a section.");
            var paragraph = new XElement(w + "p", first?.Attributes(), first?.Element(w + "pPr") is { } pPr ? new XElement(pPr) : null,
                first?.Elements().Where(IsMark).Select(e => new XElement(e)), put);
            List<XElement> blocks = [.. content.Elements().Where(IsMark).Select(e => new XElement(e)), paragraph];
            // (In place, where the namespaces they are written with are declared.)
            if (temporary)
            {
                sdt.ReplaceWith(blocks);
                return stretch.Written([(sdt, blocks)]);
            }
            content.ReplaceNodes(blocks);
            return stretch.Written([(sdt, [sdt])]);
        }
        var holder = ParagraphOf(sdt);
        List<XElement> inlines = [.. content.Elements().Where(IsMark).Select(e => new XElement(e)), put];
        if (temporary)
            sdt.ReplaceWith(inlines);
        else
            content.ReplaceNodes(inlines);
        return stretch.Written([(holder, [holder])]);
    }

    /// <summary>
    /// Markup put into a paragraph at a place (see WordDocument.InsertMarkup): elements that stand among runs, put between
    /// the runs around the place (the run of the text the place is in split there), out of a hyperlink, content control or
    /// revision whose content the place begins or ends; at the paragraph's end after its last content, into an empty one
    /// after its properties. As a tracked change the runs put in stand in a w:ins. Returns the stretch's new text.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// The place is within what the document computes or keeps (a field's result, an object) or before what it shows from
    /// elsewhere (a placeholder), or markup other than runs is to be tracked; nothing changes.
    /// </exception>
    public static string InsertMarkup(Stretch stretch, ParagraphBlock paragraph, int offset, IReadOnlyList<XElement> markup, Tracking? tracking = null)
    {
        var part = Place(stretch, paragraph, offset, markup, tracking);
        return stretch.Written([(part, [part])]);
    }

    /// <summary>
    /// The drawing at a place of a paragraph's text given another wp:inline or wp:anchor in place of its own (see WordDocument.Format with
    /// DrawingFormatting), its w:drawing and its run as they were. Returns the stretch's new text.
    /// </summary>
    /// <exception cref="NotSupportedException">No drawing stands at the place, or it is not where it was read; nothing changes.</exception>
    public static string Redraw(Stretch stretch, ParagraphBlock paragraph, int offset, XElement drawn)
    {
        var parts = Parts(stretch, paragraph);
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var length = ParagraphText.Length(inline);
            if (at == offset && length > 0)
            {
                if (inline is not (DrawingInline or AnchorInline) || stretch.Find(inline.Xml) is not { } drawing || !In(drawing, parts)
                    || drawing.Elements().FirstOrDefault(e => e.Name.LocalName is "inline" or "anchor") is not { } own)
                    break;
                var made = new XElement(drawn);
                // A 3D model stands beside its picture (see MarkupCompatibility.AnnotateModels): it is placed like it.
                var model = made.Descendants(MarkupCompatibility.Annotation + "model3d").Elements().FirstOrDefault();
                made.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == MarkupCompatibility.Annotation).Remove();
                made.Descendants().Where(e => e.Name.Namespace == MarkupCompatibility.Annotation).ToList().ForEach(e => e.Remove());
                if (model != null && drawing.Parent is { Name.LocalName: "Fallback", Parent: { } both } && both.Elements(MarkupCompatibility.Mc + "Choice").Descendants(model.Name).FirstOrDefault() is { } stands
                    && stands.Ancestors().FirstOrDefault(e => e.Name.LocalName is "inline" or "anchor") is { } beside)
                {
                    stands.ReplaceWith(new XElement(model));
                    var placed = new XElement(made);
                    foreach (var name in (string[])["cNvGraphicFramePr", "graphic"])
                    {
                        if (placed.Elements().FirstOrDefault(e => e.Name.LocalName == name) is { } its && beside.Elements().FirstOrDefault(e => e.Name.LocalName == name) is { } kept)
                            its.ReplaceWith(new XElement(kept));
                    }
                    beside.ReplaceWith(placed);
                }
                own.ReplaceWith(made);
                var part = PartOf(drawing, parts);
                return stretch.Written([(part, [part])]);
            }
            at += length;
        }
        throw new NotSupportedException("No drawing stands at that place as it was read.");
    }

    /// <summary>
    /// The drawing at a place of a paragraph's text moved to another place of the stretch's text (see WordDocument.MoveDrawing): in a
    /// run of its own there with its run's formatting, put in as InsertMarkup puts markup; out of its run here, which goes where it
    /// held nothing else. Returns the stretch's new text.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// No drawing stands at the place as it was read, or the other place is within what the document computes or keeps; nothing changes.
    /// </exception>
    public static string MoveDrawing(Stretch stretch, ParagraphBlock paragraph, int offset, ParagraphBlock to, int at)
    {
        var parts = Parts(stretch, paragraph);
        XElement? drawing = null;
        var start = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var length = ParagraphText.Length(inline);
            if (start == offset && length > 0)
            {
                if (inline is DrawingInline or AnchorInline && stretch.Find(inline.Xml) is { } found && In(found, parts)
                    && RunChild(found) is { Parent.Name.LocalName: "r" } child)
                    drawing = child;
                break;
            }
            start += length;
        }
        if (drawing == null)
            throw new NotSupportedException("No drawing stands at that place as it was read.");
        var run = drawing.Parent!;
        var w = run.Name.Namespace;
        var source = PartOf(drawing, parts);
        // The run with the namespaces it declares (markup put in declares there those the part's root does not).
        var moved = new XElement(w + "r", run.Attributes().Where(a => a.IsNamespaceDeclaration).Select(a => new XAttribute(a)),
            run.Element(w + "rPr") is { } format ? new XElement(format) : null, new XElement(drawing));
        var target = Place(stretch, to, at, [moved], null);
        // Out of its run, which putting the other in may have split (the drawing in one of its parts).
        var holder = drawing.Parent!;
        if (holder.Elements().All(e => e == drawing || e.Name.LocalName is "rPr" or "lastRenderedPageBreak"))
            holder.Remove();
        else
            drawing.Remove();
        return stretch.Written(Outermost([target, source]).Select(p => (p, (IEnumerable<XElement>)[p])));
    }

    /// <summary>
    /// Marks put into the text at two places in reading order (a comment's range, see WordDocument.AddComment):
    /// <paramref name="last"/> at the second, then <paramref name="first"/> at the first, as InsertMarkup puts markup in;
    /// the places may stand in two paragraphs of the stretch. Returns the stretch's new text.
    /// </summary>
    public static string InsertMarks(Stretch stretch, ParagraphBlock from, int start, IReadOnlyList<XElement> first, ParagraphBlock to, int end,
        IReadOnlyList<XElement> last)
    {
        // The beginning after the end: a text the end was put into reads as its part before the end (see TextOf).
        HashSet<XElement> written = [Place(stretch, to, end, last, null), Place(stretch, from, start, first, null, cut: true)];
        // A range reaching into a content control that holds its text alone (plain text, a combo box, a drop-down list, a
        // date) takes it in whole, as Word puts it (measured in Word 365 by COM: a comment on characters of a control of
        // each of those kinds begins before it and ends after it, one in rich text stays within; an end with its reference
        // in a plain-text control Word takes for damage, found with docx/external/powertools/DA266-RunLevelRepeat-NoData).
        Out(first, before: true);
        Out(last, before: false);
        return stretch.Written(Outermost(written).Select(p => (p, (IEnumerable<XElement>)[p])));

        static void Out(IReadOnlyList<XElement> marks, bool before)
        {
            if (marks.Count == 0 || marks[0].Ancestors().TakeWhile(a => a.Name.LocalName != "p").LastOrDefault(TextAlone) is not { } control)
                return;
            foreach (var mark in marks)
                mark.Remove();
            if (before)
                control.AddBeforeSelf(marks);
            else
                control.AddAfterSelf(marks);
        }
    }

    /// <summary>
    /// Whether an element is a content control that holds its text alone: plain text, a combo box, a drop-down list, a date
    /// (which Word keeps comments out of, see InsertMarks, and a second paragraph, see InsertBlocks and Split).
    /// </summary>
    static bool TextAlone(XElement e) =>
        e.Name.LocalName == "sdt" && e.Element(e.Name.Namespace + "sdtPr") is { } properties
        && properties.Elements().Any(p => p.Name.Namespace == e.Name.Namespace && p.Name.LocalName is "text" or "comboBox" or "dropDownList" or "date");

    /// <summary>
    /// An answer's marks put beside those of the comment before it in its thread (see WordDocument.Reply), as Word writes a
    /// thread: its range's beginning after that comment's beginning, its end and reference after that comment's reference
    /// (or its end). Returns the stretch's new text.
    /// </summary>
    /// <exception cref="NotSupportedException">The comment's marks are not in the stretch; nothing changes.</exception>
    public static string InsertBeside(Stretch stretch, string comment, IReadOnlyList<XElement> first, IReadOnlyList<XElement> last)
    {
        var body = stretch.Xml.Root!.Elements().First();
        XElement? Mark(string name) =>
            body.Descendants().FirstOrDefault(e => e.Name.LocalName == name && e.Attributes().Any(a => a.Name.LocalName == "id" && a.Value == comment));
        var begin = Mark("commentRangeStart") ?? throw new NotSupportedException("The comment's range does not begin in the stretch.");
        var after = Mark("commentReference") is { } reference ? reference.Parent is { Name.LocalName: "r" } run ? run : reference
            : Mark("commentRangeEnd") ?? throw new NotSupportedException("The comment's range does not end in the stretch.");
        begin.AddAfterSelf(first);
        after.AddAfterSelf(last);
        // The children of the stretch that hold the marks written anew, or the marks with those beside them where they
        // stand between paragraphs.
        var written = new List<(XElement Element, IEnumerable<XElement> Written)>();
        foreach (var (mark, added) in new[] { (begin, first), (after, last) })
        {
            if (mark.Parent == body)
                written.Add((mark, [mark, .. added]));
            else if (mark.AncestorsAndSelf().First(a => a.Parent == body) is var top && written.All(w => w.Element != top))
                written.Add((top, [top]));
        }
        return stretch.Written(written);
    }

    /// <summary>
    /// The marks of comments taken out of the stretch (see WordDocument.DeleteComment): their ranges' beginnings and ends
    /// and their references, a reference's run with it where it holds nothing else. Returns the stretch's new text.
    /// </summary>
    public static string RemoveMarks(Stretch stretch, IReadOnlySet<string> comments)
    {
        var root = stretch.Xml.Root!.Elements().First();
        var marks = root.Descendants().Where(e => e.Name.LocalName is "commentRangeStart" or "commentRangeEnd" or "commentReference"
            && e.Attributes().FirstOrDefault(a => a.Name.LocalName == "id") is { } id && comments.Contains(id.Value)).ToList();
        var tops = new HashSet<XElement>();
        foreach (var mark in marks)
        {
            var top = mark.AncestorsAndSelf().First(e => e.Parent == root);
            var gone = mark.Name.LocalName == "commentReference" && mark.Parent is { Name.LocalName: "r" } run
                && run.Elements().All(e => e == mark || e.Name.LocalName == "rPr") ? run : mark;
            if (gone == top)
                tops.Add(top.Parent!);
            else
                tops.Add(top);
            gone.Remove();
        }
        // A child of the stretch that was itself a mark goes: the stretch's own text without it.
        return tops.Contains(root) ? Written(root) : stretch.Written(tops.Select(t => (t, (IEnumerable<XElement>)[t])));

        string Written(XElement all) => string.Concat(all.Nodes().Select(n => n is XElement e ? PartText.Xml(e) : n.ToString()));
    }

    /// <summary>Markup put into a paragraph at a place (see InsertMarkup); returns the part of the paragraph it went into.</summary>
    static XElement Place(Stretch stretch, ParagraphBlock paragraph, int offset, IReadOnlyList<XElement> markup, Tracking? tracking, bool cut = false)
    {
        if (offset < paragraph.TextOffset || offset > ParagraphText.End(paragraph))
            throw new ArgumentOutOfRangeException(nameof(offset), "The place is not in the paragraph's text.");
        Between(paragraph, offset);
        var parts = Parts(stretch, paragraph);
        var w = parts[0].Name.Namespace;
        List<XElement> items = [.. markup];
        if (tracking != null)
        {
            if (items.Any(e => e.Name != w + "r"))
                throw new NotSupportedException("Markup other than runs is not put in as a tracked change.");
            var ins = tracking.Mark(w, "ins");
            ins.Add(items);
            items = [ins];
        }
        XElement? before = null, after = null;
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var (s, e) = (at, at + ParagraphText.Length(inline));
            at = e;
            if (e == s)
                continue;
            if (e <= offset)
            {
                before = Holder(stretch, inline, parts, last: true) ?? before;
                continue;
            }
            if (s < offset)
            {
                // Within its text: its run split at the place.
                if (TextOf(stretch, inline, parts, cut) is not { } t)
                    throw new NotSupportedException($"The place is within what the document computes or keeps ({inline.GetType().Name}).");
                var rest = Cut(t, offset - s);
                SplitBefore(rest);
                after = rest.Parent!;
            }
            else
                after = Holder(stretch, inline, parts, last: false, cut)
                    ?? throw new NotSupportedException($"The place is before content shown from elsewhere ({inline.GetType().Name}).");
            break;
        }
        XElement part;
        if (after != null)
        {
            var node = Outermost(after, parts, last: false);
            node.AddBeforeSelf(items);
            part = node.Parent!;
        }
        else if (before != null)
        {
            var node = Outermost(before, parts, last: true);
            node.AddAfterSelf(items);
            part = node.Parent!;
        }
        else
        {
            parts[^1].Add(items);
            part = parts[^1];
        }
        if (!parts.Contains(part))
            part = PartOf(part, parts);
        return part;
    }

    /// <summary>
    /// The element of a paragraph's content that holds an inline, for markup to go beside it: the run it stands in, split
    /// so that it begins (or ends, <paramref name="last"/>) the run; of a field the run of its beginning (of its end); one
    /// that stands in no run itself (an equation, a simple field). Null for an inline read from elsewhere.
    /// </summary>
    static XElement? Holder(Stretch stretch, Inline inline, List<XElement> parts, bool last, bool cut = false)
    {
        var element = inline is TextInline { Xml.Name.LocalName: "t" } ? TextOf(stretch, inline, parts, cut) : inline.Xml is { } xml ? stretch.Find(xml) : null;
        if (element == null || !In(element, parts))
            return null;
        element = RunChild(element);
        if (IsField(inline) && element.Name.LocalName == "fldChar" && element.Parent is { Name.LocalName: "r" } begin
            && FieldRuns(element, PartOf(element, parts)) is { Count: > 0 } runs)
            return last ? runs[^1] : begin;
        if (element.Parent is not { Name.LocalName: "r" } run)
            return element;
        if (last)
        {
            if (element.ElementsAfterSelf().FirstOrDefault() is { } next)
                SplitBefore(next);
        }
        else
            SplitBefore(element);
        return element.Parent!;
    }

    /// <summary>
    /// The outermost element around a holder of a paragraph's content that it begins (or ends, <paramref name="last"/>),
    /// properties aside, within the paragraph's part: a hyperlink, a content control, a smart tag, a revision, an equation's
    /// paragraph; the holder itself where it stands in the part.
    /// </summary>
    static XElement Outermost(XElement holder, List<XElement> parts, bool last)
    {
        static bool Content(XElement e) => !e.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal);
        var node = holder;
        while (node.Parent is { } parent && !parts.Contains(parent)
            && (last ? parent.Elements().LastOrDefault(Content) : parent.Elements().FirstOrDefault(Content)) == node)
            node = parent;
        return node;
    }

    /// <summary>
    /// Blocks put after a paragraph in its body, table cell or text box (see WordDocument.InsertBlocks): after its last
    /// part, or before its first with <paramref name="before"/>; as a tracked change marked inserted as Word marks them
    /// (see Inserted). Returns the stretch's new text.
    /// </summary>
    public static string InsertBlocks(Stretch stretch, ParagraphBlock paragraph, IReadOnlyList<XElement> markup, bool before, Tracking? tracking = null)
    {
        if (tracking != null)
        {
            foreach (var block in markup)
                Inserted(block, tracking);
        }
        var parts = Parts(stretch, paragraph);
        var beside = before ? parts[0] : parts[^1];
        // A control of plain text, a list or a date holds one paragraph: Word puts another beside the control (measured in Word 365 by COM,
        // InsertParagraphAfter and -Before), and takes a file with two within for damaged.
        while (beside.Parent is { Name.LocalName: "sdtContent", Parent: { } control } && TextAlone(control)
            && !(before ? beside.ElementsBeforeSelf() : beside.ElementsAfterSelf()).Any(static e => e.Name.LocalName is "p" or "tbl" or "sdt"))
            beside = control;
        // One around a cell goes into the cell, around the paragraph it held alone, and the other one stands beside it (measured in the same way, with every kind of control).
        if (beside.Parent is { Name.LocalName: "tc", Parent: { Name.LocalName: "sdtContent", Parent: { Name.LocalName: "sdt" } around } content } cell
            && content.Elements().Count() == 1 && cell.Elements().Count(static e => !e.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal)) == 1)
        {
            var within = new XElement(around.Name, around.Attributes(), around.Elements().Where(e => e != content), new XElement(content.Name, content.Attributes(), beside));
            var made = new XElement(cell.Name, cell.Attributes(), cell.Elements().Where(e => e != beside), before ? [.. markup, within] : new[] { within }.Concat(markup));
            around.AddBeforeSelf(made);
            return stretch.Written([(around, [made])]);
        }
        if (before)
            beside.AddBeforeSelf(markup);
        else
            beside.AddAfterSelf(markup);
        return stretch.Written([(beside, before ? [.. markup, beside] : [beside, .. markup])]);
    }

    /// <summary>
    /// A block put in as a tracked change, marked as Word marks one (measured in Word 365 by COM: a paragraph and a table
    /// put in with track changes on): every paragraph's mark inserted (a w:ins in its w:pPr/w:rPr) and its runs in a w:ins,
    /// in a hyperlink, a simple field, a smart tag or a content control within them (a w:ins holds runs, not those); every
    /// table row inserted (a w:ins in its w:trPr). What already is a tracked change stays as it is; text boxes in drawings
    /// go in with their drawing's run.
    /// </summary>
    static void Inserted(XElement block, Tracking tracking)
    {
        var w = block.Name.Namespace;
        static bool InTextBox(XElement e) => e.Ancestors().Any(a => a.Name.LocalName == "txbxContent");
        foreach (var p in block.DescendantsAndSelf(w + "p").Where(p => !InTextBox(p)).ToList())
        {
            var mark = Property(Properties(p, "pPr"), "rPr", ParagraphOrder);
            if (mark.Element(w + "ins") == null)
                mark.AddFirst(tracking.Mark(w, "ins"));
            Wrapped(p);
        }
        foreach (var row in block.DescendantsAndSelf(w + "tr").Where(r => !InTextBox(r)).ToList())
        {
            var properties = row.Element(w + "trPr") ?? Made(row, w + "trPr");
            if (properties.ElementsBeforeSelf().FirstOrDefault(e => e.Name == w + "tblPrEx") is { } exceptions)
            {
                properties.Remove();
                exceptions.AddAfterSelf(properties);
            }
            if (properties.Element(w + "ins") == null)
            {
                // Before a deletion of the row and a change of its properties, the last of CT_TrPr.
                if (properties.Elements().FirstOrDefault(e => e.Name.LocalName is "del" or "trPrChange") is { } after)
                    after.AddBeforeSelf(tracking.Mark(w, "ins"));
                else
                    properties.Add(tracking.Mark(w, "ins"));
            }
        }

        // The runs among a container's children in a w:ins each stretch of them; containers that a w:ins does not hold
        // have theirs wrapped within.
        void Wrapped(XElement container)
        {
            List<XNode> stretch = [];
            void Close()
            {
                if (stretch.Count == 0)
                    return;
                var ins = tracking.Mark(w, "ins");
                stretch[0].AddBeforeSelf(ins);
                foreach (var node in stretch)
                    node.Remove();
                ins.Add(stretch);
                stretch = [];
            }
            foreach (var node in container.Nodes().ToList())
            {
                if (node is XElement { Name.LocalName: "r" } run && run.Name.Namespace == w)
                    stretch.Add(node);
                else
                {
                    Close();
                    if (node is XElement { Name.LocalName: "hyperlink" or "fldSimple" or "smartTag" or "customXml" or "dir" or "bdo" } inner && inner.Name.Namespace == w)
                        Wrapped(inner);
                    else if (node is XElement { Name.LocalName: "sdt" } control && control.Element(w + "sdtContent") is { } content)
                        Wrapped(content);
                }
            }
            Close();
        }
    }

    /// <summary>
    /// A run of its own for new text where no text is to continue: before what comes after the place (its run, or what
    /// holds it in its part of the paragraph: an equation, a field, a content control), else at the end of the paragraph's
    /// last part, never past an object between the text before and the place; in the format of the run of the text before
    /// it or after it, else of the part's mark. Returns the paragraph it went into.
    /// </summary>
    static XElement NewRun(List<XElement> parts, XElement? before, XElement? after, string text)
    {
        var p = after != null ? PartOf(after, parts) : parts[^1];
        var w = p.Name.Namespace;
        var beside = (before ?? after)?.AncestorsAndSelf(w + "r").FirstOrDefault();
        // (A run beside without properties of its own gives none: see Inserted.)
        var properties = beside != null ? beside.Element(w + "rPr") : p.Element(w + "pPr")?.Element(w + "rPr");
        var t = new XElement(w + "t");
        var run = new XElement(w + "r", properties != null ? new XElement(w + "rPr", properties.Elements().Where(e => !IsRevision(e) && e.Name.LocalName != "rPrChange")) : null, t);
        SetContent(t, text);
        // (Before something in a run that holds more before it, a tab behind a tab: the run split there.)
        if (after is { Parent.Name.LocalName: "r" })
            SplitBefore(after);
        if ((after?.AncestorsAndSelf(w + "r").FirstOrDefault() ?? after?.AncestorsAndSelf().FirstOrDefault(a => a.Parent == p)) is { } next)
            next.AddBeforeSelf(run);
        else
            p.Add(run);
        return ParagraphOf(run);
    }

    /// <summary>
    /// A link or a field whose text was taken away whole gone too, rather than left empty (measured in Word 365 by COM, scratchpad
    /// b9/linkback.vbs, linkover.vbs: Backspace behind one or Delete before one selects it whole, the next key takes it away);
    /// the marks in a link stay where it stood.
    /// </summary>
    static void Gone(XElement element, List<XElement> parts)
    {
        if (element.Name.LocalName == "fldChar")
        {
            foreach (var run in FieldRuns(element, PartOf(element, parts)) ?? [])
                run.Remove();
            return;
        }
        foreach (var mark in element.Descendants().Where(IsMark).ToList())
        {
            mark.Remove();
            element.AddBeforeSelf(mark);
        }
        element.Remove();
    }

    /// <summary>A run of new text in the format of properties, not placed yet.</summary>
    static XElement NewRun(XElement near, XElement? properties, string text)
    {
        var w = ParagraphOf(near).Name.Namespace;
        var t = new XElement(w + "t");
        var run = new XElement(w + "r", properties != null ? new XElement(w + "rPr", properties.Elements().Where(e => !IsRevision(e) && e.Name.LocalName != "rPrChange")) : null, t);
        SetContent(t, text);
        return run;
    }

    /// <summary>New content put beside what it goes beside (see Outside), as a tracked change in a w:ins; returns the paragraph it went into.</summary>
    static XElement Put((XElement Node, bool After, XElement? Format) place, XElement run, Tracking? tracking)
    {
        var w = run.Name.Namespace;
        var (content, node) = (run, place.Node);
        if (tracking != null)
        {
            content = tracking.Mark(w, "ins");
            content.Add(run);
            node = Out(node, tracking, place.After);
        }
        if (place.After)
            node.AddAfterSelf(content);
        else
            node.AddBeforeSelf(content);
        return ParagraphOf(run);
    }

    /// <summary>Whether an element is a note's reference or own mark.</summary>
    static bool IsNoteMark(XElement e) => e.Name.LocalName is "footnoteReference" or "endnoteReference" or "footnoteRef" or "endnoteRef";

    /// <summary>Whether a run shows what the format of text beside it goes by: anything but a note's reference, not deleted.</summary>
    static bool Shows(XElement run) => run.Elements().Any(e => e.Name.LocalName != "rPr" && !IsNoteMark(e))
        && !run.Ancestors().Any(a => a.Name.LocalName is "del" or "moveFrom");

    /// <summary>
    /// Where text put beside a run of a note's reference goes, and in which format: never the reference's, but of what stands
    /// nearest of the paragraph's other content before it, else after it, else of the paragraph's mark, not hidden (measured in
    /// Word 365 by COM, scratchpad b9/notefmt: X after a bold word and a reference bold, before a reference that begins a paragraph
    /// in the format of the text after it, before one alone in its paragraph in the mark's).
    /// </summary>
    static (XElement Node, bool After, XElement? Format) BesideNote(XElement run, bool after)
    {
        var p = ParagraphOf(run);
        var w = p.Name.Namespace;
        var others = p.Descendants(w + "r").Where(r => r != run && ParagraphOf(r) == p && Shows(r)).ToList();
        if ((others.LastOrDefault(r => r.IsBefore(run)) ?? others.FirstOrDefault(r => r.IsAfter(run))) is { } near)
            return (run, after, near.Parent is { Name.LocalName: "hyperlink" } ? null : near.Element(w + "rPr"));
        var mark = p.Element(w + "pPr")?.Element(w + "rPr");
        return (run, after, mark?.Elements().Any(e => e.Name.LocalName is "vanish" or "specVanish") == true ? null : mark);
    }

    /// <summary>
    /// Where text put at an edge of a link or of a field's result goes, where text stands at it: Word's cursor stands outside
    /// there, and the text goes beside it, in the format of the field's end or beginning (a link's has none; measured in Word
    /// 365 by COM, scratchpad b9/linkedge.vbs: the cursor brought there by End, Home and the arrow keys, X after w:hyperlink
    /// plain, after a field's end in its format; a link's beginning with no text before it plain). Null where the text
    /// does not end or begin one.
    /// </summary>
    static (XElement Node, bool After, XElement? Format)? Outside(XElement t, bool atEnd)
    {
        var w = t.Name.Namespace;
        static bool Passed(XElement e) => e.Name.LocalName is "rPr" or "bookmarkStart" or "bookmarkEnd" or "proofErr" or "commentRangeStart" or "commentRangeEnd" or "permStart" or "permEnd";
        XElement? Next(IEnumerable<XElement> after, IEnumerable<XElement> before) => (atEnd ? after : before.Reverse()).FirstOrDefault(e => !Passed(e));
        if (t.Parent is not { Name.LocalName: "r" } run)
            return null;
        var next = Next(t.ElementsAfterSelf(), t.ElementsBeforeSelf());
        if (next == null)
        {
            next = Next(run.ElementsAfterSelf(), run.ElementsBeforeSelf());
            if (next == null)
                return run.Parent?.Name.LocalName switch
                {
                    "hyperlink" => (run.Parent, atEnd, null),
                    "fldSimple" => (run.Parent, atEnd, run.Element(w + "rPr")),
                    _ => null,
                };
            if (next.Name.LocalName != "r")
                return null;
            next = Next(next.Elements(), next.Elements());
        }
        if (next is not { Name.LocalName: "fldChar", Parent: { Name.LocalName: "r" } } mark)
            return null;
        var type = (string?)mark.Attribute(w + "fldCharType");
        if (atEnd && type == "end")
        {
            if (mark.ElementsAfterSelf().FirstOrDefault() is { } rest)
                SplitBefore(rest);
            return (mark.Parent, true, mark.Parent.Element(w + "rPr"));
        }
        if (atEnd || type != "separate")
            return null;
        // Its beginning, past the fields in its instruction.
        var depth = 0;
        foreach (var character in ParagraphOf(t).Descendants(w + "fldChar").Reverse().SkipWhile(c => c != mark).Skip(1))
        {
            var kind = (string?)character.Attribute(w + "fldCharType");
            if (kind == "end")
                depth++;
            else if (kind == "begin" && depth-- == 0)
            {
                SplitBefore(character);
                return (character.Parent!, false, character.Parent!.Element(w + "rPr"));
            }
        }
        return null;
    }

    /// <summary>
    /// Where text put behind a field that shows as a character goes: behind its end, past a link it ends, in the format of its
    /// end (as Outside; measured in Word 365 by COM, scratchpad b9/fieldedit.vbs). Null for anything else.
    /// </summary>
    static (XElement Node, bool After, XElement? Format)? Behind(Stretch stretch, Inline inline, List<XElement> parts)
    {
        if (!IsField(inline) || Holder(stretch, inline, parts, last: true) is not { } holder)
            return null;
        var w = holder.Name.Namespace;
        var format = (holder.Name.LocalName == "r" ? holder : holder.Descendants(w + "r").FirstOrDefault())?.Element(w + "rPr");
        var node = holder;
        while (node.Parent is { Name.LocalName: "hyperlink" } link && !node.ElementsAfterSelf().Any())
            node = link;
        return (node, true, format);
    }

    /// <summary>The paragraphs not within another of them.</summary>
    static IEnumerable<XElement> Outermost(HashSet<XElement> paragraphs) => paragraphs.Where(p => !p.Ancestors().Any(paragraphs.Contains));

    /// <summary>
    /// A paragraph split in two at a place (as Enter splits it): what comes before stays, what comes after goes into a
    /// new paragraph after it with the same paragraph properties, the section the paragraph ends (its w:sectPr) going with
    /// the second, which keeps the mark. Runs and the hyperlinks, insertions and smart tags around the place are split
    /// too; as a tracked change the first half's mark, the new one, is marked inserted. Of a paragraph the reader joined
    /// from several the part the place is in is split, where the place is between two parts the second (after a hidden
    /// mark the first, at its end); a part that runs into the next (its mark deleted or hidden) keeps that mark in its
    /// second half, the first half ending with a mark of its own that does not (measured in Word 365 by COM: Enter in the
    /// first of two paragraphs joined by a deleted mark, the final view shown, leaves the first half a plain mark, the
    /// second the deleted one). At the edges of a link or a field it goes beside that, which stays whole (as Outside;
    /// measured in Word 365 by COM, scratchpad b9/linkedge.vbs, fieldedit.vbs). Returns the stretch's new text and where the
    /// second paragraph begins in it.
    /// </summary>
    public static (string Text, int Second) Split(Stretch stretch, ParagraphBlock paragraph, int offset, Tracking? tracking = null, string? next = null)
    {
        if (offset < paragraph.TextOffset || offset > ParagraphText.End(paragraph))
            throw new ArgumentOutOfRangeException(nameof(offset), "The place is not in the paragraph's text.");
        Between(paragraph, offset);
        var parts = Parts(stretch, paragraph);
        Whole(stretch, paragraph, parts);
        // Where the second paragraph begins: before an element of the paragraph, or at its end; and the part the text before
        // the place stands in, where the place is between elements.
        XElement? first = null, textBefore = null;
        var between = false;
        var shown = Shown(paragraph, inline => stretch.Find(inline.Xml));
        var opening = shown.Where(f => f.Start == offset).OrderByDescending(f => f.End).Select(f => f.Element).FirstOrDefault();
        var closing = shown.Where(f => f.End == offset).OrderBy(f => f.Start).Select(f => f.Element).FirstOrDefault();
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var (s, e) = (at, at + ParagraphText.Length(inline));
            at = e;
            if (e <= offset && !(e == offset && s == offset && inline is not (BookmarkEndInline or PermissionInline { Start: false } or CommentInline { Start: false })))
            {
                if (e > s && stretch.Find(inline.Xml) is { } passed && In(passed, parts))
                    textBefore = PartOf(passed, parts);
                continue;
            }
            if (e == s && closing != null && stretch.Find(inline.Xml) is { } mark && Within(mark, closing, parts))
                continue;
            if (s >= offset)
            {
                between = true;
                var element = stretch.Find(inline.Xml);
                if (element == null || !In(element, parts))
                {
                    // A mark the reader moved in from before the paragraph stays where it is.
                    if (e == s)
                        continue;
                    throw new NotSupportedException($"What the place is before was not read from the paragraph ({inline.GetType().Name}).");
                }
                first = RunChild(element);
                if (opening != null && (first == opening || Within(first, opening, parts)))
                    first = opening;
                break;
            }
            // Within a text: its run split there.
            var t = TextOf(stretch, inline, parts) ?? throw new NotSupportedException($"The place is within what cannot be split ({inline.GetType().Name}).");
            var value = ReadText(t);
            var rest = new XElement(t);
            SetText(t, value[..(offset - s)]);
            SetText(rest, value[(offset - s)..]);
            t.AddAfterSelf(rest);
            (first, textBefore) = (rest, PartOf(t, parts));
            break;
        }
        var p = first != null ? PartOf(first, parts) : parts[^1];
        // At the start of a part after one whose mark is hidden, the caret stands before that mark (Word puts it there
        // coming from either side where hidden text is not shown): that part is split at its end, its first half taking a
        // mark of its own and the empty second going on with the hidden one (measured in Word 365 by COM: "Erster Teil
        // eins." with a hidden mark before "Zweiter Teil zwei." split there leaves the first apart and an empty paragraph
        // running into the second, as typing there continues the first); after a deleted mark the part after it is split.
        if (between && first != null && textBefore != null && parts.IndexOf(p) is var k and > 0 && textBefore != p && MarkHidden(parts[k - 1]))
            (p, first) = (parts[k - 1], null);
        // Whether the place is at the start of the paragraph (of the part split): none of its text before it.
        var atStart = first != null && textBefore != p;
        // A control of plain text, a list or a date holds one paragraph: Enter does nothing in it, at its edges either (measured in Word 365 by COM).
        if (p.Parent is { Name.LocalName: "sdtContent", Parent: { } holder } && TextAlone(holder))
            throw new NotSupportedException("The place is within a control that holds its text alone, which is not split.");
        var w = p.Name.Namespace;
        var read = p;
        var block = first != null && parts.Count == 1 ? AsBlock(p, first) : null;
        if (block != null)
            p = block.Element(w + "sdtContent")!.Element(w + "p")!;
        var second = new XElement(p.Name, p.Attributes().Where(a => a.Name.Namespace != W14));
        if (p.Element(w + "pPr") is { } pPr)
        {
            second.Add(new XElement(pPr));
            pPr.Element(w + "sectPr")?.Remove();
            // A tracked change of the paragraph's formatting stays with its own mark, the second half's, as a tracked change
            // and where the paragraph splits at its start (a new one before it); else Word takes it as accepted in both
            // halves (measured in Word 365 by COM: Enter in a paragraph centered as a tracked change leaves both halves
            // centered without a w:pPrChange, at its start the new paragraph without one and the paragraph with it; with
            // tracking the first half, its mark inserted, without one and the second with it).
            pPr.Element(w + "pPrChange")?.Remove();
            if (tracking == null && !atStart)
                second.Element(w + "pPr")!.Element(w + "pPrChange")?.Remove();
            if (p != parts[^1] && pPr.Element(w + "rPr") is { } joining)
            {
                foreach (var made in joining.Elements().Where(e => e.Name.LocalName is "del" or "moveFrom" or "vanish" or "specVanish").ToList())
                    made.Remove();
            }
        }
        // The style for the paragraph after it, where it splits at its end ("" the default one, of no pStyle).
        if (next is { Length: 0 })
            second.Element(w + "pPr")?.Element(w + "pStyle")?.Remove();
        else if (next != null)
            Property(Properties(second, "pPr"), "pStyle", ParagraphOrder).SetAttributeValue(w + "val", next);
        if (first != null)
        {
            // The element and what follows it, out of each element around it up to the paragraph, which is split there:
            // where nothing of it but its properties stands before, it goes whole (no empty run stays behind).
            var moved = first;
            // Within a simple field: it goes on as the complex field it stands for, whose result can span paragraphs.
            foreach (var simple in first.Ancestors().TakeWhile(a => a != p).Where(a => a.Name.LocalName == "fldSimple").ToList())
                Complex(simple);
            while (moved.Parent != p)
            {
                var around = moved.Parent ?? throw new NotSupportedException("The place stands in no paragraph.");
                // At the beginning of a content control it goes before it; within one Word splits none with text beside it (measured in
                // Word 365 by COM, scratchpad b9/sdtkeys.vbs: TypeParagraph refused).
                if (around.Name.LocalName == "sdtContent" && !moved.ElementsBeforeSelf().Any() && around.Parent is { Name.LocalName: "sdt" } control && control.Parent != null && control.Ancestors().Contains(p))
                {
                    moved = control;
                    continue;
                }
                if (around.Name.LocalName is not ("r" or "hyperlink" or "ins" or "moveTo" or "smartTag" or "customXml" or "bdo" or "dir"))
                    throw new NotSupportedException($"The place is within a w:{around.Name.LocalName}, which is not split.");
                if (moved.ElementsBeforeSelf().All(e => e.Name.LocalName is "rPr" or "smartTagPr" or "customXmlPr"))
                {
                    moved = around;
                    continue;
                }
                var copy = new XElement(around.Name, around.Attributes(),
                    around.Elements().Where(e => e.Name.LocalName is "rPr" or "smartTagPr" or "customXmlPr").Select(e => new XElement(e)));
                var following = moved.NodesAfterSelf().ToList();
                moved.Remove();
                copy.Add(moved);
                foreach (var node in following)
                {
                    node.Remove();
                    copy.Add(node);
                }
                around.AddAfterSelf(copy);
                moved = copy;
            }
            // (A field begun before the place and not ended there goes on in the second paragraph, its result spanning them, as
            // in Word, measured in Word 365 by COM, scratchpad b9/enterfield.vbs: a link's and a table of contents' too.)
            var after = moved.NodesAfterSelf().ToList();
            moved.Remove();
            second.Add(moved);
            foreach (var node in after)
            {
                node.Remove();
                second.Add(node);
            }
            // Before all of its text, what the paragraph keeps for its section goes on with the text (see SectionPlan).
            if (atStart)
            {
                foreach (var plan in SectionPlan.In([p]).AsEnumerable().Reverse())
                {
                    plan.Remove();
                    if (second.Element(w + "pPr") is { } properties)
                        properties.AddAfterSelf(plan);
                    else
                        second.AddFirst(plan);
                }
            }
        }
        FirstHalfsMark(p, second);
        if (tracking != null)
            Marked(p, "ins", tracking);
        // In the stretch, so that it is written with the prefixes of its scope.
        p.AddAfterSelf(second);
        if (block != null)
            return (stretch.Written([(read, [block])]), stretch.Text.Start(read) - stretch.Head + PartText.Xml(block).IndexOf(PartText.Xml(p), StringComparison.Ordinal) + PartText.Xml(p).Length);
        return (stretch.Written([(p, [p, second])]), stretch.Text.Start(p) - stretch.Head + PartText.Xml(p).Length);
    }

    /// <summary>
    /// A paragraph that holds nothing but a rich text content control (and marks), with a place within the control, made a control around the
    /// paragraph, which holds the control's content, for the place to split it there (measured in Word 365 by COM, scratchpad
    /// b9/sdtkeys.vbs: Enter in such a control leaves a block control around both halves, with tracking too; with text beside it, or in a
    /// control of plain text, a list or a date, Word refuses it); returns the control standing where the paragraph did, or null where
    /// that is not so.
    /// </summary>
    static XElement? AsBlock(XElement p, XElement first)
    {
        var w = p.Name.Namespace;
        if (first.Ancestors().TakeWhile(a => a != p).LastOrDefault(a => a.Name == w + "sdt") is not { } control || control.Parent != p
            || p.Elements().Any(e => e != control && e.Name.LocalName != "pPr" && !IsMark(e)) || control.Element(w + "sdtContent") is not { } content)
            return null;
        if (control.Element(w + "sdtPr")?.Elements().Any(e => e.Name.LocalName is "dataBinding" or "showingPlcHdr" or "text" or "date" or "comboBox" or "dropDownList"
                or "docPartObj" or "docPartList" or "citation" or "bibliography" or "equation" or "picture" or "checkbox" or "lock") == true)
            return null;
        // At its very beginning the place stands before it (see Split).
        if (!first.AncestorsAndSelf().TakeWhile(a => a != content).Any(a => a.ElementsBeforeSelf().Any(e => e.Name.LocalName != "rPr")))
            return null;
        var nodes = new List<XNode>();
        foreach (var node in p.Nodes().ToList())
        {
            if (node == control)
            {
                nodes.AddRange(content.Nodes());
                continue;
            }
            nodes.Add(node);
        }
        foreach (var node in nodes)
            node.Remove();
        var block = new XElement(control.Name, control.Attributes(), control.Elements().Where(e => e != content), new XElement(w + "sdtContent", new XElement(p.Name, p.Attributes(), nodes)));
        p.ReplaceWith(block);
        return block;
    }

    /// <summary>
    /// The mark of a paragraph's first half, a new one, in the format of the text before it, where none stands there of the
    /// text after it; the second half keeps the mark the paragraph had (measured in Word 365 by COM, scratchpad b9/markfmt.vbs:
    /// Enter in italic text under a mark of 24 pt leaves the first half's mark italic, at the paragraph's start the new empty
    /// paragraph's too, and the second's of 24 pt). After a link's end, before its beginning, none (as Outside). Hidden stays
    /// out, which would run the halves into one.
    /// </summary>
    static void FirstHalfsMark(XElement p, XElement second)
    {
        var w = p.Name.Namespace;
        var run = p.Descendants(w + "r").Where(r => ParagraphOf(r) == p).LastOrDefault(Shows)
            ?? second.Descendants(w + "r").Where(r => r.Ancestors(w + "p").FirstOrDefault() == second).FirstOrDefault(Shows);
        if (run == null)
            return;
        var format = run.Parent is { Name.LocalName: "hyperlink" } ? null : run.Element(w + "rPr");
        var given = format?.Elements().Where(e => !IsRevision(e) && e.Name.LocalName is not ("rPrChange" or "vanish" or "specVanish" or "webHidden")).ToList() ?? [];
        var mark = p.Element(w + "pPr")?.Element(w + "rPr");
        if (mark == null && given.Count == 0)
            return;
        mark ??= Property(Properties(p, "pPr"), "rPr", ParagraphOrder);
        foreach (var had in mark.Elements().Where(e => !IsRevision(e)).ToList())
            had.Remove();
        mark.Add(given.Select(e => new XElement(e)));
        if (!mark.HasElements)
            mark.Remove();
        if (p.Element(w + "pPr") is { HasElements: false } empty)
            empty.Remove();
    }

    /// <summary>
    /// A paragraph the reader joined from several brought apart where its part <paramref name="part"/> runs into the next:
    /// that part's mark a paragraph's own again, neither hidden nor deleted (its w:vanish and w:specVanish, or its w:del,
    /// taken away), as Word makes it where a selection over it is deleted (see EditSession.Separated). Returns the
    /// stretch's new text and where the next part begins in it.
    /// </summary>
    /// <exception cref="NotSupportedException">The mark is not hidden or deleted of its own (a style hides it, a tracked move took it).</exception>
    public static (string Text, int Second) Separate(Stretch stretch, ParagraphBlock paragraph, int part)
    {
        var parts = Parts(stretch, paragraph);
        if (part < 0 || part + 1 >= parts.Count)
            throw new ArgumentOutOfRangeException(nameof(part), "The paragraph was not read from so many paragraphs.");
        var (p, next) = (parts[part], parts[part + 1]);
        var w = p.Name.Namespace;
        var mark = p.Element(w + "pPr")?.Element(w + "rPr");
        if (mark?.Element(w + "moveFrom") != null)
            throw new NotSupportedException("The paragraph's mark was moved away (a tracked move).");
        var made = mark?.Elements().Where(e => e.Name.LocalName is "del" or "vanish" or "specVanish").ToList() ?? [];
        if (made.Count == 0)
            throw new NotSupportedException("The paragraph's mark is not hidden or deleted of its own (a style hides it).");
        var length = PartText.Xml(p).Length;
        foreach (var e in made)
            e.Remove();
        return (stretch.Written([(p, [p])]), stretch.Text.Start(next) - stretch.Head + PartText.Xml(p).Length - length);
    }

    /// <summary>
    /// A paragraph taken away with all its content (all the paragraphs it was read from, where the reader joined
    /// several), the section it ends merging with the next one; as a tracked change its runs and its marks are deleted
    /// (see Deleted), what the author inserted going away outright.
    /// </summary>
    public static string Remove(Stretch stretch, ParagraphBlock paragraph, Tracking? tracking = null)
    {
        var parts = Parts(stretch, paragraph);
        Whole(stretch, paragraph, parts);
        // A body, a cell or a text box ends with a paragraph (the body before its own section properties): seen in the
        // document, as the stretch may end with the paragraph.
        if (!(paragraph.Parts?[^1] ?? paragraph.Element).ElementsAfterSelf().Any(e => e.Name.LocalName is "p" or "tbl" or "sdt" or "customXml"))
            throw new NotSupportedException("The paragraph is the last of its body, cell or text box.");
        // Nor does a field over several paragraphs lose its beginning or its end.
        if (OpenFields(parts.SelectMany(p => p.Descendants())) != 0)
            throw new NotSupportedException("The paragraph holds the beginning or the end of a field over several paragraphs.");
        if (tracking == null || parts.All(p => OwnMark(p, tracking)
                && p.Descendants(p.Name.Namespace + "r").All(r => r.Ancestors().FirstOrDefault(IsRevision) is { Name.LocalName: "ins" } ins && tracking.Own(ins))))
            return stretch.Written(parts.Select(p => (p, (IEnumerable<XElement>)[])));
        foreach (var p in parts)
        {
            foreach (var run in p.Descendants(p.Name.Namespace + "r").Where(r => ParagraphOf(r) == p).ToList())
                Deleted(run, tracking);
            if (!MarkDeleted(p))
                Marked(p, "del", tracking);
        }
        return stretch.Written(parts.Select(p => (p, (IEnumerable<XElement>)[p])));
    }

    /// <summary>
    /// What stands between two paragraphs of one body, cell or text box taken away, as deleting a selection over it does
    /// (measured in Word 365 by COM: a selection from within a paragraph over a whole table into the next paragraph
    /// deleted leaves the two paragraphs' ends joined, the table gone): the paragraphs there, whole tables and content
    /// controls, the marks between them (the sections those paragraphs end merging with the next one). As a tracked change
    /// paragraphs and tables are deleted as Word deletes them (see Deleted); content controls are not deleted so. Returns
    /// the stretch's new text.
    /// </summary>
    public static string RemoveBetween(Stretch stretch, ParagraphBlock first, ParagraphBlock last, Tracking? tracking = null)
    {
        var (p, q) = (Parts(stretch, first)[^1], Parts(stretch, last)[0]);
        if (p.Parent != q.Parent || !p.ElementsAfterSelf().Contains(q))
            throw new NotSupportedException("The paragraphs are not of one body, cell or text box, the first before the second.");
        var between = p.ElementsAfterSelf().TakeWhile(e => e != q).ToList();
        // Nor does a field over several paragraphs lose its beginning or its end.
        if (OpenFields(between.SelectMany(e => e.DescendantsAndSelf())) != 0)
            throw new NotSupportedException("What stands between the paragraphs holds the beginning or the end of a field over several paragraphs.");
        if (tracking == null)
            return stretch.Spliced([(stretch.Text.End(stretch.Text.Start(p)), stretch.Text.Start(q), "")]);
        return stretch.Written(Deleted(between, tracking));
    }

    /// <summary>
    /// Blocks taken away as a tracked change, as Word deletes them with track changes on (measured in Word 365 by COM: a
    /// table deleted so keeps its rows, each marked deleted in its w:trPr, and the paragraphs of its cells, their runs and
    /// marks deleted): a paragraph's runs deleted (see Deleted) and its mark marked deleted, one the author inserted going
    /// away outright (see Remove); a table's rows marked deleted, those of tables within it too, with all its paragraphs
    /// (not those of text boxes, which go with their drawing's run); the marks between them (bookmarks) as they are. Returns
    /// what takes each block's place, for Stretch.Written.
    /// </summary>
    /// <exception cref="NotSupportedException">A block is neither a paragraph nor a table (a content control); nothing changes.</exception>
    static List<(XElement, IEnumerable<XElement>)> Deleted(IReadOnlyList<XElement> blocks, Tracking tracking)
    {
        if (blocks.FirstOrDefault(e => e.Name.LocalName is not ("p" or "tbl") && !IsMark(e)) is { } other)
            throw new NotSupportedException($"A w:{other.Name.LocalName} is not taken away as a tracked change.");
        var written = new List<(XElement, IEnumerable<XElement>)>();
        foreach (var e in blocks.Where(e => !IsMark(e)))
        {
            if (e.Name.LocalName == "p" && OwnMark(e, tracking)
                && e.Descendants(e.Name.Namespace + "r").All(r => r.Ancestors().FirstOrDefault(IsRevision) is { Name.LocalName: "ins" } ins && tracking.Own(ins)))
            {
                written.Add((e, []));
                continue;
            }
            DeletedWithin(e, tracking);
            written.Add((e, [e]));
        }
        return written;
    }

    /// <summary>
    /// What a paragraph, a table or a row holds deleted as a tracked change (see Deleted): its rows, those of tables within
    /// too, marked deleted, its paragraphs' runs deleted and their marks marked deleted; not what text boxes hold.
    /// </summary>
    static void DeletedWithin(XElement element, Tracking tracking)
    {
        var w = element.Name.Namespace;
        // (In a text box within it: one it stands in itself is where the deletion is made.)
        bool InTextBox(XElement e) => e != element && e.Ancestors().TakeWhile(a => a != element).Any(a => a.Name.LocalName == "txbxContent");
        foreach (var row in element.DescendantsAndSelf(w + "tr").Where(r => !InTextBox(r)).ToList())
            DeletedRow(row, tracking);
        foreach (var p in element.DescendantsAndSelf(w + "p").Where(p => !InTextBox(p)).ToList())
        {
            // A content control showing its placeholder goes as a range holding it takes it (see Held).
            foreach (var sdt in p.Descendants(w + "sdt").Where(c => ParagraphOf(c) == p && c.Element(w + "sdtPr")?.Element(w + "showingPlcHdr") != null).ToList())
                ControlDeleted(sdt, tracking);
            // An equation's runs (m:r) are no w:r, and it would stay: refused, as Replace refuses one in its range (Word puts
            // a w:del into each m:r, measured in Word 365 by COM; the equation emptied so is not left out yet, found with
            // SessionCheck on docx/generated/equations and powertools/WC/WC023-Table-4-Row-Image-After-Delete-1-Row).
            if (p.Descendants(Equations.MathLayout.M + "oMath").Any(m => ParagraphOf(m) == p))
                throw new NotSupportedException("An equation is not taken away as a tracked change.");
            // A simple field's runs deleted would leave the field standing (and a w:del is not to hold a w:fldSimple): it
            // goes as the complex field it stands for (found with SessionCheck, changes tracked, on docx/local/fsf3-a: a
            // STYLEREF in a header's paragraph taken away went into the paragraph joined after it).
            foreach (var field in p.Descendants(w + "fldSimple").Where(f => ParagraphOf(f) == p).Reverse().ToList())
                Complex(field);
            foreach (var run in p.Descendants(w + "r").Where(r => ParagraphOf(r) == p).ToList())
                Deleted(run, tracking);
            if (!MarkDeleted(p))
                Marked(p, "del", tracking);
        }
    }

    /// <summary>
    /// A simple field (w:fldSimple) written as the complex field it stands for: its beginning, instruction, separator and end
    /// in runs of their own in the format of its first run, its result between them as it was (fields within it, done
    /// before it, as their complex fields too).
    /// </summary>
    static XElement Complex(XElement field)
    {
        var w = field.Name.Namespace;
        var format = field.Descendants(w + "r").FirstOrDefault()?.Element(w + "rPr");
        XElement Run(XElement content) => new(w + "r", format != null ? new XElement(format) : null, content);
        var result = field.Nodes().ToList();
        foreach (var node in result)
            node.Remove();
        // (Its data, of a legacy form field, goes with its beginning.)
        var data = result.OfType<XElement>().Where(e => e.Name == w + "fldData").ToList();
        result.RemoveAll(n => n is XElement e && data.Contains(e));
        XElement Character(string type) => new(w + "fldChar", new XAttribute(w + "fldCharType", type),
            type == "begin" ? field.Attributes().Where(a => a.Name == w + "fldLock" || a.Name == w + "dirty").Select(a => new XAttribute(a)) : null,
            type == "begin" ? data : null);
        var begin = Character("begin");
        field.ReplaceWith([Run(begin), Run(new XElement(w + "instrText", new XAttribute(XNamespace.Xml + "space", "preserve"), field.Attribute(w + "instr")?.Value ?? "")),
            Run(Character("separate")), .. result, Run(Character("end"))]);
        return begin;
    }

    /// <summary>A table row marked deleted as a tracked change (a w:del in its w:trPr, after an insertion of it, before a change of its properties: CT_TrPr).</summary>
    static void DeletedRow(XElement row, Tracking tracking)
    {
        var w = row.Name.Namespace;
        var properties = row.Element(w + "trPr") ?? Made(row, w + "trPr");
        if (properties.ElementsBeforeSelf().FirstOrDefault(e => e.Name == w + "tblPrEx") is { } exceptions)
        {
            properties.Remove();
            exceptions.AddAfterSelf(properties);
        }
        if (properties.Element(w + "del") != null)
            return;
        if (properties.Element(w + "trPrChange") is { } change)
            change.AddBeforeSelf(tracking.Mark(w, "del"));
        else
            properties.Add(tracking.Mark(w, "del"));
    }

    /// <summary>
    /// Rows of a table taken away whole with what stands between the table and a paragraph outside it, as deleting a
    /// selection that reaches from the one into the other does (measured in Word 365 by COM: a selection from within a
    /// paragraph before a table into its k-th row, Delete, Backspace and Selection.Delete alike, takes the paragraph's
    /// text from there, its mark and the first k rows away, whatever their cells hold, and the paragraph's text before
    /// it goes on at the beginning of the row after, which keeps its own properties; one from within the r-th row into a
    /// paragraph after the table takes the rows from the r-th on and that paragraph's text up to there; a cell left that
    /// went on with the merge of one taken away comes out empty and unmerged). The rows are known by a paragraph of each
    /// (<paramref name="rows"/>, none at all where the selection reaches to the table's beginning), the whole table with
    /// <paramref name="all"/>; <paramref name="paragraph"/> stands before the table where <paramref name="into"/> is
    /// given, the first paragraph of the first row left, which its content then begins, else after it. As a tracked
    /// change (from within the table only) the rows and what stands between are deleted as Word deletes them (see
    /// Deleted). Returns the stretch's new text and where the paragraph the content went into begins in it (-1 where none
    /// did).
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// The table and the paragraph are not of one body, cell or text box, a row stands in a content control, the paragraph
    /// before the table ends a section, or a field over several paragraphs would lose its beginning or end; nothing
    /// changes.
    /// </exception>
    public static (string Text, int Into) RemoveRows(Stretch stretch, ParagraphBlock paragraph, TableBlock table, IReadOnlyList<ParagraphBlock> rows, bool all,
        ParagraphBlock? into, Tracking? tracking = null)
    {
        var parts = Parts(stretch, paragraph);
        var p = into != null ? parts[^1] : parts[0];
        var tbl = stretch.Find(table.Element) ?? throw new NotSupportedException("The table is not where it was read.");
        var w = tbl.Name.Namespace;
        if (p.Parent != tbl.Parent || !(into != null ? p.ElementsAfterSelf().Contains(tbl) : tbl.ElementsAfterSelf().Contains(p)))
            throw new NotSupportedException("The table and the paragraph are not of one body, cell or text box.");
        if (into != null && (parts.Count > 1 || p.Element(w + "pPr")?.Element(w + "sectPr") != null))
            throw new NotSupportedException("The paragraph before the table ends a section or runs into it over a deleted or hidden mark.");
        var between = into != null ? p.ElementsAfterSelf().TakeWhile(e => e != tbl).ToList() : tbl.ElementsAfterSelf().TakeWhile(e => e != p).ToList();
        // The rows' elements, one after another in the table (rows deleted as a tracked change, which the model leaves out, between them).
        var trs = rows.Select(r => Parts(stretch, r)[0].Ancestors(w + "tr").FirstOrDefault(tr => tr.Parent == tbl)
            ?? throw new NotSupportedException("A row stands in a content control or custom markup around rows.")).ToList();
        var taken = new List<XElement>();
        for (var tr = trs.FirstOrDefault(); tr != null; tr = tr.ElementsAfterSelf().FirstOrDefault())
        {
            if (tr.Name != w + "tr" || (!trs.Contains(tr) && tr.Element(w + "trPr")?.Element(w + "del") == null))
                throw new NotSupportedException("The rows do not follow one another in the table.");
            taken.Add(tr);
            if (tr == trs[^1])
                break;
        }
        if (taken.Count > 0 && taken[^1] != trs[^1])
            throw new NotSupportedException("The rows do not follow one another in the table.");
        if (OpenFields(taken.Concat(between).SelectMany(e => e.DescendantsAndSelf())) != 0)
            throw new NotSupportedException("What is taken away holds the beginning or the end of a field over several paragraphs.");
        // The cells of the row after that go on with the merge of cells taken away: each begins the merge where the row
        // after it goes on with it too, else stands alone.
        if (!all && tracking == null && taken.Count > 0 && taken[^1].ElementsAfterSelf(w + "tr").FirstOrDefault() is { } below)
        {
            var under = below.ElementsAfterSelf(w + "tr").FirstOrDefault();
            foreach (var (tc, column) in Columns(below))
            {
                if (tc.Element(w + "tcPr")?.Element(w + "vMerge") is not { } merge || merge.Attribute(w + "val")?.Value is not (null or "continue"))
                    continue;
                if (under != null && Columns(under).FirstOrDefault(c => c.Column == column).Cell?.Element(w + "tcPr")?.Element(w + "vMerge") is { } next
                    && next.Attribute(w + "val")?.Value is null or "continue")
                    merge.SetAttributeValue(w + "val", "restart");
                else
                    merge.Remove();
            }
        }
        if (tracking != null)
        {
            if (into != null)
                throw new NotSupportedException("A paragraph does not go into a table's row as a tracked change.");
            foreach (var tr in taken)
                DeletedWithin(tr, tracking);
            return (stretch.Written([(tbl, [tbl]), .. Deleted(between, tracking)]), -1);
        }
        foreach (var tr in taken)
            tr.Remove();
        if (into == null)
        {
            var (from, to) = (stretch.Text.Start(tbl), stretch.Text.End(stretch.Text.Start(between.Count > 0 ? between[^1] : tbl)));
            return (stretch.Spliced([(from, to, all ? "" : PartText.Xml(tbl))]), -1);
        }
        if (all)
            throw new ArgumentException("A paragraph's content goes into a row left.", nameof(all));
        var c = Parts(stretch, into)[0];
        var content = p.Nodes().Where(n => n is not XElement { Name.LocalName: "pPr" }).ToList();
        foreach (var node in content)
            node.Remove();
        if (c.Element(w + "pPr") is { } own)
            own.AddAfterSelf(content);
        else
            c.AddFirst(content);
        var (start, end) = (stretch.Text.Start(p), stretch.Text.End(stretch.Text.Start(tbl)));
        var xml = PartText.Xml(tbl);
        return (stretch.Spliced([(start, end, xml)]), start - stretch.Head + xml.IndexOf(PartText.Xml(c), StringComparison.Ordinal));
    }

    /// <summary>The cells of a table row with the grid column each begins at (after its w:gridBefore, each spanning its w:gridSpan).</summary>
    static List<(XElement Cell, int Column)> Columns(XElement tr)
    {
        var w = tr.Name.Namespace;
        static int Number(XElement? e) =>
            e?.Attribute(e.Name.Namespace + "val")?.Value is { } value && int.TryParse(value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out var n) ? n : 0;
        var column = Number(tr.Element(w + "trPr")?.Element(w + "gridBefore"));
        var cells = new List<(XElement Cell, int Column)>();
        foreach (var tc in tr.Elements(w + "tc"))
        {
            cells.Add((tc, column));
            column += Math.Max(1, Number(tc.Element(w + "tcPr")?.Element(w + "gridSpan")));
        }
        return cells;
    }

    /// <summary>
    /// A selection from a place in a paragraph to a later one in it or in another of the same body, cell or text box copied
    /// (see WordDocument.Copy): two marks put at its ends in the stretch, as InsertMarks puts a comment's range (runs split
    /// there; within a content control that holds its text alone too), each paragraph from the first to the last copied, the first's content before its mark and the last's after
    /// it cut away at every level (the properties of the paragraph and of what holds the marks staying), the changes
    /// accepted, without bookmarks, comments' ranges and references, permissions, proofing marks, notes' references, the
    /// paragraphs' ids and sections. The stretch is not written back: it is the copy's. Returns the paragraphs written with
    /// the prefixes of the stretch.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// An end is within what cannot be split (a field's result, a computed text), something but paragraphs stands between,
    /// or a paragraph copied with its mark runs into the next over a deleted or hidden mark; nothing is copied.
    /// </exception>
    public static List<string> Copy(Stretch stretch, ParagraphBlock first, int offset, ParagraphBlock last, int lastOffset)
    {
        var w = Parts(stretch, first)[0].Name.Namespace;
        var (start, end) = (new XElement(w + "bookmarkStart", new XAttribute(w + "id", "-7"), new XAttribute(w + "name", "_FreeSlateCopy")),
            new XElement(w + "bookmarkEnd", new XAttribute(w + "id", "-7")));
        // (Placed as InsertMarks places them, a range within a control that holds its text alone staying within it.)
        Place(stretch, last, lastOffset, [end], null);
        Place(stretch, first, offset, [start], null, cut: true);
        var (p, q) = (ParagraphOf(start), ParagraphOf(end));
        if (p.Parent != q.Parent || p != q && !p.ElementsAfterSelf().Contains(q))
            throw new NotSupportedException("The selection's ends are not of one body, cell or text box.");
        List<XElement> paragraphs = p == q ? [p] : [p, .. p.ElementsAfterSelf().TakeWhile(e => e != q), q];
        if (paragraphs.FirstOrDefault(e => e.Name != w + "p") is { } other)
            throw new NotSupportedException($"A w:{other.Name.LocalName} stands between the selection's paragraphs.");
        if (paragraphs.SkipLast(1).Any(e => MarkDeleted(e) || MarkHidden(e)))
            throw new NotSupportedException("A paragraph copied with its mark runs into the next (its mark deleted or hidden).");
        // What a paragraph keeps for its section stays with it (see SectionPlan).
        foreach (var plan in SectionPlan.In(paragraphs))
            plan.Remove();
        Cut(start, before: true);
        Cut(end, before: false);
        // A content control that shows what is bound to it, its placeholder or text it computes (a date, a list's item, a
        // gallery's) shows other text where it goes; a field the selection holds a part of alone reads otherwise: the text alone.
        if (paragraphs.SelectMany(e => e.Descendants(w + "sdtPr")).Any(c => c.Elements().Any(e => e.Name.LocalName is "dataBinding" or "showingPlcHdr" or "date"
                or "comboBox" or "dropDownList" or "docPartObj" or "docPartList" or "citation" or "bibliography" or "equation" or "picture" or "checkbox")))
            throw new NotSupportedException("The selection holds a content control showing a bound value, its placeholder or what it computes.");
        var depth = 0;
        foreach (var e in paragraphs.SelectMany(p => p.Descendants()).Where(e => e.Name.LocalName is "fldChar" or "instrText" or "delInstrText"))
        {
            var type = e.Attribute(w + "fldCharType")?.Value;
            if (type == "begin")
                depth++;
            else if (type == "end")
                depth--;
            if (depth < 0 || depth == 0 && type != "end")
                throw new NotSupportedException("The selection holds a part of a field alone.");
        }
        if (depth != 0)
            throw new NotSupportedException("The selection holds a part of a field alone.");
        foreach (var e in paragraphs)
            Accepted(e);
        return [.. paragraphs.Select(PartText.Xml)];

        // What stands before (after) a mark in its paragraph taken away, the mark too: at every level from it up, the
        // properties staying (w:pPr, w:sdtPr …).
        static void Cut(XElement mark, bool before)
        {
            for (var node = mark; node.Parent is { } parent && node.Name.LocalName != "p"; node = parent)
            {
                foreach (var sibling in (before ? node.ElementsBeforeSelf() : node.ElementsAfterSelf()).Where(e => !e.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal)).ToList())
                    sibling.Remove();
            }
            mark.Remove();
        }
    }

    /// <summary>
    /// A paragraph copied as it reads with its tracked changes accepted (see Copy): deletions gone, insertions unwrapped,
    /// changes of properties and the marks of revisions dropped; ranges (bookmarks, comments', permissions, moves), proofing
    /// marks and the runs of comments' and notes' references taken away, as are its ids (w14:paraId, w14:textId), its
    /// section and what holds nothing any more (a hyperlink, smart tag or custom markup left empty); content controls give
    /// their content alone. Inner elements first: an insertion unwrapped gives its content as copies (LINQ to XML clones
    /// nodes that have a parent), so that a deletion or a reference's run within it is to be gone before.
    /// </summary>
    static void Accepted(XElement paragraph)
    {
        var w = paragraph.Name.Namespace;
        foreach (var e in paragraph.Descendants().Reverse().ToList())
        {
            if (e.Parent == null && e != paragraph)
                continue;
            var name = e.Name.LocalName;
            var marks = e.Parent?.Name.LocalName is "rPr" or "trPr" or "pPr" or "numPr";
            if (name is "rPrChange" or "pPrChange" or "sectPrChange" or "tblPrChange" or "trPrChange" or "tcPrChange" or "tblGridChange" or "numberingChange" or "proofErr"
                || name is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "permStart" or "permEnd"
                || name.EndsWith("RangeStart", StringComparison.Ordinal) || name.EndsWith("RangeEnd", StringComparison.Ordinal)
                || name is "del" or "moveFrom" or "ins" or "moveTo" && marks)
                e.Remove();
            else if (name is "del" or "moveFrom")
                e.Remove();
            else if (name is "ins" or "moveTo")
                e.ReplaceWith(e.Nodes());
            else if (name == "r" && e.Elements().Any(c => c.Name.LocalName is "commentReference" or "footnoteReference" or "endnoteReference"))
                e.Remove();
        }
        paragraph.Element(w + "pPr")?.Element(w + "sectPr")?.Remove();
        foreach (var id in paragraph.Attributes().Where(a => a.Name.Namespace == W14 && a.Name.LocalName is "paraId" or "textId").ToList())
            id.Remove();
        foreach (var control in paragraph.Descendants(w + "sdt").Reverse().ToList())
            control.ReplaceWith(control.Element(w + "sdtContent")?.Nodes());
        foreach (var holder in paragraph.Descendants().Where(e => e.Name.LocalName is "hyperlink" or "smartTag" or "customXml" or "dir" or "bdo").Reverse().ToList())
        {
            if (!holder.Elements().Any(c => !c.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal)))
                holder.Remove();
        }
    }

    /// <summary>
    /// A paragraph given the properties of another (its w:pPr, without a section), as a pasted paragraph's mark brings
    /// them to the paragraph it ends (measured in Word 365 by COM, Range.FormattedText: "one.|Beta two.|Gam" pasted into
    /// "Target| paragraph here." leaves "Targetone." in the first paragraph's style and alignment). The section it ends
    /// stays with it; as a tracked change the properties it had are kept in a w:pPrChange (see Format). Returns the
    /// stretch's new text.
    /// </summary>
    public static string Properties(Stretch stretch, ParagraphBlock paragraph, XElement? given, Tracking? tracking = null)
    {
        var parts = Parts(stretch, paragraph);
        var p = parts[^1];
        var w = p.Name.Namespace;
        var properties = Properties(p, "pPr");
        var section = properties.Element(w + "sectPr");
        var had = properties.Elements().Where(e => e.Name.LocalName is not ("sectPr" or "pPrChange")).Select(e => new XElement(e)).ToList();
        properties.RemoveNodes();
        properties.Add(given?.Elements().Where(e => e.Name.LocalName is not ("sectPr" or "pPrChange")).Select(e => new XElement(e)));
        if (section != null)
        {
            if (properties.Elements().FirstOrDefault(e => e.Name.LocalName == "pPrChange") is { } change)
                change.AddBeforeSelf(section);
            else
                properties.Add(section);
        }
        if (tracking != null)
        {
            var change = tracking.Mark(w, "pPrChange");
            change.Add(new XElement(w + "pPr", had.Where(e => e.Name.LocalName != "rPr")));
            properties.Add(change);
        }
        if (!properties.HasElements)
            properties.Remove();
        return stretch.Written([(p, [p])]);
    }

    /// <summary>
    /// A paragraph joined with the paragraph after it, as Delete at its end joins them (measured in Word 365 by COM,
    /// the paragraph's properties alike for Delete, Backspace and Range.Delete): the first keeps its properties (its
    /// style, alignment, spacing, indents, list), the second's content goes after its own, and it takes the second's
    /// mark (the mark's run properties) and the section the second ends (the section the first ended merging with the
    /// next); joined <paramref name="backward"/>, as Backspace at the second's start joins them, it keeps its own
    /// mark's run properties with the tracked changes of the second's (measured in Word 365 by COM: a first's italic
    /// mark and a second's bold one joined by Backspace leave an italic mark, by Delete a bold one; a second's hidden
    /// mark comes out shown, a deleted one stays deleted). An empty first goes away with what marks it holds (a
    /// bookmark), the second staying as it was, but for what the first holds of a field over paragraphs (the end of a
    /// table of contents), which goes on at the second's beginning. Marks between them (bookmarks, comment ranges) go
    /// between their contents. Of paragraphs the reader joined from several the first's last part and the second's
    /// first part are joined, which takes the first part's mark, deleted where it runs into the second's other parts
    /// (measured in Word 365 by COM: Backspace before such a paragraph keeps its first part's deleted mark); an empty
    /// first goes away with all its parts. Returns the stretch's new text and whether the first paragraph stays.
    /// <paramref name="keepChange"/>: a tracked change of the first's formatting stays as it is (a join a program makes, not Word's).
    /// </summary>
    public static (string Text, bool First) Join(Stretch stretch, ParagraphBlock paragraph, ParagraphBlock next, Tracking? tracking = null,
        bool backward = false, bool keepChange = false)
    {
        var (mine, others) = (Parts(stretch, paragraph), Parts(stretch, next));
        var (p, q) = (mine[^1], others[0]);
        Whole(stretch, paragraph, mine);
        Whole(stretch, next, others);
        var marks = new List<XElement>();
        for (var node = p.NextNode; node != q; node = node.NextNode)
        {
            if (node == null)
                throw new NotSupportedException("The paragraphs do not follow one another.");
            if (node is XElement e)
            {
                // With tracking a table deleted as a tracked change, gone where the changes are accepted (see ModelReader),
                // as deleting a selection over it leaves it.
                if (tracking != null && e.Name.LocalName == "tbl"
                    && e.Descendants(e.Name.Namespace + "tr").Where(tr => tr.Ancestors(e.Name.Namespace + "tbl").First() == e).All(tr => tr.Element(e.Name.Namespace + "trPr")?.Element(e.Name.Namespace + "del") != null))
                    continue;
                if (!IsMark(e))
                    throw new NotSupportedException($"A w:{e.Name.LocalName} stands between the paragraphs.");
                marks.Add(e);
            }
        }
        var w = p.Name.Namespace;
        // As a tracked change the first's mark is deleted, the paragraphs joined as the change is accepted; the second
        // takes the first's formatting as a tracked change, which the joined paragraph has then as it has without tracking
        // (measured in Word 365 by COM: a centered paragraph joined with a plain one leaves the second centered, its
        // w:pPrChange keeping its own alignment, or the change it had; the same formatting, or an empty first, none).
        if (tracking != null && !OwnMark(p, tracking))
        {
            Marked(p, "del", tracking);
            if (ParagraphText.End(paragraph) == paragraph.TextOffset || !Took(q, p, tracking))
                return (stretch.Written([(p, [p])]), true);
            return (stretch.Written([(p, [p]), (q, [q])]), true);
        }
        if (ParagraphText.End(paragraph) == paragraph.TextOffset)
        {
            // What an empty first holds of a field over paragraphs (a table of contents' end) goes on into the second.
            if (mine.Count > 1 && mine.Any(part => part.Descendants(w + "fldChar").Any()))
                throw new NotSupportedException("The paragraph holds the beginning or the end of a field over several paragraphs.");
            if (p.Descendants(w + "fldChar").Any())
            {
                var held = p.Nodes().Where(n => n is not XElement { Name.LocalName: "pPr" }).ToList();
                foreach (var node in held.Concat(marks))
                    node.Remove();
                if (q.Element(w + "pPr") is { } own)
                    own.AddAfterSelf(held, marks);
                else
                    q.AddFirst(held, marks);
                return (stretch.Spliced([(stretch.Text.Start(p), stretch.Text.End(stretch.Text.Start(q)), PartText.Xml(q))]), false);
            }
            return (stretch.Written(mine.Select(part => (part, (IEnumerable<XElement>)[]))), false);
        }
        var (start, end) = (stretch.Text.Start(p), stretch.Text.End(stretch.Text.Start(q)));
        // The second's mark and section in the first's properties, where they stand in w:pPr: before a change of them.
        // Word takes a tracked change of the first's formatting as accepted where the two join (measured in Word 365 by
        // COM: a paragraph centered as a tracked change joined with the next stays centered without a w:pPrChange); the
        // author's own inserted mark taken away (a split undone with tracking) leaves the second's.
        var properties = p.Element(w + "pPr");
        var ownMark = properties?.Element(w + "rPr");
        ownMark?.Remove();
        properties?.Element(w + "sectPr")?.Remove();
        var ownChange = properties?.Element(w + "pPrChange");
        ownChange?.Remove();
        var taken = q.Element(w + "pPr")?.Elements().Where(e => e.Name.LocalName is "rPr" or "sectPr").Select(e => new XElement(e)).ToList() ?? [];
        if (backward)
        {
            static bool Revision(XElement e) => e.Name.LocalName is "ins" or "del" or "moveFrom" or "moveTo";
            var mark = new XElement(w + "rPr", (taken.FirstOrDefault(e => e.Name.LocalName == "rPr")?.Elements().Where(Revision) ?? [])
                .Concat(ownMark?.Elements().Where(e => !Revision(e)) ?? []).Select(e => new XElement(e)));
            taken.RemoveAll(e => e.Name.LocalName == "rPr");
            if (mark.HasElements)
                taken.Insert(0, mark);
        }
        if (tracking != null && (ownChange ?? q.Element(w + "pPr")?.Element(w + "pPrChange")) is { } kept)
            taken.Add(new XElement(kept));
        else if (keepChange && ownChange != null)
            taken.Add(new XElement(ownChange));
        if (taken.Count > 0)
        {
            if (properties == null)
                p.AddFirst(properties = new XElement(w + "pPr"));
            if (properties.Element(w + "pPrChange") is { } change)
                change.AddBeforeSelf(taken);
            else
                properties.Add(taken);
        }
        var content = q.Nodes().Where(n => n is not XElement { Name.LocalName: "pPr" }).ToList();
        foreach (var node in marks.Concat(content))
            node.Remove();
        p.Add(marks, content);
        return (stretch.Spliced([(start, end, PartText.Xml(p))]), true);
    }

    /// <summary>
    /// Page setup given to a section (see SectionFormatting): its properties as the document read them (a paragraph's
    /// w:sectPr or the body's own, <paramref name="sectPr"/>), found in the stretch and set; where the body has none of its
    /// own, one made after the stretch's last child (which the body's last is then). As a tracked change the properties
    /// it had (but for its headers and footers) are kept in a w:sectPrChange. Returns the stretch's new text.
    /// </summary>
    /// <exception cref="NotSupportedException">The section's properties are not in the stretch; nothing changes.</exception>
    public static string Format(Stretch stretch, XElement? sectPr, SectionFormatting format, Tracking? tracking = null)
    {
        var (properties, written) = Section(stretch, sectPr);
        Format(properties, format, tracking);
        return written();
    }

    /// <summary>
    /// Header and footer references put into a section's properties (see WordDocument.Header), after those it has, before
    /// its other properties; a missing w:sectPr of the body made as Format makes it. Returns the stretch's new text.
    /// </summary>
    /// <exception cref="NotSupportedException">The section's properties are not in the stretch; nothing changes.</exception>
    public static string AddReferences(Stretch stretch, XElement? sectPr, IReadOnlyList<XElement> references)
    {
        var (properties, written) = Section(stretch, sectPr);
        if (properties.Elements().LastOrDefault(e => e.Name.LocalName is "headerReference" or "footerReference") is { } last)
            last.AddAfterSelf(references);
        else
            properties.AddFirst(references);
        return written();
    }

    /// <summary>A section's reference to its header (with <paramref name="footer"/> its footer) of a kind taken away (see WordDocument.LinkToPrevious). Returns the stretch's new text.</summary>
    /// <exception cref="NotSupportedException">The section's properties are not in the stretch; nothing changes.</exception>
    public static string RemoveReference(Stretch stretch, XElement sectPr, string kind, bool footer)
    {
        var (properties, written) = Section(stretch, sectPr);
        var w = properties.Name.Namespace;
        foreach (var reference in properties.Elements(w + (footer ? "footerReference" : "headerReference")).Where(r => ((string?)r.Attribute(w + "type") ?? "default") == kind).ToList())
            reference.Remove();
        return written();
    }

    /// <summary>
    /// What a section has of its own that only the first of its parts keeps where it is split in parts (see
    /// WordDocument.TurnTablePages): its header and footer references, its first page's own (w:titlePg), how it begins
    /// (w:type) and the number of its first page (w:pgNumType's start).
    /// </summary>
    static bool OwnOfSection(XElement e) => e.Name.LocalName is "headerReference" or "footerReference" or "titlePg" or "type";

    /// <summary>
    /// A section's properties (see Section) given what another section's have of their own (see OwnOfSection): with
    /// <paramref name="from"/> null they lose theirs, the section going on with the headers, footers and page numbers of
    /// those before it and beginning on a new page; else they take copies of the other's in their places. Returns the
    /// stretch's new text.
    /// </summary>
    /// <exception cref="NotSupportedException">The section's properties are not in the stretch; nothing changes.</exception>
    public static string TakeOwn(Stretch stretch, XElement? sectPr, XElement? from)
    {
        var (properties, written) = Section(stretch, sectPr);
        var w = properties.Name.Namespace;
        properties.Elements().Where(OwnOfSection).Remove();
        if (properties.Element(w + "pgNumType") is { } numbers)
        {
            numbers.Attribute(w + "start")?.Remove();
            if (!numbers.HasAttributes && !numbers.HasElements)
                numbers.Remove();
        }
        if (from != null)
        {
            var references = from.Elements().Where(e => e.Name.LocalName is "headerReference" or "footerReference").ToList();
            // The prefixes of the references' ids declared where they are not yet (a document of Word's namespace alone declares the
            // relationships' where its first reference stands).
            foreach (var space in references.SelectMany(e => e.Attributes()).Select(a => a.Name.Namespace).Where(n => n != XNamespace.None && n != w).Distinct())
            {
                if (properties.GetPrefixOfNamespace(space) == null)
                    properties.SetAttributeValue(XNamespace.Xmlns + (from.GetPrefixOfNamespace(space) ?? "r"), space.NamespaceName);
            }
            properties.AddFirst(references.Select(e => new XElement(e)));
            foreach (var own in from.Elements().Where(e => e.Name.LocalName is "titlePg" or "type"))
                Property(properties, own.Name.LocalName, SectionOrder).ReplaceWith(new XElement(own));
            if (from.Element(w + "pgNumType")?.Attribute(w + "start") is { } start)
                Property(properties, "pgNumType", SectionOrder).SetAttributeValue(w + "start", start.Value);
        }
        return written();
    }

    /// <summary>
    /// A section's properties as the document read them (a paragraph's w:sectPr or the body's own) found in the stretch,
    /// or where the body has none, one made after the stretch's last child (which the body's last is then); and how the
    /// stretch's new text is written once they are changed.
    /// </summary>
    static (XElement Properties, Func<string> Written) Section(Stretch stretch, XElement? sectPr)
    {
        var body = stretch.Xml.Root!.Elements().First();
        if (sectPr == null)
        {
            var last = body.Elements().Last();
            var made = new XElement(body.Name.Namespace + "sectPr");
            last.AddAfterSelf(made);
            return (made, () => stretch.Written([(last, [last, made])]));
        }
        var properties = stretch.Find(sectPr) ?? throw new NotSupportedException("The section's properties are not in the stretch.");
        var top = properties.AncestorsAndSelf().First(e => e.Parent == body);
        return (properties, () => stretch.Written([(top, [top])]));
    }

    static void Format(XElement properties, SectionFormatting format, Tracking? tracking)
    {
        var w = properties.Name.Namespace;
        if (tracking != null && properties.Element(w + "sectPrChange") == null)
        {
            var change = tracking.Mark(w, "sectPrChange");
            change.Add(new XElement(w + "sectPr", properties.Elements().Where(e => e.Name.LocalName is not ("headerReference" or "footerReference"))
                .Select(e => new XElement(e))));
            properties.Add(change);
        }
        XElement Set(string name) => Property(properties, name, SectionOrder);
        // What a section is without them (a page upright, numbers going on in decimals, one column, its text at the top,
        // beginning on a new page) is not written.
        void Unset(string name) => properties.Element(w + name)?.Remove();
        double Of(XElement element, string name) => double.TryParse((string?)element.Attribute(w + name), System.Globalization.NumberStyles.Float,
            System.Globalization.CultureInfo.InvariantCulture, out var said) ? said : 0;
        // How wide the section's text is, in twentieths of a point.
        double Room() => properties.Element(w + "pgSz") is { } page && properties.Element(w + "pgMar") is { } margins
            ? Of(page, "w") - Of(margins, "left") - Of(margins, "right") - Of(margins, "gutter") : 0;
        var room = Room();
        if (format.PageWidth != null || format.PageHeight != null || format.Orientation != null)
        {
            var size = Set("pgSz");
            if (format.PageWidth is { } width)
            {
                size.SetAttributeValue(w + "w", Twips(width));
                size.SetAttributeValue(Wml.Own + "w", null);
            }
            if (format.PageHeight is { } height)
            {
                size.SetAttributeValue(w + "h", Twips(height));
                size.SetAttributeValue(Wml.Own + "h", null);
            }
            if (format.Orientation is { } orientation)
                size.SetAttributeValue(w + "orient", orientation == "landscape" ? "landscape" : null);
        }
        if (format.Top != null || format.Bottom != null || format.Left != null || format.Right != null || format.Header != null || format.Footer != null
            || format.Gutter != null)
        {
            var margins = Set("pgMar");
            foreach (var (name, value) in new[] { ("top", format.Top), ("right", format.Right), ("bottom", format.Bottom), ("left", format.Left),
                ("header", format.Header), ("footer", format.Footer), ("gutter", format.Gutter) })
            {
                if (value is { } points)
                    margins.SetAttributeValue(w + name, Twips(points));
            }
        }
        // Columns with widths of their own that fill the text's width fill the new one too, their distances as they were.
        if (format.Columns == null && format.ColumnWidths == null && Room() is > 0 and var wide && Math.Abs(wide - room) > 0.5
            && properties.Element(w + "cols") is { } uneven && (string?)uneven.Attribute(w + "equalWidth") is "0" or "false" or "off" && uneven.Elements(w + "col").ToList() is { Count: > 1 } parts)
        {
            var between = parts.Take(parts.Count - 1).Sum(c => Of(c, "space"));
            var texts = parts.Sum(c => Of(c, "w"));
            if (texts > 0 && wide > between && Math.Abs(texts + between - room) < 20)
                foreach (var part in parts)
                    part.SetAttributeValue(w + "w", Twips(Of(part, "w") * (wide - between) / texts / 20));
        }
        if (format.Columns != null || format.ColumnSpace != null || format.ColumnLine != null || format.ColumnWidths != null)
        {
            var columns = Set("cols");
            if (format.Columns is { } count)
            {
                columns.SetAttributeValue(w + "num", count > 1 ? count.ToString(System.Globalization.CultureInfo.InvariantCulture) : null);
                columns.Attribute(w + "equalWidth")?.Remove();
                columns.Elements(w + "col").Remove();
            }
            if (format.ColumnSpace is { } space)
                columns.SetAttributeValue(w + "space", Twips(space));
            if (format.ColumnLine is { } line)
                columns.SetAttributeValue(w + "sep", line ? "1" : null);
            // Widths of their own as Word's Columns dialog writes them: equalWidth 0, a w:col each with its width and the space after it.
            if (format.ColumnWidths is { } widths)
            {
                columns.Attribute(w + "equalWidth")?.Remove();
                columns.Elements(w + "col").Remove();
                if (widths.Count > 1)
                {
                    var after = (string?)columns.Attribute(w + "space") ?? "720";
                    columns.SetAttributeValue(w + "num", widths.Count.ToString(System.Globalization.CultureInfo.InvariantCulture));
                    columns.SetAttributeValue(w + "equalWidth", "0");
                    columns.Add(widths.Select(width => new XElement(w + "col", new XAttribute(w + "w", Twips(width)), new XAttribute(w + "space", after))));
                }
            }
        }
        // Notes numbered as Word's Footnote and Endnote dialog writes it for a section: the format, the start and the restart where they are
        // not the kind's own (decimal footnotes, lower roman endnotes, from 1, on through the document), the notes' place kept.
        foreach (var (name, numbering, plain) in new[] { ("footnotePr", format.Footnotes, "decimal"), ("endnotePr", format.Endnotes, "lowerRoman") })
        {
            if (numbering == null)
                continue;
            var notes = Set(name);
            notes.Elements().Where(e => e.Name.LocalName is "numFmt" or "numStart" or "numRestart").Remove();
            if (numbering.Format != plain)
                notes.Add(new XElement(w + "numFmt", new XAttribute(w + "val", numbering.Format)));
            if (numbering.Start != 1)
                notes.Add(new XElement(w + "numStart", new XAttribute(w + "val", numbering.Start.ToString(System.Globalization.CultureInfo.InvariantCulture))));
            if (numbering.Restart != "continuous")
                notes.Add(new XElement(w + "numRestart", new XAttribute(w + "val", numbering.Restart)));
            if (!notes.HasElements && !notes.HasAttributes)
                notes.Remove();
        }
        if (format.Start is { } start)
        {
            if (start == "nextPage")
                Unset("type");
            else
                Set("type").SetAttributeValue(w + "val", start);
        }
        if (format.TitlePage is { } title)
        {
            if (title)
                Set("titlePg").Attribute(w + "val")?.Remove();
            else
                Unset("titlePg");
        }
        if (format.VerticalAlign is { } align)
        {
            if (align == "top")
                Unset("vAlign");
            else
                Set("vAlign").SetAttributeValue(w + "val", align);
        }
        if (format.Border is { } border)
        {
            if (border.Kind == "none")
                Unset("pgBorders");
            else
            {
                // Every side alike, as the Box setting of Word's Page Borders writes them: widths in eighths of a point (2 to 96), an art
                // border's in points (1 to 31), the distance in points (up to 31).
                var borders = Set("pgBorders");
                borders.RemoveAll();
                if (border.FromPage)
                    borders.SetAttributeValue(w + "offsetFrom", "page");
                var size = (Layout.ArtBorders.Names.Contains(border.Kind) ? Math.Clamp((int)Math.Round(border.Width), 1, 31)
                    : Math.Clamp((int)Math.Round(border.Width * 8), 2, 96)).ToString(System.Globalization.CultureInfo.InvariantCulture);
                var space = Math.Clamp((int)Math.Round(border.Space), 0, 31).ToString(System.Globalization.CultureInfo.InvariantCulture);
                foreach (var side in new[] { "top", "left", "bottom", "right" })
                {
                    var line = new XElement(w + side, new XAttribute(w + "val", border.Kind), new XAttribute(w + "sz", size), new XAttribute(w + "space", space),
                        new XAttribute(w + "color", border.Color ?? "auto"));
                    if (border.Shadow)
                        line.SetAttributeValue(w + "shadow", "1");
                    borders.Add(line);
                }
            }
        }
        // Line numbers as Word's Line Numbers writes them: every so many lines, restarting so (its default, every page, unsaid).
        if (format.LineNumbers is { } counted)
        {
            if (counted.CountBy <= 0)
                Unset("lnNumType");
            else
            {
                var numbering = Set("lnNumType");
                numbering.RemoveAttributes();
                numbering.SetAttributeValue(w + "countBy", counted.CountBy.ToString(System.Globalization.CultureInfo.InvariantCulture));
                if (counted.Restart is "newSection" or "continuous")
                    numbering.SetAttributeValue(w + "restart", counted.Restart);
            }
        }
        if (format.PageNumberStart != null || format.PageNumberFormat != null)
        {
            var numbers = Set("pgNumType");
            if (format.PageNumberStart is { } first)
                numbers.SetAttributeValue(w + "start", first >= 0 ? first.ToString(System.Globalization.CultureInfo.InvariantCulture) : null);
            if (format.PageNumberFormat is { } numberFormat)
                numbers.SetAttributeValue(w + "fmt", numberFormat == "decimal" ? null : numberFormat);
            if (!numbers.HasAttributes && !numbers.HasElements)
                numbers.Remove();
        }
    }

    /// <summary>The order of the section properties in w:sectPr (CT_SectPr): headers and footers first, a change of them last.</summary>
    static readonly string[] SectionOrder =
    [
        "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType",
        "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
    ];

    /// <summary>The order of the run properties in w:rPr (CT_ParaRPr, EG_RPrBase): a mark's revisions first.</summary>
    static readonly string[] RunOrder =
    [
        "ins", "del", "moveFrom", "moveTo", "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow",
        "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight",
        "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
    ];

    /// <summary>The order of the paragraph properties in w:pPr (CT_PPr): the mark's run properties, the section and a change of them last.</summary>
    static readonly string[] ParagraphOrder =
    [
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
        "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
        "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
        "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
    ];

    /// <summary>
    /// The child of a properties element (w:rPr, w:pPr) with a name, made where there is none in its place by the
    /// schema's order: before the first child that comes after it, elements of other namespaces (extensions, which come
    /// after the schema's own) and a change of the properties (w:rPrChange, w:pPrChange) counting as after it. Where the
    /// element has it twice (docx/external/libreoffice/extras-uiwriter/tdf147199: two w:sz, the reader takes the last),
    /// the others go.
    /// </summary>
    static XElement Property(XElement properties, string name, string[] order)
    {
        var w = properties.Name.Namespace;
        if (properties.Element(w + name) is { } found)
        {
            foreach (var twice in properties.Elements(w + name).Skip(1).ToList())
                twice.Remove();
            return found;
        }
        var rank = Array.IndexOf(order, name);
        var made = new XElement(w + name);
        if (properties.Elements().FirstOrDefault(e => e.Name.Namespace != w || e.Name.LocalName is "rPrChange" or "pPrChange" || Array.IndexOf(order, e.Name.LocalName) > rank) is { } after)
            after.AddBeforeSelf(made);
        else
            properties.Add(made);
        return made;
    }

    /// <summary>The properties element (w:rPr of a run, w:pPr of a paragraph) an element begins with, made where it has none.</summary>
    static XElement Properties(XElement element, string name) =>
        element.Element(element.Name.Namespace + name) ?? Made(element, element.Name.Namespace + name);

    static XElement Made(XElement parent, XName name)
    {
        var made = new XElement(name);
        parent.AddFirst(made);
        return made;
    }

    /// <summary>A length in points as twentieths of a point (twips).</summary>
    static string Twips(double points) => ((int)Math.Round(points * 20)).ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>
    /// Character formatting given to a stretch of a paragraph's text (see TextFormatting): the runs that hold it split
    /// where it begins and ends, each run within it formatted, a field the layout computes with all its runs (begin to
    /// end); bold and italic against what <paramref name="styled"/> gives of an inline's run (its format from its styles
    /// alone). Returns the stretch's new text.
    /// </summary>
    public static string Format(Stretch stretch, ParagraphBlock paragraph, int offset, int length, TextFormatting format, Tracking? tracking = null,
        Func<Inline, RunFormat?>? styled = null)
    {
        if (offset < paragraph.TextOffset || length < 0 || offset + length > ParagraphText.End(paragraph))
            throw new ArgumentOutOfRangeException(nameof(offset), "The range is not in the paragraph's text.");
        Between(paragraph, offset);
        Between(paragraph, offset + length);
        var parts = Parts(stretch, paragraph);
        var end = offset + length;
        var runs = new List<(XElement Run, Inline Inline)>();
        var touched = new HashSet<XElement>();
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var (s, e) = (at, at + ParagraphText.Length(inline));
            at = e;
            if (e == s || e <= offset || s >= end)
                continue;
            if (IsField(inline) && stretch.Find(inline.Xml) is { } begin && In(begin, parts) && FieldRuns(begin, PartOf(begin, parts)) is { } field)
            {
                runs.AddRange(field.Select(run => (run, (Inline)inline)));
                continue;
            }
            if (inline is MathInline && stretch.Find(inline.Xml) is { } equation && In(equation, parts))
            {
                MathStyled(equation, format);
                touched.Add(PartOf(equation, parts));
                continue;
            }
            var text = inline is TextInline { Xml.Name.LocalName: "t" } t ? t : null;
            var element = text != null ? TextOf(stretch, inline, parts) : inline is RubyInline or MathInline ? null : stretch.Find(inline.Xml) is { } found ? RunChild(found) : null;
            if (element == null || !In(element, parts) || element.Parent is not { Name.LocalName: "r" })
                throw new NotSupportedException($"The range holds what cannot be formatted so ({inline.GetType().Name}).");
            if (text != null)
            {
                // The part of the text within the range in a w:t of its own.
                var (from, to) = (Math.Max(offset, s) - s, Math.Min(end, e) - s);
                if (to < text.Text.Length)
                    Cut(element, to);
                if (from > 0)
                    element = Cut(element, from);
            }
            // In a run of its own.
            SplitBefore(element);
            if (element.ElementsAfterSelf().FirstOrDefault() is { } next)
                SplitBefore(next);
            runs.Add((element.Parent!, inline));
        }
        foreach (var (run, inline) in runs.DistinctBy(r => r.Run))
            Format(run, format, tracking, styled?.Invoke(inline));
        return stretch.Written(parts.Where(p => touched.Contains(p) || runs.Any(r => r.Run.Ancestors().Contains(p))).Select(p => (p, (IEnumerable<XElement>)[p])));
    }

    /// <summary>
    /// Bold and italic set on an equation: the math style of its runs (m:sty: italic where it has none), which keeps a run's w:rPr as it is and
    /// which Word records as no tracked change (measured in Word 365 by COM, scratchpad b9/keys2.vbs: of "Text x+y more", all of it
    /// made bold leaves x+y m:sty bi); runs of normal text (m:nor) take none.
    /// </summary>
    static void MathStyled(XElement equation, TextFormatting format)
    {
        if (format.Bold == null && format.Italic == null)
            return;
        var m = equation.Name.Namespace;
        foreach (var run in equation.DescendantsAndSelf(m + "r"))
        {
            var properties = run.Element(m + "rPr");
            if (properties?.Element(m + "nor") != null)
                continue;
            var style = properties?.Element(m + "sty");
            var had = (string?)style?.Attribute(m + "val") ?? "i";
            var (bold, italic) = (format.Bold ?? had is "b" or "bi", format.Italic ?? had is "i" or "bi");
            var now = bold ? italic ? "bi" : "b" : italic ? "i" : "p";
            if (now == had)
                continue;
            if (now == "i")
            {
                style!.Remove();
                if (properties is { HasElements: false })
                    properties.Remove();
                continue;
            }
            if (properties == null)
                run.AddFirst(properties = new XElement(m + "rPr"));
            if (style != null)
                style.SetAttributeValue(m + "val", now);
            else
            {
                // (After what comes before it in m:rPr, m:lit and m:scr.)
                var made = new XElement(m + "sty", new XAttribute(m + "val", now));
                if (properties.Elements().LastOrDefault(e => e.Name.LocalName is "lit" or "scr") is { } before)
                    before.AddAfterSelf(made);
                else
                    properties.AddFirst(made);
            }
        }
    }

    /// <summary>A w:t cut in two at a place in its text (as the reader reads it); returns the second half, after it in its run.</summary>
    static XElement Cut(XElement t, int at)
    {
        var value = ReadText(t);
        var rest = new XElement(t);
        SetText(t, value[..at]);
        SetText(rest, value[at..]);
        t.AddAfterSelf(rest);
        return rest;
    }

    /// <summary>A run split before one of its children: that child and what follows it go into a run of their own after it, with the same properties.</summary>
    static void SplitBefore(XElement child)
    {
        var run = child.Parent!;
        if (!child.ElementsBeforeSelf().Any(e => e.Name.LocalName != "rPr"))
            return;
        var w = run.Name.Namespace;
        var second = new XElement(run.Name, run.Attributes(), run.Element(w + "rPr") is { } properties ? new XElement(properties) : null);
        var moved = child.NodesAfterSelf().Prepend(child).ToList();
        foreach (var node in moved)
            node.Remove();
        second.Add(moved);
        run.AddAfterSelf(second);
    }

    /// <summary>
    /// The runs of a field the layout computes: a w:fldSimple's, or a complex field's from its begin to its end, which
    /// stand in its paragraph; null where it does not end there.
    /// </summary>
    static List<XElement>? FieldRuns(XElement begin, XElement p)
    {
        var w = begin.Name.Namespace;
        if (begin.Name.LocalName == "fldSimple")
            return [.. begin.Descendants(w + "r").Where(r => ParagraphOf(r) == p)];
        if (begin.Parent is not { Name.LocalName: "r" } first || (string?)begin.Attribute(w + "fldCharType") != "begin")
            return null;
        var runs = new List<XElement>();
        var depth = 0;
        foreach (var run in p.Descendants(w + "r").Where(r => ParagraphOf(r) == p).SkipWhile(r => r != first))
        {
            runs.Add(run);
            foreach (var c in run.Elements(w + "fldChar"))
                depth += (string?)c.Attribute(w + "fldCharType") switch { "begin" => 1, "end" => -1, _ => 0 };
            if (depth == 0)
                return runs;
        }
        return null;
    }

    /// <summary>
    /// Character formatting set on a run's properties, as Word's buttons set it (see TextFormatting); bold and italic
    /// against the format <paramref name="styled"/> its styles alone give it, where known; as a tracked change the
    /// properties it had kept in a w:rPrChange (the first change's, where it has one).
    /// </summary>
    static void Format(XElement run, TextFormatting format, Tracking? tracking, RunFormat? styled = null)
    {
        var w = run.Name.Namespace;
        var properties = Properties(run, "rPr");
        if (tracking != null && properties.Element(w + "rPrChange") == null)
        {
            var change = tracking.Mark(w, "rPrChange");
            change.Add(new XElement(w + "rPr", properties.Elements().Select(e => new XElement(e))));
            properties.Add(change);
        }
        void Set(string name, string? value, params string[] taken)
        {
            var e = Property(properties, name, RunOrder);
            e.SetAttributeValue(w + "val", value);
            // What an OpenDocument text said beyond Word's words goes with the value it was said of.
            e.Attributes().Where(a => a.Name.Namespace == Wml.Own).Remove();
            foreach (var attribute in taken)
                e.Attribute(w + attribute)?.Remove();
        }
        // A toggle the styles give already the run has no more of its own, any other it has (measured in Word 365 by COM,
        // the ribbon's Bold button: off on direct bold takes w:b and w:bCs away, on the character style Strong or a bold
        // paragraph style it writes them 0; on plain text both, on where the styles make the text bold nothing).
        void Toggle(string name, bool value, bool? styles)
        {
            if (styles == value)
                properties.Element(w + name)?.Remove();
            else
                Set(name, value ? null : "0");
        }
        if (format.Bold is { } bold)
        {
            Toggle("b", bold, styled?.Bold);
            Toggle("bCs", bold, styled?.BoldComplex);
        }
        if (format.Italic is { } italic)
        {
            Toggle("i", italic, styled?.Italic);
            Toggle("iCs", italic, styled?.ItalicComplex);
        }
        if (format.Underline is { } underline)
            Set("u", underline);
        if (format.Size is { } size)
        {
            var half = ((int)Math.Round(size * 2)).ToString(System.Globalization.CultureInfo.InvariantCulture);
            Set("sz", half);
            Set("szCs", half);
        }
        if (format.Font is { } font)
        {
            var fonts = Property(properties, "rFonts", RunOrder);
            foreach (var slot in new[] { "ascii", "hAnsi", "eastAsia", "cs" })
                fonts.SetAttributeValue(w + slot, font);
            foreach (var theme in new[] { "asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme" })
                fonts.Attribute(w + theme)?.Remove();
        }
        if (format.Color is { } color)
            Set("color", color, "themeColor", "themeTint", "themeShade");
        if (format.Highlight is { } highlight)
            Set("highlight", highlight);
        // What the styles do not give goes when it is taken away, what they give is written as none (measured in Word 365 by COM:
        // StrikeThrough, Superscript, AllCaps and Spacing set and taken back on plain text and on a character style that has them).
        if (format.Strike is { } strike)
        {
            Toggle("strike", strike, styled?.Strike ?? false);
            Toggle("dstrike", false, styled?.DoubleStrike ?? false);
        }
        if (format.Capitals is { } capitals)
        {
            if (capitals is not ("all" or "small" or "none"))
                throw new ArgumentException($"No capitals are called {capitals}.", nameof(format));
            Toggle("caps", capitals == "all", styled?.Caps ?? false);
            Toggle("smallCaps", capitals == "small", styled?.SmallCaps ?? false);
        }
        if (format.VerticalAlign is { } align)
        {
            if (align is not ("superscript" or "subscript" or "baseline"))
                throw new ArgumentException($"No place of letters is called {align}.", nameof(format));
            if (align == (styled?.VerticalAlign ?? "baseline"))
                properties.Element(w + "vertAlign")?.Remove();
            else
                Set("vertAlign", align);
        }
        if (format.Spacing is { } spacing)
        {
            if (spacing is not (>= -1584 and <= 1584))
                throw new ArgumentOutOfRangeException(nameof(format), spacing, "Letters stand at most 1584 points apart.");
            if (spacing == (styled?.Spacing ?? 0))
                properties.Element(w + "spacing")?.Remove();
            else
                Set("spacing", Twips(spacing));
        }
        if (format.Style is { Length: 0 })
            properties.Element(w + "rStyle")?.Remove();
        else if (format.Style is { } style)
            Set("rStyle", style);
        if (!properties.HasElements && !properties.HasAttributes)
            properties.Remove();
    }

    /// <summary>
    /// Paragraph formatting given to a paragraph (see ParagraphFormatting): in a Strict document's names (start and end
    /// for left and right), and in the names its indents have. Indents and spacing in points stand where indents in
    /// characters, spacing in lines or automatic spacing (of HTML) would stand over them: those, where the paragraph has
    /// them (of its own, of its style or its list, 0 too, which keeps a style's away), are set to 0, as Word sets them.
    /// A paragraph the reader joined from several gets it in all its parts (measured in Word 365 by COM: centering with
    /// the cursor in the first of two paragraphs joined by a deleted mark centers both). Returns the stretch's new text.
    /// </summary>
    public static string Format(Stretch stretch, ParagraphBlock paragraph, ParagraphFormatting format, Tracking? tracking = null)
    {
        var parts = Parts(stretch, paragraph);
        Whole(stretch, paragraph, parts);
        foreach (var p in parts)
            Format(p, paragraph, format, tracking);
        return stretch.Written(parts.Select(p => (p, (IEnumerable<XElement>)[p])));
    }

    static void Format(XElement p, ParagraphBlock paragraph, ParagraphFormatting format, Tracking? tracking)
    {
        var w = p.Name.Namespace;
        var strict = w != Wml.W;
        var properties = Properties(p, "pPr");
        // As a tracked change the properties it had (but for its mark's and its section) are kept in a w:pPrChange.
        if (tracking != null && properties.Element(w + "pPrChange") == null)
        {
            var change = tracking.Mark(w, "pPrChange");
            change.Add(new XElement(w + "pPr", properties.Elements().Where(e => e.Name.LocalName is not ("rPr" or "sectPr")).Select(e => new XElement(e))));
            properties.Add(change);
        }
        if (format.Style is { Length: 0 })
            properties.Element(w + "pStyle")?.Remove();
        else if (format.Style is { } style)
            Property(properties, "pStyle", ParagraphOrder).SetAttributeValue(w + "val", style);
        // The list: its level before its numbering instance, as w:numPr has them (CT_NumPr).
        if (format.List is { Length: 0 })
            properties.Element(w + "numPr")?.Remove();
        else if (format.List != null || format.ListLevel != null)
        {
            var numPr = Property(properties, "numPr", ParagraphOrder);
            if (format.ListLevel is { } level)
            {
                if (numPr.Element(w + "ilvl") is not { } ilvl)
                    numPr.AddFirst(ilvl = new XElement(w + "ilvl"));
                ilvl.SetAttributeValue(w + "val", level.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
            if (format.List is { } list)
            {
                if (numPr.Element(w + "numId") is not { } numId)
                {
                    numId = new XElement(w + "numId");
                    if (numPr.Element(w + "ilvl") is { } before)
                        before.AddAfterSelf(numId);
                    else
                        numPr.AddFirst(numId);
                }
                numId.SetAttributeValue(w + "val", list);
            }
        }
        if (format.Alignment is { } alignment)
            Property(properties, "jc", ParagraphOrder).SetAttributeValue(w + "val", strict ? alignment switch { "left" => "start", "right" => "end", _ => alignment } : alignment);
        if (format.Left != null || format.Right != null || format.FirstLine != null)
        {
            var ind = Property(properties, "ind", ParagraphOrder);
            var (left, right) = strict || ind.Attribute(w + "start") != null || ind.Attribute(w + "end") != null ? ("start", "end") : ("left", "right");
            var had = paragraph.Format;
            if (format.Left is { } l)
            {
                ind.SetAttributeValue(w + left, Twips(l));
                ind.SetAttributeValue(w + (left + "Chars"), had.LeftChars != null ? "0" : null);
            }
            if (format.Right is { } r)
            {
                ind.SetAttributeValue(w + right, Twips(r));
                ind.SetAttributeValue(w + (right + "Chars"), had.RightChars != null ? "0" : null);
            }
            // A first line in characters stands over one in twips, and a hanging one makes the left one count in
            // characters too (see ParagraphFormat.ApplyCharacterUnits): with a left indent given, the first line keeps
            // where it stood, in twips.
            if ((format.FirstLine ?? (format.Left != null && had.FirstLineChars is not (null or 0) ? had.FirstLine ?? 0 : null)) is { } first)
            {
                ind.SetAttributeValue(w + (first >= 0 ? "firstLine" : "hanging"), Twips(Math.Abs(first)));
                ind.Attribute(w + (first >= 0 ? "hanging" : "firstLine"))?.Remove();
                ind.Attribute(w + "hangingChars")?.Remove();
                ind.SetAttributeValue(w + "firstLineChars", had.FirstLineChars != null ? "0" : null);
            }
        }
        if (format.Before != null || format.After != null || format.Lines != null || format.LinesAtLeast != null || format.LinesExactly != null)
        {
            var spacing = Property(properties, "spacing", ParagraphOrder);
            var had = paragraph.Format;
            if (format.Before is { } before)
            {
                spacing.SetAttributeValue(w + "before", Twips(before));
                spacing.SetAttributeValue(w + "beforeLines", had.BeforeLines != null ? "0" : null);
                spacing.SetAttributeValue(w + "beforeAutospacing", had.BeforeAuto != null ? "0" : null);
            }
            if (format.After is { } after)
            {
                spacing.SetAttributeValue(w + "after", Twips(after));
                spacing.SetAttributeValue(w + "afterLines", had.AfterLines != null ? "0" : null);
                spacing.SetAttributeValue(w + "afterAutospacing", had.AfterAuto != null ? "0" : null);
            }
            if (format.Lines is { } lines)
            {
                spacing.SetAttributeValue(w + "line", ((int)Math.Round(lines * 240)).ToString(System.Globalization.CultureInfo.InvariantCulture));
                spacing.SetAttributeValue(w + "lineRule", "auto");
            }
            if (format.LinesAtLeast is { } least)
            {
                spacing.SetAttributeValue(w + "line", Twips(least));
                spacing.SetAttributeValue(w + "lineRule", "atLeast");
            }
            if (format.LinesExactly is { } exactly)
            {
                spacing.SetAttributeValue(w + "line", Twips(exactly));
                spacing.SetAttributeValue(w + "lineRule", "exact");
            }
        }
    }

    /// <summary>
    /// Replace as a tracked change (see Tracking), as Word makes it with Track Changes on: the text of the range deleted
    /// (each run of it in a w:del, its w:t as w:delText; what the author inserted goes away outright), the new text
    /// inserted after it in a w:ins, in the format of the text before it, or into the author's insertion it continues.
    /// </summary>
    static string ReplaceTracked(Stretch stretch, ParagraphBlock paragraph, int offset, int length, string text, Tracking tracking, List<XElement> held)
    {
        var parts = Parts(stretch, paragraph);
        var end = offset + length;
        var deleted = new List<XElement>();
        // The element the new text follows (the last of the range, else the text before the place), the one it goes
        // before, and the author's inserted text it goes into.
        XElement? before = null, after = null;
        (XElement T, int Index)? continued = null;
        (XElement Node, bool After, XElement? Format)? beside = null;
        var at = paragraph.TextOffset;
        foreach (var inline in paragraph.Content)
        {
            var (s, e) = (at, at + ParagraphText.Length(inline));
            at = e;
            if (e == s)
                continue;
            if (inline.Placeholder is { } shown)
            {
                if (s >= offset && after == null)
                    after = stretch.Find(shown);
                continue;
            }
            var t = TextOf(stretch, inline, parts);
            var within = Math.Max(s, offset) < Math.Min(e, end);
            if (t == null && Foreign(stretch, inline, parts))
            {
                if (within || text.Length > 0 && s < offset && offset <= e)
                    throw new NotSupportedException("The range reaches into content shown from elsewhere (a placeholder).");
                continue;
            }
            if (t != null)
            {
                var length0 = ((TextInline)inline).Text.Length;
                if (within)
                {
                    // The part within the range in a run of its own.
                    var (from, to) = (Math.Max(offset, s) - s, Math.Min(end, e) - s);
                    if (to < length0)
                        Cut(t, to);
                    if (from > 0)
                        t = Cut(t, from);
                    SplitBefore(t);
                    if (t.ElementsAfterSelf().FirstOrDefault() is { } rest)
                        SplitBefore(rest);
                    deleted.Add(t.Parent!);
                    before = t;
                }
                else if (length == 0 && s <= offset && offset <= e)
                {
                    // At the edge of a link or of a field's result it goes beside that (see Outside).
                    if (text.Length > 0 && beside == null && continued == null && (e == offset || before == null && s == offset))
                        beside = Outside(t, atEnd: e == offset);
                    // At the place: into the author's insertion, else after the text before it (cut there).
                    if (t.Ancestors().FirstOrDefault(IsRevision) is { Name.LocalName: "ins" } ins && tracking.Own(ins))
                        continued ??= (t, offset - s);
                    else if (offset == s)
                        after ??= t;
                    else
                    {
                        if (offset < e)
                            Cut(t, offset - s);
                        before = t;
                    }
                }
                else if (e <= offset)
                    before = t;
                else if (after == null && s >= end)
                    after = t;
            }
            else if (within && FieldParts(stretch, inline, parts) is { } field)
            {
                // A whole field in deletions, a simple one as the complex field it stands for (measured in Word 365 by COM,
                // scratchpad b9/fieldedit2.vbs: Backspace twice or selected and deleted, complex and simple alike).
                if (field is [{ Name.LocalName: "fldSimple" } simple] && Complex(simple) is var begin)
                    field = FieldRuns(begin, ParagraphOf(begin)) ?? throw new NotSupportedException("The field does not end where it begins.");
                deleted.AddRange(field);
                before = field[^1].Elements().Last();
            }
            else if (within)
            {
                if (!Removable(inline) || stretch.Find(inline.Xml) is not { } found || !In(found, parts) || RunChild(found) is not { Parent.Name.LocalName: "r" } element)
                    throw new NotSupportedException($"The range holds what cannot be taken away so ({inline.GetType().Name}).");
                SplitBefore(element);
                if (element.ElementsAfterSelf().FirstOrDefault() is { } rest)
                    SplitBefore(rest);
                deleted.Add(element.Parent!);
                before = element;
            }
            else if (s >= end && after == null)
            {
                after = stretch.Find(inline.Xml);
                if (inline is NoteReferenceInline && length == 0 && s == offset && text.Length > 0 && before == null && continued == null && beside == null && after is { Parent.Name.LocalName: "r" })
                    beside = BesideNote(SplitOut(after, after.Parent!), false);
            }
            else if (e == offset && Holder(stretch, inline, parts, last: true) is { } holder)
            {
                before = holder.Name.LocalName == "r" ? holder.Elements().Last() : holder;
                if (length == 0 && text.Length > 0)
                    beside = inline is NoteReferenceInline ? BesideNote(holder, true) : Behind(stretch, inline, parts);
            }
        }
        // A field the range holds whole is deleted whole, a simple one as the complex field it stands for (see Gone; Word, measured
        // in Word 365 by COM, scratchpad b9/linkover.vbs), but one typed over alone (see Replace); the text of a link in deletions in it, new
        // text after it.
        XElement? like = deleted.FirstOrDefault();
        if (length > 0)
        {
            foreach (var (s, _, element) in Shown(paragraph, inline => stretch.Find(inline.Xml)).Where(f => f.Start >= offset && f.End <= end && (text.Length == 0 || f.End - f.Start < length)).ToList())
            {
                if (element.Parent == null)
                    continue;
                if (element.Name.LocalName == "hyperlink")
                {
                    if (before != null && before.Ancestors().Contains(element))
                        before = element;
                    if (s == offset)
                        like = new XElement(element.Name.Namespace + "r");
                    continue;
                }
                if (deleted.Contains(element))
                    continue;
                var begin = element.Name.LocalName == "fldSimple" ? Complex(element) : element;
                var runs = FieldRuns(begin, ParagraphOf(begin)) ?? [];
                deleted.InsertRange(s == offset ? 0 : deleted.Count, runs.Where(run => !deleted.Contains(run)));
                if (runs.Count > 0 && text.Length > 0)
                {
                    before = runs[^1].Elements().Last();
                    if (s == offset)
                        like = runs[0];
                }
            }
        }
        // The new text first, while what it follows stands where it did; then the range deleted.
        var touched = new HashSet<XElement>(deleted.Select(run => PartOf(run, parts)));
        if (text.Length > 0)
        {
            if (beside is { } place)
                touched.Add(Put(place, NewRun(place.Node, place.Format, text), tracking));
            else if (continued is { } into)
            {
                var value = ReadText(into.T);
                touched.Add(PartOf(into.T, parts));
                SetContent(into.T, value[..into.Index] + text + value[into.Index..]);
            }
            else
                touched.Add(Inserted(parts, before, after, text, tracking, like));
        }
        foreach (var run in deleted)
            Deleted(run, tracking);
        foreach (var sdt in held)
        {
            touched.Add(PartOf(sdt, parts));
            ControlDeleted(sdt, tracking);
        }
        return stretch.Written(parts.Where(touched.Contains).Select(p => (p, (IEnumerable<XElement>)[p])));
    }

    /// <summary>Whether an element marks a tracked change around the runs in it.</summary>
    static bool IsRevision(XElement element) => element.Name.LocalName is "ins" or "del" or "moveFrom" or "moveTo";

    /// <summary>
    /// New text in a run of its own in a w:ins: after the run of the element before it, else before the run of the
    /// element after it, else at the end of the paragraph's last part; out of the changes around that run (split where
    /// the run does not end or begin them); in the format of the run it follows or precedes, else of the part's mark.
    /// Returns the part it went into.
    /// </summary>
    static XElement Inserted(List<XElement> parts, XElement? before, XElement? after, string text, Tracking tracking, XElement? like = null)
    {
        var p = before != null ? PartOf(before, parts) : after != null ? PartOf(after, parts) : parts[^1];
        var w = p.Name.Namespace;
        var beside = (like ?? before ?? after)?.AncestorsAndSelf(w + "r").FirstOrDefault();
        // A run beside without properties of its own gives none: the mark gives its own only where no run stands beside
        // (measured in Word 365 by COM: "XX" typed at the end of plain text before an italic mark, and at the start of
        // plain text before a bold one, is plain with changes tracked and without; the mark's gave tracked text typed
        // before a hidden mark that mark's w:vanish, found with scratchpad tb/jmprobe.vbs).
        var properties = beside != null ? beside.Element(w + "rPr") : p.Element(w + "pPr")?.Element(w + "rPr");
        var t = new XElement(w + "t");
        var ins = tracking.Mark(w, "ins");
        ins.Add(new XElement(w + "r", properties != null ? new XElement(w + "rPr", properties.Elements().Where(e => !IsRevision(e) && e.Name.LocalName != "rPrChange")) : null, t));
        SetContent(t, text);
        if (before?.AncestorsAndSelf(w + "r").FirstOrDefault() is { } previous)
        {
            if (before.ElementsAfterSelf().FirstOrDefault() is { } rest)
                SplitBefore(rest);
            Out(previous, tracking, after: true).AddAfterSelf(ins);
        }
        else if (before?.AncestorsAndSelf().FirstOrDefault(a => a.Parent == p) is { } standing)
            standing.AddAfterSelf(ins);
        else if (after?.AncestorsAndSelf(w + "r").FirstOrDefault() is { } next)
        {
            if (after.ElementsBeforeSelf().Any(e => e.Name.LocalName != "rPr"))
                SplitBefore(after);
            Out(after.Parent!, tracking, after: false).AddBeforeSelf(ins);
        }
        else if (after?.AncestorsAndSelf().FirstOrDefault(a => a.Parent == p) is { } holder)
            holder.AddBeforeSelf(ins);
        else
            p.Add(ins);
        return p;
    }

    /// <summary>
    /// A run taken out of the changes around it (w:ins, w:del) to put something beside it: each change split after it
    /// (or before it), the part that goes on in a copy of the change with an id of its own; the outermost change around
    /// it, or the run.
    /// </summary>
    static XElement Out(XElement run, Tracking tracking, bool after)
    {
        var place = run;
        while (place.Parent is { } change && IsRevision(change))
        {
            var others = (after ? place.NodesAfterSelf() : place.NodesBeforeSelf()).ToList();
            if (others.Any(n => n is XElement))
            {
                var part = tracking.Copy(change);
                foreach (var node in others)
                    node.Remove();
                part.Add(others);
                if (after)
                    change.AddAfterSelf(part);
                else
                    change.AddBeforeSelf(part);
            }
            place = change;
        }
        return place;
    }

    /// <summary>
    /// A run deleted as a tracked change: in the author's own insertion it goes away (and the insertion with it where
    /// nothing is left); else into a w:del of its own, its w:t as w:delText and w:instrText as w:delInstrText.
    /// </summary>
    static void Deleted(XElement run, Tracking tracking)
    {
        var w = run.Name.Namespace;
        if (run.Ancestors().FirstOrDefault(IsRevision) is { } change)
        {
            if (change.Name.LocalName is "del" or "moveFrom")
                return;
            if (change.Name.LocalName == "ins" && tracking.Own(change))
            {
                run.Remove();
                if (!change.Elements().Any())
                    change.Remove();
                return;
            }
        }
        foreach (var t in run.Elements(w + "t").ToList())
            t.Name = w + "delText";
        foreach (var instruction in run.Elements(w + "instrText").ToList())
            instruction.Name = w + "delInstrText";
        var del = tracking.Mark(w, "del");
        run.ReplaceWith(del);
        del.Add(run);
    }

    /// <summary>
    /// A paragraph given another's formatting as a tracked change (the second of two joined, see Join): the other's
    /// properties but for its mark's, its section and a change of them in place of its own, those it had kept in a
    /// w:pPrChange where it has none yet. Whether they differed (else it stays as it is).
    /// </summary>
    static bool Took(XElement q, XElement p, Tracking tracking)
    {
        var w = q.Name.Namespace;
        static bool Formatting(XElement e) => e.Name.LocalName is not ("rPr" or "sectPr" or "pPrChange");
        var given = p.Element(w + "pPr")?.Elements().Where(Formatting).ToList() ?? [];
        var had = q.Element(w + "pPr")?.Elements().Where(Formatting).ToList() ?? [];
        if (given.Count == had.Count && given.Zip(had).All(e => XNode.DeepEquals(e.First, e.Second)))
            return false;
        var properties = Properties(q, "pPr");
        if (properties.Element(w + "pPrChange") == null)
        {
            var change = tracking.Mark(w, "pPrChange");
            change.Add(new XElement(w + "pPr", had.Select(e => new XElement(e))));
            properties.Add(change);
        }
        foreach (var e in had)
            e.Remove();
        properties.AddFirst(given.Select(e => new XElement(e)));
        return true;
    }

    /// <summary>
    /// A paragraph's mark marked as a tracked change of a kind (ins, del) in its run properties, where they begin
    /// (CT_ParaRPr); an insertion takes the place of the changes the mark had (it is a new mark).
    /// </summary>
    static void Marked(XElement p, string kind, Tracking tracking)
    {
        var w = p.Name.Namespace;
        var mark = Property(Properties(p, "pPr"), "rPr", ParagraphOrder);
        if (kind == "ins")
        {
            foreach (var change in mark.Elements().Where(IsRevision).ToList())
                change.Remove();
            mark.AddFirst(tracking.Mark(w, kind));
        }
        else if (mark.Elements().LastOrDefault(IsRevision) is { } last)
            last.AddAfterSelf(tracking.Mark(w, kind));
        else
            mark.AddFirst(tracking.Mark(w, kind));
    }

    /// <summary>Whether a paragraph's mark is the author's own insertion (a tracked change).</summary>
    static bool OwnMark(XElement p, Tracking tracking) =>
        p.Element(p.Name.Namespace + "pPr")?.Element(p.Name.Namespace + "rPr")?.Elements(p.Name.Namespace + "ins").Any(tracking.Own) == true;

    /// <summary>Whether an element between paragraphs is a mark, which goes into a paragraph (a bookmark, a comment's range, a proofing mark).</summary>
    static bool IsMark(XElement element) =>
        element.Name.LocalName is "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd" or "permStart" or "permEnd" or "proofErr"
        || element.Name.LocalName.EndsWith("RangeStart", StringComparison.Ordinal) || element.Name.LocalName.EndsWith("RangeEnd", StringComparison.Ordinal);

    /// <summary>
    /// Checks that a paragraph's content was read from its parts (see Parts), bookmarks and other marks aside, which the
    /// reader moves into the paragraph after them.
    /// </summary>
    static void Whole(Stretch stretch, ParagraphBlock paragraph, List<XElement> parts)
    {
        if (paragraph.Content.Any(inline => ParagraphText.Length(inline) > 0 && Foreign(stretch, inline, parts)))
            throw new NotSupportedException("The paragraph holds content shown from elsewhere (a placeholder).");
    }

    /// <summary>
    /// Whether an inline of a paragraph was not read from its parts: a placeholder another content control or the
    /// glossary shows; what the reader made of nothing (Xml null) aside.
    /// </summary>
    static bool Foreign(Stretch stretch, Inline inline, List<XElement> parts) =>
        inline.Xml != null && (stretch.Find(inline.Xml) is not { } element || !In(element, parts));
}
