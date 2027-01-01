using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;

namespace FreeSlate.Docx.Layout;

/// <summary>
/// The fields Word computes when it prints (catalog: field.evaluation; measured with docx/local/fields, a document whose
/// fields saved wrong results): page numbers and references to pages (PAGE, NUMPAGES, SECTIONPAGES, PAGEREF),
/// sequences (SEQ), the text of the nearest paragraph of a style (STYLEREF), the section number (SECTION), dates and
/// times (DATE, TIME, PRINTDATE, SAVEDATE) and conditions (IF). Word keeps the saved results of the others (document
/// properties, formulas, FILENAME, NUMWORDS, USERNAME, DOCVARIABLE, MERGEFIELD …), and so does the layout.
/// </summary>
/// <remarks>
/// Error texts and the words of PAGEREF \p are in the language of Word's user interface: German as measured with
/// docx/local/fielderrors, else English; an empty field shows nothing.
/// </remarks>
public sealed partial class FieldEvaluator
{
    readonly DocumentContext context;
    readonly bool german;

    string T(string english, string germanText) => german ? germanText : english;

    /// <summary>Whether the body has a field that Word updates when it prints, which updates its IF fields too.</summary>
    bool bodyUpdates;

    /// <summary>The document's properties by Word's DOCPROPERTY names: the core and extended ones that hold text, the custom ones.</summary>
    Dictionary<string, string?>? properties;

    /// <summary>A custom property of a type the layout does not show (dates, booleans ...), which keeps the saved result.</summary>
    const string Unread = "\u0001";

    /// <summary>
    /// A document property's text for DOCPROPERTY, Word's error where the document has none of that name or it is empty;
    /// null (the saved result) for the built-in ones the layout does not know at print time (dates, counts, security).
    /// </summary>
    string? DocumentProperty(string name)
    {
        properties ??= Properties();
        if (properties.TryGetValue(name, out var value))
            return value == Unread ? null : string.IsNullOrEmpty(value) ? T("Error! Unknown document property name.", "Fehler! Unbekannter Name für Dokument-Eigenschaft.") : value;
        return name.ToUpperInvariant() is "BYTES" or "CHARACTERS" or "CHARACTERSWITHSPACES" or "CREATETIME" or "LASTPRINTED" or "LASTSAVEDTIME"
            or "LINES" or "PAGES" or "PARAGRAPHS" or "REVISIONNUMBER" or "SECURITY" or "TOTALEDITINGTIME" or "WORDS" or "ODMADOCID"
            ? null
            : T("Error! Unknown document property name.", "Fehler! Unbekannter Name für Dokument-Eigenschaft.");
    }

    /// <summary>The package's core, extended and custom properties by Word's names (see <see cref="DocumentProperty"/>).</summary>
    Dictionary<string, string?> Properties()
    {
        var result = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
        var package = context.Package;
        System.Xml.Linq.XElement? Part(string type) =>
            package.FirstRelationship("/", type)?.Target is { } part && package.Exists(part) ? context.Load(part).Root : null;
        static string? Child(System.Xml.Linq.XElement? root, string name) => root?.Elements().FirstOrDefault(e => e.Name.LocalName == name)?.Value;
        var core = Part("core-properties");
        foreach (var (word, element) in new[] { ("Title", "title"), ("Subject", "subject"), ("Author", "creator"), ("Keywords", "keywords"),
                     ("Comments", "description"), ("Category", "category"), ("LastSavedBy", "lastModifiedBy") })
            result[word] = Child(core, element);
        var app = Part("extended-properties");
        foreach (var (word, element) in new[] { ("Company", "Company"), ("Manager", "Manager"), ("HyperlinkBase", "HyperlinkBase"),
                     ("Template", "Template"), ("NameofApplication", "Application") })
            result[word] = Child(app, element);
        if (Part("custom-properties") is { } custom)
        {
            foreach (var property in custom.Elements().Where(e => e.Name.LocalName == "property"))
            {
                if ((string?)property.Attribute("name") is not { } name)
                    continue;
                var value = property.Elements().FirstOrDefault();
                result[name] = value?.Name.LocalName is "lpwstr" or "lpstr" or "bstr" or "i1" or "i2" or "i4" or "i8" or "int" or "ui1" or "ui2"
                    or "ui4" or "ui8" or "uint" or "r4" or "r8" or "decimal" ? value.Value : Unread;
            }
        }
        return result;
    }

    /// <summary>Whether a result is one of Word's error texts (which Word sets in bold).</summary>
    public static bool IsError(string value) => value.StartsWith("Error! ", StringComparison.Ordinal) || value.StartsWith("Fehler! ", StringComparison.Ordinal);
    readonly Dictionary<FieldInline, string> sequences = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<FieldInline, int> sections = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<FieldInline, ParagraphBlock> paragraphOf = new(ReferenceEqualityComparer.Instance);

    /// <summary>The text of every bookmark and the paragraph it begins in (REF).</summary>
    readonly Dictionary<string, (StringBuilder Text, ParagraphBlock Paragraph)> bookmarks = new(StringComparer.Ordinal);

    /// <summary>The first note reference in every bookmark (NOTEREF).</summary>
    readonly Dictionary<string, NoteReferenceInline> noteMarks = new(StringComparer.Ordinal);

    /// <summary>The paragraphs that stand where bookmarks are open: their text is the bookmarks' (see For).</summary>
    readonly HashSet<ParagraphBlock> covered = new(ReferenceEqualityComparer.Instance);

    /// <summary>The words of the instructions of fields (see Words), each split once.</summary>
    readonly Dictionary<string, List<string>> instructionWords = new(StringComparer.Ordinal);

    List<string> WordsOf(FieldInline field) =>
        instructionWords.TryGetValue(field.Instruction, out var words) ? words : instructionWords[field.Instruction] = Words(field.Instruction);

    /// <summary>The type and the number format of the instructions of fields (FieldInline.Type, NumberFormat), each worked out once.</summary>
    readonly Dictionary<string, (string Type, string? Format)> instructionKinds = new(StringComparer.Ordinal);

    (string Type, string? Format) KindOf(FieldInline field) =>
        instructionKinds.TryGetValue(field.Instruction, out var kind) ? kind : instructionKinds[field.Instruction] = (field.Type, field.NumberFormat);

    /// <summary>The fields of the body whose results depend on the pages (see Paged), which Update compares.</summary>
    readonly List<FieldInline> pagedFields = [];

    /// <summary>The body's blocks, and its paragraphs in their order with the place of each (by Block.Id), worked out where asked.</summary>
    readonly List<Block> blocks;
    List<ParagraphBlock>? paragraphs;
    Dictionary<int, int>? order;

    List<ParagraphBlock> Paragraphs
    {
        get
        {
            if (paragraphs == null)
            {
                paragraphs = [];
                void Add(IEnumerable<Block> list)
                {
                    foreach (var block in list)
                    {
                        if (block is ParagraphBlock paragraph)
                            paragraphs.Add(paragraph);
                        else if (block is TableBlock table)
                        {
                            foreach (var cell in table.Table.Rows.SelectMany(r => r.Cells))
                                Add(cell.Blocks);
                        }
                    }
                }
                Add(blocks);
            }
            return paragraphs;
        }
    }

    Dictionary<int, int> Order
    {
        get
        {
            if (order == null)
            {
                order = [];
                for (var k = 0; k < Paragraphs.Count; k++)
                    order[Paragraphs[k].Id] = k;
            }
            return order;
        }
    }

    /// <summary>
    /// The paragraphs that hold fields of the body whose results depend on the page they stand on (PAGE, SECTIONPAGES,
    /// PAGEREF \p), by Block.Id: the pages of those alone are taken in (see paragraphPages).
    /// </summary>
    readonly HashSet<int> pagedParagraphs = [];

    // What the pages of the last layout tell.
    List<PageBox> pages = [];

    /// <summary>The pages of the layout in progress, where a header's STYLEREF looks back from its page.</summary>
    public List<PageBox>? Current { get; set; }

    /// <summary>Whether a header's STYLEREF had to guess its page's paragraphs, or its PAGEREF the page of a bookmark (no layout before): another one follows.</summary>
    bool guessed;

    /// <summary>The fields of headers and footers that came out empty on a page (see <see cref="FieldInline.Unmerged"/>).</summary>
    readonly HashSet<FieldInline> emptied = new(ReferenceEqualityComparer.Instance);

    /// <summary>Whether a field came out empty for the first time in the layout in progress: another one follows.</summary>
    bool newlyEmptied;

    /// <summary>Whether another layout follows: a header's field guessed, or one came out empty for the first time.</summary>
    internal bool Pending => guessed || newlyEmptied;

    /// <summary>Notes that a header's or footer's field came out empty on a page.</summary>
    public void Empty(FieldInline field) => newlyEmptied |= emptied.Add(field);

    /// <summary>Whether a header's or footer's field came out empty on some page.</summary>
    public bool Emptied(FieldInline field) => emptied.Contains(field);

    /// <summary>The page whose header the layout in progress measures, for its fields without a page of their own.</summary>
    public PageBox? Laying { get; set; }

    /// <summary>
    /// What the fields know at a point of a layout in progress (see Paginator.Checkpoint): the last layout's pages and
    /// the pages its bookmarks and paragraphs stood on, the fields that came out empty, and whether another layout
    /// follows.
    /// </summary>
    internal sealed record Snapshot(List<PageBox> Pages, Dictionary<string, PageBox> BookmarkPages, Dictionary<int, PageBox> ParagraphPages,
        HashSet<FieldInline> Emptied, bool Guessed, bool NewlyEmptied);

    /// <summary>The fields' state now, the last layout's shared with <paramref name="before"/> where it is the same layout.</summary>
    internal Snapshot Take(Snapshot? before)
    {
        var same = before != null && ReferenceEquals(before.Pages, pages);
        return new(pages, same ? before!.BookmarkPages : bookmarkPages, same ? before!.ParagraphPages : paragraphPages,
            new(emptied, ReferenceEqualityComparer.Instance), guessed, newlyEmptied);
    }

    /// <summary>
    /// Whether fields read in these blocks what they read in another evaluator's (edited) blocks: the same bookmarks,
    /// those whose text a REF field reads with the same text (all where a header or footer holds a REF field, see
    /// Referenced), the same marks of the notes in bookmarks, and the same sequence numbers in their order (a paragraph
    /// read anew holds fields of its own, see Paginator.throughToEnd); what depends on pages aside.
    /// </summary>
    internal bool ReadsAs(FieldEvaluator other)
    {
        if (ReferenceEquals(bookmarks, other.bookmarks) && ReferenceEquals(noteMarks, other.noteMarks) && ReferenceEquals(sequences, other.sequences))
            return true;
        if (bookmarks.Count != other.bookmarks.Count || !bookmarks.Keys.All(other.bookmarks.ContainsKey))
            return false;
        var (mine, theirs) = (Referenced(), other.Referenced());
        var read = mine == null || theirs == null ? bookmarks.Keys : mine.Union(theirs);
        return read.All(name => bookmarks.GetValueOrDefault(name).Text?.ToString() == other.bookmarks.GetValueOrDefault(name).Text?.ToString())
            && noteMarks.Count == other.noteMarks.Count && noteMarks.All(n => other.noteMarks.TryGetValue(n.Key, out var o) && o.Mark == n.Value.Mark)
            && sequences.Values.SequenceEqual(other.sequences.Values);
    }

    /// <summary>
    /// The names of the bookmarks whose text the body's REF fields read, or null where a header or footer holds a REF
    /// field too, whose names are not worked out: then every bookmark's text counts (see ReadsAs).
    /// </summary>
    HashSet<string>? Referenced()
    {
        if (!referencedKnown)
            (referenced, referencedKnown) = (StoriesRefer(context) ? null : [.. paragraphOf.Keys.Where(f => KindOf(f).Type == "REF").Select(WordsOf)
                .Where(w => w.Count > 1 && !w[1].StartsWith('\\')).Select(w => w[1])], true);
        return referenced;
    }

    HashSet<string>? referenced;
    bool referencedKnown;

    /// <summary>Whether a header or footer of the document holds a REF field (see Referenced).</summary>
    static bool StoriesRefer(DocumentContext context) => (bool)storiesRefer.GetValue(context, c =>
        c.Package.Relationships(c.MainPart).Where(r => !r.External && (r.Is("header") || r.Is("footer")) && c.Package.Exists(r.Target))
            .Any(r => c.Load(r.Target).Root?.Descendants().Any(e =>
                (e.Name == Wml.W + "instrText" ? e.Value : e.Name == Wml.W + "fldSimple" ? (string?)e.Attribute(Wml.W + "instr") : null) is { } instruction
                && System.Text.RegularExpressions.Regex.IsMatch(instruction, @"^\s*REF\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) == true));

    static readonly ConditionalWeakTable<DocumentContext, object> storiesRefer = new();

    /// <summary>A header or footer of the document changed: whether they hold REF fields is worked out anew (see StoriesRefer).</summary>
    public static void StoriesChanged(DocumentContext context) => storiesRefer.Remove(context);

    /// <summary>Whether the fields know what a snapshot of the same layout knew: those that came out empty and whether another layout follows.</summary>
    internal bool Knows(Snapshot snapshot) => emptied.SetEquals(snapshot.Emptied) && guessed == snapshot.Guessed && newlyEmptied == snapshot.NewlyEmptied;

    /// <summary>Goes back to a snapshot's state.</summary>
    internal void Restore(Snapshot snapshot)
    {
        pages = snapshot.Pages;
        (bookmarkPages, paragraphPages) = (snapshot.BookmarkPages, snapshot.ParagraphPages);
        emptied.Clear();
        emptied.UnionWith(snapshot.Emptied);
        (guessed, newlyEmptied) = (snapshot.Guessed, snapshot.NewlyEmptied);
    }

    /// <summary>
    /// The body paragraphs of a page whose header is laid out: while the layout in progress lays the page out, those
    /// of the same page of the last layout (a header's height decides where the page's text begins).
    /// </summary>
    List<ParagraphBlock> ParagraphsOf(PageBox on) => PageOf(on).Paragraphs;

    PageBox PageOf(PageBox on)
    {
        if (Current is { } current && !current.Contains(on) && on.Paragraphs.Count == 0 && on.Beside.Count == 0)
        {
            if (pages.FirstOrDefault(p => p.Number == on.Number) is { } before)
                return before;
            guessed = true;
        }
        return on;
    }

    /// <summary>
    /// The first or last of the paragraphs that begin on a page and match, by the order of the text: its own or one of tables and frames
    /// (see Paginator.Begin).
    /// </summary>
    ParagraphBlock? Begun(PageBox page, Func<ParagraphBlock, bool> matches, bool last)
    {
        ParagraphBlock? In(List<ParagraphBlock> list) => last ? list.LastOrDefault(matches) : list.FirstOrDefault(matches);
        var (own, beside) = (In(page.Paragraphs), In(page.Beside));
        return own == null || beside == null ? own ?? beside : Order.GetValueOrDefault(own.Id) < Order.GetValueOrDefault(beside.Id) == last ? beside : own;
    }

    /// <summary>The pages before a page, the nearest first: of the layout in progress where it holds the page or is
    /// laying it out, else of the last layout.</summary>
    IEnumerable<PageBox> Before(PageBox on)
    {
        var list = Current is { } current && (current.Contains(on) || current.Count == 0 || current[^1].Number < on.Number) ? current : pages;
        var index = list.IndexOf(on);
        if (index < 0)
            index = list.Count(p => p.Number < on.Number);
        for (var p = index - 1; p >= 0; p--)
            yield return list[p];
    }
    Dictionary<string, PageBox> bookmarkPages = new(StringComparer.Ordinal);
    /// <summary>The page each paragraph of the last layout began on, by Block.Id (its copies' too).</summary>
    Dictionary<int, PageBox> paragraphPages = [];

    /// <summary>The time the fields' dates and times show: when the document is printed.</summary>
    readonly DateTime now;

    public FieldEvaluator(DocumentContext context, List<Block> blocks)
    {
        this.context = context;
        this.blocks = blocks;
        now = context.Printed ?? DateTime.Now;
        german = context.Culture.TwoLetterISOLanguageName == "de";
        var counters = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var section = 0;
        var open = new Dictionary<string, string>(StringComparer.Ordinal);
        // Whether the walk is in a text box (see Boxes).
        var boxed = false;
        // shown: whether the inlines' text is what the bookmarks around them hold (not where a sequence's saved result
        // stands, whose number the bookmarks hold as Word prints it).
        void Inlines(IEnumerable<Inline> inlines, ParagraphBlock paragraph, bool shown = true)
        {
            foreach (var inline in inlines)
            {
                if (BoxesOf(inline) is { Count: > 0 } boxes)
                {
                    Boxes(boxes);
                    continue;
                }
                switch (inline)
                {
                    case BookmarkInline start:
                        bookmarks.TryAdd(start.Name, (new StringBuilder(), paragraph));
                        if (start.Id != null)
                            open[start.Id] = start.Name;
                        continue;
                    case BookmarkEndInline end:
                        open.Remove(end.Id);
                        continue;
                    case TextInline text:
                        if (shown)
                        {
                            foreach (var name in open.Values)
                                bookmarks[name].Text.Append(text.Text);
                        }
                        continue;
                    case NoteReferenceInline note when !note.Own:
                        foreach (var name in open.Values)
                            noteMarks.TryAdd(name, note);
                        continue;
                }
                if (inline is not FieldInline field)
                    continue;
                paragraphOf[field] = paragraph;
                var type = KindOf(field).Type;
                bodyUpdates |= !boxed && (field.OfPages || type is not ("IF" or "SYMBOL" or "DOCPROPERTY" or "" or "QUOTE") && !FieldInline.IsCalculated(field.Instruction));
                if (type is "PAGE" or "SECTIONPAGES" || field.OfPages || type == "PAGEREF" && WordsOf(field).Contains("\\p"))
                    pagedParagraphs.Add(paragraph.Id);
                if (Paged(field))
                    pagedFields.Add(field);
                sections[field] = section;
                if (type == "SEQ")
                {
                    // A REF of a caption's bookmark prints the caption's number as Word prints it, not the result saved, before
                    // the caption as after it (measured with docx/local/refseq-stale: captions saved stale, simple and complex
                    // fields, arabic and roman: Word's PDF shows "Figure 2" and "Table II" where both saved 1, and its fields read
                    // so after F9). A bookmark in a text box holds the result saved (see Boxes).
                    var number = sequences[field] = Sequence(field, counters) ?? T("Error! No sequence specified.", "Fehler! Es wurde keine Folge festgelegt.");
                    if (shown && !boxed)
                    {
                        foreach (var name in open.Values)
                            bookmarks[name].Text.Append(number);
                    }
                    Inlines(field.Cached, paragraph, shown && boxed);
                    continue;
                }
                Inlines(field.Cached, paragraph, shown);
            }
        }
        // The text boxes of a drawing where it stands: Word numbers their sequences on from there, a text box's caption among
        // the body's by its anchor, inline or floating; a REF of a bookmark in one prints the bookmark's text as saved, the
        // number of a caption's sequence too (measured with docx/local/refseq-boxes: captions in the body, an inline and a
        // floating box print 1 to 5 where all saved 1, REFs of the boxes' bookmarks "Figure 1" before and after F9). Their
        // bookmarks hold their own text alone, not the body's around their anchor, nor the body's theirs.
        void Boxes(List<List<Block>> boxes)
        {
            var (outer, wasBoxed) = (open, boxed);
            (open, boxed) = (new Dictionary<string, string>(StringComparer.Ordinal), true);
            foreach (var box in boxes)
                Blocks(box);
            (open, boxed) = (outer, wasBoxed);
        }
        void Blocks(IEnumerable<Block> list)
        {
            foreach (var block in list)
            {
                switch (block)
                {
                    case ParagraphBlock paragraph:
                        if (open.Count > 0)
                            covered.Add(paragraph);
                        // A heading resets the sequences that restart at its level (SEQ \s).
                        if (paragraph.Format.OutlineLevel is { } level and < 9 && counters.Count > 0)
                        {
                            foreach (var key in counters.Keys.Where(k => k.EndsWith($"\u0001{level + 1}", StringComparison.Ordinal)).ToList())
                                counters[key] = 0;
                        }
                        Inlines(paragraph.Content, paragraph);
                        if (paragraph.EndsSection != null)
                            section++;
                        break;
                    case TableBlock table:
                        foreach (var row in table.Table.Rows)
                        {
                            foreach (var cell in row.Cells)
                                Blocks(cell.Blocks);
                        }
                        break;
                }
            }
        }
        Blocks(blocks);
    }

    /// <summary>An evaluator of other blocks that reads what this one read of its own (see For).</summary>
    FieldEvaluator(FieldEvaluator source, List<Block> blocks)
    {
        (context, german, now, this.blocks) = (source.context, source.german, source.now, blocks);
        (bodyUpdates, properties) = (source.bodyUpdates, source.properties);
        (sequences, sections, paragraphOf, bookmarks, noteMarks) = (source.sequences, source.sections, source.paragraphOf, source.bookmarks, source.noteMarks);
        (covered, instructionWords, pagedParagraphs) = (source.covered, source.instructionWords, source.pagedParagraphs);
        (instructionKinds, pagedFields, CountsPages) = (source.instructionKinds, source.pagedFields, source.CountsPages);
    }

    /// <summary>
    /// The fields of the blocks after an edit (see Paginator.Relayout), <paramref name="differing"/> those that differ
    /// (the edited ones and the ones they replaced): where none of those holds what fields read (bookmarks, fields, note
    /// references), stands where a bookmark is open or, with sequences, is a heading, what this evaluator read of its
    /// blocks holds for the new ones too (what the pages tell comes from a snapshot, see Restore); else they are read
    /// whole.
    /// </summary>
    internal FieldEvaluator For(List<Block> blocks, IEnumerable<Block> differing) =>
        differing.Any(Affects) ? new FieldEvaluator(context, blocks) : new FieldEvaluator(this, blocks);

    /// <summary>Whether a block changes what fields read (see For), in its paragraphs, its tables' cells and its text boxes.</summary>
    bool Affects(Block block) => block switch
    {
        ParagraphBlock paragraph => paragraph.Content.Any(i => i is BookmarkInline or BookmarkEndInline or FieldInline or NoteReferenceInline
                || BoxesOf(i).Any(box => box.Any(Affects)))
            || covered.Contains(paragraph) || sequences.Count > 0 && paragraph.Format.OutlineLevel is < 9,
        TableBlock table => table.Table.Rows.SelectMany(r => r.Cells).SelectMany(c => c.Blocks).Any(Affects),
        _ => false,
    };

    static readonly List<List<Block>> none = [];

    /// <summary>The text boxes of a drawing, a shape's own and those of the shapes in its group or canvas; none for other inlines.</summary>
    static List<List<Block>> BoxesOf(Inline inline)
    {
        var (text, children) = inline switch
        {
            DrawingInline drawing => (drawing.Text, drawing.ChildText),
            AnchorInline anchor => (anchor.Text, anchor.ChildText),
            _ => (null, null),
        };
        if (text == null && children == null)
            return none;
        var boxes = new List<List<Block>>();
        if (text != null)
            boxes.Add(text);
        foreach (var (_, child) in children ?? [])
            boxes.Add(child);
        return boxes;
    }

    /// <summary>
    /// The names of the bookmarks that begin in a paragraph and in the text boxes that stand on its page with it: a PAGEREF of a caption
    /// in a box names that page (measured with Word: boxes in the text and in a cell).
    /// </summary>
    internal static IEnumerable<string> BookmarksOf(ParagraphBlock paragraph)
    {
        foreach (var inline in paragraph.Content)
        {
            if (inline is BookmarkInline bookmark)
                yield return bookmark.Name;
            else if (inline is DrawingInline or AnchorInline)
            {
                foreach (var name in BoxesOf(inline).SelectMany(box => box).SelectMany(Of))
                    yield return name;
            }
        }
        static IEnumerable<string> Of(Block block) => block switch
        {
            ParagraphBlock paragraph => BookmarksOf(paragraph),
            TableBlock table => table.Table.Rows.SelectMany(r => r.Cells).SelectMany(c => c.Blocks).SelectMany(Of),
            _ => [],
        };
    }

    /// <summary>The fields of the body whose results came out otherwise in the last Update, and the paragraph each stands in.</summary>
    internal IReadOnlyList<FieldInline> Changed => changed;
    List<FieldInline> changed = [];

    internal ParagraphBlock? ParagraphOf(FieldInline field) => paragraphOf.GetValueOrDefault(field);

    /// <summary>Whether a field's result depends on the pages.</summary>
    public static bool Paged(FieldInline field) => Paged(field.Type) || field.OfPages;

    static bool Paged(string type) => type is "PAGE" or "NUMPAGES" or "SECTIONPAGES" or "PAGEREF" or "STYLEREF";

    /// <summary>Whether something the pages are laid out with but the body, a note, says how many pages there are.</summary>
    internal bool CountsPages { get; init; }

    /// <summary>Takes in the pages of a layout; whether a result that depends on them changed.</summary>
    public bool Update(List<PageBox> laid)
    {
        var before = new Dictionary<FieldInline, string?>(ReferenceEqualityComparer.Instance);
        foreach (var field in pagedFields)
            before[field] = Value(field, null);
        var again = guessed || newlyEmptied || CountsPages && pages.Count != laid.Count;
        (guessed, newlyEmptied) = (false, false);
        // The layout's pages as the fields read them from now on: without what stands on them (see PageBox.Facts), as
        // the checkpoints of the next layout keep them (see Take), which would else keep this layout alive whole; but
        // where a header or footer reads the lines of pages (STYLEREF, see CharacterReference).
        pages = StoriesReadLines(context) ? laid : laid.ConvertAll(FactsOf);
        // New maps: snapshots and evaluators share the old ones (see Take, Restore).
        (bookmarkPages, paragraphPages) = (new(StringComparer.Ordinal), []);
        for (var k = 0; k < laid.Count; k++)
        {
            var (page, kept) = (laid[k], pages[k]);
            foreach (var (name, _, _) in page.Bookmarks)
                bookmarkPages.TryAdd(name, kept);
            if (pagedParagraphs.Count == 0)
                continue;
            foreach (var list in (ReadOnlySpan<List<ParagraphBlock>>)[page.Paragraphs, page.Beside])
            {
                foreach (var paragraph in list)
                {
                    if (pagedParagraphs.Contains(paragraph.Id))
                        paragraphPages.TryAdd(paragraph.Id, kept);
                }
            }
        }
        changed = [.. before.Where(f => Value(f.Key, null) != f.Value).Select(f => f.Key)];
        return again || changed.Count > 0;
    }

    /// <summary>A page as the fields keep it (see Update), made once for each page: a page laid out is not changed after.</summary>
    static PageBox FactsOf(PageBox page) => facts.GetValue(page, p => p.Facts());

    static readonly ConditionalWeakTable<PageBox, PageBox> facts = new();

    /// <summary>Whether a header or footer of the document holds a STYLEREF field, which may read the lines of pages (see CharacterReference).</summary>
    static bool StoriesReadLines(DocumentContext context) => (bool)storiesReadLines.GetValue(context, c =>
        c.Package.Relationships(c.MainPart).Where(r => !r.External && (r.Is("header") || r.Is("footer")) && c.Package.Exists(r.Target))
            .Any(r => c.Load(r.Target).Root?.Descendants().Any(e =>
                (e.Name == Wml.W + "instrText" ? e.Value : e.Name == Wml.W + "fldSimple" ? (string?)e.Attribute(Wml.W + "instr") : null)
                ?.Contains("STYLEREF", StringComparison.OrdinalIgnoreCase) == true) == true));

    static readonly ConditionalWeakTable<DocumentContext, object> storiesReadLines = new();

    /// <summary>
    /// Whether the blocks are a long body's first ones while the rest is read (see WordDocument.Early): a field keeps the result
    /// Word saved rather than show an error for what stands after them.
    /// </summary>
    public bool OfFirstBlocks { get; init; }

    /// <summary>A field's result, or null where it keeps the one Word saved; <paramref name="on"/> is the page of a header or footer.</summary>
    public string? Value(FieldInline field, PageBox? on) =>
        fitting && Late(field) ? null : Evaluated(field, on) is { } value && !(OfFirstBlocks && IsError(value)) ? Cased(value, field) : null;

    /// <summary>
    /// A field's result as the columns of a table that fits itself to its contents are measured with it in a header or footer: Word fits
    /// them before it works out what fields say of the document, its bookmarks and its records, which until then hold their saved results,
    /// also as parts of an IF; page numbers, dates, formulas and headings count as they print (measured with Word on every kind saved
    /// longer and shorter than it prints, in modes 12 and 15; docx/external/libreoffice/writerfilter-dmapper/field-char-height-header-toc).
    /// </summary>
    public string? Fitted(FieldInline field, PageBox on)
    {
        fitting = true;
        try
        {
            return Value(field, on);
        }
        finally
        {
            fitting = false;
        }
    }

    bool fitting;

    bool Late(FieldInline field) => KindOf(field).Type is "REF" or "DOCPROPERTY" or "PRINTDATE" || FieldInline.IsTold(field.Instruction)
        || KindOf(field).Type == "QUOTE" && !field.OfPages;

    /// <summary>A result as the \* switch of the field has its letters: Upper, Lower, FirstCap or Caps (the first of each word); Word's error texts stay.</summary>
    string Cased(string value, FieldInline field)
    {
        var how = KindOf(field).Format?.ToUpperInvariant();
        if (how is not ("UPPER" or "LOWER" or "FIRSTCAP" or "CAPS") || value.Length == 0 || IsError(value))
            return value;
        var letters = (LanguageCulture(field.Format.Language) ?? context.Culture).TextInfo;
        if (how is "UPPER" or "LOWER")
            return how == "UPPER" ? letters.ToUpper(value) : letters.ToLower(value);
        var text = value.ToCharArray();
        for (var i = 0; i < (how == "CAPS" ? text.Length : 1); i++)
        {
            if (i == 0 || char.IsWhiteSpace(text[i - 1]))
                text[i] = letters.ToUpper(text[i]);
        }
        return new string(text);
    }

    string? Evaluated(FieldInline field, PageBox? on)
    {
        var words = WordsOf(field);
        var (type, numberFormat) = KindOf(field);
        var format = NumberText.FieldFormat(numberFormat);
        var paragraph = paragraphOf.GetValueOrDefault(field);
        var page = on ?? (paragraph != null ? paragraphPages.GetValueOrDefault(paragraph.Id) : null);
        var calculated = FieldInline.IsCalculated(field.Instruction);
        // In the body only what hangs on the page is calculated (see FieldInline.IsCalculated): "IF { DOCPROPERTY x } = "x" ..." keeps its
        // saved result there.
        if ((calculated || field.Nested != null && type == "IF") && on == null && !(field.OfPages && page != null && pages.Count > 0))
            return null;
        if (calculated && type != "QUOTE")
            return FieldFormula.Result(field.Nested != null ? Composed(field, on, page, false) : field.Instruction, context.Culture, field.Format.Language, new Nowhere(this));
        // What a field shows is one of the words of the instruction it stands in, whatever it says: "PAGEREF { QUOTE "place" }" is the page
        // of the bookmark of that name, in the body too (measured with Word).
        if (field.Nested != null)
            words = Words(Composed(field, on, page, true)).ConvertAll(w => w.Replace(OneBlank, ' ').Replace(OneQuote, '"'));
        switch (type)
        {
            case "QUOTE":
                return words.Count > 1 ? words[1] : null;
            case "PAGE" when page != null:
                return page.ChapterPrefix + NumberText.Format(page.DisplayNumber, format ?? page.Section.PageNumberFormat);
            case "NUMPAGES" when pages.Count > 0:
                return NumberText.Format(PageBox.Count(pages, context.Profile), format);
            case "SECTIONPAGES" when page != null:
                return NumberText.Format(pages.Count(p => p.SectionIndex == page.SectionIndex && !p.Blank), format);
            case "SECTION" when sections.TryGetValue(field, out var section):
                return NumberText.Format(section + 1, format);
            case "SECTION" when on != null:
                return NumberText.Format(on.SectionIndex + 1, format);
            // Sequences count in the body alone (measured with Word).
            case "SEQ" when on != null && !sequences.ContainsKey(field):
                return T("Error! Main Document Only.", "Fehler! Nur Hauptdokument");
            case "SEQ":
                return sequences.GetValueOrDefault(field);
            // References of OpenDocument texts to what is not there say so in the words of the programs that write them, whatever they ask for.
            case "REF" or "PAGEREF" or "NOTEREF" when context.Profile.OpenDocument && words.Count > 1 && !words[1].StartsWith('\\') && !bookmarks.ContainsKey(words[1]):
                return T("Error: Reference source not found", "Fehler: Verweis nicht gefunden");
            case "REF" or "NOTEREF" when context.Profile.OpenDocument && words.Count > 1 && bookmarks.TryGetValue(words[1], out var place) && words.Skip(2).Any(w => w is "\\n" or "\\r" or "\\w" or "\\p"):
                return paragraph == null && on == null ? null : words.Contains("\\p") ? Direction(field, words[1], place.Paragraph, paragraph) : NumberOf(place.Paragraph, paragraph, words);
            case "PAGEREF" when words.Count > 1 && bookmarkPages.TryGetValue(words[1], out var target):
            {
                // \p: "above" or "below" on the same page, else "on page" and the number.
                var number = target.ChapterPrefix + NumberText.Format(target.DisplayNumber, format ?? target.Section.PageNumberFormat);
                if (!words.Contains("\\p"))
                    return number;
                if (page != target)
                    return T($"on page {number}", $"Seite {number}");
                return paragraph != null && Above(words[1], paragraph, field) ? T("above", "oben") : T("below", "unten");
            }
            // A header's or footer's is laid out before anything knows where the bookmark stands.
            case "PAGEREF" when on != null && pages.Count == 0 && words.Count > 1 && bookmarks.ContainsKey(words[1]):
                guessed = true;
                return null;
            case "PAGEREF" when words.Count > 1 && !bookmarks.ContainsKey(words[1]):
                return T("Error! Bookmark not defined.", "Fehler! Textmarke nicht definiert.");
            // NOTEREF: the mark of the note in the bookmark, Word's error where the bookmark is missing (measured with
            // docx/local/nref-*: a saved "9" printed as the note's 1; the error in bold in modes 14 and 15, with and
            // without MERGEFORMAT; powertools/RP043, RP044).
            // A reference without a bookmark's name (docx/external/libreoffice/extras-ooxmlexport/Unsupportedtextfields:
            // NOTEREF without a name and REF "").
            case "NOTEREF" or "REF" when words.Count < 2 || words[1].Length == 0 || words[1].StartsWith('\\'):
                return T("Error! No bookmark name given.", "Fehler! Es wurde kein Textmarkenname vergeben.");
            case "NOTEREF" when words.Count > 1 && !words[1].StartsWith('\\') && !bookmarks.ContainsKey(words[1]):
                return T("Error! Bookmark not defined.", "Fehler! Textmarke nicht definiert.");
            case "NOTEREF" when words.Count > 1 && noteMarks.TryGetValue(words[1], out var note) && note.Mark.Length > 0:
                return note.Mark;
            case "":
                return "";
            case "STYLEREF" when field.Chapter is { } chapter:
                return ChapterText(chapter, field, on);
            case "STYLEREF" when words.Count > 1:
                return StyleReference(words, field, on);
            // Texts of OpenDocument show when they were saved and printed as they say it, which their reader wrote down.
            case "PRINTDATE" or "SAVEDATE" when context.Profile.OpenDocument:
                return null;
            case "DATE" or "TIME" or "PRINTDATE" or "SAVEDATE":
                return Date(field, words);
            // Word computes IF where it updates the fields of the story when it prints: always in headers and footers, in
            // the body where it has a field of the kinds Word updates then (measured with docx/local/iff-*: a body's IF
            // keeps its saved "maybe" in modes 11 to 15 and without one, a header's prints "yes"; ifg-*: with a PAGEREF,
            // REF, SEQ, DATE, NUMPAGES, PAGE or STYLEREF beside it the body's prints "yes" too, with a header's PAGE not;
            // docx/external/libreoffice/extras-ooxmlimport/tdf125038c, found by agent BK).
            case "IF" when on != null || bodyUpdates || field.Nested != null:
                return Condition(words);
            // Headers and footers show a document property as it is when Word prints, Word's error where the package has
            // none of that name or it is empty; the body keeps the result Word saved (measured with docx/local/dpp-*: a
            // saved "Stale" in the body whatever the property, in a header a custom property's and the core title's
            // value, the error in bold for a missing custom property and an empty subject; docx/external/libreoffice/
            // extras-odfexport/tdf151100, found by agent BL).
            case "DOCPROPERTY" when on != null && words.Count > 1:
                return DocumentProperty(words[1]);
            // What the document says of itself; its own words, where the field has any, are what it says from now on. One that says no author
            // gets the name of Word's user, whom nobody knows here: the saved one stays (measured, see FieldInline.IsTold).
            case "TITLE" or "SUBJECT" or "AUTHOR" or "KEYWORDS" or "COMMENTS" when on != null:
                if (words.Count > 1 && !words[1].StartsWith('\\'))
                    return words[1];
                properties ??= Properties();
                return properties.GetValueOrDefault(type) is { Length: > 0 } said ? said : type == "AUTHOR" ? null : "";
            case "MERGEFIELD" when on != null:
            {
                if (words.Count < 2 || words[1].StartsWith('\\'))
                    return T("Error! No bookmark name given.", "Fehler! Es wurde kein Textmarkenname vergeben.");
                string? Beside(string name) => words.IndexOf(name) is var i and >= 0 && i + 1 < words.Count ? words[i + 1] : null;
                return Beside("\\b") + "«" + words[1] + "»" + Beside("\\f");
            }
            case "REF" when words.Count > 1 && !words[1].StartsWith('\\'):
                // REF: the bookmark's text, or with \n the number of its paragraph.
                if (!bookmarks.TryGetValue(words[1], out var marked))
                    return T("Error! Reference source not found.", "Fehler! Verweisquelle konnte nicht gefunden werden.");
                return words.Contains("\\n") || words.Contains("\\r") || words.Contains("\\w") ? marked.Paragraph.Label?.Text ?? "" : marked.Text.ToString();
            case "SYMBOL" when words.Count > 1:
            {
                // SYMBOL: the character of its code (decimal or 0x hexadecimal) in the field's own formatting.
                var code = words[1];
                var ok = code.StartsWith("0x", StringComparison.OrdinalIgnoreCase)
                    ? int.TryParse(code[2..], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var hex) ? hex : -1
                    : int.TryParse(code, NumberStyles.Integer, CultureInfo.InvariantCulture, out var dec) ? dec : -1;
                return ok > 0 && ok <= 0x10FFFF ? char.ConvertFromUtf32(ok) : null;
            }
        }
        return null;
    }

    const char OneBlank = '\uF8F0', OneQuote = '\uF8F1';

    /// <summary>A field's instruction with the results of the fields in it, each as one word where it is <paramref name="worded"/>.</summary>
    string Composed(FieldInline field, PageBox? on, PageBox? page, bool worded)
    {
        var (text, from) = (new StringBuilder(), 0);
        foreach (var (at, nested) in field.Nested!)
        {
            text.Append(field.Instruction, from, at - from);
            from = at;
            var said = Value(nested, nested.OfPages || nested.Type is "PAGE" or "NUMPAGES" or "SECTIONPAGES" ? page : on)
                ?? string.Concat(nested.Cached.OfType<TextInline>().Select(t => t.Text));
            text.Append(worded ? said.Replace(' ', OneBlank).Replace('"', OneQuote) : said);
        }
        return text.Append(field.Instruction, from, field.Instruction.Length - from).ToString();
    }

    /// <summary>What a formula on a page can look up: the document's bookmarks, no table.</summary>
    sealed class Nowhere(FieldEvaluator fields) : FieldFormula.IPlace
    {
        public (int Row, int Cell) At => (0, 0);

        public string? Bookmark(string name) => fields.bookmarks.TryGetValue(name, out var marked) ? marked.Text.ToString() : null;

        public FieldFormula.ICells? Table(string? bookmark) => null;
    }

    /// <summary>
    /// A SYMBOL field's character in its own font (\f) and size (\s, points) over the field's formatting, or null
    /// (docx/external/libreoffice/extras-ooxmlexport/tdf85161: code 94 in Symbol prints ⊥).
    /// </summary>
    public RunFormat? SymbolFormat(FieldInline field, RunFormat format)
    {
        if (field.Type != "SYMBOL")
            return null;
        var words = WordsOf(field);
        string? After(string name) => words.IndexOf(name) is var i and >= 0 && i + 1 < words.Count ? words[i + 1] : null;
        var (font, size) = (After("\\f"), After("\\s"));
        if (font == null && size == null)
            return null;
        var shown = format.Clone();
        if (font is { Length: > 0 })
        {
            (shown.Ascii, shown.HAnsi, shown.EastAsia, shown.ComplexScript) = (font, font, font, font);
            (shown.AsciiTheme, shown.HAnsiTheme, shown.EastAsiaTheme, shown.ComplexScriptTheme) = (null, null, null, null);
        }
        if (size != null && double.TryParse(size, NumberStyles.Float, CultureInfo.InvariantCulture, out var points) && points > 0)
            (shown.Size, shown.SizeComplex) = (points, points);
        return shown;
    }

    /// <summary>
    /// The vertical alignment a NOTEREF with \f gives its number, its note mark's (measured with docx/local/nref-ok-f-14,
    /// -15: superscript as the mark), or null.
    /// </summary>
    public string? NoteAlignment(FieldInline field)
    {
        var words = WordsOf(field);
        return field.Type == "NOTEREF" && words.Count > 1 && words.Contains("\\f") && noteMarks.TryGetValue(words[1], out var note)
            ? note.Format.VerticalAlign : null;
    }

    /// <summary>Whether a bookmark stands in a paragraph before a field's, or before the field in its own (measured with Word).</summary>
    bool Above(string bookmark, ParagraphBlock paragraph, FieldInline field)
    {
        var at = Paragraphs.FindIndex(p => p.Content.OfType<BookmarkInline>().Any(b => b.Name == bookmark));
        var own = Order.GetValueOrDefault(paragraph.Id);
        return at >= 0 && (at < own || at == own && paragraph.Content.TakeWhile(i => !ReferenceEquals(i, field)).OfType<BookmarkInline>().Any(b => b.Name == bookmark));
    }

    /// <summary>
    /// SEQ: the next number of its sequence, the current one (\c) or one it resets to (\r n), hidden with \h; \s n
    /// counts anew after every heading of level n.
    /// </summary>
    static string? Sequence(FieldInline field, Dictionary<string, int> counters)
    {
        var words = Words(field.Instruction);
        if (words.Count < 2)
            return null;
        var key = words[1];
        var at = words.IndexOf("\\s");
        if (at >= 0 && at + 1 < words.Count && int.TryParse(words[at + 1], out var level))
            key += $"\u0001{level}";
        var value = counters.GetValueOrDefault(key);
        var reset = words.IndexOf("\\r");
        if (reset >= 0 && reset + 1 < words.Count && int.TryParse(words[reset + 1], out var start))
            value = start;
        else if (!words.Contains("\\c"))
            value++;
        counters[key] = value;
        return words.Contains("\\h") ? "" : NumberText.Format(value, NumberText.FieldFormat(field.NumberFormat));
    }

    /// <summary>
    /// STYLEREF: the text of a paragraph of the style (named, or a heading level by number): in a header or footer the
    /// first on its page (the last with \l), else the last before the page; in the body the nearest before the field,
    /// else after it. \n gives the paragraph's number instead.
    /// </summary>
    string? StyleReference(List<string> words, FieldInline field, PageBox? on)
    {
        on ??= Laying;
        var name = words[1];
        if (CharacterReference(name, words.Contains("\\l"), field, on) is { } marked)
            return marked;
        // A note of an OpenDocument text keeps what it was saved with: the place of its fields is not known here.
        if (context.Profile.OpenDocument && on == null && !paragraphOf.ContainsKey(field))
            return null;
        // Whether paragraphs of a style match, looked up once for each.
        var matching = new Dictionary<(string? Style, int? Level), bool>();
        bool Matches(ParagraphBlock p)
        {
            var key = (p.Format.Style, p.Format.OutlineLevel);
            return matching.TryGetValue(key, out var known) ? known : matching[key] = Named(p);
        }
        bool Named(ParagraphBlock p)
        {
            var id = p.Format.Style ?? context.Styles.DefaultParagraphStyle;
            // OpenDocument texts name a style, whatever level its paragraphs have.
            if (context.Profile.OpenDocument)
                return id != null && string.Equals(context.Styles.Find(id)?.Name, int.TryParse(name, out _) ? "heading " + name : name, StringComparison.OrdinalIgnoreCase);
            if (int.TryParse(name, out var level))
                return p.Format.OutlineLevel == level - 1 && id != null && context.Styles.Find(id)?.Name is { } heading && heading.StartsWith("heading", StringComparison.OrdinalIgnoreCase);
            // A built-in heading goes by the name Word's user interface gives it, in its language (docx/external/
            // libreoffice/extras-ooxmlexport/suppress-non-numerical, core-fields/styleref-flags, tdf86790: "Heading 1"
            // finds no "heading 1" in German Word; tdf149089: nor does "标题 1"; StyleRef-DE, tdf166850: "Überschrift
            // 1" finds it).
            var own = id != null ? context.Styles.Find(id)?.Name : null;
            var made = StyleSheet.IdOfShown(name);
            if (own != null && Heading(own) is { } ownLevel)
                (own, made) = (T($"Heading {ownLevel}", $"Überschrift {ownLevel}"), null);
            // So does Normal, "Standard" in German Word (docx/external/libreoffice/extras-ooxmlexport/
            // Unsupportedtextfields: STYLEREF Normal prints the error).
            if (string.Equals(own, "Normal", StringComparison.OrdinalIgnoreCase))
                return string.Equals(T("Normal", "Standard"), name, StringComparison.OrdinalIgnoreCase);
            return string.Equals(id, name, StringComparison.OrdinalIgnoreCase) || string.Equals(own, name, StringComparison.OrdinalIgnoreCase) || made != null && string.Equals(id, made, StringComparison.OrdinalIgnoreCase);
        }
        ParagraphBlock? found = null;
        var last = words.Contains("\\l");
        if (on != null)
        {
            // An empty paragraph of the style that ended a section at the page's top before the next section took
            // the page empties the field on the way, though the page shows what follows (Word's PDF of docx/external/
            // libreoffice/extras-ooxmlexport/tdf170602_exportContext: an empty heading holding a section break after a
            // page break; the headers print "Einleitung" and all others plain; docx/local/tdh-g).
            if (field.Unmerged != null && on.Passed.Any(Matches))
                Empty(field);
            found = Begun(PageOf(on), Matches, last);
            if (found == null)
            {
                foreach (var page in Before(on))
                {
                    found = Begun(page, Matches, last: true);
                    if (found != null)
                        break;
                }
            }
            // Without one on the page or before it, the first after it (measured with docx/local/fsf4-c: a header's
            // STYLEREF on a page before the first heading prints that heading, not the error).
            found ??= Paragraphs.FirstOrDefault(Matches);
        }
        else if (paragraphOf.TryGetValue(field, out var paragraph))
        {
            var at = Order.GetValueOrDefault(paragraph.Id);
            // The nearest before it: looked for from there back.
            for (var i = Math.Min(at, Paragraphs.Count - 1); i >= 0 && found == null; i--)
            {
                if (Matches(Paragraphs[i]))
                    found = Paragraphs[i];
            }
            found ??= Paragraphs.Skip(at + 1).FirstOrDefault(Matches);
        }
        if (found == null && context.Profile.OpenDocument)
            return T("Error: Reference source not found", "Fehler: Verweis nicht gefunden");
        // A heading level that no paragraph has gives an error of its own (docx/external/libreoffice/
        // extras-ooxmlexport/tdf146248).
        if (found == null && int.TryParse(name, out _))
            return T("Error! No text of specified style in document.", "Fehler! Kein Text mit angegebener Formatvorlage im Dokument.");
        if (found == null)
            return T($"Error! Use the Home tab to apply {name} to the text that you want to appear here.",
                $"Fehler! Verwenden Sie die Registerkarte 'Start', um {name} dem Text zuzuweisen, der hier angezeigt werden soll.");
        if (words.Contains("\\n") || words.Contains("\\r") || words.Contains("\\w"))
            return context.Profile.OpenDocument ? NumberOf(found, paragraphOf.GetValueOrDefault(field), words) : found.Label?.Text ?? "";
        // \s (Word's captions with chapter numbers): the number alone, from its first digit to its last, without the
        // level's text around it (docx/external/powertools/HC061: "Table {STYLEREF 1 \s}." of a heading "1." prints
        // "Table 1.").
        if (words.Contains("\\s"))
        {
            var label = found.Label?.Text ?? "";
            var (first, end) = (label.IndexOfAny("0123456789".ToCharArray()), label.LastIndexOfAny("0123456789".ToCharArray()));
            return first >= 0 ? label[first..(end + 1)] : label.Trim().Trim('.', ')', '(', ':', '-');
        }
        return Text(found.Content, context.Profile.OpenDocument).Trim();
    }

    /// <summary>
    /// The chapter field of an OpenDocument text: the last heading of its level or a higher one, at or before its paragraph; in a
    /// header at or before the paragraph the page begins with, else the first on the page; in a footer the last on the page or
    /// before it; nothing where there is none (measured with LibreOffice).
    /// </summary>
    string? ChapterText(string chapter, FieldInline field, PageBox? on)
    {
        on ??= Laying;
        var words = chapter.Split(' ');
        var level = int.Parse(words[0], CultureInfo.InvariantCulture) - 1;
        bool Counts(ParagraphBlock p) => p.Format.OutlineLevel <= level;
        chapters ??= [.. Paragraphs.Where(p => p.Format.OutlineLevel is >= 0 and < 9)];
        ParagraphBlock? Back(int at) => chapters.FindLastIndex(p => Counts(p) && Order.GetValueOrDefault(p.Id) <= at) is >= 0 and var i ? chapters[i] : null;
        ParagraphBlock? found;
        if (on != null)
        {
            var here = ParagraphsOf(on);
            int Before() => this.Before(on).FirstOrDefault(p => p.Paragraphs.Count > 0) is { } page ? Order.GetValueOrDefault(page.Paragraphs[^1].Id) : -1;
            if (words.Contains("last"))
                found = Back(here.Count > 0 ? Order.GetValueOrDefault(here[^1].Id) : Before());
            else
            {
                var source = Current is { } current && !current.Contains(on) && on.Lines.Count == 0 ? pages.FirstOrDefault(p => p.Number == on.Number) : on;
                var begins = source?.Lines.Where(l => !l.Story).MinBy(l => l.Top)?.Line.First != false;
                found = Back(here.Count > 0 ? Order.GetValueOrDefault(here[0].Id) - (begins ? 0 : 1) : Before()) ?? here.FirstOrDefault(Counts);
            }
        }
        else if (paragraphOf.TryGetValue(field, out var paragraph))
            found = Back(Order.GetValueOrDefault(paragraph.Id));
        else
            return null;
        if (found == null)
            return "";
        if (words[1] == "name")
            return Text(found.Content, open: true).Trim();
        var number = found.Label?.Text.Trim() ?? "";
        if (words[1] == "number")
            return number;
        var (first, end) = (0, number.Length);
        while (first < end && !char.IsLetterOrDigit(number[first]))
            first++;
        while (end > first && !char.IsLetterOrDigit(number[end - 1]))
            end--;
        return number[first..end];
    }

    /// <summary>The body's headings in their order (see ChapterText).</summary>
    List<ParagraphBlock>? chapters;

    /// <summary>
    /// STYLEREF of a character style: the text of the first run of runs in it on the page of a header or footer (the
    /// last with \l), else the last before the page; in the body the nearest before the field, else after it; null
    /// where the name is no character style (docx/external/libreoffice/extras-ooxmlexport/tdf163894_from_top: a
    /// dictionary's headers show the first and the last entry of the page).
    /// </summary>
    string? CharacterReference(string name, bool last, FieldInline field, PageBox? on)
    {
        var style = context.Styles.Find(name) is { Type: "character" } byId ? byId
            : context.Styles.IdByName(name, "character") is { } id ? context.Styles.Find(id)
            : StyleSheet.IdOfShown(name) is { } made && context.Styles.Find(made) is { Type: "character" } shown ? shown : null;
        if (style == null)
            return null;
        // The groups of runs in the style, in a paragraph's order.
        List<string> Groups(ParagraphBlock paragraph)
        {
            var groups = new List<string>();
            StringBuilder? current = null;
            foreach (var inline in paragraph.Content)
            {
                if (inline is TextInline text && text.Format.Style == style.Id)
                    (current ??= new StringBuilder()).Append(text.Text);
                else if (inline is TextInline or TabInline or FieldInline && current != null)
                {
                    groups.Add(current.ToString());
                    current = null;
                }
            }
            if (current != null)
                groups.Add(current.ToString());
            return groups.Where(g => g.Trim().Length > 0).ToList();
        }
        // The groups of runs in the style on a page, as its body's lines show them (a paragraph's runs on the pages
        // they stand on).
        List<string> OnPage(PageBox page)
        {
            var groups = new List<string>();
            StringBuilder? current = null;
            foreach (var line in page.Lines.Where(l => l.Top >= page.BodyTop - 0.5 && l.Top < page.BodyBottom))
            {
                foreach (var piece in line.Line.Pieces)
                {
                    if (piece.Style.CharacterStyle == style.Id && !piece.IsLabel)
                        (current ??= new StringBuilder()).Append(piece.Text);
                    else if (current != null && piece.Text.Trim().Length > 0)
                    {
                        groups.Add(current.ToString());
                        current = null;
                    }
                }
            }
            if (current != null)
                groups.Add(current.ToString());
            return groups.Where(g => g.Trim().Length > 0).ToList();
        }
        string? found = null;
        if (on != null)
        {
            var source = Current is { } current && !current.Contains(on) && on.Lines.Count == 0 ? pages.FirstOrDefault(p => p.Number == on.Number) : on;
            if (source == null)
                guessed = true;
            var here = source != null ? OnPage(source) : [];
            found = here.Count > 0 ? last ? here[^1] : here[0] : null;
            foreach (var page in Before(on))
            {
                if (found != null)
                    break;
                found = OnPage(page).LastOrDefault();
            }
        }
        else if (paragraphOf.TryGetValue(field, out var paragraph))
        {
            var at = Order.GetValueOrDefault(paragraph.Id);
            found = Paragraphs.Take(at + 1).SelectMany(Groups).LastOrDefault() ?? Paragraphs.Skip(at + 1).SelectMany(Groups).FirstOrDefault();
        }
        return found?.Trim() ?? T($"Error! Use the Home tab to apply {name} to the text that you want to appear here.",
            $"Fehler! Verwenden Sie die Registerkarte 'Start', um {name} dem Text zuzuweisen, der hier angezeigt werden soll.");
    }

    /// <summary>
    /// The level of a built-in heading style's name in the languages Word names it in (heading 1, Überschrift 1, Titre 1,
    /// Título 1, Titolo 1, Kop 1 …; field codes name styles as the user's Word does), or null.
    /// </summary>
    static int? Heading(string name)
    {
        var match = System.Text.RegularExpressions.Regex.Match(name.Trim(),
            @"^(heading|überschrift|titre|título|titulo|titolo|kop|rubrik|otsikko|overskrift|nagłówek|заголовок|başlık|nadpis|címsor|kopregel|cabeçalho|títol)\s*(\d)$",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);
        return match.Success ? match.Groups[2].Value[0] - '0' : null;
    }

    /// <summary>The text of inlines as a paragraph shows it.</summary>
    /// <param name="open">Whether as in the fields of OpenDocument texts: a line break is a space, and the marks of notes are left out.</param>
    static string Text(IEnumerable<Inline> inlines, bool open = false)
    {
        var sb = new StringBuilder();
        foreach (var inline in inlines)
        {
            switch (inline)
            {
                case TextInline t: sb.Append(t.Text); break;
                case TabInline: sb.Append(' '); break;
                case FieldInline f: sb.Append(Text(f.Cached, open)); break;
                case NoteReferenceInline n when !open: sb.Append(n.Mark); break;
                case BreakInline when open: sb.Append(' '); break;
            }
        }
        return sb.ToString();
    }

    /// <summary>
    /// Where Word's own date data, those of Windows, differ from .NET's, by culture ("de-CH") or language ("de"): AM and PM (none in most
    /// European languages, upper case in English but in a few countries), the short time where it is not that of twelve hours, "h:mm" with
    /// AM or PM after it (measured with docx/local/datelang and, in the afternoon, with TIME fields without a picture in 80 languages:
    /// "4:56 PM", in German, French or Italian "4:56 "), the short date and the long time; null where they agree. The calendar is the
    /// Gregorian in all of them (ar-SA too).
    /// </summary>
    static readonly Dictionary<string, (string? Am, string? Pm, string? Time, string? Date, string? LongTime)> WordDates = new(StringComparer.OrdinalIgnoreCase)
    {
        ["en"] = ("AM", "PM", null, null, null),
        ["en-AU"] = ("AM", "PM", null, "d/MM/yyyy", null),
        ["en-IE"] = ("am", "pm", null, null, null),
        ["en-IN"] = ("AM", "PM", null, "dd-MM-yyyy", "HH:mm:ss"),
        ["en-NZ"] = ("am", "pm", null, null, null),
        ["en-ZA"] = ("am", "pm", null, null, null),
        ["de"] = ("", "", null, null, null),
        ["de-AT"] = ("AM", "PM", null, null, null),
        ["de-CH"] = ("AM", "PM", null, null, null),
        ["fr"] = ("", "", null, null, null),
        ["fr-BE"] = ("", "", null, "dd-MM-yy", null),
        ["fr-CA"] = ("", "", null, null, "HH:mm:ss"),
        ["fr-CH"] = ("AM", "PM", null, null, null),
        ["es"] = ("", "", null, null, null),
        ["es-AR"] = (null, null, null, null, null),
        ["es-CL"] = (null, null, null, null, null),
        ["es-CO"] = (null, null, null, null, null),
        ["es-ES"] = ("", "", null, "dd/MM/yyyy", null),
        ["es-MX"] = ("a. m.", "p. m.", null, null, "hh:mm:ss tt"),
        ["it"] = ("", "", null, null, null),
        ["it-CH"] = ("AM", "PM", null, null, null),
        ["nl"] = ("", "", null, null, null),
        ["nl-NL"] = ("", "", null, "d-M-yyyy", null),
        ["lb"] = ("", "", null, "dd.MM.yy", null),
        ["da"] = ("", "", null, "dd-MM-yyyy", "HH:mm:ss"),
        ["nn"] = ("f.m.", "e.m.", null, null, null),
        ["sv"] = ("", "", "h.mm tt", null, null),
        ["fi"] = (null, null, "h.mm tt", null, null),
        ["lv"] = ("priekšp.", "pēcp.", null, null, null),
        ["ru"] = ("", "", null, null, "H:mm:ss"),
        ["uk"] = ("", "", null, null, "H:mm:ss"),
        ["be"] = ("", "", null, "dd.MM.yy", null),
        ["bg"] = ("", "", null, "d.M.yyyy 'г.'", "H:mm:ss"),
        ["hr"] = ("", "", null, "d.M.yyyy.", "H:mm:ss"),
        ["hy"] = ("", "", null, null, null),
        ["sq"] = ("p.d.", "m.d.", null, null, null),
        ["hu"] = (null, null, "tt h:mm", null, null),
        ["pl"] = ("AM", "PM", null, null, null),
        ["pt"] = ("", "", null, null, null),
        ["tr"] = ("ÖÖ", "ÖS", null, null, null),
        ["el"] = ("πμ", "μμ", null, null, "h:mm:ss tt"),
        ["id"] = ("AM", "PM", "h.mm tt", null, null),
        ["vi"] = (null, null, null, null, "h:mm:ss tt"),
        ["ja"] = ("午前", "午後", "tth時m分", null, null),
        ["zh"] = ("上午", "下午", "H时m分", null, null),
        ["ko"] = ("오전", "오후", "tt h시 m분", "yyyy-MM-dd", null),
        ["ar"] = ("ص", "م", "h:mm  tt", "dd/MM/yyyy", "hh:mm:ss  tt"),
        // With a plain quotation mark, not the gershayim; its AM by its PM.
        ["he"] = ("לפנה\"צ", "אחה\"צ", null, "dd/MM/yyyy", null),
    };

    static readonly System.Collections.Concurrent.ConcurrentDictionary<string, CultureInfo?> languageCultures = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The culture a w:lang value ("en-US") formats dates in, as Word does, or null where .NET knows none.</summary>
    internal static CultureInfo? LanguageCulture(string? language) => string.IsNullOrEmpty(language) ? null : languageCultures.GetOrAdd(language, name =>
    {
        try
        {
            var culture = (CultureInfo)CultureInfo.GetCultureInfo(name).Clone();
            var format = culture.DateTimeFormat;
            if (format.Calendar is not GregorianCalendar)
                format.Calendar = new GregorianCalendar();
            if (!WordDates.TryGetValue(culture.Name, out var word))
                WordDates.TryGetValue(culture.TwoLetterISOLanguageName, out word);
            (format.AMDesignator, format.PMDesignator) = (word.Am ?? format.AMDesignator, word.Pm ?? format.PMDesignator);
            (format.ShortTimePattern, format.LongTimePattern) = (word.Time ?? "h:mm tt", word.LongTime ?? format.LongTimePattern);
            format.ShortDatePattern = word.Date ?? format.ShortDatePattern;
            // The names of months and days are Windows', not .NET's, which change with the system.
            if (OfficeDates.Of(name) is { } names)
            {
                (format.MonthNames, format.MonthGenitiveNames) = (names.MonthNames, names.MonthGenitiveNames);
                (format.AbbreviatedMonthNames, format.AbbreviatedMonthGenitiveNames) = (names.AbbreviatedMonthNames, names.AbbreviatedMonthGenitiveNames);
                (format.DayNames, format.AbbreviatedDayNames) = (names.DayNames, names.AbbreviatedDayNames);
            }
            return CultureInfo.ReadOnly(culture);
        }
        catch (CultureNotFoundException)
        {
            return null;
        }
    });

    /// <summary>
    /// DATE, TIME, PRINTDATE and SAVEDATE show the time of printing in the picture of their \@ switch, else in the
    /// short date (or short time) of the field's language, whose names and AM/PM they take too, whatever the
    /// computer's regional settings (measured with docx/local/datelang on a German Windows: en-US "Tuesday, October
    /// 13, 2026", "10/13/2026" and "12:22 PM", de-DE "Dienstag", "13.10.2026" and no AM/PM, fr-FR "mardi",
    /// "13/10/2026" and "oct."); Word's AM/PM is .NET's tt.
    /// </summary>
    string Date(FieldInline field, List<string> words)
    {
        var culture = LanguageCulture(field.Format.Language) ?? LanguageCulture(context.Culture.Name) ?? context.Culture;
        // SAVEDATE too shows the time Word prints the document, whatever its properties say (measured with
        // docx/local/svd-core, svd-none: saved 2020-01-02 or without core properties, both print the export time, a
        // CREATEDATE its result, locked fields theirs; docx/external/libreoffice/extras-ooxmlexport/
        // tdf148380_modifiedField, pandoc/text_in_shape_format).
        var time = now;
        var at = words.IndexOf("\\@");
        // Without a picture PRINTDATE and SAVEDATE show the short date and the long time of the field's language, to the
        // minute (docx/external/libreoffice/extras-ooxmlexport/tdf148380_printField: "12/10/2026 11:21:00" in en-GB,
        // "3:34:00 PM" printed at 15:34:25).
        var dated = field.Type is "PRINTDATE" or "SAVEDATE";
        if (dated)
            time = new DateTime(time.Year, time.Month, time.Day, time.Hour, time.Minute, 0, time.Kind);
        var picture = at >= 0 && at + 1 < words.Count ? words[at + 1]
            : field.Type == "TIME" ? culture.DateTimeFormat.ShortTimePattern
            : dated ? culture.DateTimeFormat.ShortDatePattern + " " + culture.DateTimeFormat.LongTimePattern
            : culture.DateTimeFormat.ShortDatePattern;
        // The cultures say "tt" for what a picture calls AM/PM.
        return Dated(time, at >= 0 && at + 1 < words.Count ? picture : picture.Replace("tt", "am/pm", StringComparison.Ordinal), culture);
    }

    /// <summary>
    /// A time in a picture as Word's fields have them ("dd.MM.yyyy HH:mm"): D, Y and S say what d, y and s do; a letter alone is a number
    /// without a zero before it, a year of two digits; one repeated more often than it has forms begins anew ("ddddd" prints "Tuesday29");
    /// letters without a meaning print as they are (measured with Word on 50 pictures).
    /// </summary>
    internal static string Dated(DateTime time, string picture, CultureInfo culture)
    {
        var sb = new StringBuilder();
        var quoted = false;
        // The part that ends before the place in the picture: a further one of its letter stands apart from it by an empty text.
        var before = '\0';
        for (var i = 0; i < picture.Length; i++)
        {
            var c = picture[i];
            var (letter, most) = quoted ? default : c switch
            {
                'd' or 'D' => ('d', 4),
                'M' => ('M', 4),
                'y' or 'Y' => ('y', 4),
                'h' or 'H' => (c, 2),
                'm' => ('m', 2),
                's' or 'S' => ('s', 2),
                _ => default((char Letter, int Most)),
            };
            if (letter != 0)
            {
                var count = 1;
                while (count < most && i + 1 < picture.Length && (picture[i + 1] == c || letter is 'd' or 'y' or 's' && char.ToLowerInvariant(picture[i + 1]) == letter))
                    (count, i) = (count + 1, i + 1);
                if (before == letter)
                    sb.Append("''");
                if (letter == 'd' && count == 1 && OfficeDates.First(culture.Name, time.Day) && picture.AsSpan(i + 1).StartsWith(" MMMM", StringComparison.Ordinal))
                    sb.Append("'1er'");
                else
                    sb.Append(letter, letter == 'y' && count == 1 ? 2 : count);
                before = letter;
                continue;
            }
            before = '\0';
            if (c == '\'')
            {
                quoted = !quoted;
                sb.Append(c);
                continue;
            }
            if (!quoted && (picture.AsSpan(i).StartsWith("am/pm", StringComparison.OrdinalIgnoreCase)))
            {
                sb.Append("tt");
                i += 4;
                continue;
            }
            // A backslash takes the character after it as it is (docx/external/libreoffice/extras-uiwriter/tdf164620:
            // "dddd\ dd\ MMMM\ yyyy" prints "Wednesday 14 October 2026", "dd\/MM\/yyyy\ H:mm:ss\ AM/PM"
            // "14/10/2026 15:36:19 PM").
            if (!quoted && c == '\\')
            {
                if (i + 1 < picture.Length)
                    sb.Append('\\').Append(picture[++i]);
                continue;
            }
            // Separators stay as written, not the culture's, and so do letters .NET alone gives a meaning.
            if (!quoted && (c is '/' or ':' or '%' || char.IsAsciiLetter(c)))
            {
                sb.Append('\\').Append(c);
                continue;
            }
            sb.Append(c);
        }
        if (sb.Length == 0)
            return "";
        // A picture of one letter names a whole format of .NET's.
        if (sb.Length == 1)
            sb.Insert(0, '%');
        try
        {
            return time.ToString(sb.ToString(), culture);
        }
        catch (FormatException)
        {
            return time.ToString(culture);
        }
    }

    /// <summary>IF: compares two values (as numbers where both are, else as text, * and ? matching any) and shows one of two texts.</summary>
    static string? Condition(List<string> words)
    {
        if (words.Count < 6 || words[2] is not ("=" or "<>" or "<" or "<=" or ">" or ">="))
            return null;
        var (a, op, b) = (words[1], words[2], words[3]);
        int comparison;
        if (double.TryParse(a, NumberStyles.Float, CultureInfo.InvariantCulture, out var x) && double.TryParse(b, NumberStyles.Float, CultureInfo.InvariantCulture, out var y))
            comparison = x.CompareTo(y);
        else if (op is "=" or "<>" && (b.Contains('*') || b.Contains('?')))
            comparison = System.Text.RegularExpressions.Regex.IsMatch(a, "^" + System.Text.RegularExpressions.Regex.Escape(b).Replace("\\*", ".*").Replace("\\?", ".") + "$") ? 0 : 1;
        else
            comparison = string.CompareOrdinal(a, b);
        var result = op switch
        {
            "=" => comparison == 0, "<>" => comparison != 0, "<" => comparison < 0, "<=" => comparison <= 0, ">" => comparison > 0, _ => comparison >= 0,
        };
        return result ? words[4] : words[5];
    }

    /// <summary>The words of a field instruction, quotes removed from quoted ones.</summary>
    internal static List<string> Words(string instruction)
    {
        var words = new List<string>();
        var sb = new StringBuilder();
        var quoted = false;
        var any = false;
        foreach (var c in instruction)
        {
            if (c == '"')
            {
                // A switch written against its argument's quote is a word of its own (docx/external/libreoffice/
                // extras-uiwriter/tdf164620: SAVEDATE \@"MMMM\ d', 'yyyy").
                if (!quoted && sb.Length == 2 && sb[0] == '\\')
                {
                    words.Add(sb.ToString());
                    sb.Clear();
                }
                quoted = !quoted;
                any = true;
                continue;
            }
            if (char.IsWhiteSpace(c) && !quoted)
            {
                if (sb.Length > 0 || any)
                    words.Add(sb.ToString());
                sb.Clear();
                any = false;
                continue;
            }
            sb.Append(c);
        }
        if (sb.Length > 0 || any)
            words.Add(sb.ToString());
        // A backslash before the field's name does not hide it (as Model.TypeOf).
        if (words.Count > 0 && words[0].Length > 1 && words[0][0] == '\\' && char.IsLetter(words[0][1]))
            words[0] = words[0].TrimStart('\\');
        return words;
    }
}
