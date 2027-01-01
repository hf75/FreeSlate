using System.Collections.Immutable;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Layout;
using FreeSlate.Fonts;
using FreeSlate.Opc;
using FreeSlate.Rendering;

namespace FreeSlate;

/// <summary>The kinds of files a document is given out as (see WordDocument.ToArray).</summary>
public enum WordFormat
{
    /// <summary>Word's own (.docx).</summary>
    OpenXml,

    /// <summary>A text of OpenDocument (.odt).</summary>
    OpenDocument,
}

/// <summary>
/// A Word document opened to change it and to save it (catalog: package.opc): its paragraphs by the ids the reader gives
/// them (Block.Id, which the places of its pages name, see PlacesItem) and keep through changes; text replaced at places
/// of a paragraph's text (Docx.ParagraphText), a paragraph split in two, joined with the next or taken away, text and
/// paragraphs given direct formatting (Docx.TextFormatting, Docx.ParagraphFormatting), as tracked changes where an
/// author is set (Docx.Tracking); markup, blocks and notes put in with the parts they bring (see InsertMarkup); each
/// change undone and done again; its pages as it reads now (with its markup or as all its tracked changes accepted);
/// and the document saved as DOCX: the stretches of its body it changed written anew in the XML they were read from,
/// every other byte of the package as it was (see Docx.TextEdits).
/// A change is made in the XML the blocks it touches were read from, a stretch of the main part's text: parsed afresh,
/// changed, made ready as the part was when it was loaded and read anew in place of those blocks (ModelReader.Reread),
/// the numbers of the lists after it worked out anew; its pages are laid out again from the last checkpoint before it
/// (Paginator.Relayout). Where reading cannot begin afresh around a change (a paragraph whose mark is hidden, a field
/// reaching to the body's end, a content control showing a placeholder that later ones show too), the document is read
/// again whole. Changes reach the body's paragraphs, in tables and text boxes too, the notes' (see ReadNotes) and those
/// of headers and footers (see ChangeStory).
/// </summary>
public sealed partial class WordDocument : IEditableDocument
{
    readonly OpcPackage package;
    readonly FontLocator? fonts;
    readonly CultureInfo culture;
    readonly DateTime? printed;
    readonly bool markup;
    DocumentContext context = null!;
    ModelReader reader = null!;

    /// <summary>The body's blocks as the document reads now, and its paragraphs (of tables and text boxes too) by id, each with the block of the body it stands in.</summary>
    List<Block> blocks = [];
    readonly Dictionary<int, (ParagraphBlock Paragraph, Block Top)> paragraphs = [];

    /// <summary>
    /// The body's blocks as a version keeps them (see Version): the same as blocks, in a list that shares what a change
    /// left as it was with the list before it, so that each version costs what its change read anew, not all the blocks.
    /// </summary>
    ImmutableList<Block> kept = [];

    /// <summary>The blocks of the body the last change read anew (all of them where it read the document whole).</summary>
    List<Block> fresh = [];

    /// <summary>
    /// The main part's bytes as the document was read from them whole last, their text, its loaded body, and the start
    /// tags of its root and body with end tags for them, which stretches of the body are parsed within (see Stretch).
    /// </summary>
    byte[] whole = null!;
    PartText wholeText = null!;
    XElement? body;
    string head = "", tail = "";

    /// <summary>The stretches of the body changed since it was read whole, in order (see Island); the versions share what they have alike.</summary>
    ImmutableList<Island> islands = [];

    /// <summary>
    /// The stretches of the body read anew since (see Piece), in order; the piece each child of the body read anew was read from, and
    /// the slice of it (see Slice).
    /// </summary>
    readonly List<Piece> pieces = [];
    readonly Dictionary<XElement, Piece> pieceOf = new(ReferenceEqualityComparer.Instance);
    readonly Dictionary<XElement, Slice> sliceOf = new(ReferenceEqualityComparer.Instance);

    /// <summary>The versions of the document, one for each change (see Version), and the one it reads as now.</summary>
    readonly List<Version> versions = [];
    int version;

    /// <summary>How often the document was read whole, when it was opened and where a change could not be read anew.</summary>
    int wholeReads;

    /// <summary>
    /// The layout of the body as it read when its pages were laid out last: the blocks, the paginator (which lays them out
    /// again from its checkpoints), the pages it gave, their scenes, the papers they name and the budget of 3D text each
    /// had and took (see DocumentContext.Text3DBudget); null before the first or after the document was read whole.
    /// </summary>
    List<Block>? laid;
    ParagraphLayout? layout;
    Paginator? paginator;
    PageRenderer? renderer;
    List<PageBox> shown = [];
    List<PageScene>? scenes;
    List<(int Paper, double Budget, double Cost, int Papers)> drawnAs = [];

    /// <summary>The papers of the pages drawn, in the order they came (a page's scene names its paper by its place here), of which a page and those before it hold so many (see drawnAs).</summary>
    readonly List<(double Width, double Height)> papers = [];

    /// <summary>
    /// How many pages drawn when they were asked for stay drawn (see Scene): those nearest the page asked for last, the
    /// others back to their sketches, to be drawn again when they are asked for again; so a long document scrolled
    /// through or written out keeps the drawings of so many pages, not of all of them.
    /// </summary>
    const int PagesKeptDrawn = 32;

    /// <summary>How many of the scenes are drawn (see PagesKeptDrawn).</summary>
    int drawnScenes;

    /// <summary>The budget of 3D text the document's pages are drawn with, from the first (see DocumentContext.Text3DBudget).</summary>
    double budget;

    /// <summary>
    /// A stretch of the main part's text as read whole (Start to End) and the text that stands there now, so many characters (Length):
    /// runs of the texts it was read from, one after the other (see Run). A change in it takes the place of the runs it changed (see
    /// Piece), so that a version keeps the text it changed and shares the rest with the others, not the whole stretch again.
    /// </summary>
    sealed record Island(int Start, int End, ImmutableList<Run> Runs, int Length)
    {
        public Island(int start, int end, string text) : this(start, end, [new Run(text, 0, text.Length)], text.Length)
        {
        }

        /// <summary>The text that stands there now, put together: as long as the stretch, for reading it, not for keeping.</summary>
        public string Text
        {
            get
            {
                if (Runs.Count == 1 && Runs[0] is { From: 0 } only && only.Length == only.Source.Length)
                    return only.Source;
                var text = new StringBuilder(Length);
                foreach (var run in Runs)
                    text.Append(run.Source, run.From, run.Length);
                return text.ToString();
            }
        }

        /// <summary>Whether it reads as <paramref name="text"/> from <paramref name="start"/> to <paramref name="end"/>.</summary>
        public bool Reads(string text, int start, int end)
        {
            if (Length != end - start)
                return false;
            foreach (var run in Runs)
            {
                if (!text.AsSpan(start, run.Length).SequenceEqual(run.Source.AsSpan(run.From, run.Length)))
                    return false;
                start += run.Length;
            }
            return true;
        }

        /// <summary>The first of the islands (in order) a test holds for that holds for all after it too; their count where it holds for none.</summary>
        public static int First(ImmutableList<Island> islands, Func<Island, bool> holds)
        {
            var (low, high) = (0, islands.Count);
            while (low < high)
            {
                var middle = (low + high) / 2;
                if (holds(islands[middle]))
                    high = middle;
                else
                    low = middle + 1;
            }
            return low;
        }

        /// <summary>The stretches two versions changed otherwise: those of either the other has not, alike in place and text.</summary>
        public static List<Island> Differing(ImmutableList<Island> one, ImmutableList<Island> other)
        {
            var differ = new List<Island>();
            for (var (i, j) = (0, 0); i < one.Count || j < other.Count;)
            {
                var (a, b) = (i < one.Count ? one[i] : null, j < other.Count ? other[j] : null);
                if (a != null && b != null && a.Start == b.Start)
                {
                    if (!a.Equals(b))
                        differ.AddRange([a, b]);
                    (i, j) = (i + 1, j + 1);
                }
                else if (a != null && (b == null || a.Start < b.Start))
                {
                    differ.Add(a);
                    i++;
                }
                else
                {
                    differ.Add(b!);
                    j++;
                }
            }
            return differ;
        }
    }

    /// <summary>A run of a text: so many characters of <paramref name="Source"/> from <paramref name="From"/> on, kept without copying them.</summary>
    readonly record struct Run(string Source, int From, int Length);

    /// <summary>
    /// A stretch of the main part's text as read whole (Start to End) that the body read anew since: its text in slices, each read at
    /// once (see Slice), and the same text as runs, one for each slice (see Island), so many characters in all (Length). A change of
    /// some of its children reads those anew and takes the place of their slices, the others staying as they were read (see Reach).
    /// </summary>
    sealed class Piece(int start, int end, ImmutableList<Slice> slices, ImmutableList<Run> runs, int length)
    {
        public int Start { get; } = start;
        public int End { get; } = end;
        public ImmutableList<Slice> Slices { get; set; } = slices;
        public ImmutableList<Run> Runs { get; set; } = runs;
        public int Length { get; set; } = length;
    }

    /// <summary>
    /// A slice of a piece read at once: the text of <paramref name="Read"/> from <paramref name="From"/> to <paramref name="To"/>, within
    /// the tags around the body (see head), and the children of the body read from it, in order, whose line info is where they stand in Read.
    /// </summary>
    sealed record Slice(PartText Read, int From, int To, IReadOnlyList<XElement> Children);

    /// <summary>
    /// Where a change of children of the body stands (see ReachOf): the stretch of the main part's text as read whole it takes the place
    /// of (Start to End: the pieces its first and last children were read from, else these children's own), the children it reads anew
    /// (Old) and the stretch of their text it is made in (Stretch). Where the first was read from a piece (First), the piece's slices
    /// before its own (the one at FirstSlice) stay, with the part of that slice before it (Before, its run BeforeRun), so many characters
    /// in all (LengthBefore); likewise after the last (Last, LastSlice, After, AfterRun, LengthAfter).
    /// </summary>
    sealed record Reach(int Start, int End, List<XElement> Old, Stretch Stretch, Piece? First, int FirstSlice, Slice? Before, Run BeforeRun,
        int LengthBefore, Piece? Last, int LastSlice, Slice? After, Run AfterRun, int LengthAfter)
    {
        /// <summary>Whether the change stands within one piece, which it then changes in place.</summary>
        public bool InOnePiece => First != null && ReferenceEquals(First, Last);

        /// <summary>The slices of the stretch after the change: those that stay, with the change's own (<paramref name="made"/>) in place of the others.</summary>
        public ImmutableList<Slice> Slices(Slice made) =>
            Joined(First?.Slices, Last?.Slices, [.. Before != null ? [Before] : Array.Empty<Slice>(), made, .. After != null ? [After] : Array.Empty<Slice>()]);

        /// <summary>The runs of the stretch's text after the change, one for each of its slices (see Slices).</summary>
        public ImmutableList<Run> Runs(Run made) =>
            Joined(First?.Runs, Last?.Runs, [.. Before != null ? [BeforeRun] : Array.Empty<Run>(), made, .. After != null ? [AfterRun] : Array.Empty<Run>()]);

        ImmutableList<T> Joined<T>(ImmutableList<T>? first, ImmutableList<T>? last, T[] middle)
        {
            if (InOnePiece)
                return first!.RemoveRange(FirstSlice, LastSlice - FirstSlice + 1).InsertRange(FirstSlice, middle);
            var list = ImmutableList.CreateBuilder<T>();
            if (first != null)
                list.AddRange(first.Take(FirstSlice));
            list.AddRange(middle);
            if (last != null)
                list.AddRange(last.Skip(LastSlice + 1));
            return list.ToImmutable();
        }
    }

    /// <summary>
    /// A version of the document: the main part's bytes it was read from whole, the stretches of its body changed since,
    /// its body's blocks (see kept), whose ids the blocks read for it again take, and the other parts as it has them (see
    /// partBytes).
    /// </summary>
    sealed record Version(byte[] Whole, ImmutableList<Island> Islands, ImmutableList<Block> Blocks, ImmutableDictionary<string, byte[]?> Parts);

    WordDocument(OpcPackage package, FontLocator? fonts, CultureInfo culture, DateTime? printed, bool markup)
    {
        (this.package, this.fonts, this.culture, this.printed, this.markup) = (package, fonts, culture, printed, markup);
        ReadWhole(portions: true);
    }

    /// <summary>
    /// Opens a Word document, read into memory (so that it can be saved over its file): a password-protected one with its
    /// password (it is saved without it); its fields of the date print at <paramref name="printed"/> (now when null), its
    /// numbers and dates in <paramref name="culture"/>; with <paramref name="markup"/> it reads with its tracked changes
    /// and comments as Word shows them with all markup (catalog: review.revisions), else as all of them accepted.
    /// </summary>
    /// <exception cref="PasswordException">The document needs a password, or the password is wrong.</exception>
    public static WordDocument Open(string path, string? password = null, FontLocator? fonts = null, CultureInfo? culture = null, DateTime? printed = null,
        bool markup = false) =>
        Open(File.ReadAllBytes(path), password, fonts, culture, printed, markup);

    /// <summary>Opens a Word document from its bytes, as Open opens a file.</summary>
    /// <exception cref="PasswordException">The document needs a password, or the password is wrong.</exception>
    public static WordDocument Open(byte[] bytes, string? password = null, FontLocator? fonts = null, CultureInfo? culture = null, DateTime? printed = null,
        bool markup = false) =>
        new(OpcPackage.Open(bytes, password).Holding("Word document"), fonts, culture ?? CultureInfo.CurrentCulture, printed, markup);

    /// <summary>
    /// Opens a text of OpenDocument that is encrypted for the holders of OpenPGP keys, as LibreOffice saves one, with one of these keys;
    /// any other document opens as Open opens it.
    /// </summary>
    /// <param name="key">The key with its secret part, opened with its passphrase (see <see cref="OpenPgpKey.Open(string, string?)"/>).</param>
    /// <exception cref="PasswordException">The document is not encrypted for this key, whose secret part may be missing or locked; or it needs a password.</exception>
    public static WordDocument OpenWithKey(string path, OpenPgpKey key, FontLocator? fonts = null, CultureInfo? culture = null, DateTime? printed = null, bool markup = false) =>
        OpenWithKey(File.ReadAllBytes(path), key, fonts, culture, printed, markup);

    /// <summary>Opens a text of OpenDocument that is encrypted for the holders of OpenPGP keys from its bytes; see <see cref="OpenWithKey(string, OpenPgpKey, FontLocator?, CultureInfo?, DateTime?, bool)"/>.</summary>
    /// <exception cref="PasswordException">The document is not encrypted for this key, whose secret part may be missing or locked; or it needs a password.</exception>
    public static WordDocument OpenWithKey(byte[] bytes, OpenPgpKey key, FontLocator? fonts = null, CultureInfo? culture = null, DateTime? printed = null, bool markup = false) =>
        new(OpcPackage.Open(bytes, key).Holding("Word document"), fonts, culture ?? CultureInfo.CurrentCulture, printed, markup);

    /// <summary>
    /// The author whose changes are tracked changes (Word's Track Changes: see Docx.Tracking), or null: changes are made
    /// as they are; and the time they carry, now where null.
    /// </summary>
    public string? Author { get; set; }
    public DateTime? ChangedAt { get; set; }

    /// <summary>
    /// The tracked changes a change is made as, from the id <paramref name="firstId"/> gives on, or null without Author: by
    /// Author at ChangedAt (now where null); by "Author" where the document's settings ask for personal information to be
    /// removed (w:removePersonalInformation), at no time where they ask for times to be removed (w:removeDateAndTime), as
    /// Word writes them on saving (found with scratch/CommentTrip: Word saves the comments of such documents by its own
    /// word for an author, "Autor" in German).
    /// </summary>
    Tracking? Tracked(Func<int> firstId) => Author is { } author && Writer(author) is var (name, date) ? new Tracking(name, date, firstId()) : null;

    /// <summary>Who a change or a comment is written by and when, as the document's settings let them be (see Tracked).</summary>
    (string Author, DateTime? Date) Writer(string author) =>
        (context.Settings.Child("removePersonalInformation").OnOff() == true ? "Author" : author,
            context.Settings.Child("removeDateAndTime").OnOff() == true ? null : ChangedAt ?? DateTime.Now);

    /// <summary>The id the next tracked change takes: one more than the greatest id the main part's elements have.</summary>
    int changeId = -1;

    /// <summary>The parts besides the main part whose ids the next tracked change's id is past (see ChangeId).</summary>
    readonly HashSet<string> idsKnown = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The body's blocks as the document reads now.</summary>
    public IReadOnlyList<Block> Blocks
    {
        get
        {
            Read();
            return blocks;
        }
    }

    /// <summary>A paragraph of the body, of a note or of a header or footer (of their tables and text boxes too) by its id, or null.</summary>
    public ParagraphBlock? Paragraph(int id) => Found(id)?.Paragraph;

    /// <summary>The text of a paragraph (see ParagraphText).</summary>
    public string Text(int paragraph) => ParagraphText.Of(Find(paragraph).Paragraph);

    /// <summary>
    /// Whether a paragraph of that id is the body's, a footnote's or endnote's or a header's or footer's (in tables and
    /// text boxes too), which the document changes; those of headers and footers once the layout read them.
    /// </summary>
    public bool Contains(int paragraph) => Found(paragraph) != null;

    /// <summary>The first paragraph of the body, of the first cell where a table begins it (see IEditableDocument.Beginning).</summary>
    public int? Beginning => Blocks.Select(b => b is ParagraphBlock paragraph ? paragraph.Id : Within(b).Cast<int?>().FirstOrDefault()).FirstOrDefault(id => id != null);

    /// <summary>The word a place stands inside, as Word's formatting buttons take it (see Editing.Words).</summary>
    public (int Offset, int Length)? WordAt(int paragraph, int offset)
    {
        var p = Find(paragraph).Paragraph;
        var text = ParagraphText.Of(p);
        return Editing.Words.Around(text, offset - p.TextOffset) is var (at, length) ? (at + p.TextOffset, length) : null;
    }

    /// <summary>Whether a change can be undone, and one undone done again.</summary>
    public bool CanUndo => version > 0;
    public bool CanRedo => version + 1 < versions.Count;

    /// <summary>How many changes the document holds as it reads now: 0 as opened, one more for each change made, one less for each undone.</summary>
    public int Changes => version;

    /// <summary>
    /// The paragraph just before or after a paragraph in its body, table cell or text box, or null where none is (at its
    /// edge, or where a table stands between).
    /// </summary>
    public int? Before(int paragraph) => Beside(paragraph, -1);
    public int? After(int paragraph) => Beside(paragraph, 1);

    /// <summary>Deleting a selection over paragraphs keeps the mark of the one it begins inside, as Word does (see IEditableDocument.KeepsMarks).</summary>
    public bool KeepsMarks => true;

    /// <summary>Whether changes are made as tracked changes: where an author is set (see Author).</summary>
    public bool Tracks => Author != null;

    /// <summary>
    /// The paragraph after or before a paragraph in reading order: on over the tables of its body, cell or text box, their
    /// cells row by row (a table's in a cell too); a text box is a story of its own, its paragraphs not among the body's.
    /// Null at the end of the body or of the text box.
    /// </summary>
    public int? Next(int paragraph) => Reading(paragraph, 1);
    public int? Previous(int paragraph) => Reading(paragraph, -1);

    int? Reading(int paragraph, int step)
    {
        var (p, top) = Find(paragraph);
        var (story, at) = StoryOf(top, p);
        var flat = Flat(story[at]);
        var k = flat.FindIndex(f => ReferenceEquals(f, p)) + step;
        while (k < 0 || k >= flat.Count)
        {
            at += step;
            if (at < 0 || at >= story.Count)
                return null;
            flat = Flat(story[at]);
            k = step > 0 ? 0 : flat.Count - 1;
        }
        return flat[k].Id;
    }

    /// <summary>
    /// The story a paragraph stands in, the body's blocks or the blocks of the text box nearest around it, and the place
    /// there of the block that holds it (itself, or a table it stands in).
    /// </summary>
    (List<Block> Story, int At) StoryOf(Block top, ParagraphBlock paragraph)
    {
        (List<Block>, int)? found = null;
        bool Search(Block block, List<Block> story, int at)
        {
            if (ReferenceEquals(block, paragraph))
            {
                found = (story, at);
                return true;
            }
            foreach (var list in ModelReader.Inner(block))
            {
                for (var k = 0; k < list.Count; k++)
                {
                    // A paragraph's lists are its text boxes, stories of their own; a table's its cells, in its story.
                    if (block is ParagraphBlock ? Search(list[k], list, k) : Search(list[k], story, at))
                        return true;
                }
            }
            return false;
        }
        var (list, index) = TopList(top, walking: true);
        return Search(top, list, index) ? found!.Value : throw new InvalidOperationException("The paragraph is not in the block.");
    }

    /// <summary>The paragraphs of a block in reading order, a table's cell by cell, row by row, not those of text boxes (see flat).</summary>
    List<ParagraphBlock> Flat(Block block)
    {
        if (block is ParagraphBlock paragraph)
            return [paragraph];
        if (flat is var (of, list) && ReferenceEquals(of, block))
            return list;
        var all = new List<ParagraphBlock>();
        void Add(Block inner)
        {
            if (inner is ParagraphBlock p)
                all.Add(p);
            else
            {
                foreach (var cell in ModelReader.Inner(inner))
                {
                    foreach (var b in cell)
                        Add(b);
                }
            }
        }
        Add(block);
        flat = (block, all);
        return all;
    }

    /// <summary>The paragraphs of the table walked last (see Flat), as a walk over a long table asks for them again and again.</summary>
    (Block Of, List<ParagraphBlock> Paragraphs)? flat;

    /// <summary>
    /// The id of the paragraph so many places before or after one in its body, cell or text box, or null; a walk over
    /// the body finds the places of its blocks in an index of them all (see IndexOf), one question alone by looking.
    /// </summary>
    int? Beside(int paragraph, int step, bool walking = true)
    {
        var (p, top) = Find(paragraph);
        return ListOf(top, p, walking) is var (list, index) && index + step >= 0 && index + step < list.Count && list[index + step] is ParagraphBlock beside
            ? beside.Id
            : null;
    }

    /// <summary>
    /// Replaces the text of a paragraph from a place, so many characters, by other text (without breaks): it takes the
    /// format of the text before it.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// The range holds what cannot be changed so (see TextEdits), or the paragraph would not read so afterwards (the place
    /// is in what the document computes, such as a table of contents, or keeps, such as an object); nothing changes.
    /// </exception>
    public void Replace(int paragraph, int offset, int length, string text) => Replace(paragraph, offset, length, text, onward: false);

    public void TakePart(int paragraph, int offset, int length) => Replace(paragraph, offset, length, "", onward: true);

    void Replace(int paragraph, int offset, int length, string text, bool onward)
    {
        var (p, top) = Find(paragraph);
        // Text put into a content control's placeholder takes its place, characters taken away there leave it, and a range
        // reaching into it from outside leaves it (see TextEdits.Placeholder); a range holding it whole takes it along (see TextEdits.Held).
        var shown = TextEdits.Placeholder(p, offset, length, onward);
        if (shown is var (_, _, last) && text.Length == 0 && offset + length <= last)
            return;
        if (shown is var (control, _, _))
            ShownAlike(control);
        foreach (var held in TextEdits.Held(p, offset, length, onward))
            ShownAlike(held);
        var expected = markup ? null : ParagraphText.Of(p) is var now && offset - p.TextOffset is var at and >= 0 && at + length <= now.Length
            ? shown is var (_, start, end) ? now.Remove(start - p.TextOffset, end - start).Insert(start - p.TextOffset, text)
                : now.Remove(at, length).Insert(at, TextEdits.Kept(p, offset, length, onward)).Insert(at, text)
            : null;
        Change(top, top, (stretch, tracking) => TextEdits.Replace(stretch, p, offset, length, text, tracking, onward));
        if (expected != null && !Reads(paragraph, expected))
            throw Refused("The paragraph would not read so: the place is in what the document computes or keeps.");
    }

    /// <summary>The paragraphs the last change read anew (see fresh), of tables and text boxes too.</summary>
    IEnumerable<ParagraphBlock> Fresh()
    {
        IEnumerable<ParagraphBlock> Within(Block block) =>
            (block is ParagraphBlock paragraph ? [paragraph] : Enumerable.Empty<ParagraphBlock>()).Concat(ModelReader.Inner(block).SelectMany(list => list).SelectMany(Within));
        return fresh.SelectMany(Within);
    }

    /// <summary>Whether a paragraph of the body, of a note, of a header or footer or of a comment reads so (as all its tracked changes accepted).</summary>
    bool Reads(int paragraph, string text) =>
        (paragraphs.TryGetValue(paragraph, out var found) || noteParagraphs.TryGetValue(paragraph, out found) || storyParagraphs.TryGetValue(paragraph, out found)
            || commentParagraphs.TryGetValue(paragraph, out found))
        && ParagraphText.Of(found.Paragraph) == text;

    /// <summary>The change just made taken back and forgotten, as if it had not been made: a refusal of it.</summary>
    NotSupportedException Refused(string why)
    {
        Go(version - 1);
        versions.RemoveRange(version + 1, versions.Count - version - 1);
        return new NotSupportedException(why);
    }

    /// <summary>Puts text into a paragraph at a place (see Replace).</summary>
    public void Insert(int paragraph, int offset, string text) => Replace(paragraph, offset, 0, text);

    /// <summary>Takes so many characters of a paragraph's text away from a place (see Replace).</summary>
    public void Delete(int paragraph, int offset, int length) => Replace(paragraph, offset, length, "");

    /// <summary>
    /// Splits a paragraph in two at a place, as Enter does; returns the id of the second, or of the paragraph the reader
    /// joins it into (the first, where its mark is hidden). The first keeps the paragraph's id.
    /// </summary>
    /// <exception cref="NotSupportedException">The place is within what cannot be split (a field, a content control); nothing changes.</exception>
    public int Split(int paragraph, int offset)
    {
        var (p, top) = Find(paragraph);
        var before = markup ? null : ParagraphText.Of(p);
        var second = 0;
        // The new paragraph after the paragraph, whose id stays with its text; split at its start, before it.
        var made = offset <= p.TextOffset ? 0 : 1;
        // At its end a paragraph whose style names another one for the paragraph after it (w:next) gives the new paragraph
        // that one, as Word's style for the following paragraph does: after a heading comes text.
        var next = offset >= ParagraphText.End(p) && context.Styles.Find(p.Format.Style) is { Next: { } following } style && following != style.Id
            ? context.Styles.Find(following) is { Default: true } ? "" : following
            : null;
        var where = Change(top, top, (stretch, tracking) =>
        {
            var (text, at) = TextEdits.Split(stretch, p, offset, tracking, next);
            second = at;
            return text;
        }, () => Plain(top, p) is { } i ? [.. blocks.Take(i + made), new ModelReader.NewBlock(), .. blocks.Skip(i + made)] : null);
        bool Second(XElement? element) => element != null && where(element) == second;
        // The second half may be a part of a paragraph the reader joins (a mark deleted or hidden), or an empty one with a
        // hidden mark, which the reader leaves out (see TextEdits.Split): then the paragraph after it.
        var id = Fresh().FirstOrDefault(p => (p.Parts ?? [p.Element]).Any(Second))?.Id
            ?? Fresh().Where(p => where(First(p)) > second).MinBy(p => where(First(p)))?.Id ?? paragraph;
        // Two paragraphs that read as the halves, the second where the place was.
        var at = offset - p.TextOffset;
        if (before != null && at >= 0 && at <= before.Length && !(Reads(id, before[at..]) && Beside(id, -1, walking: false) is { } first && Reads(first, before[..at])))
            throw Refused("The paragraph would not split so: the place is in what the document computes or keeps.");
        return id;
    }

    /// <summary>
    /// Joins a paragraph with the paragraph after it in its body, cell or text box, as Delete at its end does, or
    /// <paramref name="backward"/> as Backspace at the second's start does, the joined paragraph keeping the first's mark
    /// (see TextEdits.Join); returns the id of the joined paragraph, which stands where the first did.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// No paragraph follows it there, or the two cannot be joined so, or the joined paragraph would not read as the two
    /// one after the other; nothing changes.
    /// </exception>
    public int Join(int paragraph, bool backward = false) => Join(paragraph, backward, keepChange: false);

    /// <summary>
    /// Joins a paragraph with the paragraph after it as <see cref="Join(int, bool)"/> does; <paramref name="keepChange"/>, a tracked change
    /// of the first's formatting stays as it is (a join a program makes, as a write takes away a placeholder after the paragraphs it wrote,
    /// not one Word's Delete makes, which takes the change as accepted).
    /// </summary>
    public int Join(int paragraph, bool backward, bool keepChange)
    {
        var (p, top) = Find(paragraph);
        var (list, index) = ListOf(top, p) ?? throw new ArgumentException($"The document's body has no paragraph {paragraph}.", nameof(paragraph));
        if (index + 1 >= list.Count || list[index + 1] is not ParagraphBlock next)
            throw new NotSupportedException("No paragraph follows the paragraph in its body, cell or text box.");
        var both = markup ? null : ParagraphText.Of(p) + ParagraphText.Of(next);
        var (first, start) = (true, -1);
        var where = Change(top, ReferenceEquals(list, blocks) ? next : top, (stretch, tracking) =>
        {
            start = stretch.Find(First(p)) is { } element ? stretch.Text.Start(element) - stretch.Head : -1;
            var (text, stays) = TextEdits.Join(stretch, p, next, tracking, backward, keepChange);
            first = stays;
            return text;
        }, () => Plain(top, p) is { } i && next.Parts == null ? [.. blocks.Take(first ? i + 1 : i), .. blocks.Skip(first ? i + 2 : i + 1)] : null);
        // The joined paragraph begins where the first began (its id goes by its text and place, see ModelReader.Keep).
        var id = Fresh().FirstOrDefault(p => start >= 0 && where(First(p)) == start)?.Id ?? (first ? paragraph : next.Id);
        // Backspace before a paragraph the reader joined over a hidden mark shows that mark (see TextEdits.Join): the second
        // of them comes apart again after the joined one.
        if (both != null && !Reads(id, both) && !(backward && next.Parts != null && Beside(id, 1, walking: false) is { } apart
                && paragraphs.TryGetValue(id, out var joined) && ParagraphText.Of(joined.Paragraph) is var joinedText
                && both.StartsWith(joinedText, StringComparison.Ordinal) && Reads(apart, both[joinedText.Length..])))
            throw Refused("The paragraphs would not join so: one holds what the document computes or keeps.");
        return id;
    }

    /// <summary>
    /// The text a field shows where the character at a place of a paragraph's text is one, else null: what the layout computes where it
    /// computes one (a sequence's number, a reference's text, a page number), as the page shows it; else the result saved.
    /// </summary>
    public string? FieldText(int paragraph, int offset) =>
        TextEdits.FieldInlineAt(Find(paragraph).Paragraph, offset) is not { } field ? null
            : layout?.Evaluator?.Value(field, null) ?? string.Concat(field.Cached.OfType<TextInline>().Select(t => t.Text));

    /// <summary>
    /// The instruction of the field whose character stands at a place of a paragraph's text (one Word computes as it lays the page out:
    /// PAGE, NUMPAGES, DATE …); null where none stands there.
    /// </summary>
    public string? FieldInstruction(int paragraph, int offset)
    {
        var p = Find(paragraph).Paragraph;
        var at = p.TextOffset;
        foreach (var inline in p.Content)
        {
            var length = ParagraphText.Length(inline);
            if (at == offset && length > 0)
                return inline is FieldInline field ? field.Instruction.Trim() : null;
            at += length;
        }
        return null;
    }

    /// <summary>
    /// The saved results of the body's fields that Word shows as saved when it opens a document but computes as it prints, a sequence's
    /// number, a reference's text, a page reference, a note's mark (SEQ, REF, PAGEREF, NOTEREF, see FieldEvaluator), set to what the
    /// layout shows where they differ, Word's errors aside: Word then shows them as the pages do, as after F9. In its paragraphs, tables'
    /// cells and text boxes, within other fields' results too (a table of contents' page numbers). The document is laid out first, whole
    /// where it has page references; not at all where it has none of those fields. Again where that changed what fields read (a REF of a
    /// text box's caption reads its number as saved, see FieldEvaluator), up to three times. One change for all, none where all are as
    /// shown; returns whether one was made.
    /// </summary>
    public bool RefreshFields()
    {
        var made = 0;
        while (made < 3 && RefreshFieldsOnce())
            made++;
        Combine(made);
        return made > 0;
    }

    bool RefreshFieldsOnce()
    {
        var fields = BodyFields(field => field.Type is "SEQ" or "REF" or "PAGEREF" or "NOTEREF");
        if (fields.Count == 0)
            return false;
        // The pages whole for page references, else the fields read anew from the blocks as they are (see Paginator.Relayout).
        if (fields.Any(f => f.Field.Type == "PAGEREF"))
        {
            while (LayingOut && LayOut(64))
            {
            }
        }
        else
            Scenes();
        if (layout?.Evaluator is not { } evaluator)
            return false;
        var stale = fields.Select(f => (f.Field, f.Top, Shown: evaluator.Value(f.Field, null)))
            .Where(f => f.Shown is { } shown && !FieldEvaluator.IsError(shown) && shown != string.Concat(f.Field.Cached.OfType<TextInline>().Select(t => t.Text)))
            .ToList();
        if (stale.Count == 0)
            return false;
        Change(stale[0].Top, stale[^1].Top, (stretch, _) => TextEdits.Results(stretch, [.. stale.Select(f => ((Inline)f.Field, f.Shown!))]));
        return true;
    }

    /// <summary>
    /// The body's fields of a kind in order, each with the block of the body it stands in: in its paragraphs, tables' cells and text
    /// boxes, within other fields' results too.
    /// </summary>
    List<(FieldInline Field, Block Top)> BodyFields(Func<FieldInline, bool> wanted)
    {
        var fields = new List<(FieldInline Field, Block Top)>();
        void Inlines(IEnumerable<Inline> inlines, Block top)
        {
            foreach (var inline in inlines)
            {
                switch (inline)
                {
                    case FieldInline field:
                        if (wanted(field))
                            fields.Add((field, top));
                        Inlines(field.Cached, top);
                        break;
                    case DrawingInline { Text: var text, ChildText: var children }:
                        Boxes(text, children, top);
                        break;
                    case AnchorInline { Text: var text, ChildText: var children }:
                        Boxes(text, children, top);
                        break;
                }
            }
        }
        void Boxes(List<Block>? text, IReadOnlyList<(XElement Shape, List<Block> Text)>? children, Block top)
        {
            Blocks(text ?? [], top);
            foreach (var (_, child) in children ?? [])
                Blocks(child, top);
        }
        void Blocks(IEnumerable<Block> list, Block? top)
        {
            foreach (var block in list)
            {
                if (block is ParagraphBlock paragraph)
                    Inlines(paragraph.Content, top ?? block);
                else
                {
                    foreach (var inner in ModelReader.Inner(block))
                        Blocks(inner, top ?? block);
                }
            }
        }
        Read();
        Blocks(blocks, null);
        return fields;
    }

    /// <summary>The names of the bookmarks that begin in a paragraph (or right before it, between the paragraphs), in order.</summary>
    public IReadOnlyList<string> BookmarksOf(int paragraph) => [.. Find(paragraph).Paragraph.Content.OfType<BookmarkInline>().Select(b => b.Name)];

    /// <summary>
    /// The index entries a paragraph marks (Word's Mark Entry: XE fields, which show nothing and the model leaves out), each its text as
    /// the field gives it ("main:sub" for a subentry), in order; read from the paragraph's XML, simple and complex fields alike.
    /// </summary>
    public IReadOnlyList<string> IndexEntriesOf(int paragraph)
    {
        var p = Find(paragraph).Paragraph.Element;
        var w = p.Name.Namespace;
        var entries = new List<string>();
        void Instruction(string text)
        {
            var match = System.Text.RegularExpressions.Regex.Match(text, @"^\s*XE\s+(?:""((?:[^""\\]|\\.)*)""|(\S+))", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (match.Success)
                entries.Add((match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value).Replace("\\\"", "\"", StringComparison.Ordinal));
        }
        // Complex fields: the instruction of each at its own depth, up to its separator or end.
        var open = new Stack<System.Text.StringBuilder?>();
        foreach (var e in p.Descendants())
        {
            if (e.Name == w + "fldSimple")
                Instruction((string?)e.Attribute(w + "instr") ?? "");
            else if (e.Name == w + "fldChar")
            {
                switch ((string?)e.Attribute(w + "fldCharType"))
                {
                    case "begin":
                        open.Push(new System.Text.StringBuilder());
                        break;
                    case "separate" when open.Count > 0:
                        if (open.Pop() is { } instruction)
                            Instruction(instruction.ToString());
                        open.Push(null);
                        break;
                    case "end" when open.Count > 0:
                        if (open.Pop() is { } ended)
                            Instruction(ended.ToString());
                        break;
                }
            }
            else if (e.Name == w + "instrText" && open.Count > 0 && open.Peek() is { } building)
                building.Append(e.Value);
        }
        return entries;
    }

    /// <summary>
    /// The bookmarks that begin in a paragraph, in order: each one's name, the place of its text it begins at and the one it ends at,
    /// null where it ends in another paragraph.
    /// </summary>
    public IReadOnlyList<(string Name, int Start, int? End)> BookmarkSpans(int paragraph)
    {
        var p = Find(paragraph).Paragraph;
        var spans = new List<(string Name, int Start, int? End)>();
        var open = new Dictionary<string, int>(StringComparer.Ordinal);
        var at = p.TextOffset;
        foreach (var inline in p.Content)
        {
            if (inline is BookmarkInline start)
            {
                if (start.Id != null)
                    open[start.Id] = spans.Count;
                spans.Add((start.Name, at, null));
            }
            else if (inline is BookmarkEndInline end && open.Remove(end.Id, out var index))
                spans[index] = spans[index] with { End = at };
            at += ParagraphText.Length(inline);
        }
        return spans;
    }

    /// <summary>
    /// The names of the bookmarks the body's fields lead to or read (REF, PAGEREF, NOTEREF, a HYPERLINK's \l), in its paragraphs, tables'
    /// cells and text boxes and within other fields' results; worked out once for each state of the document.
    /// </summary>
    public IReadOnlySet<string> ReferencedBookmarks()
    {
        if (referenced is var (at, known) && at == version && ReferenceEquals(versions[version], referencedVersion))
            return known;
        var names = new HashSet<string>(StringComparer.Ordinal);
        void Inlines(IEnumerable<Inline> inlines)
        {
            foreach (var inline in inlines)
            {
                switch (inline)
                {
                    case FieldInline field:
                        var words = field.Instruction.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                        if (field.Type is "REF" or "PAGEREF" or "NOTEREF" && words.Length > 1 && !words[1].StartsWith('\\'))
                            names.Add(words[1].Trim('"'));
                        else if (field.Type == "HYPERLINK" && Array.IndexOf(words, "\\l") is var l and >= 0 && l + 1 < words.Length)
                            names.Add(words[l + 1].Trim('"'));
                        Inlines(field.Cached);
                        break;
                    // A link's text in a w:hyperlink to a bookmark of the document (w:anchor).
                    case TextInline { Xml.Parent.Parent: { Name.LocalName: "hyperlink" } link } when link.Attribute(Wml.W + "anchor") is { } anchor:
                        names.Add(anchor.Value);
                        break;
                    case DrawingInline { Text: var text, ChildText: var children }:
                        Blocks(text ?? []);
                        foreach (var (_, child) in children ?? [])
                            Blocks(child);
                        break;
                    case AnchorInline { Text: var text, ChildText: var children }:
                        Blocks(text ?? []);
                        foreach (var (_, child) in children ?? [])
                            Blocks(child);
                        break;
                }
            }
        }
        void Blocks(IEnumerable<Block> list)
        {
            foreach (var block in list)
            {
                if (block is ParagraphBlock paragraph)
                    Inlines(paragraph.Content);
                else
                {
                    foreach (var inner in ModelReader.Inner(block))
                        Blocks(inner);
                }
            }
        }
        Blocks(blocks);
        (referenced, referencedVersion) = ((version, names), versions[version]);
        return names;
    }

    (int Version, HashSet<string> Names)? referenced;
    Version? referencedVersion;

    /// <summary>
    /// The links of a paragraph's text (w:hyperlink, and HYPERLINK fields), in order: the stretch of the text each shows and where it leads
    /// (an address, or "#" and a bookmark's name).
    /// </summary>
    public IReadOnlyList<(int Start, int End, string Target)> LinksOf(int paragraph)
    {
        var (p, top) = Find(paragraph);
        var links = new List<(int, int, string)>();
        foreach (var (start, end, element) in TextEdits.Stretches(p))
        {
            if (element.Name.LocalName == "hyperlink")
            {
                var id = (string?)element.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.NamespaceName.EndsWith("relationships", StringComparison.Ordinal));
                if (id != null && package.Relationship(PartOf(top), id) is { } related)
                    links.Add((start, end, related.Target));
                else if ((string?)element.Attributes().FirstOrDefault(a => a.Name.LocalName == "anchor") is { Length: > 0 } anchor)
                    links.Add((start, end, "#" + anchor));
                continue;
            }
            var instruction = element.Name.LocalName == "fldSimple" ? (string?)element.Attributes().FirstOrDefault(a => a.Name.LocalName == "instr") : null;
            if (instruction != null && HyperlinkTarget(instruction) is { } target)
                links.Add((start, end, target));
        }
        return links;
    }

    /// <summary>Where a HYPERLINK field's instruction leads: its address, or "#" and the bookmark its \l names; null for another field.</summary>
    static string? HyperlinkTarget(string instruction)
    {
        var match = System.Text.RegularExpressions.Regex.Match(instruction, @"^\s*HYPERLINK\s+(?:""([^""]*)""|(\S+))?(?:.*?\\l\s+""([^""]*)"")?", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (!match.Success)
            return null;
        var address = match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Success ? match.Groups[2].Value : "";
        return address.Length > 0 && !address.StartsWith('\\') ? address : match.Groups[3].Success ? "#" + match.Groups[3].Value : null;
    }

    public (int Start, int End)? FieldAt(int paragraph, int offset, bool ending) => TextEdits.FieldAt(Find(paragraph).Paragraph, offset, ending);

    public int Standing(int paragraph, int offset) => TextEdits.Standing(Find(paragraph).Paragraph, offset);

    public bool PlainText(int paragraph, int offset) => TextEdits.PlainText(Find(paragraph).Paragraph, offset);

    /// <summary>
    /// A selection from a place to a later one, brought out over the links and fields it holds one end of (measured in Word 365 by
    /// COM, scratchpad b9/partial.vbs, keys2.vbs: Word's selection goes so as soon as it is made: from before a link or a
    /// field into its result to behind its end, from its result out of it to before its beginning; over paragraphs too, a
    /// table of contents' first entry and the text before it select all of it; within a result it stays).
    /// </summary>
    public (int First, int From, int Last, int To) OverFields(int first, int from, int last, int to)
    {
        for (var turn = 0; turn < 8 && (first, from) != (last, to); turn++)
        {
            var was = (first, from, last, to);
            var (p, top) = Find(first);
            var q = Find(last).Paragraph;
            from = TextEdits.Over(p, from, first == last ? to : int.MaxValue).From;
            to = TextEdits.Over(q, first == last ? from : -1, to).To;
            if (ListOf(top, p, walking: true) is var (list, i) && (first == last ? i : list.FindIndex(i, b => ReferenceEquals(b, q))) is var j and >= 0)
            {
                // The ends of fields the selection holds and whether they find one another there.
                var (ends, begins) = (0, 0);
                for (var k = i; k <= j; k++)
                {
                    if (list[k] is not ParagraphBlock paragraph)
                        continue;
                    foreach (var (_, begin, at) in TextEdits.FieldMarks(paragraph))
                    {
                        if (k == i && (at < from || at == from && !begin) || k == j && (at > to || at == to && begin))
                            continue;
                        if (begin)
                            begins += k == i && at == from ? 0 : 1;
                        else if (begins > 0)
                            begins--;
                        else if (!(k == j && at == to))
                            ends++;
                    }
                }
                // Back to the beginning of the outermost that ends in it, on to the end of the outermost that begins in it.
                for (var k = i; ends > 0 && k >= 0; k--)
                {
                    if (list[k] is not ParagraphBlock paragraph)
                        continue;
                    foreach (var (_, begin, at) in Enumerable.Reverse(TextEdits.FieldMarks(paragraph)))
                    {
                        if (k == i && (at > from || at == from && !begin))
                            continue;
                        ends += begin ? -1 : 1;
                        if (ends == 0)
                        {
                            (first, from) = (paragraph.Id, at);
                            break;
                        }
                    }
                }
                for (var k = j; begins > 0 && k < list.Count; k++)
                {
                    if (list[k] is not ParagraphBlock paragraph)
                        continue;
                    foreach (var (_, begin, at) in TextEdits.FieldMarks(paragraph))
                    {
                        if (k == j && (at < to || at == to && begin))
                            continue;
                        begins += begin ? 1 : -1;
                        if (begins == 0)
                        {
                            (last, to) = (paragraph.Id, at);
                            break;
                        }
                    }
                }
            }
            if ((first, from, last, to) == was)
                break;
        }
        return (first, from, last, to);
    }

    /// <summary>
    /// The fields whose beginnings and ends stand in different paragraphs within a selection from a place to a later one taken away,
    /// their results left as text (see EditSession.DeleteSelection); as tracked changes their parts deleted.
    /// </summary>
    /// <exception cref="NotSupportedException">The paragraphs would not read as they did; nothing changes.</exception>
    public void Unfield(int first, int from, int last, int to)
    {
        var (p, top) = Find(first);
        var (q, lastTop) = Find(last);
        if (ListOf(top, p, walking: true) is not var (list, i) || list.FindIndex(i, b => ReferenceEquals(b, q)) is not (var j and > 0))
            return;
        var fields = new List<(XElement Begin, XElement End)>();
        var open = new Stack<(XElement Mark, int In)>();
        for (var k = i; k <= j; k++)
        {
            if (list[k] is not ParagraphBlock paragraph)
                continue;
            foreach (var (mark, begin, at) in TextEdits.FieldMarks(paragraph))
            {
                if (k == i && (at < from || at == from && !begin) || k == j && (at > to || at == to && begin))
                    continue;
                if (begin)
                    open.Push((mark, k));
                else if (open.TryPop(out var begun) && begun.In != k)
                    fields.Add((begun.Mark, mark));
            }
        }
        if (fields.Count == 0)
            return;
        var texts = list.GetRange(i, j - i + 1).OfType<ParagraphBlock>().Select(b => (b.Id, Text: ParagraphText.Of(b))).ToList();
        Change(ReferenceEquals(list, blocks) ? p : top, ReferenceEquals(list, blocks) ? q : top, (stretch, tracking) => TextEdits.Unfield(stretch, fields, tracking));
        if (!markup && !texts.All(t => Reads(t.Id, t.Text)))
            throw Refused("The paragraphs would not read so without the fields over them.");
    }

    public (int Start, int End)? Placeholder(int paragraph, int offset, int length)
    {
        var p = Find(paragraph).Paragraph;
        return TextEdits.Placeholder(p, offset, length) is var (_, start, end) ? (start, end) : TextEdits.Reached(p, offset, length);
    }

    /// <summary>
    /// Checks that text put into a content control's placeholder leaves what the later controls of its docPart show as
    /// it was: those that show its content (see ModelReader.Shown) hold the same of their own, which they show once it
    /// shows its placeholder no longer, as Word writes what they showed into them on saving (measured in Word 365 by COM,
    /// scratchpad b6/sphprobe.vbs: of three controls of docx/local/sph-sep, "Alpha one", "Bravo two" and "Charlie three",
    /// all showing "Alpha one", X typed into the first leaves the others holding "Alpha one"). Word makes its forms so
    /// (its controls of one docPart alike); where they differ the change is refused, as the document would show them
    /// otherwise.
    /// </summary>
    void ShownAlike(XElement control)
    {
        // The controls that show the control's content: read from its elements, standing in another.
        bool Within(XElement? element) => element != null && element.Ancestors().Contains(control);
        KnowStories();
        var showing = new HashSet<XElement>();
        foreach (var (paragraph, _) in paragraphs.Values.Concat(storyParagraphs.Values))
        {
            if (paragraph.Placeholder is { } block && block != control && Within(paragraph.Element))
                showing.Add(block);
            foreach (var inline in paragraph.Content)
            {
                if (inline.Placeholder is { } shown && shown != control && Within(inline.Xml))
                    showing.Add(shown);
            }
        }
        var w = control.Name.Namespace;
        if (showing.Count == 0 || control.Element(w + "sdtContent") is not { } content)
            return;
        foreach (var other in showing)
        {
            // In an inline control a block control's first paragraph shows, its runs.
            var own = other.Element(w + "sdtContent")?.Elements().ToList() ?? [];
            var shown = own.Any(e => e.Name == w + "p") || content.Element(w + "p") is not { } first ? content.Elements() : first.Elements().Where(e => e.Name != w + "pPr");
            if (Plain(own) != Plain(shown))
                throw new NotSupportedException("Later content controls show the placeholder and hold other text of their own.");
        }

        // The elements' markup without the ids Word gives its editing sessions and paragraphs (w:rsid…, w14:paraId, w14:textId).
        static string Plain(IEnumerable<XElement> elements) => string.Concat(elements.Select(e =>
        {
            var copy = new XElement(e);
            foreach (var id in copy.DescendantsAndSelf().Attributes().Where(a => a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal) || a.Name.LocalName is "paraId" or "textId" || a.Name == Odf.OdfMarks.Number).ToList())
                id.Remove();
            return copy.ToString(SaveOptions.DisableFormatting);
        }));
    }

    /// <summary>
    /// The places in a paragraph's text where the paragraphs the reader joined into it meet (see ParagraphBlock.Parts:
    /// those whose marks are hidden or deleted run into the next), in order: where the text of each after the first
    /// begins; none for a paragraph of its own.
    /// </summary>
    public IReadOnlyList<int> Seams(int paragraph)
    {
        var p = Find(paragraph).Paragraph;
        if (p.Parts is not { Count: > 1 } parts)
            return [];
        var seams = new List<int>();
        var (at, part) = (p.TextOffset, 0);
        foreach (var inline in p.Content)
        {
            var length = ParagraphText.Length(inline);
            // The text of a later part begins here (those before it without text of their own meeting at the same place).
            if (length > 0 && inline.Xml?.AncestorsAndSelf().FirstOrDefault(parts.Contains) is { } within
                && Enumerable.Range(0, parts.Count).First(k => parts[k] == within) is var k && k > part)
            {
                for (; part < k; part++)
                    seams.Add(at);
            }
            at += length;
        }
        return seams;
    }

    /// <summary>
    /// A paragraph the reader joined from several brought apart where two of them meet (see Seams): the mark of the one
    /// before the place a paragraph's own again, neither hidden nor deleted (see TextEdits.Separate), as Word makes it
    /// where a selection over it is deleted or typed over (see EditSession.Separated); returns the id of the paragraph
    /// after it, the first keeping the paragraph's id.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// The document tracks its changes (Word then deletes the mark as a tracked change), or the mark is not hidden or
    /// deleted of its own (a style hides it, a tracked move took it); nothing changes.
    /// </exception>
    public int Separate(int paragraph, int offset)
    {
        if (Author != null)
            throw new NotSupportedException("With changes tracked Word deletes the mark between them as a tracked change.");
        var (p, top) = Find(paragraph);
        var part = Seams(paragraph) is var seams && Enumerable.Range(0, seams.Count).FirstOrDefault(k => seams[k] == offset, -1) is var found and >= 0
            ? found : throw new ArgumentOutOfRangeException(nameof(offset), "The paragraphs the paragraph was read from do not meet there.");
        var text = markup ? null : ParagraphText.Of(p);
        var (first, second) = (-1, -1);
        var where = Change(top, top, (stretch, tracking) =>
        {
            first = stretch.Find(First(p)) is { } element ? stretch.Text.Start(element) - stretch.Head : -1;
            var (edited, at) = TextEdits.Separate(stretch, p, part);
            second = at;
            return edited;
        }, () => ReferenceEquals(top, p) && IndexOf(top) is var i ? [.. blocks.Take(i + 1), new ModelReader.NewBlock(), .. blocks.Skip(i + 1)] : null);
        // The first stands where the paragraph began, keeping its id; the second (with those after it it still runs into)
        // where the next part began.
        var after = Fresh().FirstOrDefault(q => (q.Parts ?? [q.Element]).Any(e => where(e) == second))?.Id;
        var at = offset - p.TextOffset;
        if (Fresh().FirstOrDefault(q => first >= 0 && where(First(q)) == first)?.Id != paragraph || after is not { } next
            || text != null && !(Reads(paragraph, text[..at]) && Reads(next, text[at..])))
            throw Refused("The paragraphs would not come apart so.");
        return next;
    }

    /// <summary>
    /// Gives a stretch of a paragraph's text character formatting (see TextFormatting): its runs split where it begins
    /// and ends, those within it formatted.
    /// </summary>
    /// <exception cref="NotSupportedException">The stretch holds what cannot be formatted so (an equation, a ruby, what the reader made); nothing changes.</exception>
    public void Format(int paragraph, int offset, int length, TextFormatting format)
    {
        var (p, top) = Find(paragraph);
        // What the styles alone give a run (its character and table style under the paragraph's), which bold and italic
        // are set against.
        RunFormat? Styled(Inline inline) => inline.Format.Origin is { } origin ? context.Styles.Run(p.Format.Style, origin.CharacterStyle, null, origin.Table) : null;
        Change(top, top, (stretch, tracking) => TextEdits.Format(stretch, p, offset, length, format, tracking, Styled));
    }

    /// <summary>Gives a paragraph paragraph formatting (see ParagraphFormatting).</summary>
    /// <exception cref="NotSupportedException">The paragraph holds content of another (see TextEdits); nothing changes.</exception>
    public void Format(int paragraph, ParagraphFormatting format)
    {
        var (p, top) = Find(paragraph);
        Change(top, top, (stretch, tracking) => TextEdits.Format(stretch, p, format, tracking));
    }

    /// <summary>
    /// A paragraph whose lines are exactly so high (its own w:spacing or its style's, the rule exact) given lines at least so high, so
    /// that a picture in its line shows whole: Word cuts it at the line's height (measured in Word 365, scratchpad tables/probe2: a
    /// picture put in in a cell of the notebook's tone, its lines 20 points high, shows only its lowest part). Whether it was so.
    /// </summary>
    public bool OpenLines(int paragraph)
    {
        if (Find(paragraph).Paragraph.Format is not { LineRule: "exact", Line: { } line })
            return false;
        Format(paragraph, new ParagraphFormatting { LinesAtLeast = line / 20 });
        return true;
    }

    /// <summary>The stretches of a paragraph's text whose runs have a character style (w:rStyle), see IEditableDocument.CharacterStyles.</summary>
    public IReadOnlyList<(int Offset, int Length, string Style)> CharacterStyles(int paragraph)
    {
        var p = Find(paragraph).Paragraph;
        var stretches = new List<(int Offset, int Length, string Style)>();
        var at = p.TextOffset;
        foreach (var inline in p.Content)
        {
            var length = ParagraphText.Length(inline);
            if (length > 0 && inline.Format.Origin?.CharacterStyle is { Length: > 0 } style)
            {
                if (stretches.Count > 0 && stretches[^1] is var (offset, before, last) && last == style && offset + before == at)
                    stretches[^1] = (offset, before + length, style);
                else
                    stretches.Add((at, length, style));
            }
            at += length;
        }
        return stretches;
    }

    /// <summary>
    /// Gives the document style definitions (see IEditableDocument.DefineStyles): the styles part with the given ones in place of
    /// those of their ids, or after the others, a version of its own; the body read whole again with its stretches changed put in
    /// (as Apply reads it where it cannot read a stretch alone), its blocks keeping their ids, its pictures with captions as high as
    /// their captions are now (see FitFigure).
    /// </summary>
    /// <exception cref="NotSupportedException">The document has no styles part; nothing changes.</exception>
    public void DefineStyles(string markup, string? numbering = null)
    {
        Read();
        if (StylesPart() is not { } part)
            throw new NotSupportedException("The document has no styles part.");
        var styles = Xml(package.ReadBytes(part));
        Define(styles.Root!, XElement.Parse(markup));
        var changes = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase) { [part] = Bytes(styles) };
        // The lists the styles name: in the numbering part, or in a new one where the document has none.
        if (numbering != null)
        {
            var given = XElement.Parse(numbering);
            if (NumberingPart() is { } numberingPart)
            {
                var lists = Xml(package.ReadBytes(numberingPart));
                Number(lists.Root!, given);
                changes[numberingPart] = Bytes(lists);
            }
            else
            {
                var lists = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(given.Name, given.Attributes(), given.Elements()));
                Added("", [new NewPart("numbering", "/word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", Bytes(lists))], changes, context.MainPart);
            }
        }
        var (was, previous, changed) = (blocks, wholeText, islands);
        Put(changes);
        package.Replace(context.MainPart, Spliced(whole, changed));
        ReadWhole();
        Rebase(previous, changed);
        ModelReader.Keep(was, blocks);
        Index();
        versions.RemoveRange(version + 1, versions.Count - version - 1);
        versions.Add(new Version(whole, islands, kept, partBytes));
        version++;
        var start = version - 1;
        FitFigures();
        Combine(version - start);
    }

    /// <summary>The name of a style the document defines, by its id (see IEditableDocument.StyleName).</summary>
    public string? StyleName(string id)
    {
        Read();
        return context.Styles.Find(id)?.Name;
    }

    /// <summary>The id of a style the document defines, by its name in any case ("heading 1", "toc 1"; see StyleSheet.Named), or null.</summary>
    public string? StyleIdNamed(string name)
    {
        Read();
        return context.Styles.Named(name)?.Id;
    }

    /// <summary>The paragraph style of a paragraph (its w:pStyle), null for the default one.</summary>
    public string? ParagraphStyle(int paragraph) => Find(paragraph).Paragraph.Format.Style;

    /// <summary>
    /// A numbering part's root (w:numbering) with the definitions of another (see DefineStyles): its abstract lists and its lists
    /// in place of those of their ids, or after the others of their kind (abstract lists before lists, as the schema has them).
    /// </summary>
    static void Number(XElement root, XElement given)
    {
        var w = root.Name.Namespace;
        foreach (var (kind, key) in new[] { ("abstractNum", "abstractNumId"), ("num", "numId") })
        {
            foreach (var definition in given.Elements(w + kind))
            {
                var id = (string?)definition.Attribute(w + key);
                var made = new XElement(definition);
                if (root.Elements(w + kind).FirstOrDefault(d => (string?)d.Attribute(w + key) == id) is { } own)
                    own.ReplaceWith(made);
                else if (root.Elements(w + kind).LastOrDefault() is { } last)
                    last.AddAfterSelf(made);
                else if (root.Elements().FirstOrDefault(e => kind == "abstractNum" ? e.Name.LocalName is "num" or "numIdMacAtCleanup" : e.Name.LocalName == "numIdMacAtCleanup") is { } after)
                    after.AddBeforeSelf(made);
                else
                    root.Add(made);
            }
        }
    }

    /// <summary>The numbering part, where the package has one.</summary>
    string? NumberingPart() =>
        package.FirstRelationship(context.MainPart, "numbering") is { External: false } related && package.Exists(related.Target) ? related.Target : null;

    /// <summary>A styles part's root (w:styles) with the definitions of another (see DefineStyles).</summary>
    static void Define(XElement root, XElement given)
    {
        var w = root.Name.Namespace;
        if (given.Element(w + "docDefaults") is { } defaults)
        {
            if (root.Element(w + "docDefaults") is { } own)
                own.ReplaceWith(new XElement(defaults));
            else
                root.AddFirst(new XElement(defaults));
        }
        foreach (var style in given.Elements(w + "style"))
        {
            var id = (string?)style.Attribute(w + "styleId");
            if (root.Elements(w + "style").FirstOrDefault(s => (string?)s.Attribute(w + "styleId") == id) is { } own)
                own.ReplaceWith(new XElement(style));
            else
                root.Add(new XElement(style));
        }
    }

    /// <summary>The styles part, where the package has one.</summary>
    string? StylesPart() =>
        package.FirstRelationship(context.MainPart, "styles") is { External: false } related && package.Exists(related.Target) ? related.Target : null;

    /// <summary>Takes a paragraph away with all its content; the section it ends goes on into the next one.</summary>
    /// <exception cref="NotSupportedException">It is the last of its body, cell or text box; nothing changes.</exception>
    public void Remove(int paragraph)
    {
        var (p, top) = Find(paragraph);
        Change(top, top, (stretch, tracking) => TextEdits.Remove(stretch, p, tracking), () => Plain(top, p) is { } i ? [.. blocks.Take(i), .. blocks.Skip(i + 1)] : null);
    }

    /// <summary>
    /// The place among the body's blocks of a paragraph of the body itself, read from a paragraph of its own, which a change
    /// without tracking takes away, splits or joins block for block (see Change); null for one in a table or text box, one
    /// the reader joined from several (see ParagraphBlock.Parts), and where changes are tracked.
    /// </summary>
    int? Plain(Block top, ParagraphBlock paragraph) =>
        ReferenceEquals(top, paragraph) && paragraph.Parts == null && Author == null ? IndexOf(top) : null;

    /// <summary>
    /// Takes away what stands between two paragraphs of one body, table cell or text box (see TextEdits.RemoveBetween):
    /// paragraphs, whole tables and what marks stand between them.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// The two are not of one body, cell or text box, the first before the second, or a field over paragraphs would lose
    /// its beginning or end; nothing changes.
    /// </exception>
    public void RemoveBetween(int first, int last)
    {
        var (p, top) = Find(first);
        var (q, lastTop) = Find(last);
        var (list, i) = ListOf(top, p, walking: true) ?? throw new ArgumentException($"The document's body has no paragraph {first}.", nameof(first));
        var j = !ReferenceEquals(list, blocks) ? list.FindIndex(b => ReferenceEquals(b, q)) : ReferenceEquals(lastTop, q) ? IndexOf(q, walking: true) : -1;
        if (j <= i)
            throw new NotSupportedException("The paragraphs are not of one body, cell or text box, the first before the second.");
        // The blocks read anew take the ids of the body without those taken away (see Change).
        if (j > i + 1)
            Change(ReferenceEquals(list, blocks) ? p : top, ReferenceEquals(list, blocks) ? q : top, (stretch, tracking) => TextEdits.RemoveBetween(stretch, p, q, tracking),
                () => ReferenceEquals(list, blocks) && Author == null ? [.. blocks.Take(i + 1), .. blocks.Skip(j)] : null);
    }

    /// <summary>Undoes the last change not undone; false where there is none.</summary>
    public bool Undo()
    {
        Read();
        if (!CanUndo)
            return false;
        Go(version - 1);
        return true;
    }

    /// <summary>Does the last change undone again; false where there is none.</summary>
    public bool Redo()
    {
        Read();
        if (!CanRedo)
            return false;
        Go(version + 1);
        return true;
    }

    /// <summary>Takes the last changes as one (see IEditableDocument.Combine): the versions between them go.</summary>
    public void Combine(int count)
    {
        if (count < 2 || count > version)
            return;
        versions.RemoveRange(version - count + 1, count - 1);
        version -= count - 1;
    }

    /// <summary>
    /// How many pages after the one a change begins on are laid out with it before the rest is left as it was, to be laid
    /// out by LayOut (see LayingOut).
    /// </summary>
    public const int PagesAtOnce = 3;

    /// <summary>
    /// The pages of the document as it reads now, laid out and drawn as DocxConverter does (see PageScene): at first so
    /// many pages (PagesAtOnce), the rest laid out by LayOut (see LayingOut); after a change laid out again from the last
    /// checkpoint before it, the pages the paginator gives as it gave them kept as they were drawn (see
    /// Paginator.Relayout); after a change that moves what follows on, so many pages, the rest as they were until LayOut
    /// lays them out.
    /// </summary>
    public IReadOnlyList<PageScene> Scenes()
    {
        if (reading)
            return Early();
        if (early)
            return scenes!;
        Resign();
        if (scenes != null && ReferenceEquals(laid, blocks) && !notesPending && !NotesChanged() && storiesChanged.Count == 0)
            return scenes;
        List<PageBox> pages;
        if (paginator == null || layout == null || renderer == null)
        {
            layout = new ParagraphLayout(context, new RunStyles(context));
            if (!notesFresh || NotesChanged())
                ReadNotes();
            notesFresh = false;
            var (footnotes, endnotes, separator, continuation) = notesLaid;
            notesPending = false;
            notesChanged.Clear();
            storiesChanged.Clear();
            paginator = new Paginator(context, layout, reader) { EndnoteContinuation = continuation, KeepCheckpoints = true };
            pages = paginator.Paginate(blocks, reader.LastSection(), footnotes, endnotes, separator, PagesAtOnce);
            renderer = NewRenderer(layout, reader, blocks);
            scenes = null;
        }
        else
        {
            // Notes read anew go to the layout, which lays out again from the blocks that refer to those whose XML changed.
            KnowNotes();
            if (notesPending)
            {
                var (footnotes, endnotes, separator, continuation) = notesLaid;
                paginator.Renote(footnotes, endnotes, separator, continuation, [.. notesChanged.Select(n => (n.Endnote, n.Id))]);
                notesChanged.Clear();
                notesPending = false;
            }
            // Headers and footers read anew too, which it finishes anew on the pages that show them.
            if (storiesChanged.Count > 0)
            {
                paginator.Restory(storiesChanged);
                storiesChanged.Clear();
            }
            // The last section's properties (the body's own w:sectPr, see SectionFormatting), changed or put back, which it
            // lays out anew from the section's first block.
            if (reader.LastSection() is var lastSection && !XNode.DeepEquals(lastSection.Element, paginator.LastSection?.Element))
                paginator.Resection(lastSection);
            pages = paginator.Relayout(blocks, PagesAtOnce).Pages;
        }
        Draw(pages);
        laid = blocks;
        return scenes!;
    }

    /// <summary>The parts other than the main part that changes gave new bytes, took away or added since the notes were read (see Set).</summary>
    readonly HashSet<string> touched = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The footnotes' and the endnotes' parts when the notes were read (see ReadNotes).</summary>
    string?[] noteParts = [];

    /// <summary>The footnotes' and the endnotes' parts as the package has them now.</summary>
    string?[] NoteParts() => [package.FirstRelationship(context.MainPart, "footnotes")?.Target, package.FirstRelationship(context.MainPart, "endnotes")?.Target];

    /// <summary>
    /// Whether the notes read otherwise than when they were read (see ReadNotes): changes moved their references
    /// (ModelReader.NotesMoved), or gave a notes part new bytes, added it or took it away.
    /// </summary>
    bool NotesChanged() => reader.NotesMoved || touched.Count > 0 && NoteParts().Concat(noteParts).Any(p => p != null && touched.Contains(p));

    /// <summary>
    /// Whether pages after those the last change laid out still stand as they did before it, or are not laid out yet where
    /// the document's layout grows from its first pages (see LayOut).
    /// </summary>
    public bool LayingOut => reading || early || paginator?.Paused == true || !ReferenceEquals(laid, blocks) || notesPending || NotesChanged() || storiesChanged.Count > 0;

    /// <summary>
    /// Lays out about so many more of the pages the last change left as they were (see LayingOut), and draws those that
    /// come out otherwise, or as many as about the time of a slice gives time for; whether more are left. Scenes gives the
    /// pages as they then stand.
    /// </summary>
    public bool LayOut(int pages = 0)
    {
        if (pages > 0)
            return Step(pages);
        var clock = Stopwatch.GetTimestamp();
        while (Step(1) && Stopwatch.GetElapsedTime(clock).TotalMilliseconds < SliceTime)
        {
        }
        return LayingOut;
    }

    /// <summary>How long in ms LayOut goes on at a time, for input to come between.</summary>
    const double SliceTime = 10;

    /// <summary>The next step of the layout (see LayOut): so many pages, or a slice of what comes before them; whether more are left.</summary>
    bool Step(int pages)
    {
        // A long body is read bit by bit first, then laid out from its first page (see reading).
        if (reading)
        {
            // (A few at a time, within LayOut's time: children differ a lot in what they take.)
            var many = pages == int.MaxValue ? int.MaxValue : 16;
            if (context.Loading)
            {
                if (!context.LoadBody(many))
                    blocks = reader.BeginBody(bitByBit: true);
            }
            else if (reader.BodyRead)
                Done();
            else
                reader.ReadBody(many);
            return LayingOut;
        }
        if (early)
        {
            // The notes first, bit by bit, then the pages from the first (see notesAhead).
            if (!notesKnown)
            {
                if (readAhead != null)
                {
                    ReadNotes();
                    notesFresh = true;
                }
                else
                    NotesAhead();
                return LayingOut;
            }
            Leave();
            Scenes();
            return LayingOut;
        }
        if (scenes == null || !ReferenceEquals(laid, blocks) || notesPending || NotesChanged() || storiesChanged.Count > 0)
            Scenes();
        else if (paginator?.Continue(pages) is { } relaid)
            Draw(relaid.Pages);
        return LayingOut;
    }

    /// <summary>
    /// The scenes of the pages laid out: a page the paginator gives as it gave it before is kept as it was drawn, where the
    /// pages before it took the same budget of 3D text; the others drawn, or left to be drawn by Scene (see drawLater).
    /// </summary>
    void Draw(List<PageBox> pages)
    {
        renderer!.Settings = paginator!.Settings;
        // The first pages as they stand stay as they were drawn (of the same budget, the first's, on the same papers), not one by
        // one: a step of a growing layout is not to take time by all its pages.
        var same = 0;
        if (scenes != null && !markup && drawnAs.Count > 0 && drawnAs[0].Budget == budget)
        {
            var these = CollectionsMarshal.AsSpan(pages);
            var those = CollectionsMarshal.AsSpan(shown);
            for (var most = Math.Min(Math.Min(these.Length, those.Length), scenes.Count); same < most && ReferenceEquals(these[same], those[same]);)
                same++;
        }
        var drawn = new List<PageScene>(pages.Count);
        if (same > 0)
        {
            drawn.AddRange(CollectionsMarshal.AsSpan(scenes)[..same]);
            for (var k = same; k < scenes!.Count; k++)
                drawnScenes -= scenes[k].Drawn ? 1 : 0;
        }
        else
            drawnScenes = 0;
        var was = drawnAs.GetRange(same, drawnAs.Count - same);
        drawnAs.RemoveRange(same, was.Count);
        var papersKept = same > 0 ? drawnAs[same - 1].Papers : 0;
        papers.RemoveRange(papersKept, papers.Count - papersKept);
        // The pages take the budget of 3D text in their order, as a pass over all of them gives it: a page drawn before is
        // kept where it had the same.
        context.Text3DBudget = same > 0 ? drawnAs[same - 1].Budget - drawnAs[same - 1].Cost : budget;
        // The markup view shades comment ranges over the pages they reach: a page drawn takes those the pages before left open.
        var open = markup ? new HashSet<string>() : null;
        for (var k = same; k < pages.Count; k++)
        {
            var page = pages[k];
            var (width, height) = (page.PaperWidth, page.PaperHeight);
            var paper = 0;
            while (paper < papers.Count && !(Math.Abs(papers[paper].Width - width) < 0.01 && Math.Abs(papers[paper].Height - height) < 0.01))
                paper++;
            if (paper == papers.Count)
                papers.Add((width, height));
            var left = context.Text3DBudget;
            if (scenes != null && k < scenes.Count && k < shown.Count && ReferenceEquals(page, shown[k]) && k - same < was.Count && was[k - same] is var before && before.Paper == paper && before.Budget == left)
            {
                drawn.Add(scenes[k]);
                context.Text3DBudget -= before.Cost;
            }
            else
            {
                if (open != null)
                    renderer.OpenComments(open);
                drawn.Add(drawLater ? renderer.Sketch(page, $"paper{paper}") : renderer.Scene(page, $"paper{paper}"));
            }
            if (open != null)
                PageRenderer.LeftOpen(page, open);
            drawnAs.Add((paper, left, left - context.Text3DBudget, papers.Count));
            drawnScenes += drawn[k].Drawn ? 1 : 0;
        }
        (scenes, shown) = (drawn, pages);
    }

    /// <summary>
    /// Whether pages are drawn when they are asked for (see Scene) rather than as they are laid out: unless the document
    /// shows its markup, whose pane widens a page as far as its comments reach, or a part holds 3D text (w14:props3d),
    /// which takes a budget the pages share in their order (DocumentContext.Text3DBudget).
    /// </summary>
    bool drawLater;

    /// <summary>
    /// The page whose lines show a place of a paragraph (see IEditableDocument.PageOf): the first that lays out its text up
    /// to the place, else the last that shows the paragraph; its lines of the body, of tables, headers, footers and notes.
    /// </summary>
    public int? PageOf(int paragraph, int offset)
    {
        Scenes();
        int? last = null;
        for (var k = 0; k < shown.Count; k++)
        {
            foreach (var placed in shown[k].Lines)
            {
                // Large letters stand in the first line of the paragraph after them.
                if (placed.Line is { First: true, Paragraph.Capital.Id: var letters } && letters == paragraph)
                    return k;
                if (placed.Line.Paragraph?.Id != paragraph || placed.Line.Sources is not { Count: > 0 } sources)
                    continue;
                if (sources[^1] >= offset)
                    return k;
                last = k;
            }
        }
        return last;
    }

    /// <summary>
    /// The number a page (0-based, of those laid out so far) shows, as its section numbers its pages (its format, its start, a chapter's
    /// number before it), as PAGE prints it there; null for a page not laid out.
    /// </summary>
    public string? PageNumberText(int page)
    {
        Scenes();
        return page >= 0 && page < shown.Count && shown[page] is { } box
            ? box.ChapterPrefix + Docx.NumberText.Format(box.DisplayNumber, box.Section.PageNumberFormat) : null;
    }

    /// <summary>The page the layout puts a bookmark on (0-based), of those laid out so far; null where none has it.</summary>
    public int? PageOf(string bookmark)
    {
        Scenes();
        var page = shown.FindIndex(p => p.Bookmarks.Any(b => b.Name == bookmark));
        return page >= 0 ? page : null;
    }

    public PageScene Scene(int page)
    {
        var all = Scenes();
        if (all[page] is { Drawn: false } sketch)
        {
            renderer!.Settings = paginator!.Settings;
            context.Text3DBudget = budget;
            if (markup)
            {
                var open = new HashSet<string>();
                for (var k = 0; k < page; k++)
                    PageRenderer.LeftOpen(shown[k], open);
                renderer.OpenComments(open);
            }
            scenes![page] = renderer.Scene(shown[page], sketch.Paper);
            if (++drawnScenes > PagesKeptDrawn)
            {
                // The drawn page farthest from this one goes back to its sketch.
                var far = -1;
                for (var k = 0; k < scenes.Count; k++)
                {
                    if (k != page && scenes[k].Drawn && (far < 0 || Math.Abs(k - page) > Math.Abs(far - page)))
                        far = k;
                }
                if (far >= 0)
                {
                    scenes[far] = renderer.Sketch(shown[far], scenes[far].Paper);
                    drawnScenes--;
                }
            }
        }
        return scenes![page];
    }

    /// <summary>Writes the document as DOCX (see OpcPackage.Save), without what editing left unnamed (see Unnamed).</summary>
    public void Save(Stream output) => Save(output, marks: false);

    /// <param name="marks">Whether the parts of a document read from OpenDocument keep what says which piece of that file each is (see Odf/OdfMarks).</param>
    void Save(Stream output, bool marks)
    {
        var main = Spliced(whole, islands);
        package.Replace(context.MainPart, main);
        var changes = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        Unnamed(new PartText(main).Text, changes);
        var settled = PackageSignatures.Settled(package, changes) ?? changes;
        if (!marks)
            Unmarked(settled);
        package.Save(output, settled);
    }

    /// <summary>What says which piece of a file of OpenDocument each is taken out of a save, among the changes.</summary>
    void Unmarked(Dictionary<string, byte[]?> changes)
    {
        if (package.Foreign == null)
            return;
        foreach (var part in package.PartNames.Where(n => n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            if ((changes.TryGetValue(part, out var now) ? now : package.ReadBytes(part)) is { } bytes && Odf.OdfMarks.Without(bytes) is { } plain)
                changes[part] = plain;
        }
    }

    /// <summary>
    /// Whether the file has digital signatures, which a document saved changed loses, as in Word: a host asks before the first change. One
    /// of the macros of an OpenDocument file alone does not count: it stays while they are unchanged.
    /// </summary>
    public bool IsSigned => PackageSignatures.Any(package);

    /// <summary>The digital signatures the document was opened with, held against the file as it was opened (see Workbook.VerifySignatures).</summary>
    public IReadOnlyList<PackageSignature> VerifySignatures(SignatureTrust? trust = null) => PackageSignatures.Read(package, trust ?? SignatureTrust);

    /// <summary>
    /// What editing left unnamed taken out of a save, among the changes (see Unrelated): of the relationships a part names by
    /// their ids (see Sweepable), those the main part, or a part editing gave new bytes (notes, comments, headers, footers),
    /// no longer names, where it named them when the document was opened or they came since; with them the parts only they
    /// reached, a deleted picture's, chart's or diagram's, as Word's saving leaves them out. What the file left unnamed
    /// already stays as it was; the package itself keeps everything, which undoing brings back.
    /// </summary>
    void Unnamed(string main, Dictionary<string, byte[]?> changes)
    {
        var parts = new List<string> { context.MainPart };
        foreach (var name in partBytes.Keys)
        {
            var part = name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) ? OpcPackage.SourcePart(name) : name;
            if (part != "/" && !string.Equals(part, OpcPackage.ContentTypesPart, StringComparison.OrdinalIgnoreCase) && package.Exists(part)
                && !parts.Contains(part, StringComparer.OrdinalIgnoreCase))
                parts.Add(part);
        }
        var taken = new List<(string Source, IReadOnlyCollection<string> Ids)>();
        foreach (var part in parts)
        {
            var now = package.Relationships(part);
            if (!now.Any(Sweepable))
                continue;
            var named = Named(part == context.MainPart ? main : new PartText(package.ReadBytes(part)).Text, now, n => package.Exists(n) ? package.ReadBytes(n) : null);
            var opened = package.OriginalRelationships(part);
            if (!namedWhenOpened.TryGetValue(part, out var namedThen))
                namedWhenOpened[part] = namedThen = package.Original(part) is { } bytes ? Named(new PartText(bytes).Text, opened, package.Original) : [];
            taken.Add((part, [.. now.Where(r => Sweepable(r) && !named.Contains(r.Id) && (namedThen.Contains(r.Id) || opened.All(o => o.Id != r.Id))).Select(r => r.Id)]));
        }
        Unrelated(taken, changes);
    }

    /// <summary>What the parts named when the document was opened (see Unnamed), by part, as they are asked for.</summary>
    readonly Dictionary<string, HashSet<string>> namedWhenOpened = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// The values a part's XML gives its attributes, the ids of the relationships it names among them; with those of the data of
    /// the diagrams it names, which name a diagram's drawing by a relationship of the part.
    /// </summary>
    static HashSet<string> Named(string xml, IReadOnlyList<Relationship> relationships, Func<string, byte[]?> read)
    {
        var values = Referring.In(xml).Values;
        foreach (var data in relationships.Where(r => r.Is("diagramData") && !r.External && values.Contains(r.Id)).ToList())
        {
            if (read(data.Target) is { } bytes)
                values.UnionWith(Referring.In(new PartText(bytes).Text).Values);
        }
        return values;
    }

    /// <summary>
    /// Saves the document as a file of the kind its name says, over the one it was opened from too: .odt, .ott (a template) and .fodt
    /// (one XML file) are texts of OpenDocument, .odm a master text of it, .odf, .odc and .odi the formula, the chart or the picture a
    /// document holds alone; any other name gives a DOCX file.
    /// </summary>
    /// <exception cref="NotSupportedException">The name says a presentation, a drawing or a spreadsheet of OpenDocument, or one object of a document that holds more.</exception>
    public void Save(string target) => Save(target, null);

    /// <summary>Saves the document as a file of the kind its name says, encrypted with a password, which is asked for on opening; null or empty for none.</summary>
    /// <exception cref="NotSupportedException">The name says a presentation, a drawing or a spreadsheet of OpenDocument, one object of a document that holds more, or one XML file with a password.</exception>
    public void Save(string target, string? password) => Save(target, new OpenDocumentSecurity { Password = password });

    /// <summary>
    /// Saves the document as a file of the kind its name says, encrypted and signed; a file of OpenDocument that is one XML document
    /// (.fodt) is neither, and only those of OpenDocument are encrypted for the holders of OpenPGP keys.
    /// </summary>
    /// <exception cref="NotSupportedException">The name says a kind of file that is not signed, or one the document cannot be saved as (see <see cref="Save(string, string?)"/>).</exception>
    /// <exception cref="InvalidOperationException">The macros are to be signed, and the file has none; or a recipient's key encrypts nothing, or is no longer good.</exception>
    public void Save(string target, OpenDocumentSecurity security)
    {
        target = Path.GetFullPath(target);
        var directory = Path.GetDirectoryName(target)!;
        Directory.CreateDirectory(directory);
        var temporary = Path.Combine(directory, $"~{Path.GetFileName(target)}.{Guid.NewGuid():N}.tmp");
        var other = Odf.OdfWriter.Of(Path.GetExtension(target)) is { } kind ? Odf.OdfSigner.Secured(security, kind.Flat, (package.Foreign, package.Signed), password => Written(kind.Kind, kind.Template, kind.Flat, password))
            : security.IsNone ? null : ToArray(WordFormat.OpenXml, security);
        using (var stream = File.Create(temporary))
        {
            if (other != null)
                stream.Write(other);
            else
                Save(stream);
        }
        File.Move(temporary, target, overwrite: true);
    }

    /// <summary>The document as the bytes of a file of a kind.</summary>
    /// <param name="password">A password the file is encrypted with; it is asked for on opening.</param>
    public byte[] ToArray(WordFormat format = WordFormat.OpenXml, string? password = null)
    {
        switch (format)
        {
            case WordFormat.OpenXml:
                using (var buffer = new MemoryStream())
                {
                    Save(buffer);
                    return string.IsNullOrEmpty(password) ? buffer.ToArray() : OfficeCrypto.Encrypt(buffer.ToArray(), password);
                }
            case WordFormat.OpenDocument:
                return Written(Odf.OdfKind.Text, template: false, flat: false, password);
            default:
                throw new ArgumentOutOfRangeException(nameof(format));
        }
    }

    /// <summary>The document as the bytes of a file of a kind, encrypted and signed; only OpenDocument is encrypted for the holders of OpenPGP keys.</summary>
    /// <exception cref="NotSupportedException">A file of Office Open XML is to be encrypted for such ones.</exception>
    /// <exception cref="InvalidOperationException">The macros are to be signed, and the file has none; or a recipient's key encrypts nothing, or is no longer good.</exception>
    public byte[] ToArray(WordFormat format, OpenDocumentSecurity security) =>
        format == WordFormat.OpenDocument ? Odf.OdfSigner.Secured(security, false, (package.Foreign, package.Signed), password => ToArray(format, password)) : PackageSigner.Secured(security, password => ToArray(format, password));

    /// <summary>The document as it reads now in OpenDocument.</summary>
    byte[] Written(Odf.OdfKind kind, bool template, bool flat, string? password)
    {
        var alone = kind is Odf.OdfKind.Formula or Odf.OdfKind.Chart or Odf.OdfKind.Image;
        if (!alone && kind is not (Odf.OdfKind.Text or Odf.OdfKind.Master))
            throw new NotSupportedException("A text is saved as a text of OpenDocument, not as a presentation, a drawing, a spreadsheet, a database or a page of the web.");
        if (flat && !string.IsNullOrEmpty(password))
            throw new NotSupportedException("An OpenDocument file that is one XML document cannot be encrypted.");
        // What was read from such a file is that file, with what was changed since.
        if (package.Foreign != null)
        {
            using var now = new MemoryStream();
            Save(now, marks: true);
            if (Odf.OdfMerge.Save(package, now.ToArray(), kind, template, flat, password, bytes =>
            {
                using var one = new Docx.DocumentContext(OpcPackage.Open(bytes), fonts) { Culture = culture };
                return Odf.OdtWriter.Write(one, kind, template: false, password: null, marking: true);
            }) is { } merged)
                return merged;
        }
        // Read afresh from what a DOCX file of it holds: the document itself stays as it is.
        using var written = new Docx.DocumentContext(OpcPackage.Open(ToArray()), fonts) { Culture = culture };
        var file = Odf.OdtWriter.Write(written, alone ? Odf.OdfKind.Text : kind, template && !alone, flat || alone ? null : password);
        return alone ? Odf.OdfAlone.Of(file, kind, template, password) : flat ? Odf.OdfFlat.Write(file) : file;
    }

    public void Dispose() => package.Dispose();

    (ParagraphBlock Paragraph, Block Top) Find(int id) =>
        Found(id) ?? throw new ArgumentException($"The document's body, notes, headers, footers and comments have no paragraph {id}.", nameof(id));

    /// <summary>A paragraph of the body, of a note, of a header or footer or of a comment by its id, with the block of its story it stands in, or null.</summary>
    (ParagraphBlock Paragraph, Block Top)? Found(int id)
    {
        Read();
        if (paragraphs.TryGetValue(id, out var found))
            return found;
        KnowNotes();
        if (noteParagraphs.TryGetValue(id, out found))
            return found;
        KnowStories();
        if (storyParagraphs.TryGetValue(id, out found))
            return found;
        KnowComments();
        return commentParagraphs.TryGetValue(id, out found) ? found : null;
    }

    /// <summary>
    /// A change made in the stretch of the body the blocks from <paramref name="from"/> to <paramref name="to"/> were
    /// read from (the children of the body they stand in, see StretchOf): <paramref name="edit"/> gives the stretch's new
    /// text, which the document then reads (see Apply), a version of its own. <paramref name="like"/> gives, once the edit
    /// is made, the body's blocks as the change is known to leave them (those it took away left out, a NewBlock where it
    /// made one), whose ids the blocks read anew take: by their text alone a block taken away could give its id to one
    /// alike that stays (two empty paragraphs), which the next change read in place would give again. Returns where an
    /// element of the new text stands in it.
    /// </summary>
    Func<XElement, int> Change(Block from, Block to, Func<Stretch, Tracking?, string> edit, Func<IReadOnlyList<Block>?>? like = null,
        IReadOnlyDictionary<string, byte[]?>? changes = null, bool lastSection = false)
    {
        // A change in a note is made in its part (see ChangeNote), in a header or footer in its own (see ChangeStory).
        if (noteOf.TryGetValue(from, out var note))
            return ChangeNote(note, edit, changes);
        if (storyOf.TryGetValue(from, out var story))
            return ChangeStory(story, edit, changes);
        if (commentOf.TryGetValue(from, out var comment))
            return ChangeComment(comment, edit, changes);
        var reach = ReachOf(IndexOf(from), IndexOf(to), lastSection);
        var (start, end, stretch) = (reach.Start, reach.End, reach.Stretch);
        var tracking = Tracked(() => ChangeId());
        var text = edit(stretch, tracking);
        if (tracking != null)
            changeId = tracking.NextId;
        // The stretches changed before but those within this one, which takes their place where its text differs: the change's text
        // between what stays of the pieces it reaches into.
        var runs = reach.Runs(new Run(text, 0, text.Length));
        var island = new Island(start, end, runs, reach.LengthBefore + text.Length + reach.LengthAfter);
        var (first, after) = (Island.First(islands, i => i.End > start), Island.First(islands, i => i.Start >= end));
        var changed = islands.RemoveRange(first, after - first);
        if (!island.Reads(wholeText.Text, start, end))
            changed = changed.Insert(first, island);
        changes = NotesGone(stretch, text, changed, tracking != null, changes);
        // The other parts the change gives new bytes before the body is read anew: it reads what they hold (notes, the
        // targets of relationships).
        var partsBefore = partBytes;
        if (changes is { Count: > 0 })
            Put(changes);
        Func<XElement, int> where;
        try
        {
            where = Apply(start, end, text, reach.Old, null, changed, like?.Invoke(), reach, runs);
        }
        catch
        {
            Restore(partsBefore);
            throw;
        }
        versions.RemoveRange(version + 1, versions.Count - version - 1);
        versions.Add(new Version(whole, islands, kept, partBytes));
        version++;
        return where;
    }

    /// <summary>
    /// The id the next tracked change takes (see changeId); one made in another part (a note's, a header's) past the
    /// greatest id of that part's text too, the first time a change is made there (the ids given since are below it).
    /// </summary>
    int ChangeId(string? part = null, Func<string>? text = null)
    {
        if (changeId < 0)
            changeId = islands.Select(i => i.Text).Prepend(wholeText.Text).Select(Greatest).DefaultIfEmpty(0).Max() + 1;
        if (part != null && text != null && idsKnown.Add(part))
            changeId = Math.Max(changeId, Greatest(text()) + 1);
        return changeId;

        static int Greatest(string text) =>
            System.Text.RegularExpressions.Regex.Matches(text, @"(?<=[\s:]id="")\d{1,9}(?="")").Select(m => int.Parse(m.Value, CultureInfo.InvariantCulture)).DefaultIfEmpty(0).Max();
    }

    /// <summary>The document as it reads in another of its versions: the stretches whose text differs read anew (see Apply).</summary>
    void Go(int target)
    {
        var to = versions[target];
        // Headers and footers the version has otherwise are read anew (see Restory), settings it has otherwise given the
        // layout (see SettingsChanged).
        var stories = StoriesDiffering(partBytes, to.Parts);
        var settings = SettingsPart() is { } settingsPart
            && (partBytes.TryGetValue(settingsPart, out var was) != to.Parts.TryGetValue(settingsPart, out var now) || !ReferenceEquals(was, now));
        // Styles or lists the version defines otherwise (see DefineStyles) are those of every block: the body is read whole again; not
        // for lists alone that one of them has and the other not (see AddList), which are taken in as the version has them.
        bool Differs(string? part) => part != null
            && (partBytes.TryGetValue(part, out var wasThen) != to.Parts.TryGetValue(part, out var nowThen) || !ReferenceEquals(wasThen, nowThen));
        byte[]? BytesOf(ImmutableDictionary<string, byte[]?> parts, string part) => parts.TryGetValue(part, out var bytes) ? bytes : package.Original(part);
        var numbering = NumberingPart();
        var lists = numbering != null && Differs(numbering) && !Differs(StylesPart()) ? ListsOnly(BytesOf(partBytes, numbering), BytesOf(to.Parts, numbering)) : null;
        // So is a version whose main part differs before the body (the pages' colour, see SetPageColor), which no stretch of it holds;
        // and one whose data a content control of the body is bound to differs (see WordDocument.Bound), whose headers and footers bound
        // to it are read anew too.
        var data = partBytes.Keys.Concat(to.Parts.Keys).Distinct(StringComparer.OrdinalIgnoreCase).Where(DataStore).Any(Differs);
        var restyled = Differs(StylesPart()) || Differs(numbering) && lists == null
            || body != null && wholeText.Start(body) is var bodyStart and >= 0 && wholeText.TagEnd(bodyStart) is var bodyText
                && Island.Differing(islands, to.Islands).Any(i => i.Start < bodyText)
            || data && BodyBound();
        Restore(to.Parts);
        if (data)
        {
            reader.DataChanged();
            stories = [.. stories.Union(BoundStories(), StringComparer.OrdinalIgnoreCase)];
        }
        foreach (var list in lists ?? [])
            context.Numbering.Take(list);
        if (restyled)
        {
            var previous = wholeText;
            package.Replace(context.MainPart, Spliced(whole, to.Islands));
            ReadWhole();
            Rebase(previous, to.Islands);
            ModelReader.Keep(to.Blocks, blocks);
            Index();
            if (data && BoundStories() is { Count: > 0 } bound)
                Restory(bound);
            versions[target] = new Version(whole, islands, kept, partBytes);
            version = target;
            return;
        }
        if (stories.Count > 0)
            Restory(stories);
        if (settings)
            SettingsChanged();
        if (Island.Differing(islands, to.Islands) is { Count: > 0 } differ)
        {
            var (old, before, start, end) = Covering(differ.Min(i => i.Start), differ.Max(i => i.End));
            var text = new StringBuilder();
            var at = start;
            foreach (var island in to.Islands.Where(i => i.Start >= start && i.End <= end))
            {
                text.Append(wholeText.Text, at, island.Start - at);
                foreach (var run in island.Runs)
                    text.Append(run.Source, run.From, run.Length);
                at = island.End;
            }
            text.Append(wholeText.Text, at, end - at);
            Apply(start, end, text.ToString(), old, before, to.Islands, to.Blocks);
        }
        versions[target] = new Version(whole, islands, kept, partBytes);
        version = target;
    }

    /// <summary>
    /// The stretch of the body (<paramref name="start"/> to <paramref name="end"/> of the main part's text as read whole)
    /// read as <paramref name="text"/> now, the stretches changed since the document was read whole being
    /// <paramref name="changed"/>: in place of the children <paramref name="old"/> of the body (none to put them before
    /// <paramref name="before"/>) the text is parsed within the tags around the body's children, made ready as the part
    /// was when loaded and read anew (ModelReader.Reread), the blocks read anew taking the ids of <paramref name="like"/>
    /// where given (another version of the body), else of the blocks they stand for; where the reader cannot read it so,
    /// the document is read again whole (the main part's bytes with the stretches changed put in), the versions' stretches
    /// changed taken over (see Rebase). With <paramref name="reach"/> the text is that of the change's children alone, between what
    /// stays of the pieces it reaches into (whose runs with the text's own are <paramref name="runs"/>, see Reach), which stays as it
    /// was read. Returns where an element read from the text stands in it, or -1.
    /// </summary>
    Func<XElement, int> Apply(int start, int end, string text, List<XElement> old, XElement? before, ImmutableList<Island> changed, IReadOnlyList<Block>? like,
        Reach? reach = null, ImmutableList<Run>? runs = null)
    {
        var was = blocks;
        var read = new PartText(head + text + tail);
        var xml = BoundedXml.Parse(read.Text, LoadOptions.PreserveWhitespace | LoadOptions.SetLineInfo);
        var children = xml.Root?.Elements().FirstOrDefault() is { } parent ? context.Prepare(parent) : [];
        if (head.Length > 0 && reader.Reread(blocks, old, before, children, like) is { } result)
        {
            var slice = new Slice(read, head.Length, head.Length + text.Length, children);
            Piece piece;
            if (reach is { InOnePiece: true })
            {
                // In place: the piece's other slices stay, and so do their children's places.
                piece = reach.First!;
                (piece.Slices, piece.Runs, piece.Length) = (reach.Slices(slice), runs!, reach.LengthBefore + text.Length + reach.LengthAfter);
            }
            else
            {
                piece = reach != null
                    ? new Piece(start, end, reach.Slices(slice), runs!, reach.LengthBefore + text.Length + reach.LengthAfter)
                    : new Piece(start, end, [slice], [new Run(text, 0, text.Length)], text.Length);
                pieces.RemoveAll(p => p.Start >= start && p.End <= end);
                pieces.Insert(pieces.FindIndex(p => p.Start >= end) is var k and >= 0 ? k : pieces.Count, piece);
                foreach (var kept in piece.Slices)
                {
                    foreach (var child in kept.Children)
                        pieceOf[child] = piece;
                }
            }
            foreach (var e in old)
            {
                pieceOf.Remove(e);
                sliceOf.Remove(e);
            }
            foreach (var child in children)
                (pieceOf[child], sliceOf[child]) = (piece, slice);
            // The children of the slices cut around the change go with what stays of them.
            foreach (var cut in new[] { reach?.Before, reach?.After })
            {
                foreach (var child in cut?.Children ?? [])
                    sliceOf[child] = cut!;
            }
            (blocks, islands) = (result, changed);
            Reindex(was);
            return element => Top(element) is { } top && ReferenceEquals(sliceOf.GetValueOrDefault(top), slice) && read.Start(element) is var at and >= 0 ? at - head.Length : -1;
        }
        // Read whole, with the main part's bytes as they read now: where the stretch's text went is where it stood, the
        // stretches changed before it moving it on, and what stays of a piece before it.
        var moved = start + changed.Where(i => i.End <= start).Sum(i => i.Length - (i.End - i.Start)) + (reach?.LengthBefore ?? 0);
        var previous = wholeText;
        package.Replace(context.MainPart, Spliced(whole, changed));
        ReadWhole();
        Rebase(previous, changed);
        ModelReader.Keep(like ?? was, blocks);
        Index();
        var length = text.Length;
        return element => wholeText.Start(element) - moved is var at and >= 0 && at < length ? at : -1;
    }

    /// <summary>
    /// The versions' stretches changed as stretches of the main part's text as read whole now, which is the text it was
    /// read from whole before (<paramref name="previous"/>) with <paramref name="applied"/> put in: where a version's
    /// stretches and the applied ones meet, the stretch of both, with the version's text where it differs. Where that
    /// stretch now holds no text (a paragraph the version has and the text has not), it takes in the child of the body
    /// after it (before it, at the body's end), so that it is known where it goes.
    /// </summary>
    void Rebase(PartText previous, IReadOnlyList<Island> applied)
    {
        var children = body?.Elements().Where(e => wholeText.Start(e) >= 0).ToList() ?? [];
        for (var v = 0; v < versions.Count; v++)
        {
            var own = versions[v].Islands;
            var regions = new List<(int Start, int End)>();
            foreach (var (s, e) in own.Concat(applied).Select(i => (i.Start, i.End)).OrderBy(r => r.Start))
            {
                if (regions.Count > 0 && s <= regions[^1].End)
                    regions[^1] = (regions[^1].Start, Math.Max(regions[^1].End, e));
                else
                    regions.Add((s, e));
            }
            string Text(IReadOnlyList<Island> set, int s, int e)
            {
                var text = new StringBuilder();
                var at = s;
                foreach (var island in set.Where(i => i.Start >= s && i.End <= e))
                {
                    text.Append(previous.Text, at, island.Start - at).Append(island.Text);
                    at = island.End;
                }
                return text.Append(previous.Text, at, e - at).ToString();
            }
            var rebased = new List<Island>();
            foreach (var (s, e) in regions)
            {
                var (mine, now) = (Text(own, s, e), Text(applied, s, e));
                // Where the region begins in the text now: moved on by the applied stretches before it, which end before it.
                var start = s + applied.Where(i => i.End < s).Sum(i => i.Text.Length - (i.End - i.Start));
                if (mine != now)
                    rebased.Add(new Island(start, start + now.Length, mine));
            }
            for (var k = 0; k < rebased.Count; k++)
            {
                var (start, end, mine) = (rebased[k].Start, rebased[k].End, rebased[k].Text);
                if (start != end)
                    continue;
                if (children.FirstOrDefault(c => wholeText.Start(c) >= end) is { } after && after.Name.LocalName != "sectPr")
                {
                    // With the child after it; with the next stretch where that one begins in the child.
                    var until = wholeText.End(wholeText.Start(after));
                    if (k + 1 < rebased.Count && rebased[k + 1].Start < until)
                    {
                        var next = rebased[k + 1];
                        rebased[k] = new Island(start, next.End, mine + wholeText.Text[start..next.Start] + next.Text);
                        rebased.RemoveAt(k + 1);
                    }
                    else
                        rebased[k] = new Island(start, until, mine + wholeText.Text[start..until]);
                }
                else if (children.LastOrDefault(c => wholeText.Start(c) < start) is { } prior)
                {
                    var from = wholeText.Start(prior);
                    if (k > 0 && rebased[k - 1].End > from)
                    {
                        var last = rebased[k - 1];
                        rebased[k - 1] = new Island(last.Start, start, last.Text + wholeText.Text[last.End..start] + mine);
                        rebased.RemoveAt(k--);
                    }
                    else
                        rebased[k] = new Island(from, start, wholeText.Text[from..start] + mine);
                }
            }
            versions[v] = versions[v] with { Whole = whole, Islands = ImmutableList.CreateRange(rebased) };
        }
    }

    /// <summary>The stretch of the body's text the blocks <paramref name="first"/> to <paramref name="last"/> stand in, as a change of them takes it (see ReachOf).</summary>
    Stretch StretchOf(int first, int last, bool lastSection = false) => ReachOf(first, last, lastSection).Stretch;

    /// <summary>
    /// Where a change of the blocks <paramref name="first"/> to <paramref name="last"/> of the body stands (see Reach): the children of
    /// the body they stand in and their text, from the first's start to the last's end, parsed afresh; the stretch of the main part's
    /// text (as read whole) it takes the place of, with the pieces they were read from; with <paramref name="lastSection"/> on to the
    /// body's own section properties after them (see SectionFormatting), which no block holds.
    /// </summary>
    Reach ReachOf(int first, int last, bool lastSection = false)
    {
        if (head.Length == 0 || Top(First(blocks[first])) is not { } a || Top(Last(blocks[last])) is not { } b)
            throw new NotSupportedException("The paragraph is not where it was read.");
        if (lastSection && BodySection() is { } section)
        {
            // Where Word keeps them, after the last block (docx/external/libreoffice/extras-ooxmlimport/tdf108849 has
            // them before it).
            if (section.Parent != b.Parent || !b.IsBefore(section))
                throw new NotSupportedException("The body's own section properties do not follow its last block.");
            b = section;
        }
        if (RangeOf(a) is not { } from || RangeOf(b) is not { } to)
            throw new NotSupportedException("The paragraph is not where it was read.");
        var (start, end) = (from.Start, to.End);
        var old = new List<XElement>();
        for (var e = a; e != null; e = Next(e))
        {
            old.Add(e);
            if (e == b)
                break;
        }
        // Where the first starts and the last ends, in the texts they were read from: a slice's, else the main part's as read whole.
        var (fromText, fromAt) = sliceOf.TryGetValue(a, out var firstSlice) ? (firstSlice.Read, firstSlice.Read.Start(a)) : (wholeText, wholeText.Start(a));
        var (toText, toAt) = sliceOf.TryGetValue(b, out var lastSlice) ? (lastSlice.Read, lastSlice.Read.End(lastSlice.Read.Start(b))) : (wholeText, wholeText.End(wholeText.Start(b)));
        // Their text, from the texts the stretch reads from one after the other (the slices of its pieces and the main part's text
        // between them), each with where it begins in it.
        var parts = new List<(PartText Source, int From, int To, int At)>();
        var text = new StringBuilder();
        var (taking, taken) = (false, false);
        void Take(PartText source, int s, int e)
        {
            if (taken || e <= s)
                return;
            if (!taking && source == fromText && fromAt >= s && fromAt < e)
                (taking, s) = (true, fromAt);
            if (!taking)
                return;
            if (source == toText && toAt > s && toAt <= e)
                (taken, e) = (true, toAt);
            parts.Add((source, s, e, text.Length));
            text.Append(source.Text, s, e - s);
        }
        var at = start;
        foreach (var piece in pieces.Where(p => p.Start >= start && p.End <= end))
        {
            Take(wholeText, at, piece.Start);
            foreach (var slice in piece.Slices)
                Take(slice.Read, slice.From, slice.To);
            at = piece.End;
        }
        Take(wholeText, at, end);
        if (!taken)
            throw new NotSupportedException("The paragraph is not where it was read.");
        // What stays of the pieces the first and the last were read from, before and after them.
        var (firstPiece, lastPiece) = (pieceOf.GetValueOrDefault(a), pieceOf.GetValueOrDefault(b));
        var (firstIndex, lastIndex, lengthBefore, lengthAfter) = (0, 0, 0, 0);
        (Slice? before, Slice? after, Run beforeRun, Run afterRun) = (null, null, default, default);
        if (firstPiece != null && firstSlice != null)
        {
            firstIndex = firstPiece.Slices.IndexOf(firstSlice, ReferenceEqualityComparer.Instance);
            var cut = fromAt - firstSlice.From;
            lengthBefore = firstPiece.Runs.Take(firstIndex).Sum(r => r.Length) + cut;
            if (cut > 0)
                (before, beforeRun) = (firstSlice with { To = fromAt, Children = [.. firstSlice.Children.TakeWhile(c => c != a)] }, firstPiece.Runs[firstIndex] with { Length = cut });
        }
        if (lastPiece != null && lastSlice != null)
        {
            lastIndex = lastPiece.Slices.IndexOf(lastSlice, ReferenceEqualityComparer.Instance);
            var rest = lastSlice.To - toAt;
            lengthAfter = rest + lastPiece.Runs.Skip(lastIndex + 1).Sum(r => r.Length);
            if (rest > 0 && lastPiece.Runs[lastIndex] is var run)
                (after, afterRun) = (lastSlice with { From = toAt, Children = [.. lastSlice.Children.SkipWhile(c => c != b).Skip(1)] }, run with { From = run.From + run.Length - rest, Length = rest });
        }
        try
        {
            return new Reach(start, end, old, new Stretch(head, text.ToString(), tail, read => Where(read, parts)), firstPiece, firstIndex, before, beforeRun,
                lengthBefore, lastPiece, lastIndex, after, afterRun, lengthAfter);
        }
        catch (System.Xml.XmlException e)
        {
            // Children of the body that markup compatibility chose from an alternative stand within it in the text.
            throw new NotSupportedException("The paragraph is not where it was read: it stands in an alternative of markup compatibility.", e);
        }
    }

    /// <summary>
    /// Where an element of the body stands in a stretch's text within the tags around it, or -1: by its line info, in the text it was
    /// read from (a slice's, else the main part's as read whole), among the stretches of texts the stretch's own text is made of (see
    /// ReachOf: where each begins in it).
    /// </summary>
    int Where(XElement read, List<(PartText Source, int From, int To, int At)> parts)
    {
        if (Top(read) is not { } top)
            return -1;
        var source = sliceOf.TryGetValue(top, out var slice) ? slice.Read : wholeText;
        var at = source.Start(read);
        foreach (var part in parts)
        {
            if (part.Source == source && at >= part.From && at < part.To)
                return head.Length + part.At + at - part.From;
        }
        return -1;
    }

    /// <summary>
    /// The children of the body overlapping the stretch <paramref name="start"/> to <paramref name="end"/> of the main
    /// part's text (as read whole), with the others read from the same pieces; where there are none, the child the
    /// stretch stands before; and the stretch they cover with it.
    /// </summary>
    (List<XElement> Old, XElement? Before, int Start, int End) Covering(int start, int end)
    {
        var children = body!.Elements().ToList();
        // From the last child that begins at or before the stretch (the first of its piece): it may reach into it.
        var (from, last) = (0, -1);
        for (var i = 0; i < children.Count; i++)
        {
            var at = pieceOf.TryGetValue(children[i], out var piece) ? piece.Start : wholeText.Start(children[i]);
            if (at > start)
                break;
            if (at > last)
                (from, last) = (i, at);
        }
        var old = new List<XElement>();
        for (var i = from; i < children.Count; i++)
        {
            if (RangeOf(children[i]) is not { } range || range.End <= start)
                continue;
            if (range.Start >= end)
                return (old, old.Count == 0 ? children[i] : null, start, end);
            old.Add(children[i]);
            (start, end) = (Math.Min(start, range.Start), Math.Max(end, range.End));
        }
        return (old, null, start, end);
    }

    /// <summary>The stretch of the main part's text (as read whole) a child of the body was read from: its piece's, else its own; null for one made after.</summary>
    (int Start, int End)? RangeOf(XElement child)
    {
        if (pieceOf.TryGetValue(child, out var piece))
            return (piece.Start, piece.End);
        var start = wholeText.Start(child);
        return start < 0 ? null : (start, wholeText.End(start));
    }

    /// <summary>The element after one among its siblings, white space aside.</summary>
    static XElement? Next(XElement element)
    {
        for (var node = element.NextNode; node != null; node = node.NextNode)
        {
            if (node is XElement next)
                return next;
        }
        return null;
    }

    /// <summary>The child of the body an element stands in (itself, or one around it), or null for one outside it.</summary>
    XElement? Top(XElement element)
    {
        var top = element;
        while (top.Parent is { } parent && parent != body)
            top = parent;
        return top.Parent == body && body != null ? top : null;
    }

    /// <summary>
    /// The first and the last element a block was read from: a paragraph's parts where the reader joined several (see
    /// ParagraphBlock.Parts); of a paragraph a block control shows as its placeholder the control, which may show another
    /// control's paragraph (see ParagraphBlock.Placeholder).
    /// </summary>
    static XElement First(Block block) => block switch
    {
        ParagraphBlock { Placeholder: { } control } => control,
        ParagraphBlock paragraph => paragraph.Parts?[0] ?? paragraph.Element,
        TableBlock table => table.Element,
        _ => throw new ArgumentOutOfRangeException(nameof(block)),
    };

    static XElement Last(Block block) => block switch
    {
        ParagraphBlock { Placeholder: { } control } => control,
        ParagraphBlock paragraph => paragraph.Parts?[^1] ?? paragraph.Element,
        TableBlock table => table.Element,
        _ => throw new ArgumentOutOfRangeException(nameof(block)),
    };

    /// <summary>
    /// Where each block of the body stands in blocks (see IndexOf), and the blocks it was worked out for: worked out where
    /// the paragraphs are walked one after the other (a selection over many of them), not for each change.
    /// </summary>
    Dictionary<Block, int>? places;
    List<Block>? placed;

    int IndexOf(Block block, bool walking = false)
    {
        if (walking && !(ReferenceEquals(placed, blocks) && places!.Count == blocks.Count))
        {
            places = new Dictionary<Block, int>(blocks.Count, ReferenceEqualityComparer.Instance);
            for (var k = 0; k < blocks.Count; k++)
                places[blocks[k]] = k;
            placed = blocks;
        }
        if (ReferenceEquals(placed, blocks) && places!.Count == blocks.Count)
            return places.TryGetValue(block, out var at) ? at : throw new InvalidOperationException("The block is not in the body.");
        for (var i = 0; i < blocks.Count; i++)
        {
            if (ReferenceEquals(blocks[i], block))
                return i;
        }
        throw new InvalidOperationException("The block is not in the body.");
    }

    /// <summary>The list of blocks a paragraph stands in within a block of the body (the body's, a cell's, a text box's) and its place there.</summary>
    (List<Block> List, int Index)? ListOf(Block top, ParagraphBlock paragraph, bool walking = false)
    {
        if (ReferenceEquals(top, paragraph))
            return TopList(top, walking);
        (List<Block>, int)? Search(Block block)
        {
            foreach (var list in ModelReader.Inner(block))
            {
                for (var k = 0; k < list.Count; k++)
                {
                    if (ReferenceEquals(list[k], paragraph))
                        return (list, k);
                    if (Search(list[k]) is { } found)
                        return found;
                }
            }
            return null;
        }
        return Search(top);
    }

    /// <summary>The main part's bytes with stretches of their text changed.</summary>
    byte[] Spliced(byte[] bytes, IReadOnlyList<Island> changed) =>
        changed.Count == 0 ? bytes : (ReferenceEquals(bytes, whole) ? wholeText : new PartText(bytes)).Spliced(changed.Select(i => (i.Start, i.End, i.Text)));

    /// <summary>
    /// Whether the body is being read bit by bit (see LayOut): a long body when the document opens, from its children
    /// read so far laid out as the first pages (see Early); the rest read before anything needs it whole (see Read).
    /// </summary>
    bool reading;

    /// <summary>How many children of a long body the first pages are laid out from while it reads.</summary>
    static int childrenAtOnce = 1000;

    /// <summary>
    /// The rest of the body read where it is read bit by bit (see reading): its XML, then its blocks; the first pages laid
    /// out meanwhile given up (see early).
    /// </summary>
    void Read()
    {
        if (reading)
        {
            if (context.Loading)
            {
                context.LoadBody(int.MaxValue);
                blocks = reader.BeginBody();
            }
            while (reader.ReadBody(int.MaxValue))
            {
            }
            Done();
        }
        Leave();
    }

    /// <summary>
    /// Whether the pages are still the first ones laid out while the body was read (see Early): until LayOut lays the
    /// body out from its first page, the slice after the one that read its end.
    /// </summary>
    bool early;

    /// <summary>The first pages laid out while the body was read given up: the next Scenes lays the body out from its first page.</summary>
    void Leave()
    {
        // (Notes read ahead for pages that do not come so are read anew when they are wanted.)
        notesAhead?.Dispose();
        (notesAhead, readAhead) = (null, null);
        if (!early)
            return;
        early = false;
        (laid, layout, paginator, renderer) = (null, null, null, null);
    }

    /// <summary>
    /// The body read to its end: its paragraphs found by id, its pages to be laid out anew from the first (the first ones
    /// were laid out from what was read first, see early).
    /// </summary>
    void Done()
    {
        reading = false;
        early = scenes != null;
        if (!early)
            (laid, layout, paginator, renderer) = (null, null, null, null);
        Index();
        // The version the document opened as.
        if (versions.Count == 0)
            versions.Add(new Version(whole, islands, kept, partBytes));
    }

    /// <summary>
    /// The first pages while the body is being read (see reading): laid out from the first children of the body by a
    /// reader of their own, which numbers their blocks as the body's reader does, so many pages (PagesAtOnce), without
    /// notes (whose numbers follow all of the body).
    /// </summary>
    IReadOnlyList<PageScene> Early()
    {
        if (scenes != null)
            return scenes;
        var own = new ModelReader(context);
        var first = own.BeginBody(childrenAtOnce);
        own.ReadBody(int.MaxValue);
        layout = new ParagraphLayout(context, new RunStyles(context)) { Evaluator = new FieldEvaluator(context, first) { OfFirstBlocks = true } };
        paginator = new Paginator(context, layout, own);
        renderer = NewRenderer(layout, own, first);
        Draw(paginator.Paginate(first, own.ReadingSection(), pages: PagesAtOnce));
        return scenes!;
    }

    /// <summary>
    /// Reads the document whole as its package has it now: its body's blocks, numbered after the ids given before, and its
    /// paragraphs by id; a long body bit by bit where asked (see reading).
    /// </summary>
    void ReadWhole(bool portions = false)
    {
        var (last, before) = (reader?.LastId ?? 0, reader);
        wholeReads++;
        notesKnown = false;
        notesFresh = false;
        Leave();
        // The main part's bytes kept by the package, so that the context reads its XML from them: unpacked once.
        if (package.FirstRelationship("/", "officeDocument")?.Target is { } main && package.Exists(main))
            package.ReadBytes(main, keep: true);
        context = new DocumentContext(package, fonts, bodyBitByBit: portions) { Culture = culture, Printed = printed, Markup = markup, ShowsSigned = version == 0, Trust = SignatureTrust };
        budget = context.Text3DBudget;
        reader = new ModelReader(context) { LastId = last };
        // The headers and footers read for the layout, which the new reader reads with their ids (see ModelReader.KeepStories).
        if (before != null)
            reader.KeepStories(before);
        whole = package.ReadBytes(context.MainPart);
        wholeText = context.MainText;
        body = context.Document.Root.Child("body");
        (head, tail) = ("", "");
        if (context.Document.Root is { } root && body != null && wholeText.Start(root) is var rootStart and >= 0 && wholeText.Start(body) is var bodyStart and >= 0
            && wholeText.TagEnd(bodyStart) is var bodyEnd && wholeText.Text[bodyEnd - 2] != '/')
        {
            var text = wholeText.Text;
            string Name(int at) => text[(at + 1)..text.IndexOfAny([' ', '\t', '\r', '\n', '/', '>'], at + 1)];
            (head, tail) = (text[rootStart..wholeText.TagEnd(rootStart)] + text[bodyStart..bodyEnd], $"</{Name(bodyStart)}></{Name(rootStart)}>");
        }
        islands = [];
        pieces.Clear();
        pieceOf.Clear();
        sliceOf.Clear();
        (laid, layout, paginator, renderer, scenes, shown) = (null, null, null, null, null, []);
        drawLater = !markup && !package.PartNames.Any(part => part.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
            && (part == context.MainPart ? whole : package.ReadBytes(part)).AsSpan().IndexOf("props3d"u8) >= 0);
        // A long body is read bit by bit (see reading): its XML, then its blocks; a short one at once.
        reading = true;
        if (!context.LoadBody(2 * childrenAtOnce))
        {
            blocks = reader.BeginBody();
            if (!portions || reader.BodyChildren <= 2 * childrenAtOnce)
                Read();
        }
    }

    /// <summary>The paragraphs of the body by id, each with the block of the body it stands in, and the blocks as the versions keep them.</summary>
    void Index()
    {
        paragraphs.Clear();
        foreach (var block in blocks)
            Collect(block, block);
        fresh = blocks;
        (kept, places, placed) = (ImmutableList.CreateRange(blocks), null, null);
    }

    /// <summary>
    /// After some blocks of the body were read anew (see Differing): the paragraphs by id, those of the blocks gone
    /// forgotten (by the layout too, which is not asked to lay them out again), those of the new ones known; and the
    /// blocks as the versions keep them, the new ones in place of those gone.
    /// </summary>
    void Reindex(List<Block> before)
    {
        var was = CollectionsMarshal.AsSpan(before);
        var now = CollectionsMarshal.AsSpan(blocks);
        var differing = Differing(was, now);
        var gone = new HashSet<ParagraphBlock>(ReferenceEqualityComparer.Instance);
        foreach (var (at, count, _, _) in differing)
        {
            foreach (var block in was.Slice(at, count))
                Forget(block, gone);
        }
        // The stretches from the last: the places of those before it stay as they were. In one builder, which copies each
        // node of the tree it changes once (a list numbered anew changes thousands of blocks one after the other).
        var list = kept.ToBuilder();
        foreach (var (at, count, from, length) in differing)
        {
            if (count == length)
            {
                for (var k = 0; k < count; k++)
                    list[at + k] = now[from + k];
            }
            else
            {
                list.RemoveRange(at, count);
                list.InsertRange(at, now.Slice(from, length).ToArray());
            }
        }
        var read = new List<Block>();
        for (var k = differing.Count - 1; k >= 0; k--)
        {
            foreach (var block in now.Slice(differing[k].From, differing[k].Length))
            {
                Collect(block, block);
                read.Add(block);
            }
        }
        (kept, fresh, places, placed) = (list.ToImmutable(), read, null, null);
        layout?.Forget(gone);
    }

    /// <summary>
    /// Where the body's blocks after a change differ from those before it: stretches of blocks gone (their place and count
    /// before) with the blocks read in their place (their place and count now), from the last to the first. The blocks
    /// stand as they stood, the same objects, where the change did not read them anew: before the stretch it changed, and
    /// after it but for blocks read anew one for one (paragraphs whose numbers it changed), so many places on as the blocks
    /// it read outnumber those gone.
    /// </summary>
    static List<(int At, int Count, int From, int Length)> Differing(ReadOnlySpan<Block> was, ReadOnlySpan<Block> now)
    {
        var head = 0;
        while (head < was.Length && head < now.Length && ReferenceEquals(was[head], now[head]))
            head++;
        var differing = new List<(int At, int Count, int From, int Length)>();
        // From the end, the blocks before and after side by side, until those of one reach the head.
        var (i, j) = (was.Length, now.Length);
        while (i > head && j > head)
        {
            if (ReferenceEquals(was[i - 1], now[j - 1]))
            {
                (i, j) = (i - 1, j - 1);
                continue;
            }
            var (endI, endJ) = (i, j);
            while (i > head && j > head && !ReferenceEquals(was[i - 1], now[j - 1]))
                (i, j) = (i - 1, j - 1);
            differing.Add((i, endI - i, j, endJ - j));
        }
        // What the one has more than the other goes with the stretch that begins there (the change's own).
        if (i > head || j > head)
        {
            if (differing.Count > 0 && differing[^1].At == i && differing[^1].From == j)
                differing[^1] = (head, differing[^1].At + differing[^1].Count - head, head, differing[^1].From + differing[^1].Length - head);
            else
                differing.Add((head, i - head, head, j - head));
        }
        return differing;
    }

    void Collect(Block block, Block top)
    {
        if (block is ParagraphBlock paragraph)
            paragraphs.TryAdd(paragraph.Id, (paragraph, top));
        foreach (var list in ModelReader.Inner(block))
        {
            foreach (var inner in list)
                Collect(inner, top);
        }
    }

    /// <summary>The paragraphs of a block gone (itself, those of its tables and text boxes) forgotten by id, and added to those gone.</summary>
    void Forget(Block block, HashSet<ParagraphBlock> gone)
    {
        if (block is ParagraphBlock paragraph)
        {
            gone.Add(paragraph);
            if (paragraphs.TryGetValue(paragraph.Id, out var known) && ReferenceEquals(known.Paragraph, paragraph))
                paragraphs.Remove(paragraph.Id);
        }
        foreach (var list in ModelReader.Inner(block))
        {
            foreach (var inner in list)
                Forget(inner, gone);
        }
    }
}
