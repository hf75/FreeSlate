using System.Runtime.InteropServices;
using System.Reflection;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;

namespace FreeSlate.Docx.Layout;

/// <summary>What line numbering needs to know of a line it counts, which lines of a column share.</summary>
/// <param name="Right">Where its column ends.</param>
/// <param name="From">The number it has instead of the next one.</param>
public sealed record LineCount(double Right, int? From);

/// <summary>
/// A line placed on a page: its left edge (the column's) and its top, in points from the page's top left; a line of
/// rotated text (table cells, catalog: table.cells) turns by <paramref name="Angle"/> degrees clockwise about a point
/// given relative to its left edge and top.
/// </summary>
public sealed record PlacedLine(Line Line, double Left, double Top, double Angle = 0, double PivotX = 0, double PivotY = 0)
{
    /// <summary>Where inline VML shapes hang from (see Vml.Hangs): a paragraph's first line's top with its space before.</summary>
    public double? HangTop { get; init; }

    /// <summary>
    /// Where the line's inline shapes and groups are drawn instead of their place in it: in a frame of a document in
    /// an older compatibility mode, the frame's left edge, as far below the page's top as the frame stands below its
    /// paragraph's place in the text (see Paginator.PlaceFrame); pictures stay where they stand.
    /// </summary>
    public (double X, double Y)? InlineOrigin { get; init; }

    /// <summary>What line numbering needs to know of a line of the body that it counts; null for others (in tables, notes or suppressed paragraphs).</summary>
    public LineCount? Numbered { get; init; }

    /// <summary>A line of a header or footer, whose inline drawings lie behind the body's text (PageRenderer).</summary>
    public bool Story { get; init; }

    /// <summary>A line of a head row that stands on an earlier page already and is repeated on this one.</summary>
    public bool Repeated { get; init; }

    /// <summary>The left inset of the text box the line stands in, which decides where its edge's half dots go (PageRenderer.OnDots).</summary>
    public double? BoxInset { get; init; }

    /// <summary>How far the line was moved across to start on a dot of Word's device (PageRenderer.OnDots).</summary>
    public double DeviceShift { get; init; }

    /// <summary>
    /// The box of the turned frame (w:framePr with w:textDirection tbRl or btLr) the line stands in, its top from the
    /// line's, from which PageRenderer puts the line on Word's device as a turned text box's (TurnedOnDots).
    /// </summary>
    public (double Left, double Width, double TopOffset, double Height)? TurnedFrame { get; init; }

    /// <summary>The space after the line's paragraph where the line ends it, in table cells (RowBox.Split).</summary>
    public double After { get; init; }

    /// <summary>
    /// How much of the line shows, down from its top, where the row it stands in ends above its bottom: rows of exact height show nothing below
    /// themselves (measured with Word in modes 12 and 15 and with LibreOffice: rows of 6 to 57 points with one to five lines of 12 and 24 points,
    /// the letters of the last one cut at the row's end); nothing where it is 0 or less; null for all of it.
    /// </summary>
    public double? Shown { get; init; }

    /// <summary>
    /// The inside of the table cell the line stands in, between its side lines, from the line's left: its drawings are cut there, those in VML
    /// reach over the next cells (measured with pictures 150 pt wide in cells of 100 pt in modes 12, 14 and 15, alone, beside text, indented
    /// and in nested tables).
    /// </summary>
    public (double Left, double Right)? Room { get; init; }

    /// <summary>Whether the line is an empty paragraph's that only ends its section (w:sectPr), which aligning the page's text leaves out.</summary>
    public bool SectionMark { get; init; }

    /// <summary>Whether the line's paragraph has widow control, in table cells (RowBox.Split).</summary>
    public bool Widow { get; init; }

    /// <summary>
    /// The room above a nested table's cell content the line stands in (the row's line and the cell's top margin, of
    /// every table it is nested in), which the cell's continuation keeps where its row is cut at the line (RowBox.Split).
    /// </summary>
    public double Carry { get; init; }

    /// <summary>
    /// The bottom margins of the nested tables' cells the line stands in and the lines below their rows, which a cut at
    /// the line leaves room for (RowBox.Split).
    /// </summary>
    public double CarryBelow { get; init; }

    /// <summary>
    /// The block of the cell's content (from 1) that is the nested table the line stands in, 0 for a line of the cell's
    /// own text (RowBox.Split).
    /// </summary>
    public int Nest { get; init; }

    /// <summary>
    /// What the space before a paragraph's first line has more than the space after the paragraph above it, in table
    /// cells, which the line keeps at the top of a split row's continuation (RowBox.Split).
    /// </summary>
    public double Lead { get; init; }

    /// <summary>Whether the line ends a paragraph kept with the next one, in table cells from Word 2013 on (RowBox.Split).</summary>
    public bool Keep { get; init; }

    /// <summary>
    /// The box of the paragraph the line stands in, in a table cell of an OpenDocument text: how it was drawn, and how far the line stands
    /// below its top (RowBox.Split).
    /// </summary>
    internal (TableLayout.Boxing Box, double Into)? Boxed { get; init; }

    /// <summary>
    /// How far below the line's top the part of a nested table it stands in reaches that has to go with it where a row
    /// splits: its row's at-least height, the whole row where it may not split (RowBox.Split).
    /// </summary>
    public double UnitHeight { get; init; }

    /// <summary>Whether the line is a turned text box's that stands on Word's device (see PageRenderer.TurnedOnDots).</summary>
    public bool DeviceTurned { get; init; }
}

/// <summary>
/// A row of a table in the body placed on a page (or a part of one a page break cuts), for an editor that changes the table by its
/// rows, cells and lines: the table's block, its row of the table's model (hidden rows counted), where the grid's lines stand on the
/// page, its top and its height (its top line with it), points, what its height has beyond its at-least height and which of its lines
/// show (see RowPlace), and whether it is a head row repeated at the top of a later page.
/// </summary>
public sealed record PlacedRow(int Table, int Row, double[] Lines, double Top, double Height, double Extra, bool Repeated, bool[] Uprights, bool[] Over, bool[] Under);

/// <summary>A page of the laid-out document.</summary>
public sealed class PageBox
{
    public int Number { get; init; }
    public required SectionProperties Section { get; init; }

    /// <summary>The footnotes that begin on the page, in the order of their references.</summary>
    public List<string> Footnotes { get; } = [];

    /// <summary>The body's paragraphs that begin on the page, in their order (for STYLEREF and PAGEREF).</summary>
    public List<ParagraphBlock> Paragraphs { get; } = [];

    /// <summary>The paragraphs of the body's tables and frames that begin on the page (see Paginator.Begin).</summary>
    internal List<ParagraphBlock> Beside { get; } = [];

    /// <summary>
    /// Empty paragraphs ending a section that the page began with before the next section took it (see Place), which
    /// a header's STYLEREF met on the way (FieldEvaluator).
    /// </summary>
    public List<ParagraphBlock> Passed { get; } = [];

    /// <summary>The number of the last chapter heading on the page or before it (section.pageNumbers), or "".</summary>
    public string Chapter { get; set; } = "";

    /// <summary>What PAGE fields put before the page number: the chapter number and its separator, or "".</summary>
    public string ChapterPrefix => Section.ChapterLevel != null && Chapter.Length > 0 ? Chapter + Section.ChapterSeparator : "";

    /// <summary>The height of the footnotes of a page of several columns, which their text must leave free.</summary>
    public double NoteBand { get; set; }
    public List<PlacedLine> Lines { get; } = [];

    /// <summary>The page's number as PAGE fields show it (w:pgNumType restarts it; catalog: section.pageNumbers).</summary>
    public int DisplayNumber { get; init; }

    /// <summary>The index of the page's section and whether the page is the section's first.</summary>
    public int SectionIndex { get; init; }
    public bool FirstOfSection { get; init; }

    /// <summary>The header and footer parts of the page, or null (catalog: headerFooter.parts).</summary>
    public string? Header { get; init; }
    public string? Footer { get; init; }

    /// <summary>Where the body begins and ends: at the margins, or below a header and above a footer that reach past them.</summary>
    public double BodyTop { get; set; }
    public double BodyBottom { get; set; }

    /// <summary>Where the last line of the page's text grid ends, below which no text of the body stands; null without one (see <see cref="TextGrid"/>).</summary>
    internal double? GridBottom { get; set; }

    /// <summary>Where the header ended and the footer began as the flow laid them out (NewPage), or null without them.</summary>
    internal double? HeaderBottom { get; set; }
    internal double? FooterTop { get; set; }

    /// <summary>The left edge and the width of the text area (mirrored margins and the gutter placed).</summary>
    public double TextLeft { get; init; }
    public double TextWidth { get; init; }

    /// <summary>A page left blank so that the next section starts on an odd or even page.</summary>
    public bool Blank { get; init; }

    /// <summary>Whether such a page before this one counts without being there, as in the texts of OpenDocument files (measured with LibreOffice).</summary>
    public bool Passes { get; init; }

    /// <summary>How many pages these are with those that only count.</summary>
    public static int Count(List<PageBox> pages, LayoutProfile profile) => pages.Count + (profile.OpenDocument ? pages.Count(p => p.Passes) : 0);

    /// <summary>The space after the paragraph that ends on this page, which vertical alignment counts.</summary>
    public double TrailingSpace { get; set; }

    /// <summary>Lines between columns (w:cols/@sep): x, top and bottom in points.</summary>
    public List<(double X, double Top, double Bottom)> ColumnLines { get; } = [];

    /// <summary>Table cell shading, table borders and dotted, dashed or diagonal lines, drawn in this order below the text.</summary>
    public List<FillRect> Shading { get; } = [];
    public List<FillRect> Borders { get; } = [];
    public List<Stroke> Strokes { get; } = [];

    /// <summary>Floating drawings anchored on the page (catalog: drawing.anchor).</summary>
    public List<PlacedDrawing> Drawings { get; } = [];

    /// <summary>The areas floating tables keep free of text on the page (catalog: table.floating).</summary>
    public List<Paginator.Exclusion> FloatingTables { get; } = [];

    /// <summary>The page's border (catalog: section.pageBorders), or null.</summary>
    public PageBorderBox? Border { get; set; }

    /// <summary>Line numbers (catalog: section.lineNumbers): the number, its style, where it ends and its baseline.</summary>
    public List<(string Text, RunStyle Style, double Right, double Baseline)> LineNumbers { get; } = [];

    /// <summary>Bookmarks that start on the page: their names and where their paragraph begins (catalog: field.bookmarks).</summary>
    public List<(string Name, double X, double Y)> Bookmarks { get; } = [];

    /// <summary>
    /// Alternative texts of tables on the page (w:tblCaption, w:tblDescription, catalog: table.accessibility) with the
    /// part of the table the page holds.
    /// </summary>
    public List<(string Text, double X, double Y, double Width, double Height)> Alternatives { get; } = [];

    /// <summary>The rows of tables in the body the page holds, where they stand, for an editor (see PlacedRow).</summary>
    public List<PlacedRow> TableRows { get; } = [];

    public double Width => Section.PageWidth;
    public double Height => Section.PageHeight;

    /// <summary>
    /// A page of vertical text is laid out turned a quarter (its <see cref="Section"/> turned): this is the page as
    /// printed, with what stands upright on it (header, footer and page border); null on other pages.
    /// </summary>
    public PageBox? Upright { get; set; }

    /// <summary>The size of the page as printed.</summary>
    public double PaperWidth => (Section.Upright ?? Section).PageWidth;
    public double PaperHeight => (Section.Upright ?? Section).PageHeight;

    /// <summary>
    /// The page as it stands with lists of its own, their items shared (placed lines, fills and drawings are not
    /// replaced in place while the flow goes on), for a checkpoint (Paginator.Checkpoint).
    /// </summary>
    /// <summary>
    /// The counts of pages a finished page (see Paginator.PaginateRun) was finished with: all pages and those of its
    /// section, which its headers and footers count; null for a page as laid out.
    /// </summary>
    internal (int Pages, int SectionPages)? Counted { get; set; }

    /// <summary>
    /// Where the items the header and the footer of a finished page (see Paginator.PaginateRun) added begin among its
    /// lines, fills, strokes and drawings, and where they end; null for a page as laid out. A page finished anew for a
    /// story read anew takes the other story's items from them (see Paginator.refinished).
    /// </summary>
    internal (StoryItems Header, StoryItems Footer, StoryItems End)? Stories { get; set; }

    /// <summary>How many lines, fills, strokes and drawings a page holds at a point (see Stories).</summary>
    internal readonly record struct StoryItems(int Lines, int Shading, int Borders, int Strokes, int Drawings)
    {
        public static StoryItems Of(PageBox page) => new(page.Lines.Count, page.Shading.Count, page.Borders.Count, page.Strokes.Count, page.Drawings.Count);

        /// <summary>The items of another page between two points of it (this one and <paramref name="end"/>) added to a page.</summary>
        public void Copy(PageBox from, StoryItems end, PageBox to)
        {
            to.Lines.AddRange(from.Lines.GetRange(Lines, end.Lines - Lines));
            to.Shading.AddRange(from.Shading.GetRange(Shading, end.Shading - Shading));
            to.Borders.AddRange(from.Borders.GetRange(Borders, end.Borders - Borders));
            to.Strokes.AddRange(from.Strokes.GetRange(Strokes, end.Strokes - Strokes));
            to.Drawings.AddRange(from.Drawings.GetRange(Drawings, end.Drawings - Drawings));
        }
    }

    /// <summary>
    /// The page without what stands on it (its lines, fills, drawings, notes), as the fields keep a layout they read
    /// (see FieldEvaluator.Update): its number, section, chapter, headers and paragraphs.
    /// </summary>
    internal PageBox Facts()
    {
        var facts = new PageBox
        {
            Number = Number, Section = Section, DisplayNumber = DisplayNumber, SectionIndex = SectionIndex, FirstOfSection = FirstOfSection,
            Header = Header, Footer = Footer, Blank = Blank, Passes = Passes, Chapter = Chapter, BodyTop = BodyTop, BodyBottom = BodyBottom, GridBottom = GridBottom,
        };
        facts.Paragraphs.AddRange(Paragraphs);
        facts.Beside.AddRange(Beside);
        return facts;
    }

    internal PageBox Copy()
    {
        var copy = new PageBox
        {
            Number = Number, Section = Section, DisplayNumber = DisplayNumber, SectionIndex = SectionIndex, FirstOfSection = FirstOfSection,
            Header = Header, Footer = Footer, TextLeft = TextLeft, TextWidth = TextWidth, Blank = Blank, Passes = Passes,
            Chapter = Chapter, NoteBand = NoteBand, BodyTop = BodyTop, BodyBottom = BodyBottom, GridBottom = GridBottom, TrailingSpace = TrailingSpace,
            Border = Border, Upright = Upright?.Copy(), HeaderBottom = HeaderBottom, FooterTop = FooterTop,
        };
        copy.Footnotes.AddRange(Footnotes);
        copy.Paragraphs.AddRange(Paragraphs);
        copy.Beside.AddRange(Beside);
        copy.Passed.AddRange(Passed);
        copy.Lines.AddRange(Lines);
        copy.ColumnLines.AddRange(ColumnLines);
        copy.Shading.AddRange(Shading);
        copy.Borders.AddRange(Borders);
        copy.Strokes.AddRange(Strokes);
        copy.Drawings.AddRange(Drawings);
        copy.FloatingTables.AddRange(FloatingTables);
        copy.LineNumbers.AddRange(LineNumbers);
        copy.Bookmarks.AddRange(Bookmarks);
        copy.Alternatives.AddRange(Alternatives);
        copy.TableRows.AddRange(TableRows);
        return copy;
    }
}

/// <summary>
/// Breaks the body into pages (catalog: engine.pagination, section.page, section.columns, paragraph.pagination):
/// sections start on a new page, an even or odd page or continue on the same page; lines fill the columns of the
/// text area; paragraphs keep their spacing (the larger of the space after the one and before the next, measured
/// with docx/generated/text-basic, as ISO/IEC 29500 17.3.1.33 says), keep with the next paragraph, keep their lines
/// together and avoid widows and orphans. At the top of a page the space before depends on how the page began
/// (measured with docx/local/sp-pagetop): all of it on the first page, after a section break what the larger space
/// has more than the space after the section's last paragraph, none after a page or column break, a page break
/// before or a natural break.
/// </summary>
/// <param name="reader">Reads the header and footer parts; without it pages have none.</param>
public sealed class Paginator(DocumentContext context, ParagraphLayout layout, ModelReader? reader = null)
{
    readonly List<PageBox> pages = [];
    readonly TableLayout tables = new(context, layout);

    // The current position: page, column, the top of the next line and whether the column is still empty.
    PageBox? page;
    SectionProperties section = new();
    int sectionIndex;
    int column;
    double y;
    bool columnEmpty = true;

    /// <summary>Where the current section's columns begin on this page (below an earlier section of the page).</summary>
    double columnTop;

    /// <summary>How far the columns before the current one reach down on this page.</summary>
    double columnsBottom;


    /// <summary>The lines of the current section on this page with the space before each, for balancing its columns.</summary>
    readonly List<FlowLine> flow = [];

    /// <summary>
    /// Where a column break stands in the current section on this page, whose columns then stay as they are (LayoutProfile.BreaksKeepColumns):
    /// the bottom of the lowest line that holds nothing but such a break, at least the columns' top; null without one.
    /// </summary>
    double? columnBroken;

    /// <summary>
    /// A line of the current section on this page: its place in the page's lines, the space before it where it does
    /// not begin a column (and where it does, for the first), its paragraph and its place in it.
    /// </summary>
    sealed record FlowLine(int Index, double Gap, double FirstGap, int Paragraph, int Line, int Lines, bool Widows, bool KeepNext, bool KeepLines)
    {
        /// <summary>The space after the line's paragraph when the line is its last.</summary>
        public double After { get; set; }

        /// <summary>The space before a paragraph's first line at the top of a column that begins below other text (see SpaceAbove).</summary>
        public double Excess { get; init; }

        /// <summary>The line's paragraph, as laid out.</summary>
        public ParagraphBlock? Block { get; init; }

        /// <summary>On the last line a paragraph has in a column: what the borders and the shading of that part took and drew.</summary>
        public BoxPart? Boxed { get; set; }
    }

    /// <summary>
    /// A part of a paragraph's box (borders and shading) in one column: how far its top lies above the part's first line, the room its top
    /// (or between) line takes above that line and its bottom line below the last, how far it reaches below them, where the between line
    /// lies above the first line, and the rectangles it drew on the page.
    /// </summary>
    readonly record struct BoxPart(double Above, double Room, double Below, double Reach, double? Between, bool Bare, bool Top, bool Bottom,
        int Shading, int Shadings, int Borders, int Bordered);

    /// <summary>Whether the section before ended with balanced columns, whose height holds their last space after.</summary>
    bool balanced;

    /// <summary>
    /// The space after the paragraph that holds the section break above: the empty one that holds it alone, else the
    /// last paragraph of text (see SpaceAbove).
    /// </summary>
    double sectionBreakAfter;

    /// <summary>Whether lines or rows of the current section stand on a page already (a continuous section's first
    /// page is the one it begins on).</summary>
    bool sectionShown = true;

    /// <summary>Whether the current page was begun by a page break and holds nothing yet: a section on a new page that
    /// would begin after it begins on it instead (StartSection).</summary>
    bool breakPage;

    /// <summary>The paragraphs a page passed that the next section took over, for its first page (PageBox.Passed).</summary>
    readonly List<ParagraphBlock> passedOver = [];

    int paragraphNumber;
    /// <summary>How the current column began, which decides the space before its first paragraph.</summary>
    enum Top { Document, Section, Break, Continuous, Leading }

    Top top = Top.Document;
    double pendingAfter;      // space after the previous paragraph
    Block? documentEnd;       // the body's last block, where no endnotes follow it
    double pendingOwnAfter;   // the same before contextual spacing dropped it
    double pendingExtra;      // the extra of the previous paragraph's last line below its text (see Led)
    ParagraphBlock? previous;

    /// <summary>
    /// The paragraph contextual spacing compares the next one with: the previous paragraph, or after a table the last
    /// paragraph of its last cell (measured with docx/local/c2-html: a contextually spaced paragraph after a table
    /// whose last paragraph has its style loses its space before).
    /// </summary>
    ParagraphBlock? stylePrevious;

    /// <summary>The blocks that stand in the text: not the large letters the paragraph after them lays out (see ParagraphBlock.Capital).</summary>
    internal static List<Block> Standing(List<Block> blocks) => blocks.Exists(b => b is ParagraphBlock { Taken: true }) ? blocks.FindAll(b => b is not ParagraphBlock { Taken: true }) : blocks;

    /// <param name="footnotes">The document's footnotes by id, with "separator" and "continuationSeparator".</param>
    /// <param name="endnotes">The document's endnotes in the order of their references, with the sections that refer to them.</param>
    /// <remarks>
    /// Floating objects with text wrapping (catalog: engine.floats) stand on the page of their anchor and push aside
    /// every line of that page, also of paragraphs above the anchor (measured with docx/generated/wrapping): the
    /// document is paginated again with the objects of each page known from the run before, until the pages keep
    /// their objects (at most four runs).
    /// </remarks>
    /// <param name="pages">
    /// Where the layout grows: how many pages a run lays out before it pauses, the rest left to Continue (see Paused); the
    /// pages it returns are those laid out so far, then those a run before laid out (a run of a layout before, or of
    /// this one that paginates anew for floating objects, fields or notes) or none.
    /// </param>
    public List<PageBox> Paginate(List<Block> blocks, SectionProperties lastSection, Dictionary<string, List<Block>>? footnotes = null,
        List<(int Section, List<Block> Blocks)>? endnotes = null, List<Block>? endnoteSeparator = null, int pages = int.MaxValue)
    {
        steps?.Dispose();
        (steps, growth, countsLeft) = (null, pages, false);
        resectioned = false;
        var paginating = Paginating(Standing(blocks), lastSection, footnotes, endnotes, endnoteSeparator).GetEnumerator();
        if (paginating.MoveNext())
        {
            steps = paginating;
            return paginating.Current;
        }
        paginating.Dispose();
        return finishedPages!;
    }

    /// <summary>
    /// Paginate's work, given step by step where the layout grows (see growth): each run pauses at the first checkpoint
    /// so many pages after the one it began or went on on, and goes on from that checkpoint in the next step as Resume
    /// goes on, the pages before it shared; a step gives the pages as they then stand.
    /// </summary>
    IEnumerable<List<PageBox>> Paginating(List<Block> blocks, SectionProperties lastSection, Dictionary<string, List<Block>>? footnotes,
        List<(int Section, List<Block> Blocks)>? endnotes, List<Block>? endnoteSeparator)
    {
        input = (blocks, lastSection, footnotes, endnotes, endnoteSeparator);
        sectionEnds = Ends(blocks);
        firstLaid = null;
        // The pages the last run returned, and those it took as the step before returned them (see PaginateRun); and where
        // a run of a growing layout pauses, the pages after it as the run before laid them out and returned them, of this
        // layout or of the layout before.
        List<PageBox> result = [];
        bool[]? resultTaken = null;
        (List<PageBox> Laid, List<PageBox> Finished)? after = growth != int.MaxValue && laid != null && finishedPages is { } finishedBefore
            && finishedBefore.Count == laid.Count ? (laid, finishedBefore) : null;
        firstRun = true;
        IEnumerable<List<PageBox>> Run()
        {
            settledRun = false;
            // What the runs before settled for the next one.
            var settled = new Settled();
            // The pages each object stood on run by run (see Settled.ForcedBreaks).
            var history = new Dictionary<XElement, List<int>>(ReferenceEqualityComparer.Instance);
            // Where each drawing of the body that text goes around stood, run by run (see Settled.Pins), and in the
            // last run that placed it.
            var placements = new Dictionary<XElement, List<(int Page, double X, double Y)>>(ReferenceEqualityComparer.Instance);
            var lastStood = new Dictionary<XElement, (int Run, int Page, double X, double Y)>(ReferenceEqualityComparer.Instance);
            // Further runs for drawings that reach above their paragraphs, where a page has several (see reaching).
            var more = 0;
            for (var run = 0; run < 5 + more; run++)
            {
                var paginator = new Paginator(context, layout, reader)
                {
                    settled = settled, EndnoteContinuation = EndnoteContinuation, settings = settings,
                    checkpoints = KeepCheckpoints || growth != int.MaxValue ? [] : null, knownEnds = sectionEnds,
                    pauseAt = growth == int.MaxValue ? null : 1 + growth, stopPages = after?.Laid, stopFinished = after?.Finished,
                };
                var returned = paginator.PaginateOnce(blocks, lastSection, footnotes, endnotes, endnoteSeparator);
                var points = paginator.checkpoints;
                var lookedAt = 0;
                // A run of a growing layout goes on from where it paused, as Resume goes on, in the next step.
                while (paginator.pausedHere)
                {
                    var at = paginator.stoppedAt!;
                    (laid, checkpoints, finishedPages, settings, paused) = (paginator.pages, points, returned, paginator.Ended, at);
                    NumberLines(returned, paginator.taken);
                    // Relayout takes a layout up where it paused where nothing of its pages needs another run (see Relayout); those
                    // before where the step before paused were looked at then.
                    firstRun = firstRun && run == 0 && paginator.reaching.Count == 0 && returned.GetRange(lookedAt, returned.Count - lookedAt) is var unseen
                        && Found(unseen).Count == 0 && Bands(unseen).Count == 0;
                    lookedAt = at.Page - 1;
                    yield return returned;
                    var next = new Paginator(context, layout, reader)
                    {
                        EndnoteContinuation = EndnoteContinuation, checkpoints = [], knownEnds = sectionEnds, settledCopy = at.State.settled,
                        pauseAt = growth == int.MaxValue ? null : at.Page + growth, stopPages = paginator.pages, stopFinished = returned, stopCounts = paginator.sectionCounts,
                        countsTo = growth == int.MaxValue ? int.MaxValue : 0,
                    };
                    next.Take(at.State, CollectionsMarshal.AsSpan(paginator.pages)[..(at.Page - 1)]);
                    if (at.Fields != null)
                        layout.Evaluator?.Restore(at.Fields);
                    returned = next.PaginateOnce(blocks, lastSection, footnotes, endnotes, endnoteSeparator, at);
                    // (The run's list alone holds them: in place, as a step is not to copy all of them.)
                    if (points!.LastIndexOf(at) is var stood and >= 0)
                        points.RemoveRange(stood, points.Count - stood);
                    points.AddRange(next.checkpoints!);
                    paginator = next;
                }
                // The pages shown with the counts they had on the way take the final ones a step at a time too (real10k: 250 ms
                // at once for all its 10 000 pages), which a change may come between, as where the layout paused (see Relayout).
                if (paginator.countsTo == 0)
                {
                    NumberLines(returned, paginator.taken);
                    firstRun = firstRun && run == 0 && paginator.reaching.Count == 0 && returned.GetRange(lookedAt, returned.Count - lookedAt) is var unseen
                        && Found(unseen).Count == 0 && Bands(unseen).Count == 0;
                    (laid, checkpoints, finishedPages, settings, paused, countsLeft) = (paginator.pages, points, returned, paginator.Ended, null, true);
                    for (var upTo = 0; upTo < returned.Count;)
                    {
                        yield return returned;
                        (paginator.countsFrom, upTo) = (upTo, growth > returned.Count / CountsAtOnce ? returned.Count : Math.Min(returned.Count, upTo + CountsAtOnce * growth));
                        (paginator.countsTo, paginator.stopPages, paginator.stopFinished, paginator.taken, paginator.refinished) = (upTo, paginator.pages, returned, null, null);
                        finishedPages = returned = paginator.FinishPages();
                        NumberLines(returned, paginator.taken);
                    }
                    countsLeft = false;
                    // (All numbered by now.)
                    paginator.taken = new bool[returned.Count];
                    paginator.taken.AsSpan().Fill(true);
                }
                (result, resultTaken) = (returned, paginator.taken);
                paused = null;
                settings = paginator.Ended;
                checkpoints = KeepCheckpoints ? points : null;
                laid = paginator.pages;
                after = (paginator.pages, returned);
                // Text frames on the page too push aside the lines above them (measured with docx/external/libreoffice/
                // extras-ooxmlexport/special_styles: the paragraphs before an envelope address framed at the page's
                // bottom stand beside it); those standing with the text move the lines they reach themselves (Lower).
                var found = Found(result);
                // Footnotes of later columns of a page take room from its earlier columns too: the page is laid out
                // again with the room they took.
                var foundBands = Bands(result);
                // A drawing above its paragraph that this run found over lines before it stays where it stood before
                // they went below it, the lines going below it in the next run: where the run before put it on the same
                // page, else where it stands now, until its paragraph stands on another page; the first run knows no
                // objects of the pages yet (see reaching).
                // Before Word 2013 its paragraph's other drawings stay with it (np-a14, see below).
                var reaching = new List<(XElement Source, (int Page, double X, double Y) Stands, List<(XElement Source, double X, double Y)> With)>();
                foreach (var (source, now) in run > 0 ? paginator.reaching : [])
                {
                    if (settled.Pins.TryGetValue(source, out var pinned) && pinned.Page == now.Page)
                        continue;
                    if (!(lastStood.TryGetValue(source, out var before) && before.Run == run - 1 && before.Page == now.Page))
                        before = (run, now.Page, now.X, now.Y);
                    List<(XElement, double, double)> with = before.Run == run || context.Profile.DrawingsFollowMovedParagraph || context.Profile.OpenDocument ? []
                        : [.. AnchorParagraph(blocks, source)?.Content.OfType<AnchorInline>().Select(a => a.Anchor).Where(a => !ReferenceEquals(a, source) && !settled.Pins.ContainsKey(a)
                            && lastStood.TryGetValue(a, out var other) && other.Run == run - 1 && other.Page == before.Page).Select(a => (a, lastStood[a].X, lastStood[a].Y)) ?? []];
                    reaching.Add((source, (before.Page, before.X, before.Y), with));
                }
                foreach (var placedPage in result)
                {
                    foreach (var drawing in placedPage.Drawings.Where(d => d.Part == context.MainPart && ExclusionOf(d) != null))
                        lastStood[drawing.Drawing] = (run, placedPage.Number, drawing.X, drawing.Y);
                }
                if (Settles(found, foundBands, settled) && reaching.Count == 0)
                {
                    settledRun = true;
                    break;
                }
                // One at a time where a page has several: it takes the lines before it and all after them further down, where the
                // next one is looked at in a run that does not know it yet (measured with 24 VML rectangles with lines of 0.25 to
                // 6 pt at their paragraphs' tops, wrapped top and bottom, several on a page, in modes 12 and 15: each has the
                // line before it below it). Long texts settle them all at once.
                var (pinnedOn, putOff, limit) = (new HashSet<int>(), false, Math.Min(12, 600 / Math.Max(1, result.Count)));
                foreach (var (source, stands, with) in reaching.OrderBy(r => r.Stands.Page))
                {
                    if (!putOff && pinnedOn.Add(stands.Page) || more >= limit)
                    {
                        foreach (var (held, x, y) in with.Prepend((source, stands.X, stands.Y)))
                        {
                            settled.Pins[held] = (stands.Page, x, y);
                            // The next run's lines go around it there.
                            if (found.TryGetValue(stands.Page, out var known) && known.FindIndex(e => ReferenceEquals(e.Source, held)) is var at and >= 0
                                && result.First(p => p.Number == stands.Page).Drawings.FirstOrDefault(d => ReferenceEquals(d.Drawing, held)) is { } drawn
                                && ExclusionOf(drawn with { X = x, Y = y }) is { } there)
                                known[at] = there;
                        }
                        continue;
                    }
                    putOff = true;
                    lastStood.Remove(source);
                    placements.Remove(source);
                    history.Remove(source);
                    if (found.TryGetValue(stands.Page, out var floats) && floats.RemoveAll(e => ReferenceEquals(e.Source, source)) > 0 && floats.Count == 0)
                        found.Remove(stands.Page);
                }
                if (putOff)
                    more++;
                // A drawing that goes back and forth on its page, pushing the lines above its paragraph down and so its
                // paragraph and itself, stays where it stood first, from where its paragraph stood without it: Word moves
                // the lines below it, not the drawing (measured with docx/local/np-c14, np-c15: a rectangle 42.55 pt
                // above its paragraph over the line before stays where that paragraph first stood, the line below it, the
                // paragraph after the line; LibreOffice's extras-layout/fdo43573-2-min). Before Word 2013 the paragraph's
                // other drawings that went back and forth with it stay too, from Word 2013 on they stand from the
                // paragraph where it ends up (np-a14: a rectangle 42.55 pt below the paragraph at 128.0, np-a15 at 209.03).
                foreach (var placedPage in result)
                {
                    foreach (var drawing in placedPage.Drawings.Where(d => d.Part == context.MainPart && ExclusionOf(d) != null))
                    {
                        if (!placements.TryGetValue(drawing.Drawing, out var stood))
                            placements[drawing.Drawing] = stood = [];
                        stood.Add((placedPage.Number, drawing.X, drawing.Y));
                    }
                }
                foreach (var (source, stood) in placements)
                {
                    if (stood.Count < 3 || settled.Pins.ContainsKey(source))
                        continue;
                    var (a, b, c) = (stood[^3], stood[^2], stood[^1]);
                    if (a.Page == b.Page && b.Page == c.Page && Math.Abs(a.Y - c.Y) < 0.01 && Math.Abs(b.Y - c.Y) > 0.01
                        && (!context.Profile.DrawingsFollowMovedParagraph || Above(source)))
                        settled.Pins[source] = stood.First(s => s.Page == c.Page);
                }
                // An object that goes back and forth between two pages pushes its own paragraph off the first of them
                // when it wraps text there: Word puts the paragraph on the second and leaves the first without the object
                // (docx/external/openxml-sdk/Document: a cover page's text box placed from the page, anchored after a
                // chart, on the page after the chart; Complex01, Strict01 page 4).
                // The first run places the objects knowing none of those before them, so the history begins with the
                // second (LibreOffice's extras-layout/fdo43573-2-min: a picture below its paragraph at the bottom of page
                // 12's left column stands higher on page 12 in the first run, on page 13 in the second and where Word
                // has it in the third; the paragraph stays in the column).
                foreach (var (page, exclusions) in run > 0 ? found : [])
                {
                    foreach (var source in exclusions.Select(e => e.Source).OfType<XElement>())
                    {
                        if (!history.TryGetValue(source, out var pages))
                            history[source] = pages = [];
                        pages.Add(page);
                    }
                }
                // Every object of the paragraph leaves the first page, not only the first one found going back and forth
                // (Document: two text boxes of the cover, one over the chart, one over a table above it).
                foreach (var (source, pages) in history)
                {
                    if (pages.Count < 3 || pages[^1] != pages[^3] || Math.Abs(pages[^1] - pages[^2]) != 1
                        || AnchorParagraph(blocks, source) is not { } anchorParagraph)
                        continue;
                    settled.ForcedBreaks.Add(anchorParagraph.Id);
                    var earlier = Math.Min(pages[^1], pages[^2]);
                    if (found.TryGetValue(earlier, out var stale) && stale.RemoveAll(e => ReferenceEquals(e.Source, source)) > 0 && stale.Count == 0)
                        found.Remove(earlier);
                }
                settled.Floats = found;
                settled.NoteBands = foundBands;
                settled.Banded = true;
            }
        }
        // Fields Word computes when it prints: those that depend on the pages take them from a layout before.
        layout.Evaluator ??= new FieldEvaluator(context, blocks) { CountsPages = footnotes?.Values.Any(note => note.Any(b => Counts(b, pages: true))) == true };
        foreach (var step in Run())
            yield return step;
        firstLaid = firstRun && checkpoints is { Count: > 0 } ? (laid!, checkpoints, result, settings, resultTaken) : null;
        firstRun = false;
        for (var pass = 0; pass < 2 && layout.Evaluator.Update(result); pass++)
        {
            foreach (var step in Run())
                yield return step;
        }
        firstLaid = null;
        layout.Evaluator.Update(result);
        // Footnotes numbered anew on every page (w:numRestart eachPage) take their numbers from the pages they land on;
        // the pages are laid out again with them until they stay (measured with docx/local/fnpages-b).
        for (var pass = 0; pass < 3 && footnotes is { Count: > 0 }; pass++)
        {
            var marks = PageNoteMarks(result);
            if (NotesKept(marks))
                break;
            layout.NoteMarks = marks;
            foreach (var step in Run())
                yield return step;
        }
        NumberLines(result, resultTaken);
        finishedPages = result;

        // The body paragraph an object is anchored in, or null.
        static ParagraphBlock? AnchorParagraph(List<Block> blocks, XElement source) =>
            blocks.OfType<ParagraphBlock>().FirstOrDefault(p => p.Content.OfType<AnchorInline>().Any(a => ReferenceEquals(a.Anchor, source)));
    }

    /// <summary>Whether the last run of Paginate settled: its floating objects and the room its notes took were those it was laid out with.</summary>
    bool settledRun;

    /// <summary>
    /// The floating objects of each page of a run that the next run's lines go around (see Settled.Floats), of the pages
    /// that have some.
    /// </summary>
    Dictionary<int, List<Exclusion>> Found(List<PageBox> run)
    {
        var found = new Dictionary<int, List<Exclusion>>();
        foreach (var p in run)
        {
            if (p.Drawings.Count == 0 && p.FloatingTables.Count == 0)
                continue;
            List<Exclusion> floats = [.. p.Drawings.Select(ExclusionOf).OfType<Exclusion>().Concat(p.FloatingTables.Where(e => e.Frame && !e.WithText || e.Banded != null))];
            if (floats.Count > 0)
                found[p.Number] = floats;
        }
        return found;
    }

    /// <summary>The room the footnotes of each page of a run with columns took (see Settled.NoteBands).</summary>
    static Dictionary<int, double> Bands(List<PageBox> run) => run.Where(p => p.NoteBand > 0).ToDictionary(p => p.Number, p => p.NoteBand);

    /// <summary>Whether a run's floating objects and the room its notes took are those it was laid out with.</summary>
    static bool Settles(Dictionary<int, List<Exclusion>> found, Dictionary<int, double> bands, Settled settled) =>
        (found.Values.All(e => e.Count == 0) || SameFloats(settled.Floats, found))
        && bands.Count == settled.NoteBands.Count && bands.All(b => settled.NoteBands.TryGetValue(b.Key, out var old) && Math.Abs(old - b.Value) < 0.01);

    static bool SameFloats(Dictionary<int, List<Exclusion>> a, Dictionary<int, List<Exclusion>> b) =>
        a.Count == b.Count && a.All(kv => b.TryGetValue(kv.Key, out var other) && other.Count == kv.Value.Count
            && other.Zip(kv.Value).All(p => Math.Abs(p.First.Top - p.Second.Top) < 0.01 && Math.Abs(p.First.Left - p.Second.Left) < 0.01));

    /// <summary>The numbers of footnotes counted anew on every page (w:numRestart eachPage), from the pages of a run.</summary>
    Dictionary<(bool Endnote, string Id), string> PageNoteMarks(List<PageBox> run)
    {
        var marks = new Dictionary<(bool Endnote, string Id), string>();
        foreach (var page in run)
        {
            var (own, settings) = (page.Section.Element.Child("footnotePr"), context.Settings.Child("footnotePr"));
            if ((own.Child("numRestart").Val() ?? settings.Child("numRestart").Val()) != "eachPage")
                continue;
            var format = own.Child("numFmt").NumberFormat() ?? settings.Child("numFmt").NumberFormat() ?? "decimal";
            var k = 0;
            foreach (var id in page.Footnotes)
                marks[(false, id)] = NumberText.Format(++k, format);
        }
        return marks;
    }

    /// <summary>Whether the footnotes keep the numbers the run was laid out with (see PageNoteMarks).</summary>
    bool NotesKept(Dictionary<(bool Endnote, string Id), string> marks) =>
        marks.Count == 0 || layout.NoteMarks is { } before && before.Count == marks.Count && before.All(m => marks.GetValueOrDefault(m.Key) == m.Value);

    /// <summary>
    /// Line numbers (w:lnNumType, catalog: section.lineNumbers) as Word prints them (measured with
    /// docx/local/line-numbers): every body line of a numbered section counts, empty ones too, except the lines of
    /// paragraphs with w:suppressLineNumbers, tables, notes, headers and footers; the first line has w:start + 1, the
    /// count starting again on every page (newPage, the default), in every section (newSection) or never
    /// (continuous); every w:countBy-th number shows, right-aligned w:distance (0.25 in by default) left of its
    /// column, on the line's baseline, in the Line Number style (not the paragraph's formatting).
    /// </summary>
    void NumberLines(List<PageBox> pages, bool[]? taken = null)
    {
        var count = 0;
        var section = -1;
        RunStyle? style = null;
        var (properties, numbering) = ((SectionProperties?)null, (XElement?)null);
        for (var k = 0; k < pages.Count; k++)
        {
            var page = pages[k];
            if (!ReferenceEquals(page.Section, properties))
                (properties, numbering) = (page.Section, page.Section.Element.Child("lnNumType"));
            if (numbering == null || (numbering.Number("countBy") ?? 0) < 1)
            {
                section = -1;
                continue;
            }
            if (style == null)
            {
                var styleId = context.Styles.Find("LineNumber") is { Type: "character" } ? "LineNumber" : null;
                style = layout.Styles.Style(context.Styles.Run(context.Styles.DefaultParagraphStyle, styleId, null), WordSlot.Ascii);
            }
            var start = (int)(numbering.Number("start") ?? 0);
            var every = (int)(numbering.Number("countBy") ?? 1);
            var distance = numbering.Twips("distance") ?? 18;
            var restart = numbering.Attr("restart") ?? "newPage";
            // What OpenDocument says beyond Word: the side the numbers stand at, how they are written, what stands at lines between them and whether empty
            // lines count (measured with LibreOffice, for which odd pages are right ones also where the margins are not mirrored).
            var place = (string?)numbering.Attribute(Wml.Own + "place");
            var format = (string?)numbering.Attribute(Wml.Own + "format");
            var (between, betweenEvery) = ((string?)numbering.Attribute(Wml.Own + "between"), (int?)numbering.Attribute(Wml.Own + "betweenBy") ?? 0);
            var withEmpty = (string?)numbering.Attribute(Wml.Own + "empty") != "0";
            var atRight = place == "right" || place is "inner" or "inside" or "outer" or "outside" && page.DisplayNumber % 2 == 0 == place.StartsWith("in", StringComparison.Ordinal);
            if (section < 0 || restart == "newPage" || restart == "newSection" && page.SectionIndex != section)
                count = start;
            section = page.SectionIndex;
            foreach (var placed in page.Lines)
            {
                if (placed.Numbered is not { } counted || !withEmpty && placed.Line.Pieces.Count == 0)
                    continue;
                count = counted.From ?? count + 1;
                if (taken?[k] == true)
                    continue;
                var shown = count % every == 0 ? NumberText.Format(count, format) : betweenEvery > 0 && count % betweenEvery == 0 ? between : null;
                if (shown != null)
                    page.LineNumbers.Add((shown, style!, atRight ? counted.Right + distance + style!.Font.Data.Width(shown, false) * style.Size : placed.Left - distance, placed.Top + placed.Line.Baseline));
            }
        }
    }

    /// <summary>
    /// A floating table (w:tblpPr, catalog: table.floating), measured with docx/local/float-tables: it takes no room in
    /// the text; its outer left edge stands w:tblpX from its column (horzAnchor text), the margin or the page, or it
    /// aligns left, right, centered, inside or outside (w:tblpXSpec); its top stands w:tblpY below the top of the
    /// paragraph after it (vertAnchor text), the top margin or the page, or aligns (w:tblpYSpec); text wraps around it
    /// on both sides, kept w:leftFromText, w:rightFromText, w:topFromText and w:bottomFromText away.
    /// </summary>
    /// <summary>The parts of floating tables that wait for the next page, the text going on beside them (see PlaceFloatingTable).</summary>
    readonly Queue<Action> floatingRests = new();

    void PlaceFloatingTable(List<Block> blocks, int index, XElement position, TableBox box, double left, double width)
    {
        double Twips(string name) => position.Twips(name) ?? 0;
        var height = box.Rows.Sum(r => r.Height) + (box.Rows.Count > 0 ? box.Rows[^1].BottomBorderWidth : 0);
        var tableWidth = box.Width;
        var (frameLeft, frameWidth) = position.Attr("horzAnchor") switch
        {
            "page" => (0.0, page!.Width),
            "margin" => (page!.TextLeft, page.TextWidth),
            _ => (left, width),
        };
        // The top of the paragraph after the table, above its space before (measured with docx/local/floatanchor-*: a
        // table at tblpY 0 stands right below the space after the paragraph before it, whatever the next one has
        // before; docx/external/libreoffice/core-text/floattable-heading-split-hyphen).
        var textTop = y + (columnEmpty ? 0 : pendingAfter);
        var anchor = VerticalAnchor(position, "vertAnchor");
        var (frameTop, frameHeight) = anchor switch
        {
            "page" => (0.0, page!.Height),
            "margin" => (page!.BodyTop, page.BodyBottom - page.BodyTop),
            _ => (textTop, 0.0),
        };
        var odd = page!.DisplayNumber % 2 == 1;
        // A table in a frame (TableReader) after paragraphs framed alike goes on below them (see PlaceFrame).
        var tableFrame = ((TableBlock)blocks[index]).Table is { Format.Framed: true } framedTable
            && framedTable.Rows.FirstOrDefault()?.Cells.FirstOrDefault()?.Blocks.FirstOrDefault() is ParagraphBlock { Format.Frame: { } cellFrame }
            ? cellFrame : null;
        // Older modes put the first cell's text at the left edge and the last cell's at the right one, the table out
        // by the inset (measured with docx/local/ftx-14-*, -15-*: left 6.0 pt left of the margin, right 6.0 pt past it
        // with cell margins of 115 twips, 5.64 with 108, centered alike; poi/Bug54771b).
        var (inset, rightInset) = context.Profile.FloatingTablesByText ? box.TextInsets : (0, 0);
        var x = position.Attr("tblpXSpec") switch
        {
            "left" => frameLeft - inset,
            "right" => frameLeft + frameWidth - tableWidth + rightInset,
            "center" => frameLeft + (frameWidth - tableWidth) / 2,
            "inside" => odd ? frameLeft - inset : frameLeft + frameWidth - tableWidth + rightInset,
            "outside" => odd ? frameLeft + frameWidth - tableWidth + rightInset : frameLeft - inset,
            // Older modes put the first cell's text at the position, as they do at an indent (measured with
            // docx/external/libreoffice/core-layout/floattable-compat14, -compat14-body, -compat14-nosplit in modes 14
            // and 12, extras-ooxmlexport/fdo68607: the text at the margin, the table 5.4 pt left of it), and the
            // table's own indent further right, which Word 2013 and later ignore (docx/local/fti-12-*, fti-14-*: tblInd
            // 108 and 720 move it 5.4 and 36 pt, from the margin, the page and the text alike, none or 0 not at all;
            // fti-15-*; docx/external/libreoffice/extras-ooxmlimport/tdf97038); a table in a frame keeps it from then on too
            // (docx/local/frsb-15: tblInd 360 puts the left line 18 pt right of the margin; frsb-12 the first cell's text;
            // extras-ooxmlexport/tdf164474).
            _ => frameLeft + Twips("tblpX") + (context.Profile.FloatingTablesByText ? (((TableBlock)blocks[index]).Table.Format.Indent ?? 0) - inset
                : ((TableBlock)blocks[index]).Table.Format is { Framed: true, Indent: { } framedIndent } ? framedIndent : 0),
        };
        // From the page, Word puts the table on its device's dot left of the position (PowerTools' DB-HeadersFooters-Src/
        // Letterhead: tblpX 1135 twips, 472.92 dots, at 472, its cells' text a dot left of where rounding put it;
        // LibreOffice's writerfilter-dmapper/floattable-header-overlap: 1362 twips, 567.5 dots, at 567).
        if (position.Attr("horzAnchor") == "page" && position.Attr("tblpXSpec") == null)
            x = WordDevice.Floored(x);
        // A table placed above the page's top stands at it (measured with docx/local/hft-*: tblpY -2000 from the
        // margin, the page or without an anchor, in the body and in a header, at the page's top edge).
        var top = Math.Max(0, position.Attr("tblpYSpec") switch
        {
            "top" or "inside" => frameTop,
            "bottom" or "outside" => frameTop + frameHeight - height,
            "center" => frameTop + (frameHeight - height) / 2,
            _ => frameTop + Twips("tblpY"),
        });
        // A table anchored to the page or the margin whose rows of its first page would reach past the page's bottom
        // moves up to end there with them: as many rows as fit between the paragraph after it and the bottom margin
        // (measured with docx/local/fpb-*: rows of 100 pt at tblpY 300 pt move up to 192 pt, six of them on the page,
        // at 500 pt three to 492 pt, one at 750 pt to 692 pt, rows of 283.5 pt at 640.85 pt two to 225 pt; at 100 and
        // at 450 pt they stay; anchored to the margin alike; in modes 12, 14 and 15, where the rows then break at the
        // bottom margin; docx/external/libreoffice/extras-ooxmlexport/tdf99140: text down to 368 pt leaves one row,
        // ending at the page's bottom, found by agent BG).
        if (anchor is "page" or "margin")
        {
            var (rows, part) = (0, 0.0);
            foreach (var row in box.Rows)
            {
                if (textTop + part + row.Height + row.BottomBorderWidth > Bottom + 0.01)
                    break;
                part += row.Height;
                rows++;
            }
            if (rows > 0)
            {
                var end = part + box.Rows[rows - 1].BottomBorderWidth;
                if (top + end > page!.Height + 0.01)
                    top = page.Height - end;
            }
        }
        if (tableFrame != null && Stacks(tableFrame, index))
            top = frameStack!.Value.Bottom;
        // A table that may not overlap others (w:tblOverlap never) moves with its distances off a floating table before
        // it on the page that it would overlap: right of it where it fits in its horizontal anchor's span, else below
        // it, its distance left then counting from its place (measured with docx/local/tc-5: beside a table at the
        // margin; td-*: below a right-aligned one, as far right as its own leftFromText; docx/external/libreoffice/
        // core-objectpositioning/floattable-tbl-overlap).
        if (((TableBlock)blocks[index]).Table.Format.NoOverlap)
        {
            var below = false;
            for (var tries = 0; tries < 8; tries++)
            {
                var (l, t, r, b) = (x - Twips("leftFromText"), top - Twips("topFromText"), x + tableWidth + Twips("rightFromText"), top + height + Twips("bottomFromText"));
                if (page.FloatingTables.FirstOrDefault(e => !e.Frame && !e.Story && e.Left < r - 0.01 && e.Right > l + 0.01 && e.Top < b - 0.01 && e.Bottom > t + 0.01)
                    is not { } other)
                    break;
                if (other.Right + (r - l) <= frameLeft + frameWidth + 0.01)
                    x = other.Right + Twips("leftFromText");
                else
                {
                    top = other.Bottom + Twips("topFromText");
                    if (!below)
                        x += Twips("leftFromText");
                    below = true;
                }
            }
        }
        // A table standing with the text over the lines before it, those of the section before too where it ends on the page,
        // before Word 2013 also over their paragraph's space after, stays where it stood for them, and they go beside it
        // where it leaves them room, else below it, the text going on after them (measured with docx/local/ftb-* and with
        // tables 10 to 75 pt above their anchor, 450 and 200 pt wide, in modes 14 and 15, with and without a section break
        // before; LibreOffice's core-text/floattable-negative-vert-offset: tblpY -269 puts the line before the table below
        // it, its paragraph after that; floattable-anchor-next-page: 1.2 pt of overlap suffice; core-layout/
        // floattable-in-section; writerfilter-dmapper/floattable-outer-nonsplit-inner: an empty paragraph whose 8 pt space
        // after reaches the next table goes below it, and below each table after); an overlap of less than a point counts for
        // nothing (writerfilter-dmapper/floattable-redline: tblpY -17 twips leaves the page's first, empty line where it is;
        // extras-layout/tdf167540: tblpY 1 twip, 43 twips from the text).
        // The lines before it reach into its distance above it too, their paragraph's space after counting before Word
        // 2013, less than a point of it counting for nothing: they go beside the table where it leaves them room, the
        // table staying where it stood for them, else below it (measured with docx/local/ftb-*: three lines before a table
        // 150 pt wide at tblpY 1 with topFromText 300, 567 and 1134 twips have their last one, two and three lines beside
        // it, with 43 twips the last one by its paragraph's 8 pt after before Word 2013; a table 450 pt wide takes them
        // below itself alike; LibreOffice's extras-ooxmlexport/table-floating-margins).
        // Every run gives one more table of a page its place, as those after it stand from the lines it moves; where the text
        // before the lines it moves has them elsewhere in the next run, it goes with them (see Exclusion.From).
        Block? banded = null;
        (Block Block, double Y)? begun = null;
        if (begins.Count > 0 && ReferenceEquals(begins[^1].Block, blocks[index]))
            begins.RemoveAt(begins.Count - 1);
        var overEarlier = !columnEmpty || column == 0 && y > page!.BodyTop + 0.01;
        if (anchor == "text")
        {
            var block = blocks[index];
            var ends = y + (context.Profile.SpaceAfterMeetsFloats ? pendingAfter : 0);
            if (settled.Floats.TryGetValue(page!.Number, out var prior) && prior.FirstOrDefault(e => e.Banded?.Id == block.Id) is { } kept
                && (kept.From is not { } stood || begins.Any(b => b.Block.Id == stood.Block.Id)))
            {
                if (kept.From is { } first)
                    begun = first with { Y = begins.First(b => b.Block.Id == first.Block.Id).Y };
                top = kept.Top + Twips("topFromText") + (begun?.Y - kept.From?.Y ?? 0);
                banded = block;
            }
            else if (overEarlier && ends - top + Twips("topFromText") > 1)
            {
                if (bandedAnew != page.Number)
                {
                    var reached = page.Lines.Where(l => !frameLines.Contains(l) && l.Left > left - width / 2 && l.Left < left + width && l.Top + l.Line.Height > top - Twips("topFromText") + 0.01)
                        .Select(l => l.Top).DefaultIfEmpty(y).Min();
                    begun = begins.Where(b => b.Column == column && b.Y <= reached + 0.01).Select(b => ((Block, double)?)(b.Block, b.Y)).LastOrDefault();
                    (banded, bandedAnew) = (block, page.Number);
                }
                if (Math.Max(x - Twips("leftFromText") - left, left + width - (x + tableWidth + Twips("rightFromText"))) < ParagraphLayout.MinimumSegment)
                    Lower(Math.Min(top - Twips("topFromText"), y - 0.02), top + height + Twips("bottomFromText"), left, width);
            }
        }
        // One placed from the page or the margin over the lines or a table of the text before it in the column takes
        // them around itself too, staying where it stood for them: the next run lays them out around it (measured with
        // docx/local/nfp-5: a table at tblpY 30 pt from the margin has a table of the text and a paragraph before it
        // beside it; in a cell alike, TableLayout.Content).
        else if (settled.Floats.TryGetValue(page!.Number, out var prior) && prior.FirstOrDefault(e => e.Banded?.Id == blocks[index].Id) is { } kept)
        {
            top = kept.Top + Twips("topFromText");
            banded = blocks[index];
        }
        else if (overEarlier)
        {
            var (l, t, r, b) = (x - Twips("leftFromText"), top - Twips("topFromText"), x + tableWidth + Twips("rightFromText"),
                Math.Min(top + height, Bottom) + Twips("bottomFromText"));
            if (page.Lines.Any(line => line.Top >= (column == 0 ? page.BodyTop : columnTop) - 0.01 && !frameLines.Contains(line) && line.Top < b - 0.01 && line.Top + line.Line.Height > t + 0.01
                    && line.Left < r - 0.01 && line.Left + Math.Max(1, line.Line.Pieces.Select(piece => piece.X + piece.Width).DefaultIfEmpty(0).Max()) > l + 0.01))
                banded = blocks[index];
        }
        // The rows at the table's place (their own offset is the table's indent, which the position replaces). A row
        // that does not fit below the rows before it on the page goes on at the top of the next page's body, where
        // the table stands at the same place across, its header rows repeated; the line below the last row of a page
        // closes the part there, and the paragraph after the table begins at the top of its last page (measured with
        // docx/external/libreoffice/core-layout/floattable, floattable-3pages, floattable-compat14 and fdo68607).
        var rowTop = top;
        var partTop = top;
        // Where the part on the page began among the page's lines, fills, strokes and drawings, which move with it where
        // it moves off a drawing of the footer (see Close).
        var partFrom = PartFrom();
        var tablePart = new TablePart(true);
        (int Lines, int Shading, int Borders, int Strokes, int Drawings, int Rows, int Bookmarks) PartFrom() =>
            (page!.Lines.Count, page.Shading.Count, page.Borders.Count, page.Strokes.Count, page.Drawings.Count, page.TableRows.Count, page.Bookmarks.Count);
        var onPage = 0;
        RowBox? last = null;
        var headers = box.Rows.TakeWhile(r => r.Header).ToList();
        void Draw(RowBox row, bool repeated = false)
        {
            // Drawings anchored in the cells stand as in the rows of other tables (docx/external/libreoffice/
            // extras-ooxmlexport/fdo68607: a text box with the title above the table).
            var anchors = new List<CellAnchor>();
            var count = page!.Lines.Count;
            tablePart = tablePart.With(row, rowTop, repeated);
            TableLayout.Draw(row, row.Height, x - box.Left, rowTop, page.Lines, page.Shading, page.Borders, page.Strokes, anchors);
            if (repeated)
                Repeat(page, count);
            // The page knows the row as the table's, as it knows the rows of tables in the text (see PlaceRow).
            if (row.Place is { } place)
                page.TableRows.Add(new PlacedRow(blocks[index].Id, place.Row, [.. place.Lines.Select(l => x - box.Left + l)], rowTop, row.Height, place.Extra, repeated,
                    place.Uprights, place.Over, place.Under));
            if (!repeated)
                Begin(page, count);
            // The table's lines stay where it stands when a table after it moves the text below itself (see Pushed).
            for (var k = count; k < page.Lines.Count; k++)
                frameLines.Add(page.Lines[k]);
            // Before Word 2013 a drawing of layoutInCell 0 placed from its paragraph in a cell stands as far below the
            // page's top as that paragraph stands below the top of the paragraph the table belongs to (measured with
            // docx/local/nie-a to nie-d: 100 pt below a cell's paragraph 20 pt below that top puts it 120 pt below the
            // page's top, whatever the table's vertAnchor; placed from its line or the page as said, nie-e, nie-f;
            // docx/external/libreoffice/extras-ooxmlexport/missing-path, extras-uiwriter/tdf78727).
            foreach (var anchor in anchors)
                page.Drawings.Add(PlaceAnchor(anchor.Anchor, page, anchor.Cell == null && context.Profile.HonorsLayoutInCell ? anchor.ParagraphTop - textTop : anchor.ParagraphTop,
                    anchor.LineTop, x - box.Left, page.TextWidth, anchor, anchor.CharacterX) is var drawing && repeated ? drawing with { Tag = Rendering.TagKey.Decoration } : drawing);
            rowTop += row.Height;
            last = row;
            onPage++;
        }
        // A part the page cuts the table after ends with the line that closes it there (RowBox.CutBottom).
        void Close(RowBox row, bool cut = false)
        {
            var (bottomBorders, bottomStrokes, bottomWidth) = cut ? row.CutBottom : (row.BottomBorders, row.BottomStrokes, row.BottomBorderWidth);
            // From Word 2013 on a table that may not overlap others moves up off a drawing of the header or footer that
            // text goes around and that its part on the page reaches below the part's top, the part then ending at the
            // drawing's top, where it still begins on the page; else it stays (measured with docx/local/fto-*: a table
            // at tblpY 1 below the text's top with rows of exactly 55 pt, five on each page of a body of 275.5 pt, below a
            // footer's rectangle at 281.25 pt behind the text, in front of it or wrapped square, 66 pt higher on every
            // page, one at 240 pt where it would leave the page staying, not wrapped, without tblOverlap never or in mode
            // 14 staying; LibreOffice's extras-layout/floattable-footer-object).
            var (partLeft, partRight) = (x - Twips("leftFromText"), x + tableWidth + Twips("rightFromText"));
            var partBottom = rowTop + bottomWidth + Twips("bottomFromText");
            if (((TableBlock)blocks[index]).Table.Format.NoOverlap && context.Profile.FloatingTablesClearStoryDrawings
                && page!.FloatingTables.Where(e => e.Story && e.Source != null && e.Top > partTop - Twips("topFromText") + 0.01 && e.Top < partBottom - 0.01
                    && e.Left < partRight - 0.01 && e.Right > partLeft + 0.01).Select(e => partBottom - e.Top).DefaultIfEmpty(0).Max() is var lift and > 0.01
                && partTop - Twips("topFromText") - lift > -0.01)
            {
                for (var k = partFrom.Lines; k < page.Lines.Count; k++)
                {
                    var moved = page.Lines[k] with { Top = page.Lines[k].Top - lift };
                    if (frameLines.Remove(page.Lines[k]))
                        frameLines.Add(moved);
                    page.Lines[k] = moved;
                }
                for (var k = partFrom.Shading; k < page.Shading.Count; k++)
                    page.Shading[k] = page.Shading[k] with { Y = page.Shading[k].Y - lift };
                for (var k = partFrom.Borders; k < page.Borders.Count; k++)
                    page.Borders[k] = page.Borders[k] with { Y = page.Borders[k].Y - lift };
                for (var k = partFrom.Strokes; k < page.Strokes.Count; k++)
                    page.Strokes[k] = page.Strokes[k].Offset(0, -lift);
                for (var k = partFrom.Drawings; k < page.Drawings.Count; k++)
                    page.Drawings[k] = page.Drawings[k] with { Y = page.Drawings[k].Y - lift };
                for (var k = partFrom.Rows; k < page.TableRows.Count; k++)
                    page.TableRows[k] = page.TableRows[k] with { Top = page.TableRows[k].Top - lift };
                for (var k = partFrom.Bookmarks; k < page.Bookmarks.Count; k++)
                    page.Bookmarks[k] = page.Bookmarks[k] with { Y = page.Bookmarks[k].Y - lift };
                rowTop -= lift;
                partTop -= lift;
                tablePart = tablePart with { Top = tablePart.Top - lift };
            }
            Lend(tablePart.Lent(row, box.Rows[^1], rowTop, cut), x - box.Left);
            tablePart = new TablePart(false);
            foreach (var fill in bottomBorders)
                page!.Borders.Add(fill with { X = x - box.Left + fill.X, Y = rowTop + fill.Y });
            page!.Strokes.AddRange(bottomStrokes.Select(s => s.Offset(x - box.Left, rowTop)));
            var (keptLeft, keptRight) = box.Kept(context.Profile, x, Twips("leftFromText"), Twips("rightFromText"));
            page.FloatingTables.Add(new Exclusion(keptLeft, partTop - Twips("topFromText"), keptRight, rowTop + bottomWidth + Twips("bottomFromText"), false, "bothSides")
                {
                    DistanceLeft = x - keptLeft, DistanceRight = keptRight - x - tableWidth, Anchor = index + 1 < blocks.Count ? blocks[index + 1] : null,
                    Banded = Math.Abs(partTop - top) < 0.01 ? banded : null, From = begun, ReachesText = context.Profile.DrawingsReachText,
                    Tables = (string?)position.Attribute(Wml.Own + "tables"),
                });
        }
        var split = false;
        // Before Word 2013 a table anchored to the page or the margin breaks on its first page where it would at the
        // paragraph after it, as many lines down, and so may reach past the bottom margin or stop above it (measured
        // with docx/local/floatsplit-14p-*: as many lines as anchored to the text; dummyv0, -v2, -v4: variants of
        // docx/external/libreoffice/core-doc/floating-table-dummy-text; floattable-compat14); Word 2013 breaks it at
        // the bottom margin (floattable-2cols, floattable-footer).
        // From Word 2013 on one standing above the text's top breaks that much above the bottom margin (measured with
        // docx/local/fm-a15, fm-e15: 60 rows at tblpY -345 twips from the margin, 50 on the first page, 51 at the text's
        // top; docx/external/libreoffice/extras-layout/tdf109053).
        var shift = anchor is not ("page" or "margin") ? 0 : context.Profile.PageTablesBreakAsText ? textTop - top : Math.Max(0, textTop - top);
        double Limit() => Bottom - (split ? 0 : shift);
        // From Word 2013 on a table anchored to the page or the margin whose first row does not fit above the bottom
        // margin stays where it stands on a page without text before it, its row reaching past the margin, and goes
        // to the next page at the same place from one with text, its next rows going on at the top of the page after
        // (measured with docx/local/flb-spec, flb-below, flb-cross: rows of 20 pt at the page's foot, at 740 and at
        // 705 pt with the bottom margin at 720 pt, after a paragraph; docx/external/powertools/DB-HeadersFooters-Src/
        // Footer: the table first on its page at the page's foot).
        var unbroken = !context.Profile.PageTablesBreakAsText && anchor is "page" or "margin";
        var emptyPage = columnEmpty && page!.Lines.Count == 0;
        // w:doNotBreakWrappedTables keeps the table whole where it stands (docx/external/libreoffice/
        // writerfilter-dmapper/do-not-break-wrapped-tables).
        var breaks = !context.Profile.KeepsWrappedTablesWhole;
        // A table anchored to the text in a section of columns does not break: where it does not fit below its place it
        // goes to the next page whole with its paragraph (LibreOffice's core-layout/floattable-multi-col: three rows in
        // two columns, the third reaching past the bottom margin, on page 2 at its place from "anchor").
        var movesWhole = section.Columns > 1 && anchor == "text" && breaks && top + height > Limit() + 0.01 && !(columnEmpty && page!.Lines.Count == 0);
        // From Word 2013 on, where the document allows text after a floating table's break, the text after the table
        // goes on beside and below its first part, each further part waiting for the next page the text or a break
        // begins, at its top, the text beside it there, its header rows repeated; parts the text does not reach take
        // pages of their own (measured with docx/local/atf-*: a table of two rows on a page with a body of 166 pt,
        // the paragraph after it beside and below its first row on page 1 and beside its second at the top of page 2;
        // six paragraphs after it, a page break after it, a table placed from the page, a header row and three rows
        // alike; the document ending after one line, a page of its own for the second row; in mode 14 and without the
        // setting the text begins beside the last part; LibreOffice's writerfilter-dmapper/floattable-wrap-on-all-pages).
        var waits = context.Profile.TextAfterFloatingTableBreak;
        var waited = false;
        // The rows from the one at from on, the first of them held, the rest of a row the page before broke, at the
        // top of the page.
        void Rows(int from, RowBox? held)
        {
            for (var r = from; r < box.Rows.Count; r++)
            {
                var row = r == from && held != null ? Continue(held) : box.Rows[r];
                // A row that does not fit splits at a line of each cell as in a table in the text, in Word 2013 and before
                // alike (also one that may not split where no row of the page is before it), else moves on; a row that
                // cannot split at the top of a page overflows (measured with docx/local/floatsplit-*: anchored to the text
                // or the page, its first row of lines or of one long paragraph; docx/external/libreoffice/core-layout/
                // floattable-rowsplit, floattable-table-row-keep).
                while (breaks && (rowTop + row.Height + row.BottomBorderWidth > Limit() + 0.01 || movesWhole))
                {
                    if (!movesWhole && Limit() - rowTop > row.TopWidth + 1 && row.Split(Limit() - rowTop - row.CutRoom, onPage == 0) is { } parts)
                    {
                        Draw(parts.Head);
                        row = parts.Tail;
                    }
                    // A row of at least height that such a table puts below the margin on a page without text before it
                    // keeps one line of each cell there and goes on at the next page (docx/external/powertools/
                    // DB-HeadersFooters-Src/Footer: a row of 45.35 pt at the page's foot cut after its first line, 9.24 pt,
                    // its text at its top); rows of exact height reach past the margin whole (flb-*).
                    else if (unbroken && emptyPage && onPage == 0 && !row.Exact && !row.CantSplit && !row.Header && Least(row) is { } least)
                    {
                        Draw(least.Head);
                        row = least.Tail;
                    }
                    // A row of at least its height taller than a page's body ends at the bottom margin at the top of a page,
                    // the rest of its height gone, the next row on the next page (found by agent BE in Word's PDF of
                    // docx/external/libreoffice/core-layout/floattable-in-text-section: rows of at least 283.5 pt on a body
                    // of 166 pt, mode 15, each on a page of its own, cut at the margin).
                    else if (onPage == 0 && (split || rowTop <= page!.BodyTop + 0.01) && !row.Exact && row.Height + row.BottomBorderWidth > Bottom - page.BodyTop + 0.01
                        && Limit() - rowTop > row.TopWidth + 1 && row.Split(Limit() - rowTop - row.CutRoom, force: true, dropRest: true) is { } cut)
                    {
                        row = cut.Head;
                        break;
                    }
                    else if (onPage == 0 && (split || rowTop <= page!.BodyTop + 0.01 || unbroken && emptyPage))
                        break;
                    // A table anchored to the text that begins on the next page goes there with its paragraph and stands
                    // where it would at it (measured with docx/local/fn-1, fn-2, fn-4: tblpY -289 and 289 twips put it as
                    // far above and below the next page's top margin, in modes 14 and 15; docx/external/libreoffice/
                    // core-layout/floattable-next-leaf-in-section).
                    var withText = last == null && anchor == "text";
                    var samePlace = last == null && unbroken;
                    if (last != null)
                        Close(last, cut: true);
                    if (waits && last != null)
                    {
                        var (at, rest) = (r, row);
                        floatingRests.Enqueue(() =>
                        {
                            rowTop = partTop = page!.BodyTop;
                            partFrom = PartFrom();
                            Rows(at, rest);
                        });
                        waited = true;
                        return;
                    }
                    NewPage(section);
                    rowTop = partTop = samePlace ? top : page!.BodyTop + (withText ? top - textTop : 0);
                    partFrom = PartFrom();
                    row = Continue(row);
                }
                Draw(row);
            }
            if (last != null)
                Close(last);
            else
            {
                var (keptLeft, keptRight) = box.Kept(context.Profile, x, Twips("leftFromText"), Twips("rightFromText"));
                page!.FloatingTables.Add(new Exclusion(keptLeft, top - Twips("topFromText"), keptRight, top + height + Twips("bottomFromText"), false, "bothSides")
                    {
                        DistanceLeft = x - keptLeft, DistanceRight = keptRight - x - tableWidth, Anchor = index + 1 < blocks.Count ? blocks[index + 1] : null,
                        Banded = banded, From = begun, ReachesText = context.Profile.DrawingsReachText, Tables = (string?)position.Attribute(Wml.Own + "tables"),
                    });
            }
        }
        // A part going on at the top of a page: its header rows first.
        RowBox Continue(RowBox row)
        {
            onPage = 0;
            split = true;
            movesWhole = false;
            if (!row.Header)
            {
                foreach (var header in headers)
                    Draw(header, repeated: true);
                onPage = 0;
            }
            return row.Header || headers.Count == 0 ? row.AtPageTop() : row.UnderHeads();
        }
        Rows(0, null);
        frameStack = tableFrame != null && !split && !waited ? (tableFrame, page!, top + height, index + 1) : null;
        if (split)
        {
            y = page!.BodyTop;
            columnEmpty = true;
            this.top = Top.Break;
        }
        // The paragraph after the table adds all its space before to the space after the paragraph before the table
        // (docx/local/floatanchor-fb: 12 pt after and 24 pt before make 36).
        pendingOwnAfter = 0;
    }

    /// <summary>
    /// A row cut after the first line of each of its cells, or, where none has more than one, after its content, the
    /// rest of its height gone (DB-HeadersFooters-Src/Footer: one line in each cell, the row 9.24 pt high on the page
    /// and nothing on the next); null where it has no lines.
    /// </summary>
    static (RowBox Head, RowBox Tail)? Least(RowBox row)
    {
        var withLines = row.Cells.Count(c => c.Lines.Count > 0);
        if (withLines == 0)
            return null;
        for (var available = row.TopWidth + 1; available < row.Height; available += 0.5)
        {
            if (row.Split(available, force: true) is { } parts && parts.Head.Cells.Count(c => c.Lines.Count > 0) >= withLines)
                return parts;
        }
        var content = row.Cells.Where(c => c.Lines.Count > 0)
            .Max(c => c.Lines.Max(l => l.Top - c.Lowered + l.Line.Height + l.After) + c.BottomMargin);
        return row.Split(content + 0.01, force: true, dropRest: true);
    }

    /// <summary>
    /// A text frame or drop cap (w:framePr, catalog: paragraph.frames): consecutive paragraphs with the same frame
    /// properties, measured with docx/local/frames. The frame takes no room in the text: it is w:w wide (else as wide
    /// as its widest content) and stands w:x from, or aligned (w:xAlign) in, its column (hAnchor text), the margin or
    /// the page, w:y below the top of the paragraph after it (vAnchor text), the margin or the page; text wraps around
    /// it, kept w:hSpace and w:vSpace away (not beside it with wrap notBeside, over it with wrap none). A drop cap is a
    /// frame of its letter at the start of the paragraph after it, a margin drop cap left of the column.
    /// </summary>
    /// <returns>The index of the first block after the frame.</returns>
    /// <summary>
    /// The frame (w:framePr) the blocks placed last stand in: its properties, page and the bottom of what it holds so
    /// far, and the block that may go on in it (see PlaceFrame, PlaceFloatingTable).
    /// </summary>
    (XElement Properties, PageBox Page, double Bottom, int Next)? frameStack;

    /// <summary>Whether a block of frame properties <paramref name="frame"/> at <paramref name="index"/> goes on in the frame placed last.</summary>
    bool Stacks(XElement frame, int index) =>
        frameStack is { } stack && stack.Next == index && ReferenceEquals(stack.Page, page) && XNode.DeepEquals(stack.Properties, frame);

    int PlaceFrame(List<Block> blocks, int index)
    {
        var first = (ParagraphBlock)blocks[index];
        var properties = first.Format.Frame!;
        var group = new List<ParagraphBlock> { first };
        var end = index + 1;
        while (end < blocks.Count && blocks[end] is ParagraphBlock { EndsSection: null } p && p.Format.Frame is { } other && XNode.DeepEquals(other, properties))
        {
            group.Add(p);
            end++;
        }
        // A frame whose first paragraph breaks the page before it (w:pageBreakBefore, its own or its style's) stands on
        // the next page, unless this one is still empty, as the text does (docx/external/libreoffice/writerfilter-dmapper/
        // framepr-pagebreak-style: a framed heading of a style with a page break before on page 2).
        if (first.Format.PageBreakBefore == true && !(columnEmpty && column == 0 && page!.Lines.Count == 0))
        {
            NewPage(section);
            this.top = Top.Break;
        }
        var (left, width) = Column(column);
        double Twips(string name) => properties.Twips(name) ?? 0;
        // A frame without a width of its own (w:w) is as wide as its paragraph, an empty one as its mark; one of several
        // paragraphs is as wide as its column (docx/external/libreoffice/extras-layout/tdf124423: two empty paragraphs
        // framed across the column, an empty paragraph 6.4 pt wide, Calibri 11's ¶; tdf135035: 127.6 pt in a column of
        // three; poi/checkboxes).
        double OwnWidth(ParagraphBlock p) => layout.Widths(p, settings, pictures: true).Max is var max && max > 0 ? max
            : layout.Styles.Mark(p.MarkFormat) is var mark ? mark.Font.Data.Width("¶", false) * mark.Size : 0;
        // A frame of one paragraph without a width is as wide as its text, at most its column (docx/external/
        // libreoffice/extras-layout/tdf135035: a frame in a column 127.6 pt wide in four lines).
        var frameWidth = properties.Twips("w") is { } w && w > 0 ? w : group.Count > 1 ? width : Math.Min(OwnWidth(first), width);
        // A frame of a given height whose paragraph runs its text down (tbRl) or up (btLr) lays it out along that
        // height, turned a quarter: its first line at the right and running down from the top, or at the left and
        // running up from the bottom, as text boxes turn theirs (docx/external/libreoffice/writerfilter-dmapper/
        // frame-direction: frames 44.35 pt wide and 820 pt high).
        var turn = first.Format.TextDirection is "tbRl" or "btLr" && properties.Twips("h") is { } along && along > 0 ? first.Format.TextDirection : null;
        var laid = Turned(turn != null, () => group.Select(p => layout.Layout(p, turn != null ? properties.Twips("h")!.Value : frameWidth, settings)).ToList());
        var content = 0.0;
        for (var k = 0; k < group.Count; k++)
            content += (k > 0 ? Between(group[k - 1], group[k]) : 0) + laid[k].Sum(l => l.Height);
        // The paragraphs' borders frame the content: their top and bottom lines with their space take room. Paragraphs
        // of the same borders (or, without, shading) share a box, each such group its own, the last one reaching down
        // to the frame's height (docx/external/libreoffice/extras-ooxmlexport/tdf154703_framePr: a bordered and shaded
        // paragraph, a shaded one and one of other borders in a frame of exact height, three boxes).
        var boxes = new List<(int From, int To, Frame? Box)>();
        for (var k = 0; k < group.Count; k++)
        {
            var own = Frame.Read(group[k].Format, context.Profile.OpenDocument);
            if (boxes.Count > 0 && (own == null ? boxes[^1].Box == null : own.Follows(boxes[^1].Box)))
                boxes[^1] = boxes[^1] with { To = k };
            else
                boxes.Add((k, k, own));
        }
        static double Opening(Frame? box) => BorderLine.Room(box?.Top);
        static double Closing(Frame? box) => BorderLine.Room(box?.Bottom);
        var frameBorders = boxes[0].Box;
        var borderTop = Opening(frameBorders);
        content += boxes.Sum(box => Opening(box.Box) + Closing(box.Box));
        var dropCap = properties.Attr("dropCap");
        // The first paragraph's space before stands in the frame, above its lines and borders (measured with
        // docx/local/fb-*: 6 and 12 pt before put the frame's text and the text below it as much lower, after 12 pt
        // after the paragraph above too; docx/external/libreoffice/core-ooxml-pass/fdo78904_fileHang).
        var spaceTop = dropCap is "drop" or "margin" ? 0 : SpaceBefore(first, null, false);
        // The last paragraph's space after stands in the frame too, below its lines and borders (measured with
        // docx/local/fk-*: 16 pt after a line framed notBeside take the text below as much lower, the text beside a
        // frame wrapped around goes on as far; docx/external/libreoffice/extras-ooxmlexport/tdf105035_framePrB).
        var spaceBottom = dropCap is "drop" or "margin" ? 0 : OwnAfter(group[^1]);
        content += spaceTop + spaceBottom;
        var height = properties.Twips("h") is { } h && h > 0 ? properties.Attr("hRule") == "exact" ? h : Math.Max(h, content) : content;
        // The paragraph the frame belongs to: the first after it.
        var next = end < blocks.Count ? blocks[end] as ParagraphBlock : null;
        var textTop = y + (columnEmpty ? 0 : Gap(next != null ? SpaceBefore(next) : 0));
        var (frameLeft, frameSpan) = properties.Attr("hAnchor") switch
        {
            "page" when dropCap is not "margin" => (0.0, page!.Width),
            "margin" or "page" => (page!.TextLeft, page.TextWidth),
            _ => (left, width),
        };
        var (frameTop, frameHeight) = VerticalAnchor(properties) switch
        {
            "page" => (0.0, page!.Height),
            "margin" => (page!.BodyTop, page.BodyBottom - page.BodyTop),
            _ => (textTop, 0.0),
        };
        var odd = page!.DisplayNumber % 2 == 1;
        var hSpace = Twips("hSpace");
        var x = dropCap == "margin" ? left - frameWidth - hSpace
            : dropCap == "drop" ? left
            // A w:x, 0 too, outweighs a w:xAlign beside it (measured with docx/local/fxa-a, -b, -f: x 720 and xAlign
            // center in either order 36 pt from the column, x 0 at the margin, in modes 14 and 15; docx/external/
            // libreoffice/extras-ooxmlexport/tdf112287B).
            : (properties.Attr("x") != null ? null : properties.Attr("xAlign")) switch
            {
                "left" => frameLeft,
                "right" => frameLeft + frameSpan - frameWidth,
                "center" => frameLeft + (frameSpan - frameWidth) / 2,
                "inside" => odd ? frameLeft : frameLeft + frameSpan - frameWidth,
                "outside" => odd ? frameLeft + frameSpan - frameWidth : frameLeft,
                _ => frameLeft + Twips("x"),
            };
        // A frame standing with the text is placed by w:y alone, its w:yAlign unseen (docx/external/libreoffice/
        // extras-ooxmlexport/tdf157572_insidiousCombination: a frame of yAlign bottom and vAnchor text below its
        // paragraph's top, not above it); so is any frame with a w:y (measured with docx/local/fya-14, fya-15: yAlign
        // center and w:y 10 stand 0.5 pt below the margin or the page, without w:y on the margin's middle;
        // tdf157572_defaultVAnchor).
        var top = dropCap is "drop" or "margin" ? textTop : (VerticalAnchor(properties) == "text" || properties.Attr("y") != null ? null : properties.Attr("yAlign")) switch
        {
            "top" or "inside" => frameTop,
            "bottom" or "outside" => frameTop + frameHeight - height,
            "center" => frameTop + (frameHeight - height) / 2,
            _ => frameTop + Twips("y"),
        };
        // Paragraphs framed as a table before them go on below it in that frame, and a table framed as paragraphs
        // before it below them (measured with LibreOffice's extras-ooxmlexport/fdo60957-2: "F", a table and "H" framed
        // alike, 5103 by 1565 twips, one below the other: F's baseline 120.5 pt, the table from 122.66 to 133.46, H's
        // baseline 142.82; ours all at the frame's top before).
        var stacked = Stacks(properties, index);
        if (stacked)
            top = frameStack!.Value.Bottom;
        // Lines above a frame standing with the text that reach into it or its w:vSpace go below it, the frame keeping
        // its place, and the text goes on below them (measured with docx/local/fi-2, fi-3, fj-2: the paragraph before
        // two frames centered with vSpace 187 and notBeside goes below both, the second standing below the first after
        // that paragraph; docx/external/libreoffice/extras-ooxmlexport/tdf105035_framePrB).
        var vSpace = Twips("vSpace");
        var withText = VerticalAnchor(properties) == "text";
        if (withText && properties.Attr("wrap") == "notBeside" && dropCap is null or "none" && !stacked)
            Lower(top - vSpace, top + height + vSpace, left, width);
        // The frame's lines, its paragraphs' borders around the whole frame. In compatibility modes before 15 Word
        // draws the inline shapes of a frame at its left edge and as far down from the page's top as the frame stands
        // below where its paragraph would stand in the text, wherever they stand in its lines, the text where it
        // belongs (see PlacedLine.InlineOrigin; measured with docx/local/framepg-*, frin-*, frio-*: in modes 11, 12 and
        // 14 a rectangle after "Framed " in a frame at page y 49.8 pt, the first paragraph below a top margin of 27 pt,
        // is drawn at the frame's left edge and 22.75 pt, after a line of 13.8 pt at 8.95 pt, with a top margin of
        // 72 pt at -22.25 pt, two rectangles both there, in a frame 49.8 pt below its paragraph at 49.8 pt, in a frame
        // without a position at the page's top; pictures where they stand; docx/external/libreoffice/
        // extras-ooxmlexport/FDO78590, Tdf147485; fdo78904: a picture).
        (double, double)? origin = context.Profile.FrameShapesAtFrameEdge && dropCap is null or "none" ? (x, top - textTop) : null;
        var lineTop = top + spaceTop + borderTop;
        var boxTops = new double[boxes.Count];
        var boxBottoms = new double[boxes.Count];
        boxTops[0] = top + (frameBorders is { OpenAbove: true } ? 0 : spaceTop);
        // A turned frame's paragraphs: where each begins across the frame and where its first glyph stands along it.
        var parts = new List<(double Start, double Glyph)>();
        for (var k = 0; k < group.Count; k++)
        {
            var opening = boxes.FindIndex(box => box.From == k);
            if (k > 0 && opening > 0)
            {
                // A new box: the one before closes below its last line, this one opens below the space between.
                var (closed, between) = (lineTop + Closing(boxes[opening - 1].Box), Between(group[k - 1], group[k]));
                var below = closed + Math.Min(between, SpaceAfter(group[k - 1], group[k]));
                boxBottoms[opening - 1] = boxes[opening - 1].Box is { OpenBelow: true } ? below : closed;
                lineTop = closed + between;
                boxTops[opening] = boxes[opening].Box is { OpenAbove: true } ? below : lineTop;
                lineTop += Opening(boxes[opening].Box);
            }
            else if (k > 0)
                lineTop += Between(group[k - 1], group[k]);
            // The paragraph's floating drawings, placed from it in the frame as in the text (docx/external/libreoffice/
            // extras-ooxmlexport/tdf90789: a page-relative VML rectangle in a framed paragraph).
            if (turn == null)
            {
                foreach (var anchor in group[k].Content.OfType<AnchorInline>())
                    page.Drawings.Add(PlaceAnchor(anchor, page, lineTop, lineTop, x, frameWidth));
            }
            parts.Add((lineTop - top, laid[k].Count > 0 ? GlyphStart(laid[k][0], group[k].Format, properties.Twips("h") ?? 0) : 0));
            foreach (var line in laid[k])
            {
                var placed = turn switch
                {
                    "tbRl" => new PlacedLine(line, x + frameWidth - (lineTop - top), top) { Angle = 90, TurnedFrame = (x, frameWidth, 0, height) },
                    "btLr" => new PlacedLine(line, x + (lineTop - top), top + height) { Angle = -90, TurnedFrame = (x, frameWidth, -height, height) },
                    _ => new PlacedLine(line, x, lineTop) { InlineOrigin = origin },
                };
                page.Lines.Add(placed);
                frameLines.Add(placed);
                Begin(page, page.Lines.Count - 1);
                lineTop += line.Height;
            }
        }
        // A frame's borders go all the way down, the last paragraph's space after inside them, to its height where it is
        // higher than its content (docx/external/libreoffice/extras-ooxmlexport/tdf131420, tdf133702: frames of 91.25
        // and 104.45 pt framed from their top to their bottom; extras-layout/tdf124423: two empty paragraphs and their
        // 8 pt after each framed 48.4 pt high; frame-wrap-auto).
        var given = properties.Twips("h") is { } fh && fh > 0 ? fh : 0;
        boxBottoms[^1] = top + (turn != null ? frameWidth : Math.Max(given, height));
        for (var i = 0; i < boxes.Count; i++)
        {
            if (turn != null && boxes[i].Box is { } turnedBox)
                DrawTurned(turnedBox, page.Shading, page.Borders, turn, x, frameWidth, top, height, boxTops[i] - top, boxBottoms[i] - top,
                    parts.GetRange(boxes[i].From, boxes[i].To - boxes[i].From + 1));
            else
                boxes[i].Box?.Draw(page, x, frameWidth, group[boxes[i].From].Format, boxTops[i], boxBottoms[i], top: true, bottom: true, between: null);
        }
        // The frame keeps free its side borders too (they stand outside its width, as paragraph borders do).
        var outerLeft = frameBorders?.Left is { Visible: true } fl ? 1.4 + fl.Space + fl.Total : 0;
        var outerRight = frameBorders?.Right is { Visible: true } fr ? 1.55 + fr.Space + fr.Total : 0;
        if (properties.Attr("wrap") != "none" && !stacked)
            page.FloatingTables.Add(new Exclusion(x - outerLeft - hSpace, top - vSpace, x + frameWidth + outerRight + hSpace, top + height + vSpace,
                properties.Attr("wrap") == "notBeside", "bothSides")
            {
                Frame = true, WithText = withText, DropCap = dropCap == "drop", NarrowestRoom = dropCap is null or "none" ? FrameRoom : 0,
            });
        frameStack = dropCap is null or "none" ? (properties, page!, top + content, end) : null;
        return end;
    }

    /// <summary>
    /// A turned frame's paragraph borders and shading, laid out along its lines and turned with them (measured with
    /// LibreOffice's extras-ooxmlexport/fdo76979: a btLr header frame 42.55 by 85.05 pt framed across its width and 3.13
    /// pt past both its ends, as far as side borders stand out; each paragraph's shading across its own lines, from the
    /// border at the lines' end to 2.52 pt before its first glyph, the mark of an empty centered paragraph in the middle).
    /// </summary>
    /// <param name="length">The frame's height, its lines' length.</param>
    /// <param name="boxTop">The box's top across the frame, from its edge where its lines begin; <paramref name="boxBottom"/> alike.</param>
    /// <param name="parts">Each paragraph's start across the frame and its first glyph along its lines.</param>
    static void DrawTurned(Frame frame, List<FillRect> shadings, List<FillRect> borders, string turn, double x, double frameWidth, double frameTop,
        double length, double boxTop, double boxBottom, List<(double Start, double Glyph)> parts)
    {
        var (localShading, localBorders) = (new List<FillRect>(), new List<FillRect>());
        frame.Draw(localShading, localBorders, 0, length, boxTop, boxBottom, top: true, bottom: true, between: null);
        var shaded = new List<FillRect>();
        foreach (var fill in localShading)
        {
            for (var k = 0; k < parts.Count; k++)
            {
                var from = k == 0 ? fill.Y : Math.Max(fill.Y, parts[k].Start);
                var to = k + 1 < parts.Count ? Math.Min(fill.Y + fill.Height, parts[k + 1].Start) : fill.Y + fill.Height;
                var start = Math.Max(fill.X, parts[k].Glyph - 2.52);
                if (to > from + 0.01 && fill.X + fill.Width > start + 0.01)
                    shaded.Add(fill with { X = start, Y = from, Width = fill.X + fill.Width - start, Height = to - from });
            }
        }
        // Down (tbRl) the lines stack from the right edge and run down from the top; up (btLr) from the left edge and up
        // from the bottom.
        FillRect Turn(FillRect r) => turn == "tbRl"
            ? r with { X = x + frameWidth - (r.Y + r.Height), Y = frameTop + r.X, Width = r.Height, Height = r.Width }
            : r with { X = x + r.Y, Y = frameTop + length - (r.X + r.Width), Width = r.Height, Height = r.Width };
        shadings.AddRange(shaded.Select(Turn));
        borders.AddRange(localBorders.Select(Turn));
    }

    /// <summary>Where a line's first glyph stands along it: its first piece, else its mark where its paragraph aligns it.</summary>
    static double GlyphStart(Line line, ParagraphFormat format, double length) =>
        line.Pieces.Count > 0 ? line.Pieces.Min(p => p.X)
        : format.Justification switch
        {
            "center" => ((format.Left ?? 0) + length - (format.Right ?? 0)) / 2,
            "right" or "end" => length - (format.Right ?? 0),
            _ => format.Left ?? 0,
        };

    /// <summary>
    /// The lines of a turned frame laid out as vertical lines, as a turned text box's are (thicker; see PageRenderer.TextBox,
    /// measured with docx/local/vertical6; LibreOffice's extras-ooxmlexport/tdf154703_framePrTextDirection: a tbRl
    /// frame's 12 pt line with its baseline 12/64 pt deeper, on Word's dot 1692).
    /// </summary>
    T Turned<T>(bool turned, Func<T> lay)
    {
        var vertical = settings.Vertical;
        settings = settings with { Vertical = vertical || turned };
        try
        {
            return lay();
        }
        finally
        {
            settings = settings with { Vertical = vertical };
        }
    }

    /// <summary>
    /// Moves the last lines of the column that reach below <paramref name="from"/> down to <paramref name="to"/>, and
    /// the text after them, where nothing but their lines stands among them and they still fit in the column.
    /// </summary>
    void Lower(double from, double to, double left, double width)
    {
        var moving = new List<int>();
        for (var k = page!.Lines.Count - 1; k >= 0; k--)
        {
            var line = page.Lines[k];
            if (frameLines.Contains(line))
                continue;
            if (line.Top + line.Line.Height <= from + 0.01 || line.Top < columnTop - 0.01 || line.Left <= left - width / 2 || line.Left >= left + width)
                break;
            moving.Add(k);
        }
        if (moving.Count == 0)
            return;
        var first = moving.Min(k => page.Lines[k].Top);
        var shift = to - first;
        bool Among(double top, double bottom) => bottom > first + 0.01 && top < y - 0.01;
        if (shift <= 0 || y + shift > Bottom + 0.01
            || page.Shading.Concat(page.Borders).Any(f => Among(f.Y, f.Y + f.Height))
            || page.Strokes.Any(s => Among(Math.Min(s.Y1, s.Y2), Math.Max(s.Y1, s.Y2)))
            || page.Drawings.Any(d => Among(d.Y, d.Y + d.Height)))
            return;
        foreach (var k in moving)
            page.Lines[k] = page.Lines[k] with { Top = page.Lines[k].Top + shift };
        y += shift;
    }

    /// <summary>
    /// The top of the first line of the current column that an object's area overlaps (which the object pushes below
    /// it), or null where it overlaps none.
    /// </summary>
    double? Pushed(Exclusion e)
    {
        var (left, width) = Column(column);
        var tops = page!.Lines.Where(l => l.Top >= columnTop - 0.01 && l.Left > left - width / 2 && l.Left < left + width
            && l.Top < e.Bottom - 0.01 && l.Top + l.Line.Height > e.Top + 0.01).Select(l => l.Top).ToList();
        return tops.Count > 0 ? tops.Min() : null;
    }

    /// <summary>Where the blocks of the text that begin on the page do so, in their order, without floating tables (see PlaceFloatingTable).</summary>
    readonly List<(Block Block, int Column, double Y)> begins = [];

    /// <summary>The page the blocks of <see cref="begins"/> stand on.</summary>
    int beginsPage;

    /// <summary>Remembers where a block of the text begins (see <see cref="begins"/>).</summary>
    void Begin(Block block)
    {
        if (page!.Number != beginsPage)
        {
            begins.Clear();
            beginsPage = page.Number;
        }
        begins.Add((block, column, y));
    }

    /// <summary>The last page on which this run found a floating table that the lines before it are yet to go around (see PlaceFloatingTable).</summary>
    int bandedAnew;

    /// <summary>The lines of text frames placed in the body, which the text below them does not move (see Lower).</summary>
    readonly HashSet<PlacedLine> frameLines = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// What a text frame's w:y and w:yAlign count from (a floating table's w:tblpY and w:tblpYSpec with
    /// <paramref name="anchor"/> vertAnchor): w:vAnchor, the margin without it; a frame without a vertical position
    /// (w:y 0 and no w:yAlign or inline) stands at its paragraph before mode 15 whatever its anchor (measured with
    /// docx/local/fd-1, fd-3, fd-5: w:y 144 pt below the top margin, yAlign bottom on the bottom margin; ff-*, fg-*:
    /// without w:y on the top margin or the page's top in mode 15, at its paragraph in modes 12 and 14 also with
    /// vAnchor margin or page and y 0, yAlign inline as no position; fh-*: the same in headers; ta-*, tb-*: a table
    /// alike; docx/external/libreoffice/extras-ooxmlexport/special_styles, core-ooxml-pass/fdo81491,
    /// core-layout/floattable-deleted-anchor).
    /// </summary>
    string VerticalAnchor(XElement properties, string anchor = "vAnchor") =>
        context.Profile.UnplacedFramesAtParagraph && (properties.Twips(anchor == "vAnchor" ? "y" : "tblpY") ?? 0) == 0
            && (properties.Attr(anchor == "vAnchor" ? "yAlign" : "tblpYSpec") is null or "inline"
                // A frame's w:y 0 is no position whatever w:yAlign beside it says (measured with docx/local/fxa-c,
                // -d: y 0 and yAlign bottom at the paragraph in mode 14, with vAnchor margin too, on the top margin
                // in mode 15; tdf112287B).
                || anchor == "vAnchor" && properties.Attr("y") != null)
            ? "text"
            : properties.Attr(anchor) ?? "margin";

    /// <summary>The endnotes' continuation separator (w:endnote type continuationSeparator).</summary>
    public List<Block>? EndnoteContinuation { get; set; }

    /// <summary>
    /// The notes read anew after a change put a reference in, took one away or moved one (see ModelReader.NotesMoved), or
    /// changed a note itself, for the layouts from now on: Relayout lays the pages out with them from where the blocks
    /// differ, the blocks that refer to notes numbered anew among those that differ, or from the first block that refers
    /// to one of the notes <paramref name="changed"/> (by kind and id); where the document has endnotes, which stand after
    /// the blocks, it lays out on to the end (see throughToEnd).
    /// </summary>
    public void Renote(Dictionary<string, List<Block>>? footnotes, List<(int Section, List<Block> Blocks)>? endnotes, List<Block>? endnoteSeparator,
        List<Block>? endnoteContinuation, IEnumerable<(bool Endnote, string Id)>? changed = null)
    {
        if (input is not var (blocks, lastSection, _, before, _))
            return;
        input = (blocks, lastSection, footnotes, endnotes, endnoteSeparator);
        EndnoteContinuation = endnoteContinuation;
        throughToEnd |= before is { Count: > 0 } || endnotes is { Count: > 0 };
        renoted.UnionWith(changed ?? []);
    }

    /// <summary>The notes changed since the last layout (see Renote), whose references the next one lays out again from.</summary>
    readonly HashSet<(bool Endnote, string Id)> renoted = [];

    /// <summary>
    /// The footnotes changed (see Renote) that no run has laid out again yet: a run does not meet the pages laid out
    /// before while one of them waits on the page in hand, as those pages hold it as it was (see SameFlow, waitingNotes;
    /// found with docx/local/fnkeep-g: a note kept for the next page, its text changed, met there as it was).
    /// </summary>
    readonly HashSet<string> changingNotes = new(StringComparer.Ordinal);

    /// <summary>The changing notes of the paginator that runs this run (see changingNotes), or null.</summary>
    HashSet<string>? waitingNotes;

    /// <summary>
    /// The stories of headers or footers read anew after changes gave their parts new bytes (see ModelReader.Restory),
    /// for the layouts from now on: the next one lays the pages out again from the first one that shows one of them
    /// taking other room than it took there (see Reroomed), on to the end (see throughToEnd), and finishes the pages that
    /// show them anew; the others as they were.
    /// </summary>
    public void Restory(IEnumerable<string> parts)
    {
        restoried.UnionWith(parts);
        (reads, lookBack) = (null, null);
    }

    /// <summary>The stories read anew since the last layout (see Restory).</summary>
    readonly HashSet<string> restoried = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The stories read anew of the paginator that runs this run (see restoried), whose pages it finishes anew, or null.</summary>
    HashSet<string>? refinish;

    /// <summary>
    /// Whether a block of a header or footer reads otherwise from page to page: it holds a field (the page's number, its
    /// counts, the text of its paragraphs; w:pgNum is read as a PAGE field) or a drawing placed on the page (see
    /// Placed: it may be held where a run before put it), in its tables and text boxes too.
    /// </summary>
    static bool PageDependent(Block block) => block switch
    {
        ParagraphBlock paragraph => paragraph.Content.Any(i => i is FieldInline or AnchorInline) || ModelReader.Inner(paragraph).Any(list => list.Any(PageDependent)),
        TableBlock table => table.Table.Rows.Any(row => row.Cells.Any(cell => cell.Blocks.Any(PageDependent))),
        _ => false,
    };

    /// <summary>The paragraphs of a block (itself, those of its tables and text boxes) added to a set.</summary>
    static void Paragraphs(Block block, HashSet<ParagraphBlock> into)
    {
        if (block is ParagraphBlock paragraph)
            into.Add(paragraph);
        foreach (var list in ModelReader.Inner(block))
        {
            foreach (var inner in list)
                Paragraphs(inner, into);
        }
    }

    /// <summary>Whether a page shows a header or footer read anew (see refinish): the run finishes it anew, not taking it as the run before finished it.</summary>
    bool Refinishes(PageBox page) =>
        refinish != null && (page.Header != null && refinish.Contains(page.Header) || page.Footer != null && refinish.Contains(page.Footer));

    /// <summary>
    /// The number of the first page laid out that shows a header or footer read anew (see Restory) taking other room than
    /// it took when the page was made (see NewPage): where a header ends or a footer begins, and room kept free of the
    /// body's text (frames, floating tables, drawings text goes around), which counts as other room wherever a page or
    /// the story has any; 0 where none does. Laid out without fields as NewPage lays them out, once for pages alike
    /// (but for headers that look back over the pages, STYLEREF).
    /// </summary>
    int Reroomed()
    {
        var alike = !StoriesLookBack();
        var known = new Dictionary<(string Part, bool Header, SectionProperties Section, double Left, double Width, bool Even), (double Edge, bool Room)>();
        var area = tables.PageArea;
        try
        {
            foreach (var p in laid!)
            {
                foreach (var (part, header, edge) in new[] { (p.Header, true, p.HeaderBottom), (p.Footer, false, p.FooterTop) })
                {
                    if (part == null || edge == null || !restoried.Contains(part))
                        continue;
                    var key = (part, header, p.Section, p.TextLeft, p.TextWidth, p.DisplayNumber % 2 == 0);
                    if (!alike || !known.TryGetValue(key, out var room))
                    {
                        tables.PageArea = AreaOf(p.Section);
                        if (header && layout.Evaluator != null)
                            layout.Evaluator.Laying = p;
                        var box = Story(part, p, null, header);
                        if (layout.Evaluator != null)
                            layout.Evaluator.Laying = null;
                        known[key] = room = (header ? box.Bottom : box.Top, box.Floats.Count > 0 || StoryObstacles(box).Any());
                    }
                    if (room.Edge != edge || room.Room || p.FloatingTables.Any(e => e.Story))
                        return p.Number;
                }
            }
            return 0;
        }
        finally
        {
            tables.PageArea = area;
        }
    }

    /// <summary>The place of the first block that refers to one of some notes (in its tables and text boxes too), or -1.</summary>
    static int Referring(List<Block> blocks, HashSet<(bool Endnote, string Id)> notes)
    {
        bool Refers(Block block) => block switch
        {
            ParagraphBlock paragraph => paragraph.Content.Any(i => i is NoteReferenceInline { Own: false } reference && notes.Contains((reference.Endnote, reference.Id)))
                || ModelReader.Inner(paragraph).Any(list => list.Any(Refers)),
            TableBlock table => table.Table.Rows.Any(row => row.Cells.Any(cell => cell.Blocks.Any(Refers))),
            _ => false,
        };
        return blocks.FindIndex(Refers);
    }

    /// <summary>
    /// Whether the pages after the blocks that differ may read otherwise than they were laid out: the endnotes changed
    /// (see Renote), or the fields read the edited blocks otherwise (a bookmark's text, a sequence's numbers, see Lay).
    /// The runs from then on do not stop where they meet the pages laid out before, also after a run paused, until one
    /// has laid them out to the end (found with docx/powertools/LIR004-en-US-upperRoman: a sequence's later field kept its
    /// number on a page met after a pause).
    /// </summary>
    bool throughToEnd;

    /// <summary>The separator that heads each page the endnotes go on to while they are laid out.</summary>
    List<Block>? continuedEndnotes;

    /// <summary>
    /// What the runs before settled for the run in hand (see Paginate); a run's own holds stay its own (heldInTable,
    /// frameLines).
    /// </summary>
    sealed class Settled
    {
        /// <summary>The floating objects of each page from the run before, which this run's lines go around.</summary>
        public Dictionary<int, List<Exclusion>> Floats { get; set; } = [];

        /// <summary>The height the footnotes of each page with columns took in the run before.</summary>
        public Dictionary<int, double> NoteBands { get; set; } = [];

        /// <summary>Whether a run before found them.</summary>
        public bool Banded { get; set; }

        /// <summary>
        /// Paragraphs that begin a new page (by Block.Id): the anchors of objects that push their own paragraph off the
        /// page they wrap text on, which Word leaves on the next page, the page before without them.
        /// </summary>
        public HashSet<int> ForcedBreaks { get; } = [];

        /// <summary>Drawings held where they stood first on a page, the runs before going back and forth (see Placed).</summary>
        public Dictionary<XElement, (int Page, double X, double Y)> Pins { get; } = new(ReferenceEqualityComparer.Instance);

        /// <summary>A copy, which the runs after do not change (see Checkpoint).</summary>
        public Settled Copy()
        {
            var copy = new Settled { Floats = Floats.ToDictionary(f => f.Key, f => f.Value.ToList()), NoteBands = new(NoteBands), Banded = Banded };
            copy.ForcedBreaks.UnionWith(ForcedBreaks);
            foreach (var (source, pin) in Pins)
                copy.Pins[source] = pin;
            return copy;
        }
    }

    /// <summary>What the runs before settled; nothing before the first.</summary>
    Settled settled = new();

    /// <summary>
    /// The settings its paragraphs are laid out under (the section's document grid, the frame they stand in), each run
    /// going on from those the run before ended with.
    /// </summary>
    TextSettings settings = new();

    /// <summary>The settings the pagination ended with, which the text boxes drawn later are laid out under (PageRenderer).</summary>
    public TextSettings Settings => settings;

    /// <summary>
    /// How high a text box's text stands laid out at a width on a page, as a box that resizes to its text takes it less its insets
    /// (see TextBoxLayout.FitToText): what an editor keeps a box in the line as high as, whose height the line takes as it is saved.
    /// </summary>
    public double TextHeight(List<Block> text, double width, PageBox page) =>
        tables.Blocks(text, Math.Max(1, width), settings with { GridCell = null },
            new PageFields(page.DisplayNumber, page.Section.PageNumberFormat, 0, 0) { Chapter = page.ChapterPrefix }).Height;

    /// <summary>
    /// The heights a text box's text that begins with a table takes in linked boxes of a width (see TextBoxLayout.Lay), the first with
    /// room for <paramref name="first"/> points, each after it for <paramref name="rest"/>: the table cut where a box ends (see
    /// TableLayout.Cut), each part as high as its room, the last as high as what it holds; one part where all fits the first box.
    /// </summary>
    public List<double> TextParts(List<Block> text, double width, double first, double rest, PageBox page)
    {
        var fields = new PageFields(page.DisplayNumber, page.Section.PageNumberFormat, 0, 0) { Chapter = page.ChapterPrefix };
        var boxSettings = settings with { GridCell = null };
        var (parts, blocks, room) = (new List<double>(), text, first);
        width = Math.Max(1, width);
        // A part a page of room at least each, no more than the pages a long table takes.
        while (parts.Count < 200)
        {
            var height = tables.Blocks(blocks, width, boxSettings, fields).Height;
            if (height <= room + 0.01 || blocks is not [TableBlock table, ..] || tables.Cut(blocks, 0, room, width, boxSettings, fields) is not { } cut)
            {
                parts.Add(height);
                break;
            }
            parts.Add(room);
            blocks = [table with { Resume = cut.Resume }, .. blocks.Skip(1)];
            room = Math.Max(rest, 12);
        }
        return parts;
    }

    /// <summary>
    /// The settings a run ended with, as what comes after it keeps them (the runs after it, Relayout, the text boxes drawn
    /// later): with the width of its column as it stood at the end, which the run's closure over its column gives from
    /// then on too, but would keep the run alive with all it holds (its pages, those of the run before it and that run's
    /// settings, and so on from edit to edit).
    /// </summary>
    TextSettings Ended => settings.ColumnWidth is { } width ? settings with { ColumnWidth = Fixed(width()) } : settings;

    static Func<double> Fixed(double width) => () => width;

    /// <summary>
    /// The width of the column the run stands in, as its paragraphs ask for it (TextSettings.ColumnWidth): a closure over
    /// the run alone, where one made in a method with closures of its own would hold what they hold too (Take's the run
    /// it takes over, which a checkpoint's run would keep alive).
    /// </summary>
    Func<double> OwnColumn() => () => Column(column).Width;

    /// <summary>
    /// Whether the runs take checkpoints to resume from (see Checkpoint, Relayout); off unless asked for, as each
    /// checkpoint copies the page in hand and the state of the flow.
    /// </summary>
    public bool KeepCheckpoints { get; init; }

    /// <summary>The checkpoints of the run whose pages Paginate returned, one on each page it could take one on, in order.</summary>
    public IReadOnlyList<Checkpoint> Checkpoints => checkpoints ?? [];

    /// <summary>The checkpoints of the run in hand (of its last run, for the paginator that runs them), or null where none are taken.</summary>
    List<Checkpoint>? checkpoints;

    /// <summary>The number of the page the last checkpoint went on on.</summary>
    int checkpointPage;

    /// <summary>What the runs before settled and what the fields knew of the last layout, as the run's checkpoints keep them.</summary>
    Settled? settledCopy;

    /// <summary>The drawings of the text that stand on pages by their numbers (see <see cref="AnchorInline.Page"/>), null for a text without any.</summary>
    Dictionary<int, List<AnchorInline>>? pagedDrawings;
    FieldEvaluator.Snapshot? fieldsCopy;

    /// <summary>The pages of the run whose pages Paginate returned as they were laid out, before they were finished (see PaginateRun).</summary>
    List<PageBox>? laid;

    /// <summary>What Paginate was given, which a run resumed from a checkpoint lays out on.</summary>
    (List<Block> Blocks, SectionProperties LastSection, Dictionary<string, List<Block>>? Footnotes, List<(int Section, List<Block> Blocks)>? Endnotes,
        List<Block>? EndnoteSeparator)? input;

    /// <summary>
    /// A point a run's flow can be taken up again from (see Resume): the first block boundary on a page, with what the
    /// run carries from block to block (the page in hand, where the next line goes, the space and the notes pending,
    /// what the runs before settled and what the fields knew). The pages before are done by then: Resume takes them
    /// from the run's pages. A checkpoint holds copies, so it can be taken up any number of times. None is taken where
    /// parts of floating tables wait for the next page (closures, see floatingRests) or the flow refers to an earlier
    /// page.
    /// </summary>
    public sealed class Checkpoint
    {
        internal Checkpoint(int page, int section, int block, int id, Paginator state, FieldEvaluator.Snapshot? fields, TableRun? table = null) =>
            (Page, Section, Block, Id, State, Fields, Table) = (page, section, block, id, state, fields, table);

        /// <summary>The number of the page the flow goes on on.</summary>
        public int Page { get; }

        /// <summary>The section and the block in it that the flow goes on with, and that block's id (Block.Id).</summary>
        public int Section { get; }
        public int Block { get; }
        public int Id { get; }

        /// <summary>The row of the block, a table, that the flow goes on with; -1 where it goes on with the block.</summary>
        public int Row => Table?.Row ?? -1;

        /// <summary>The run as it stood, in a paginator of its own that does not run.</summary>
        internal Paginator State { get; }

        /// <summary>What the fields knew (see FieldEvaluator.Snapshot), or null without fields.</summary>
        internal FieldEvaluator.Snapshot? Fields { get; }

        /// <summary>Where the flow goes on within a table, the placing of its rows as it stood (see PlaceTable), or null.</summary>
        internal TableRun? Table { get; }

        /// <summary>The checkpoint at another place of its block (see Changed).</summary>
        internal Checkpoint At(int section, int block) => new(Page, section, block, Id, State, Fields, Table);

        /// <summary>The checkpoint knowing of the pages what another run's fields knew (see Lay).</summary>
        internal Checkpoint Knowing(FieldEvaluator.Snapshot? known) => Fields == null || known == null ? this
            : new(Page, Section, Block, Id, State, Fields with { Pages = known.Pages, BookmarkPages = known.BookmarkPages, ParagraphPages = known.ParagraphPages }, Table);
    }

    /// <summary>
    /// A table's placing taken up again at a row (see PlaceTable): the row; the table as laid out, which the flow's
    /// previous table holds too; whether its header rows were left off the page; where its part on the page begins; the
    /// row placed last, which closes that part where the table breaks again; whether a break follows the table.
    /// </summary>
    /// <param name="Part">Its part on the page.</param>
    internal sealed record TableRun(int Row, TableBox Box, bool Omitted, double TableTop, RowBox? Last, bool BreakAfter, TablePart Part)
    {
        /// <summary>Whether another placing stands as this one does (the table's box compared with the flow).</summary>
        public bool Holds(TableRun other) =>
            Row == other.Row && Omitted == other.Omitted && TableTop == other.TableTop && BreakAfter == other.BreakAfter && LayoutValues.Same(Last, other.Last)
            && Part.First == other.Part.First && Part.Rows == other.Part.Rows && Part.Top == other.Part.Top && LayoutValues.Same(Part.Row?.Edges, other.Part.Row?.Edges);
    }

    /// <summary>
    /// The pages of the run a checkpoint was taken in, laid out on from the checkpoint (as Paginate's last run, with
    /// line numbers): the pages before it as the checkpoint kept them, the rest laid out again, of the blocks Paginate
    /// was given or of <paramref name="blocks"/>, the same up to the checkpoint's (by position and id). With the same
    /// blocks they are the pages Paginate returned (the invariant that checks a resumed layout).
    /// </summary>
    /// <exception cref="ArgumentException">The checkpoint's block is not where <paramref name="blocks"/> have it.</exception>
    public List<PageBox> Resume(Checkpoint from, List<Block>? blocks = null)
    {
        var (given, lastSection, footnotes, endnotes, endnoteSeparator) = input ?? throw new InvalidOperationException("Resume needs a pagination.");
        if (laid is not { } done || done.Count < from.Page - 1)
            throw new InvalidOperationException("Resume needs the pages the checkpoint was taken on.");
        var run = new Paginator(context, layout, reader) { EndnoteContinuation = EndnoteContinuation };
        run.Take(from.State, CollectionsMarshal.AsSpan(done)[..(from.Page - 1)]);
        if (from.Fields != null)
            layout.Evaluator?.Restore(from.Fields);
        var resumed = run.PaginateOnce(blocks != null ? Standing(blocks) : given, lastSection, footnotes, endnotes, endnoteSeparator, from);
        NumberLines(resumed);
        return resumed;
    }

    /// <summary>
    /// What Relayout did: the pages; the page it laid out again from, 0 where it paginated anew; the page from which the
    /// pages laid out before followed, 0 where the run went on to the end.
    /// </summary>
    public sealed record Relaid(List<PageBox> Pages, int From, int Until);

    /// <summary>
    /// Lays out the blocks Paginate was given again with some of them replaced, added or taken away (edited; new blocks
    /// with ids of their own): from the last checkpoint before the first block that differs, until a page after the
    /// last one begins as it began before (SameFlow), from where the pages laid out before follow. That stands where
    /// the run settles as the run before it did: its floating objects, the room its notes took, the fields that depend
    /// on pages, the headers and footers that hold fields and the numbers of notes counted per page are those it was
    /// laid out with. Otherwise the blocks are paginated anew (Paginate). It keeps the checkpoints for the next edit.
    /// With <paramref name="pages"/>, the run pauses at the first checkpoint so many pages after the one it began on where
    /// it has not met the pages before by then: the pages from there on stay as they were laid out before the change,
    /// until Continue lays them out (see Paused); where a layout paused before, the run begins where it paused at the
    /// latest, but at a change past that place that pages laid out before give a checkpoint for, which it lays out so
    /// many pages, the layout staying paused where it was.
    /// </summary>
    public Relaid Relayout(List<Block> blocks, int pages = int.MaxValue)
    {
        var (given, lastSection, footnotes, endnotes, endnoteSeparator) = input ?? throw new InvalidOperationException("Relayout needs a pagination.");
        blocks = Standing(blocks);
        // Drawings that stand on pages by number may come and go anywhere with a change, and the first footnote moves the text of all pages with a
        // text grid (see NewPage).
        if (pagedDrawings is { Count: > 0 } || Noted(this.footnotes) != Noted(footnotes) && lastSection.Element.Child("docGrid").OwnNumber("rows") != null
            || AnyLevels(blocks, lastSection))
            return Anew(blocks, pages);
        // A growing layout in its first run, none of whose pages so far needs another run, goes on as a layout that paused
        // there (see Paginate); else it is paginated anew.
        var fieldsAgain = false;
        if (steps != null)
        {
            steps.Dispose();
            steps = null;
            // A change while the runs after the first lay the fields out again (see Paginating) takes up what the first run
            // laid out, its fields of the body that read the pages to be laid out again from there (see refields), as after
            // any change (found with scratchpad b4/kp on science5k: a key on page 4000 while the table of contents was laid
            // out again showed 8.8 s later, the document paginated anew from its first page).
            if (!firstRun && firstLaid is var (firstPages, firstPoints, finished, ended, taken) && layout.Evaluator is { } evaluator
                && FieldPages(evaluator, finished) is var (firstPage, lastPage)
                && (firstPoints.LastOrDefault(c => c.Page < firstPage) ?? (firstPoints is [{ Section: 0, Block: 0, Row: -1 } start, ..] ? start : null)) is { } fieldsAt)
            {
                (laid, checkpoints, finishedPages, settings, paused) = (firstPages, firstPoints, finished, ended, null);
                NumberLines(finished, taken);
                refields = (fieldsAt, firstPoints.LastOrDefault(c => c.Page <= lastPage) ?? fieldsAt);
                fieldsAgain = true;
            }
            else if (!firstRun || paused == null && !countsLeft || checkpoints is not { Count: > 0 })
                return Anew(blocks, pages);
            firstLaid = null;
            settledRun = true;
            countsLeft = false;
        }
        var (from, after, head, tail, ends, held) = settledRun && laid != null && checkpoints is { Count: > 0 } ? Changed(given, blocks) : (null, [], 0, 0, sectionEnds, null);
        // (The fields laid out again once already, as Paginate lays them out twice at most.)
        fieldPasses = fieldsAgain ? 1 : 0;
        // The pages after where the layout paused are not laid out with the blocks it was given yet: the run goes on from
        // there. A change past that place is laid out at once from the checkpoint before it all the same, so many pages
        // (those laid out before gave it), the layout staying paused where it was, which lays them out again as it comes
        // there: the page typed on shows what was typed (found with scratchpad b4/kp on science5k, a key on page 80 while
        // the pages of its table of contents were laid out again: page 80 stayed as it was until that run reached it).
        if (from != null && held != null && Position(held).CompareTo(Position(from)) < 0)
        {
            if (pages == int.MaxValue)
                return Lay(blocks, held, after, head, tail, ends, pages, held);
            var ahead = Lay(blocks, from, after, head, tail, ends, pages, held);
            if (ahead.From > 0)
                paused = held;
            return ahead;
        }
        return Lay(blocks, from, after, head, tail, ends, pages, held);
    }

    /// <summary>
    /// Lays out more of the pages a layout that paused left as they were (see Relayout, Paused): from where it paused, so
    /// many pages or until they begin as they began before; null where none are left.
    /// </summary>
    public Relaid? Continue(int pages)
    {
        if (input is not var (given, _, _, _, _))
            return null;
        if (steps != null)
        {
            (growth, var from) = (pages, paused?.Page ?? 0);
            if (steps.MoveNext())
                return new Relaid(steps.Current, from, 0);
            steps.Dispose();
            steps = null;
            return new Relaid(finishedPages!, from, 0);
        }
        if (paused is { } at)
            return Lay(given, at, After(at), given.Count, 0, sectionEnds, pages, null);
        // Fields to lay out again (see refields): from the first page that holds one, meeting the pages before only after
        // the last.
        if (refields is var (fieldsAt, through))
            return Lay(given, fieldsAt, After(through), given.Count, 0, sectionEnds, pages, through);
        return null;
    }

    /// <summary>The checkpoints a run stops at, by their place: the first where two stand at one.</summary>
    static Dictionary<(int Section, int Block, int Row), Checkpoint> Stops(List<Checkpoint> after)
    {
        var stops = new Dictionary<(int Section, int Block, int Row), Checkpoint>();
        foreach (var c in after)
            stops.TryAdd((c.Section, c.Block, c.Row), c);
        return stops;
    }

    /// <summary>
    /// The checkpoints after one in the flow: after it where the list holds it, else after its place. A run that laid fields
    /// out again keeps copies of the checkpoints after it, which know what it knew (see Lay), where a pause or the fields to
    /// lay out again may still name the checkpoint copied (found with a table of contents laid out again while text was written
    /// before it: the run after took all checkpoints and added its own again, the next one met a place twice).
    /// </summary>
    List<Checkpoint> After(Checkpoint at) =>
        checkpoints!.Contains(at) ? [.. checkpoints!.SkipWhile(c => c != at).Skip(1)] : [.. checkpoints!.Where(c => Position(c).CompareTo(Position(at)) > 0)];

    /// <summary>
    /// Where the last layout paused (see Relayout): the checkpoint its flow goes on from, the pages from its page on as
    /// they were laid out before; null where the layout went to the end or met the pages before (SameFlow).
    /// </summary>
    Checkpoint? paused;

    /// <summary>
    /// Whether pages are left as they were laid out before the last changes, or not laid out yet where the layout grows
    /// (see Paginate, Relayout, Continue).
    /// </summary>
    public bool Paused => paused != null || refields != null || steps != null;

    /// <summary>
    /// A growing layout's steps (see Paginating), null where none are left; how many pages a step lays out; whether the
    /// layout is in its first run and none of its pages so far needs another (see Relayout).
    /// </summary>
    IEnumerator<List<PageBox>>? steps;

    /// <summary>
    /// Where the layout a run lays out again for stays paused after it where it does not go past it (see Lay's held): the
    /// pages after are not laid out with the blocks yet, and their counts are not final.
    /// </summary>
    Checkpoint? pausedBeyond;

    /// <summary>
    /// What the first run of a growing layout laid out where Relayout would have taken it up (see firstRun): its pages, its
    /// checkpoints, its pages as returned, the settings it ended with and the lines its pages took; kept while the runs
    /// after it lay the fields out again, for a change then (see Relayout); null otherwise.
    /// </summary>
    (List<PageBox> Laid, List<Checkpoint> Checkpoints, List<PageBox> Finished, TextSettings Settings, bool[]? Taken)? firstLaid;
    int growth = int.MaxValue;
    bool firstRun;

    /// <summary>How many pages take the final counts at a time for every page a step lays out (see Paginating).</summary>
    const int CountsAtOnce = 64;

    /// <summary>
    /// Whether the flow of a growing layout has ended, its pages taking the final counts a step at a time yet (see Paginating); the pages
    /// of a run that do so now, those outside them standing as the run before finished them (see FinishPages).
    /// </summary>
    bool countsLeft;
    int countsFrom, countsTo = int.MaxValue;

    /// <summary>
    /// Fields of the body that read the pages and came out otherwise in the last layout (a table of contents' page
    /// numbers): the checkpoints on or before the first page and the last that hold one, from which Continue lays them
    /// out with what the pages tell now (not with what the checkpoint knew); null where none wait. And how many such
    /// layouts followed one another (Paginate lays the document out again for fields twice at most).
    /// </summary>
    (Checkpoint At, Checkpoint Through)? refields;
    int fieldPasses;

    /// <summary>Where a checkpoint stands in the flow, to compare with another's.</summary>
    static (int Section, int Block, int Row) Position(Checkpoint c) => (c.Section, c.Block, c.Row);

    /// <summary>
    /// The first and the last page that hold a field of the body whose result came out otherwise (FieldEvaluator.Changed):
    /// those its paragraph stands on; null where one does not stand on any.
    /// </summary>
    static (int First, int Last)? FieldPages(FieldEvaluator fields, List<PageBox> pages)
    {
        var wanted = new HashSet<int>();
        foreach (var field in fields.Changed)
        {
            if (fields.ParagraphOf(field) is not { } paragraph)
                return null;
            wanted.Add(paragraph.Id);
        }
        var (first, last, seen) = (0, 0, new HashSet<int>());
        foreach (var page in pages)
        {
            foreach (var paragraph in page.Paragraphs)
            {
                if (!wanted.Contains(paragraph.Id))
                    continue;
                seen.Add(paragraph.Id);
                (first, last) = (first == 0 ? page.Number : first, page.Number);
            }
            // All found, and none of them the page's last, which may go on on the next page.
            if (seen.Count == wanted.Count && !(page.Paragraphs.Count > 0 && wanted.Contains(page.Paragraphs[^1].Id)))
                break;
        }
        return seen.Count == wanted.Count && first > 0 ? (first, last) : null;
    }

    /// <summary>
    /// Lays out the blocks from a checkpoint (see Relayout) until the run meets the pages laid out before at one of
    /// <paramref name="after"/> (those after the blocks that differ, the first <paramref name="head"/> and the last
    /// <paramref name="tail"/> of them the same), pauses after <paramref name="limit"/> pages, or ends;
    /// <paramref name="held"/> is where a layout before paused, at the place it has after the change, which a run that
    /// does not go past it leaves paused.
    /// </summary>
    Relaid Lay(List<Block> blocks, Checkpoint? from, List<Checkpoint> after, int head, int tail, List<int> ends, int limit, Checkpoint? held)
    {
        var (given, lastSection, footnotes, endnotes, endnoteSeparator) = input!.Value;
        // A header's field that came out empty on some page prints plain on every page (FieldInline.Unmerged): whether it
        // still does after the change shows only on all pages again (found with docx/local/fsf3-e).
        if (from?.Fields is { Emptied.Count: > 0 })
            from = null;
        if (from != null)
        {
            // The fields read the edited blocks (bookmarks' text, sequences) and know of the pages what the checkpoint's did;
            // blocks laid out again as they were (whose notes changed, see Renote) are not edited.
            var (was, now) = (given.Skip(head).Take(given.Count - tail - head).ToList(), blocks.Skip(head).Take(blocks.Count - tail - head).ToList());
            var differing = was.Count == now.Count && was.Zip(now).All(p => ReferenceEquals(p.First, p.Second)) ? [] : was.Concat(now);
            var fields = layout.Evaluator?.For(blocks, differing) ?? new FieldEvaluator(context, blocks);
            var refielding = from == refields?.At;
            // A run laying fields out again knows what the last layout's pages tell (and so do the checkpoints it keeps, see
            // below).
            var knowing = refielding && from.Fields != null && layout.Evaluator is { } latest
                ? latest.Take(null) with { Guessed = from.Fields.Guessed, NewlyEmptied = from.Fields.NewlyEmptied } : from.Fields;
            if (knowing != null)
                fields.Restore(knowing);
            var before = layout.Evaluator;
            layout.Evaluator = fields;
            throughToEnd |= before != null && !fields.ReadsAs(before);
            var run = new Paginator(context, layout, reader)
            {
                EndnoteContinuation = EndnoteContinuation, checkpoints = [], settledCopy = from.State.settled, stopPages = laid, stopSettings = settings,
                knownEnds = ends, stopFinished = finishedPages, waitingNotes = changingNotes.Count > 0 ? changingNotes : null,
                refinish = restoried.Count > 0 ? restoried : null,
                // The run stops only after the last block that differs, and not where the pages after it may read
                // otherwise (see throughToEnd) or headers look back over the pages before theirs (STYLEREF).
                stops = throughToEnd || StoriesLookBack() || before == null ? null : Stops(after),
                pauseAt = limit == int.MaxValue ? null : from.Page + limit, pausedBeyond = held,
            };
            run.Take(from.State, CollectionsMarshal.AsSpan(laid)[..Math.Min(from.Page - 1, laid!.Count)]);
            var pages = run.PaginateOnce(blocks, lastSection, footnotes, endnotes, endnoteSeparator, from);
            var settled = from.State.settled;
            // Objects text goes around settle over several runs, and where they go back and forth between pages they
            // end where the runs' way took them (Settled.Pins, ForcedBreaks): pages from the checkpoint on that have them,
            // before or now, are paginated anew, as the way from a fresh start may end elsewhere.
            var found = Found(pages);
            var kept = !found.Concat(settled.Floats).Any(f => f.Key >= from.Page && f.Value.Count > 0)
                && Settles(found, Bands(pages), settled) && run.reaching.All(r => settled.Pins.TryGetValue(r.Key, out var pin) && pin.Page == r.Value.Page);
            // Fields of the body that read the pages and came out otherwise (a table of contents' page numbers) are laid out
            // again later from the first page that holds one (see refields), twice in a row at most: then they stay as they
            // came out, as Paginate leaves them after its last run.
            var reread = kept && fields.Update(pages);
            var fieldPages = reread && fieldPasses < 2 ? FieldPages(fields, pages) : null;
            if (kept && (!reread || fieldPasses >= 2 || fieldPages != null) && run.StoriesKept() && !fields.Pending
                && (footnotes is not { Count: > 0 } || NotesKept(PageNoteMarks(pages))))
            {
                input = (blocks, lastSection, footnotes, endnotes, endnoteSeparator);
                (laid, sectionEnds) = (run.pages, ends);
                // Where the run paused, the checkpoints after its pause stay, of the pages laid out before, for a run going on
                // from there to meet them, but those up to where a layout paused before after it: the pages after that one
                // are not laid out with the blocks yet, a run meeting the pages before them would leave them so. Where it
                // stopped at or before where a layout paused before, that one stays paused.
                // The checkpoints kept after a run that laid fields out again know what it knew: the pages before them show
                // the fields as it laid them out, which a run from one of them compares the fields with (found with
                // powertools/RP/RP052-Deleted-Para-Mark: a heading taken away and put back, the table of contents before
                // the second run kept the error the run that laid it out again after the first had shown).
                var stop = run.stoppedAt;
                var keptAfter = run.pausedHere ? after.Where(c => Position(c).CompareTo(Position(stop!)) > 0 && (held == null || Position(c).CompareTo(Position(held)) > 0))
                    : stop != null ? after.SkipWhile(c => c != stop) : [];
                // Those before the run's: up to its checkpoint, or up to its place where the list holds a copy of it (see After).
                checkpoints = [.. checkpoints!.TakeWhile(c => c != from && Position(c).CompareTo(Position(from)) < 0), .. run.checkpoints!,
                    .. refielding ? keptAfter.Select(c => c.Knowing(knowing)) : keptAfter];
                paused = run.pausedHere ? stop : stop != null && held != null && Position(stop).CompareTo(Position(held)) <= 0 ? held : null;
                // A run that went on to the end laid out the pages as they now read; one that met the pages before did
                // so with the changed notes laid out (see SameFlow).
                if (!run.pausedHere && stop == null)
                    throughToEnd = false;
                if (!run.pausedHere)
                    changingNotes.Clear();
                // The pages that show the stories read anew are finished with them, also those after a pause.
                restoried.Clear();
                if (refielding)
                    refields = null;
                // From a checkpoint on a page before the first one that holds such a field: a checkpoint stands at the
                // first block boundary of its page, which on that page may come after the field's paragraph (one that began
                // on the page before, found with docx/local/leadbreak-h); at the first one where the field is on page 1.
                if (fieldPages is var (firstPage, lastPage)
                    && (checkpoints.LastOrDefault(c => c.Page < firstPage) ?? (checkpoints is [{ Section: 0, Block: 0, Row: -1 } start, ..] ? start : null)) is { } fieldsAt)
                {
                    refields = (fieldsAt, checkpoints.LastOrDefault(c => c.Page <= lastPage) ?? fieldsAt);
                    fieldPasses++;
                }
                else if (!reread)
                    fieldPasses = 0;
                settings = run.Ended;
                NumberLines(pages, run.taken);
                finishedPages = pages;
                return new Relaid(pages, from.Page, run.pausedHere ? 0 : stop?.Page ?? 0);
            }
        }
        return Anew(blocks, limit);
    }

    /// <summary>The blocks paginated anew, as a document opened with them (so many pages at first where the layout grows, see Paginate).</summary>
    Relaid Anew(List<Block> blocks, int pages)
    {
        var (_, lastSection, footnotes, endnotes, endnoteSeparator) = input!.Value;
        (paused, refields, fieldPasses, throughToEnd) = (null, null, 0, false);
        changingNotes.Clear();
        restoried.Clear();
        settings = new TextSettings();
        layout.Evaluator = null;
        layout.NoteMarks = null;
        return new Relaid(Paginate(blocks, lastSection, footnotes, endnotes, endnoteSeparator, pages), 0, 0);
    }

    /// <summary>
    /// Where <paramref name="blocks"/> differ from <paramref name="given"/> (the same blocks at the beginning and the
    /// end, some replaced, added or taken away between): the last checkpoint before the first block that differs (or
    /// null), and the checkpoints at the blocks after the last one, at the sections and places those blocks have in
    /// <paramref name="blocks"/>.
    /// </summary>
    (Checkpoint? From, List<Checkpoint> After, int Head, int Tail, List<int> Ends, Checkpoint? Held) Changed(List<Block> given, List<Block> blocks)
    {
        var a = CollectionsMarshal.AsSpan(given);
        var b = CollectionsMarshal.AsSpan(blocks);
        var head = 0;
        while (head < a.Length && head < b.Length && ReferenceEquals(a[head], b[head]))
            head++;
        var tail = 0;
        while (tail < a.Length - head && tail < b.Length - head && ReferenceEquals(a[^(tail + 1)], b[^(tail + 1)]))
            tail++;
        // The last section given other properties (see Resection): its first block laid out again as one that differs,
        // the first section anew.
        if (resectioned)
        {
            resectioned = false;
            if (sectionEnds.Count == 0 || sectionEnds[^1] + 1 >= a.Length)
                return (null, [], head, tail, Ends(sectionEnds, blocks, head, tail, given.Count), null);
            var opening = sectionEnds[^1] + 1;
            (head, tail) = (Math.Min(head, opening), Math.Min(tail, a.Length - opening - 1));
        }
        // A note changed (see Renote): the block that refers to it first is laid out again as one that differs.
        if (renoted.Count > 0)
        {
            var refers = Referring(given, renoted);
            changingNotes.UnionWith(renoted.Where(n => !n.Endnote).Select(n => n.Id));
            renoted.Clear();
            if (refers >= 0 && head == a.Length && head == b.Length)
                (head, tail) = (refers, a.Length - refers - 1);
            else if (refers >= 0)
                (head, tail) = (Math.Min(head, refers), Math.Min(tail, a.Length - refers - 1));
        }
        // A header or footer read anew that takes other room on a page (see Restory): the pages are laid out again from
        // before that page is made, on to the end, the first page anew (its first checkpoint stands on it).
        Checkpoint? storyFrom = null;
        if (restoried.Count > 0 && Reroomed() is var reroomed and > 0)
        {
            storyFrom = checkpoints!.LastOrDefault(c => c.Page < reroomed);
            if (storyFrom == null)
                return (null, [], head, tail, sectionEnds, null);
            throughToEnd = true;
        }
        if (head == a.Length && head == b.Length)
            return (storyFrom ?? checkpoints![^1], [], head, 0, sectionEnds, paused);
        var ends = Ends(sectionEnds, blocks, head, tail, given.Count);
        // The first checkpoint, before any block, knows nothing of the blocks; the others may know the block they
        // stand before (the one before looked ahead at it), and the blocks kept with the next one stand where the blocks
        // after them put them (a chain of them goes to the next page where it does not fit): the run begins before the
        // chain the first block that differs ends (found with docx/local/kc12, tk4, tk9: a chain pushed to page 2
        // came back once a block of it was taken away).
        var first = head;
        while (first > 0 && KeptWithNext(given[first - 1]))
            first--;
        // Where the section the first block that differs stands in (the last where blocks were only added after all) ends
        // with other properties now (a break put in, taken away or given others), its pages before that block are laid
        // out otherwise too: the run begins before the section's first block, in the first section anew, whose first
        // checkpoint holds the page as the section's old properties set it up (found with docx/local/kcs-2-2).
        if (given.Count > 0 && Math.Min(first, given.Count - 1) is var last && Place(sectionEnds, last) is var (section, inSection))
        {
            var lastSection = input!.Value.LastSection;
            var (endedBefore, endedNow) = (section < sectionEnds.Count ? ((ParagraphBlock)given[sectionEnds[section]]).EndsSection : lastSection,
                section < ends.Count ? ((ParagraphBlock)blocks[ends[section]]).EndsSection : lastSection);
            if (!ReferenceEquals(endedBefore, endedNow) && !XNode.DeepEquals(endedBefore?.Element, endedNow?.Element))
            {
                if (section == 0)
                    return (null, [], head, tail, ends, null);
                first = last - inSection;
            }
        }
        var at = first < given.Count ? Place(sectionEnds, first) : (Section: int.MaxValue, Block: 0);
        var from = checkpoints!.LastOrDefault(c => c.Section < at.Section || c.Section == at.Section && c.Block < at.Block)
            ?? (checkpoints![0] is { Section: 0, Block: 0 } start ? start : null);
        if (storyFrom != null && from != null && Position(storyFrom).CompareTo(Position(from)) < 0)
            from = storyFrom;
        var after = new List<Checkpoint>();
        // Where a layout paused: as it is before the blocks that differ, moved after them, gone among them.
        var held = paused != null && Index(sectionEnds, given.Count, paused.Section, paused.Block) is { } pausedAt && pausedAt < head ? paused : null;
        foreach (var c in checkpoints!)
        {
            if (Index(sectionEnds, given.Count, c.Section, c.Block) is not { } k || k < given.Count - tail)
                continue;
            var moved = Place(ends, k + blocks.Count - given.Count);
            after.Add(moved == (c.Section, c.Block) ? c : c.At(moved.Section, moved.Block));
            if (c == paused)
                held = after[^1];
        }
        return (from, after, head, tail, ends, held);
    }

    /// <summary>The places of the blocks Paginate was given (see input) that end sections, the paragraphs that hold their breaks, in order.</summary>
    List<int> sectionEnds = [];

    /// <summary>The properties of the document's last section the layout has (see Resection).</summary>
    public SectionProperties? LastSection => input?.LastSection;

    /// <summary>Whether the last section has other properties than it was laid out with (see Resection).</summary>
    bool resectioned;

    /// <summary>
    /// The document's last section given other properties (the body's own w:sectPr, which no block holds): the next
    /// relayout lays it out anew from its first block, the document anew where it has one section.
    /// </summary>
    public void Resection(SectionProperties last)
    {
        if (input is not var (blocks, _, footnotes, endnotes, endnoteSeparator))
            return;
        input = (blocks, last, footnotes, endnotes, endnoteSeparator);
        resectioned = true;
    }

    /// <summary>The places of the blocks that end sections (see sectionEnds).</summary>
    static List<int> Ends(List<Block> blocks)
    {
        var ends = new List<int>();
        for (var k = 0; k < blocks.Count; k++)
        {
            if (blocks[k] is ParagraphBlock { EndsSection: not null })
                ends.Add(k);
        }
        return ends;
    }

    /// <summary>
    /// The places of the blocks that end sections after some blocks were replaced, added or taken away between the
    /// first <paramref name="head"/> and the last <paramref name="tail"/>, which stay: those before as they were, those
    /// between found, those after moved on.
    /// </summary>
    static List<int> Ends(List<int> before, List<Block> blocks, int head, int tail, int count)
    {
        var ends = new List<int>(before.Count);
        foreach (var end in before)
        {
            if (end >= head)
                break;
            ends.Add(end);
        }
        for (var k = head; k < blocks.Count - tail; k++)
        {
            if (blocks[k] is ParagraphBlock { EndsSection: not null })
                ends.Add(k);
        }
        foreach (var end in before)
        {
            if (end >= count - tail)
                ends.Add(end + blocks.Count - count);
        }
        return ends;
    }

    /// <summary>The section a block stands in and its place in it, from the places of the blocks that end sections.</summary>
    static (int Section, int Block) Place(List<int> ends, int block)
    {
        var section = ends.BinarySearch(block);
        if (section < 0)
            section = ~section;
        return (section, block - (section > 0 ? ends[section - 1] + 1 : 0));
    }

    /// <summary>The place among all blocks of a block of a section, or null where the section has none there.</summary>
    static int? Index(List<int> ends, int count, int section, int block)
    {
        if (section > ends.Count)
            return null;
        var start = section > 0 ? ends[section - 1] + 1 : 0;
        var last = section < ends.Count ? ends[section] : count - 1;
        return block >= 0 && start + block <= last ? start + block : null;
    }

    /// <summary>
    /// Whether a header or footer of the pages has a STYLEREF field, which looks back over the pages before its own:
    /// the header's height then depends on them, and so where the text of its page begins.
    /// </summary>
    bool StoriesLookBack() =>
        lookBack ??= laid!.SelectMany(p => new[] { p.Header, p.Footer }).OfType<string>().Distinct(StringComparer.Ordinal)
            .Any(part => context.Package.Exists(part) && context.Load(part).Root is { } root && root.Descendants().Any(e =>
                (e.Name == Wml.W + "instrText" ? e.Value : (string?)e.Attribute(Wml.W + "instr"))?.Contains("STYLEREF", StringComparison.OrdinalIgnoreCase) == true));

    bool? lookBack;

    /// <summary>
    /// Whether the headers and footers of the run's pages that hold fields, laid out again with what the fields know
    /// now, end and begin where the flow had them (NewPage): their fields read the pages (NUMPAGES, STYLEREF) and the
    /// body's text (REF), and where a header ends the body begins (see Relayout).
    /// </summary>
    bool StoriesKept()
    {
        for (var k = 0; k < pages.Count; k++)
        {
            var p = pages[k];
            // Those finished anew for stories read anew stand as they stood: their room was compared then (see Reroomed).
            if (taken?[k] == true || refinished?[k] == true)
                continue;
            if (p is { HeaderBottom: { } bottom, Header: { } header } && Reads(header))
            {
                if (layout.Evaluator != null)
                    layout.Evaluator.Laying = p;
                var again = Story(header, p, null, header: true).Bottom;
                if (layout.Evaluator != null)
                    layout.Evaluator.Laying = null;
                if (again != bottom)
                    return false;
            }
            if (p is { FooterTop: { } top, Footer: { } footer } && Reads(footer) && Story(footer, p, null, header: false).Top != top)
                return false;
        }
        return true;
    }

    /// <summary>Whether a header's or footer's part holds fields.</summary>
    bool Reads(string part) => (reads ??= new(StringComparer.Ordinal)).TryGetValue(part, out var has) ? has
        : reads[part] = context.Package.Exists(part) && context.Load(part).Root?.Descendants().Any(e => e.Name == Wml.W + "fldChar" || e.Name == Wml.W + "fldSimple") == true;

    Dictionary<string, bool>? reads;

    /// <summary>
    /// For a run that lays edited blocks out again (Relayout): the checkpoints of the run before after its own, by
    /// section and block, where it stops once its flow stands as there (SameFlow), or null where it goes on to the
    /// end; that run's pages as laid out and the settings it ended with, which it goes on with from there; the
    /// checkpoint it stopped at.
    /// </summary>
    Dictionary<(int Section, int Block, int Row), Checkpoint>? stops;
    List<PageBox>? stopPages;
    TextSettings? stopSettings;
    Checkpoint? stoppedAt;

    /// <summary>
    /// For a run that lays edited blocks out again or goes on where a growing layout paused: the pages the run before
    /// returned (see finishedPages); the pages this run returned as they were (see PaginateRun), which line numbers count
    /// but do not number again; the places of the blocks that end sections.
    /// </summary>
    List<PageBox>? stopFinished;
    bool[]? taken;
    List<int>? knownEnds;

    /// <summary>The non-blank pages of each section of the run (see PaginateRun), and of the run before, where it goes on from where that paused, which it takes over.</summary>
    Dictionary<int, int>? sectionCounts, stopCounts;

    /// <summary>The pages of this run the run before laid out and finished that it finishes anew, as they show stories read anew (see refinish).</summary>
    bool[]? refinished;

    /// <summary>The pages Paginate or Relayout returned last.</summary>
    List<PageBox>? finishedPages;

    /// <summary>
    /// For a run that lays edited blocks out again: the page from which on it pauses at the first checkpoint it takes, or
    /// null; whether it paused (at stoppedAt, the pages from there on those the run before laid out).
    /// </summary>
    int? pauseAt;
    bool pausedHere;

    /// <summary>
    /// Whether a page comes out finished (see PaginateRun) by itself and the counts of pages: its header and footer hold
    /// no fields but page numbers and counts (PAGE, NUMPAGES, SECTIONPAGES), and line numbers count on no page before
    /// (restarting on every page or none at all); then whether it shows a count (NUMPAGES, SECTIONPAGES). Null where it
    /// depends on other pages. <paramref name="parts"/> holds what the parts were found to hold.
    /// </summary>
    bool? Finished(PageBox page, Dictionary<string, bool?> parts)
    {
        if (page.Section.Element.Child("lnNumType") is { } numbering && (numbering.Number("countBy") ?? 0) >= 1
            && (numbering.Attr("restart") ?? "newPage") != "newPage")
            return null;
        bool? Counts(string? part)
        {
            // A part a change made and undoing took back (on a page laid out before) holds nothing.
            if (part == null || !context.Package.Exists(part))
                return false;
            if (parts.TryGetValue(part, out var known))
                return known;
            bool? counts = false;
            foreach (var e in context.Load(part).Root?.Descendants() ?? [])
            {
                if ((e.Name == Wml.W + "instrText" ? e.Value : e.Name == Wml.W + "fldSimple" ? (string?)e.Attribute(Wml.W + "instr") : null) is not { } instruction
                    || instruction.Trim() is var code && (code.Length == 0 || code.StartsWith('\\')))
                    continue;
                var type = code.Split(' ', 2)[0].ToUpperInvariant();
                if (type is not ("PAGE" or "NUMPAGES" or "SECTIONPAGES"))
                {
                    counts = null;
                    break;
                }
                counts |= type != "PAGE";
            }
            return parts[part] = counts;
        }
        return Counts(page.Header) is { } header && Counts(page.Footer) is { } footer ? header || footer : null;
    }

    /// <summary>
    /// Whether this run's flow stands as a checkpoint's run stood there, value by value (see LayoutValues): the page in
    /// hand and the number of pages, and all else the run carries from block to block, but what it keeps laid out and
    /// its own bookkeeping, and what the fields know. From there on it would lay out what that run did.
    /// </summary>
    bool SameFlow(Checkpoint old)
    {
        var state = old.State;
        if (pages.Count != old.Page || tables.PageArea != state.tables.PageArea || !LayoutValues.Same(page, state.page))
            return false;
        // The notes go by their ids here; a changed one waiting on the page in hand stands otherwise there (see
        // changingNotes).
        if (waitingNotes is { } changed && (pageNotes.Any(changed.Contains) || unitNotes.Any(changed.Contains) || deferredNotes.Any(changed.Contains)
            || splitNote is { } split && changed.Contains(split.Id)))
            return false;
        foreach (var field in flowFields)
        {
            // Within a table the paragraph before it counts only as far as the table as laid out with it, which the
            // previous table holds: its rows read nothing else of it, and after them it is replaced (see PlaceTable).
            if (old.Table != null && field.Name is nameof(previous) or nameof(stylePrevious))
                continue;
            if (!LayoutValues.Same(field.GetValue(this), field.GetValue(state)))
                return false;
        }
        // Paragraphs are numbered from the document's beginning: the flow's lines count from the paragraph in hand, so
        // that blocks added or taken away before do not count.
        if ((paragraphNumber == 0) != (state.paragraphNumber == 0) || flow.Count != state.flow.Count
            || flow.Zip(state.flow).Any(f => !LayoutValues.Same(f.First with { Paragraph = paragraphNumber - f.First.Paragraph },
                f.Second with { Paragraph = state.paragraphNumber - f.Second.Paragraph })))
            return false;
        return layout.Evaluator is not { } fields || old.Fields is not { } then || fields.Knows(then);
    }

    /// <summary>
    /// The fields SameFlow compares as they are: the flow's, not the pages, the lines of the flow and the paragraphs'
    /// count (compared apart), what a run keeps laid out, its bookkeeping and its inputs.
    /// </summary>
    static readonly FieldInfo[] flowFields = typeof(Paginator).GetFields(BindingFlags.Instance | BindingFlags.NonPublic)
        .Where(f => !f.Name.StartsWith('<') && f.Name is not (nameof(pages) or nameof(page) or nameof(flow) or nameof(paragraphNumber) or nameof(tables)
            or nameof(keptLines) or nameof(laidTables) or nameof(pagedDrawings) or nameof(overfull) or nameof(levelledTo)
            or nameof(noteBoxes) or nameof(pagedNotes) or nameof(lineCount) or nameof(storyOwners) or nameof(checkpoints) or nameof(checkpointPage) or nameof(settledCopy) or nameof(fieldsCopy)
            or nameof(input) or nameof(laid) or nameof(settledRun) or nameof(lookBack) or nameof(reads) or nameof(stops) or nameof(stopPages)
            or nameof(stopSettings) or nameof(stoppedAt) or nameof(stopFinished) or nameof(taken) or nameof(knownEnds) or nameof(finishedPages)
            or nameof(sectionEnds) or nameof(paused) or nameof(pauseAt) or nameof(pausedHere) or nameof(refields)
            or nameof(fieldPasses) or nameof(steps) or nameof(growth) or nameof(firstRun) or nameof(firstLaid) or nameof(pausedBeyond) or nameof(renoted) or nameof(changingNotes)
            or nameof(waitingNotes) or nameof(throughToEnd) or nameof(restoried) or nameof(refinish) or nameof(refinished) or nameof(sectionCounts) or nameof(stopCounts) or nameof(countsLeft) or nameof(countsFrom) or nameof(countsTo)))
        .ToArray();

    /// <summary>
    /// Takes a checkpoint before block <paramref name="block"/> of section <paramref name="at"/>, whose id is
    /// <paramref name="id"/>, or within it where it is a table whose placing goes on at a row (<paramref name="table"/>):
    /// of the pages a copy of the one in hand; none where the flow refers to an earlier page (a stack of frames or notes
    /// kept there).
    /// </summary>
    void Keep(int at, int block, int id, TableRun? table = null)
    {
        if (!ReferenceEquals(page, pages[^1]) || frameStack is { } stack && !ReferenceEquals(stack.Page, page)
            || keptNotes is { } kept && !ReferenceEquals(kept.Page, page))
            return;
        checkpointPage = page!.Number;
        var state = new Paginator(context, layout, reader) { EndnoteContinuation = EndnoteContinuation };
        state.Take(this, []);
        state.settled = settledCopy ??= settled.Copy();
        if (layout.Evaluator != null)
            fieldsCopy = layout.Evaluator.Take(fieldsCopy);
        checkpoints!.Add(new Checkpoint(page.Number, at, block, id, state, fieldsCopy, table));
    }

    /// <summary>
    /// Takes over another run's flow as it stands: as its pages copies of <paramref name="earlier"/> and of the page in
    /// hand (what refers to that page refers to its copy), its collections copied and the lines of its flow (their
    /// space after changes), the rest as it is but for its closures: the one over the column goes over this run's, and
    /// PaginateOnce gives this run its own BreakUnseen. The paragraphs, tables and notes a run keeps laid out are not
    /// taken: they are laid out again the same.
    /// </summary>
    void Take(Paginator source, ReadOnlySpan<PageBox> earlier)
    {
        if (source.floatingRests.Count > 0 || source.mergedDown.Count > 0)
            throw new InvalidOperationException("A flow with parts of tables in hand cannot be taken over.");
        var current = source.page?.Copy();
        PageBox Copied(PageBox p) => ReferenceEquals(p, source.page) ? current! : throw new InvalidOperationException("The flow refers to a page before the one in hand.");
        // The pages before the one in hand are done: the run reads them but does not change them.
        pages.Clear();
        pages.AddRange(earlier);
        if (current != null)
            pages.Add(current);
        page = current;
        tables.PageArea = source.tables.PageArea;
        (section, sectionIndex, behind, column, y, columnEmpty, columnTop) =
            (source.section, source.sectionIndex, source.behind, source.column, source.y, source.columnEmpty, source.columnTop);
        flow.Clear();
        flow.AddRange(source.flow.Select(f => f with { }));
        (balanced, sectionBreakAfter, sectionShown, breakPage, columnBroken) = (source.balanced, source.sectionBreakAfter, source.sectionShown, source.breakPage, source.columnBroken);
        passedOver.Clear();
        passedOver.AddRange(source.passedOver);
        (paragraphNumber, top, pendingAfter, documentEnd, pendingOwnAfter) = (source.paragraphNumber, source.top, source.pendingAfter, source.documentEnd, source.pendingOwnAfter);
        (previous, stylePrevious) = (source.previous, source.stylePrevious);
        frameStack = source.frameStack is { } stack ? stack with { Page = Copied(stack.Page) } : null;
        frameLines.Clear();
        frameLines.UnionWith(source.frameLines);
        begins.Clear();
        begins.AddRange(source.begins);
        (beginsPage, bandedAnew) = (source.beginsPage, source.bandedAnew);
        continuedEndnotes = source.continuedEndnotes;
        settled = source.settled;
        settings = source.settings with { ColumnWidth = source.settings.ColumnWidth != null ? OwnColumn() : null, BreakUnseen = null };
        Copy(reaching, source.reaching);
        Copy(heldInTable, source.heldInTable);
        (endnotesFrom, nextContinuous, chapter, columnsRightToLeft, footnotes) = (source.endnotesFrom, source.nextContinuous, source.chapter, source.columnsRightToLeft, source.footnotes);
        Copy(storyOwners, source.storyOwners);
        pageNotes.Clear();
        pageNotes.AddRange(source.pageNotes);
        (notesHeight, noteSection, noteColumn, notedPage, filled) = (source.notesHeight, source.noteSection, source.noteColumn, source.notedPage, source.filled);
        (spare, columnedPage) = (source.spare, source.columnedPage);
        (splitNote, carried, carriedHere, bodyEnd) = (source.splitNote, source.carried, source.carriedHere, source.bodyEnd);
        keptNotes = source.keptNotes is { } kept ? kept with { Page = Copied(kept.Page) } : null;
        unitNotes.Clear();
        unitNotes.AddRange(source.unitNotes);
        notesYield = source.notesYield;
        deferredNotes.Clear();
        deferredNotes.AddRange(source.deferredNotes);
        (tableKept, previousTable) = (source.tableKept, source.previousTable);
        (openBox, levelled) = (source.openBox, source.levelled);

        static void Copy<TKey, TValue>(Dictionary<TKey, TValue> to, Dictionary<TKey, TValue> from) where TKey : notnull
        {
            to.Clear();
            foreach (var (key, value) in from)
                to[key] = value;
        }
    }

    /// <summary>
    /// Whether a drawing is placed above its paragraph or line: a negative offset from it, or its effect extent above reaching higher
    /// than its offset (a picture turned or tilted at the top of its paragraph, measured with a picture turned by 30 degrees placed at
    /// its paragraph's top: Word has the paragraph before it go round it, where it first stood), or its distance from the text above
    /// doing so (measured with rectangles 3.6 and 10 pt apart from the text at their paragraph's top, wrapped square and top and bottom).
    /// </summary>
    bool Above(XElement anchor) =>
        anchor.Element(Docx.Drawings.Wp + "positionV") is { } position && (string?)position.Attribute("relativeFrom") is "paragraph" or "line"
        && double.TryParse(position.Element(Docx.Drawings.Wp + "posOffset")?.Value, System.Globalization.NumberStyles.Float,
            System.Globalization.CultureInfo.InvariantCulture, out var offset)
        && offset / 12700 < Math.Max(0, Room(anchor, 0, 0).T + (context.Profile.OpenDocument ? 0 : new DrawingBox(anchor).Distance.Top));

    /// <summary>
    /// The drawings of this run placed above their paragraphs, wrapped top and bottom, over lines before them on the
    /// page, where they stand: Word leaves them there and takes the lines below them (measured with docx/local/npo-*,
    /// npe-*: a rectangle 0.5 to 5 pt above its paragraph over the line before, of text or empty, stays where the
    /// paragraph stood, the line below it, in modes 14 and 15; LibreOffice's extras-layout/fdo43573-2-min: a picture
    /// 0.91 pt above an empty paragraph, the empty one before it below the picture). Settled as pins (Settled.Pins).
    /// </summary>
    readonly Dictionary<XElement, (int Page, double X, double Y)> reaching = new(ReferenceEqualityComparer.Instance);

    /// <summary>A table's own drawings held where its first layout put them, the table below them (see PlaceTable).</summary>
    readonly Dictionary<XElement, (int Page, double X, double Y)> heldInTable = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The area a floating object keeps free of text (catalog: drawing.wrap): its box with the effect extents and the
    /// distances around it; square wrapping keeps the box, top and bottom the whole width, tight and through wrapping
    /// the wrap polygon's width beside each line's text with the distances left and right of it.
    /// </summary>
    public sealed record Exclusion(double Left, double Top, double Right, double Bottom, bool TopAndBottom, string Side)
    {
        /// <summary>The wrap polygon on the page (tight and through wrapping), or null for the box.</summary>
        public (double X, double Y)[]? Polygon { get; init; }

        /// <summary>The drawing's element, which finds the same object again in the next run.</summary>
        public XElement? Source { get; init; }

        /// <summary>
        /// What tables of an OpenDocument text do that meet it: begin "below" it, begin right of it for one at the "left", end left of it for
        /// one at the "right"; null where they stand as if it were not there.
        /// </summary>
        public string? Tables { get; init; }

        public double DistanceLeft { get; init; }

        /// <summary>A wrap polygon's distances from the text above and below it (distT, distB), see Room.</summary>
        public double DistanceTop { get; init; }
        public double DistanceBottom { get; init; }
        public double DistanceRight { get; init; }

        /// <summary>Whether the area is a text frame's (w:framePr).</summary>
        public bool Frame { get; init; }

        /// <summary>
        /// Whether the area is a floating drawing's that reaches into a line only where it reaches the line's text (see Room and
        /// LayoutProfile.DrawingsReachText).
        /// </summary>
        public bool ReachesText { get; init; }

        /// <summary>Whether the area is a drop cap's (w:framePr w:dropCap drop), whose room moves the first line beside it (LineRoom.DropCap).</summary>
        public bool DropCap { get; init; }

        /// <summary>Whether the area is a floating table's of the header or footer.</summary>
        public bool Story { get; init; }

        /// <summary>The block a floating table stands with (the one after it), whose space after counts against it before Word 2013.</summary>
        public Block? Anchor { get; init; }

        /// <summary>Whether the area is a text frame's standing with the text (w:vAnchor text), not on the page.</summary>
        public bool WithText { get; init; }

        /// <summary>The narrowest room beside the area that takes text (see FrameRoom), or 0 for any.</summary>
        public double NarrowestRoom { get; init; }

        /// <summary>The floating table whose area it is, where the lines before it go around it (see PlaceFloatingTable), else null.</summary>
        public Block? Banded { get; init; }

        /// <summary>The first block whose lines go around a floating table standing with the text after them (see Banded), and where it began on the page.</summary>
        public (Block Block, double Y)? From { get; init; }

        /// <summary>
        /// Whether text goes right of the area where its wrapText "left" leaves no room left of it (before Word 2013;
        /// measured with docx/local/wsd-14, wsd2-14: a rectangle at the column's left edge has the lines beside it on
        /// its right, from Word 2013 on below it, wsd-15; one wrapped "right" at the right edge has none on its left).
        /// </summary>
        public bool OtherSide { get; init; }
    }

    Exclusion? ExclusionOf(PlacedDrawing drawing) => ExclusionOf(drawing, own: false);

    /// <summary>
    /// How far a drawing keeps the text around it off its box besides its distances, left, above, right and below (pt): its effect
    /// extents; a VML shape with a line or turned (Vml.LineReachBox, Vml.TurnedReachBox) every pixel of 0.75 pt it touches with
    /// it, counted from where its offset starts (measured with rectangles, ovals, groups and text boxes 97.5 to 102 pt wide at 97.5 to
    /// 201 pt with lines of 0.25 to 6 pt, on both sides and below, in cells, modes 12 and 15: a 2.5 pt line takes 1.25 to 1.8 pt;
    /// turned ones by 30 to 330 degrees; extras-ooxmlexport/n592908-frame), and those its shadow touches, with the shadow's line
    /// where the shape's is thicker than 1 pt (measured with shadows of 2, 4 and 6 pt and lines of 0.75 to 4.5 pt).
    /// </summary>
    internal static (double L, double T, double R, double B) Room(XElement element, double width, double height)
    {
        var effect = new DrawingBox(element).Effect;
        var turned = Docx.Vml.TurnedSides(element);
        var line = Docx.Vml.LineReach(element) ?? Docx.Vml.TurnedReach(element);
        if ((line ?? turned) is not { } reach || line == null && Math.Max(Math.Max(Math.Abs(reach.L), Math.Abs(reach.T)), Math.Max(Math.Abs(reach.R), Math.Abs(reach.B))) < 1e-6)
            return effect;
        double At(string position) => double.TryParse(element.Element(Docx.Drawings.Wp + position)?.Element(Docx.Drawings.Wp + "posOffset")?.Value,
            System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var offset) ? offset / 12700 : 0;
        // Out from an edge in the direction the numbers grow in, the edge's own place and how far beyond it.
        static double Side(double edge, double beyond, double shape, double shadow)
        {
            var whole = Math.Ceiling((edge + beyond) / 0.75 - 0.01) * 0.75 - edge;
            var half = beyond - shape;
            return shadow <= 0 ? whole : Math.Max(whole, half > 0.5 + 1e-6 ? Math.Ceiling((edge + shape + shadow + half) / 0.75 - 0.01) * 0.75 - edge
                : Math.Round((edge + shape + shadow) / 0.75, MidpointRounding.AwayFromZero) * 0.75 - edge);
        }
        var (x, y) = (At("positionH"), At("positionV"));
        var own = turned ?? default;
        return (Side(-x, reach.L, own.L, effect.Left), Side(-y, reach.T, own.T, effect.Top),
            Side(x + width, reach.R, own.R, effect.Right), Side(y + height, reach.B, own.B, effect.Bottom));
    }

    /// <param name="own">Whether the text of the header, footer or note the drawing belongs to is asked for, not the page's.</param>
    Exclusion? ExclusionOf(PlacedDrawing drawing, bool own)
    {
        var element = drawing.Drawing;
        var box = new DrawingBox(element);
        // Of OpenDocument texts those in cells of the page's text leave the text around the table alone, those of headers, footers and notes
        // that flow with the text there the page's (measured with LibreOffice), and all of them in files with the wrapping of old. What only
        // holds the room of a margin for other programs has no effect here (see RoomOf).
        if (!box.Wraps || element.Attribute(Wml.Own + "margin") != null || (drawing.Part == context.MainPart ? box.LeavesCell : (string?)element.Attribute(Wml.Own + "stays") is { } stays
            && (stays == "text" || context.Profile.FormerWrapping && !own)))
            return null;
        var (el, et, er, eb) = Room(element, drawing.Width, drawing.Height);
        var (dl, dt, dr, db) = box.Distance;
        if (PolygonArea(context.Profile, element, box, drawing.X, drawing.Y, drawing.Width, drawing.Height) is { } area)
            return area;
        return new Exclusion(drawing.X - el - dl, drawing.Y - et - dt, drawing.X + drawing.Width + er + dr, drawing.Y + drawing.Height + eb + db,
            box.TopAndBottom, box.Side)
            {
                Source = element, OtherSide = box.Side == "left" && context.Profile.WrapsLeftOnOtherSide, DistanceLeft = el + dl, DistanceRight = er + dr,
                ReachesText = context.Profile.DrawingsReachText,
                Tables = (string?)element.Attribute(Wml.Own + "tables"),
            };
    }

    /// <summary>The area a drawing with a wrap polygon keeps the text beside it from, where it stands; null for one without.</summary>
    internal static Exclusion? PolygonArea(LayoutProfile profile, XElement element, DrawingBox box, double x, double y, double width, double height)
    {
        // Tight and through wrapping follow the wrap polygon, in 21600ths of the drawing's extent (measured with
        // docx/generated/wrap-types: text beside an oval and a triangle starts the right distance from the polygon).
        if (box.Polygon is not { } points)
            return null;
        {
            var (dl, dt, dr, db) = box.Distance;
            var onPage = points.Select(p => (x + p.X * width, y + p.Y * height)).ToArray();
            // The polygon turns with its shape, about the extent's centre (found by agent BF in Word's PDF of
            // docx/external/libreoffice/writerfilter-dmapper/tdf143208_wrapTight: a moon turned by 90 degrees has the
            // text along its turned outline, 80.5 -> 99.9 %).
            var xfrm = element.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Elements().FirstOrDefault()?
                .Elements().FirstOrDefault(e => e.Name.LocalName is "spPr" or "grpSpPr")?.Element(Ns.A + "xfrm");
            if (double.TryParse((string?)xfrm?.Attribute("rot"), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var rot) && rot % 21600000 != 0)
            {
                var (cos, sin) = (Math.Cos(rot / 60000 * Math.PI / 180), Math.Sin(rot / 60000 * Math.PI / 180));
                var (cx, cy) = (x + width / 2, y + height / 2);
                onPage = onPage.Select(p => (cx + cos * (p.Item1 - cx) - sin * (p.Item2 - cy), cy + sin * (p.Item1 - cx) + cos * (p.Item2 - cy))).ToArray();
            }
            return new Exclusion(onPage.Min(p => p.Item1) - dl, onPage.Min(p => p.Item2) - dt, onPage.Max(p => p.Item1) + dr, onPage.Max(p => p.Item2) + db, false, box.Side)
            {
                DistanceTop = dt,
                DistanceBottom = db,
                Polygon = onPage,
                DistanceLeft = dl,
                DistanceRight = dr,
                Source = element,
                OtherSide = box.Side == "left" && profile.WrapsLeftOnOtherSide,
                ReachesText = profile.DrawingsReachText,
                Tables = (string?)element.Attribute(Wml.Own + "tables"),
            };
        }
    }

    /// <summary>Whether blocks of the text's flow stand before the one at <paramref name="index"/>: all but frames, also
    /// tables in frames (floating tables of w:tblpPr count: docx/external/libreoffice/core-layout/
    /// floattable-next-leaf-in-section, the empty paragraph after one anchored to the text, ending the section, takes
    /// no line).</summary>
    static bool FlowBefore(List<Block> blocks, int index) =>
        blocks.Take(index).Any(b => b is ParagraphBlock { Format.Frame: null } || b is TableBlock { Table.Format.Framed: false });

    /// <summary>A paragraph's drawings anchored before its first page or column break.</summary>
    static List<AnchorInline> FirstPartAnchors(ParagraphBlock paragraph)
    {
        var anchors = new List<AnchorInline>();
        foreach (var inline in paragraph.Content)
        {
            if (inline is BreakInline { Type: "page" or "column" })
                break;
            if (inline is AnchorInline { Page: null } anchor)
                anchors.Add(anchor);
        }
        return anchors;
    }

    /// <summary>The height of a placed drawing with its effect extents above and below it.</summary>
    static double ExtentHeight(PlacedDrawing drawing)
    {
        var (_, top, _, bottom) = new DrawingBox(drawing.Drawing).Effect;
        return drawing.Height + top + bottom;
    }

    /// <summary>The leftmost and rightmost points of a polygon between two heights, or null where it does not reach.</summary>
    static (double Min, double Max)? Span((double X, double Y)[] polygon, double top, double bottom)
    {
        double? min = null, max = null;
        void Take(double x)
        {
            min = min is { } m ? Math.Min(m, x) : x;
            max = max is { } n ? Math.Max(n, x) : x;
        }
        for (var i = 0; i < polygon.Length; i++)
        {
            var (a, b) = (polygon[i], polygon[(i + 1) % polygon.Length]);
            if (a.Y >= top && a.Y <= bottom)
                Take(a.X);
            // Where the edge crosses the band's top and bottom.
            foreach (var y in (double[])[top, bottom])
            {
                if ((a.Y - y) * (b.Y - y) < 0)
                    Take(a.X + (b.X - a.X) * (y - a.Y) / (b.Y - a.Y));
            }
        }
        return min is { } lo && max is { } hi ? (lo, hi) : null;
    }

    /// <summary>
    /// The floating objects of the current page this run knows: those placed so far where they stand now, the others
    /// where the run before placed them.
    /// </summary>
    List<Exclusion> PageExclusions()
    {
        var placed = page!.Drawings.Select(ExclusionOf).OfType<Exclusion>().Concat(page.FloatingTables).ToList();
        var list = settled.Floats.TryGetValue(page.Number, out var before)
            ? before.Where(e => !placed.Any(p => ReferenceEquals(p.Source, e.Source) && e.Source != null)
                && !(context.Profile.FormerWrapping && e.Source != null)).ToList()
            : [];
        foreach (var exclusion in placed)
        {
            if (!list.Any(e => Math.Abs(e.Left - exclusion.Left) < 0.01 && Math.Abs(e.Top - exclusion.Top) < 0.01))
                list.Add(exclusion);
        }
        return list;
    }

    /// <summary>
    /// The room a line has beside the floating objects: the column less every object its box overlaps, keeping the
    /// sides the object's wrapText allows; where none is left, how far down the line must go.
    /// </summary>
    internal static LineRoom Room(List<Exclusion> exclusions, double paragraphTop, LineSlot slot, double columnLeft, double columnWidth)
    {
        var lineTop = paragraphTop + slot.Offset;
        var height = slot.Height;
        var segments = new List<(double Start, double End)> { (Math.Min(0, slot.Outermost ?? 0), columnWidth) };
        var skipTo = 0.0;
        // A line beside objects without room left tries again below the first of them to end (measured with
        // docx/local/td-1: a paragraph below a table on the right and beside one moved below it stands right of the
        // second as soon as the first ends), beside one wrapped along its polygon a line further down (ub-1 to ub-5,
        // ub-7: below a shape wrapped through or tight the first line stands on the paragraph's line pitch, square
        // right at its bottom, ub-6), also where one without polygon ends sooner (measured with LibreOffice's
        // extras-ooxmlexport/tdf38575_fullWidthLine: the header's picture, wrapped through, reaches into the column and a
        // floating table takes the rest; the lines after it stand on the pitch of those before, wherever the table ends).
        var (nextBottom, lineDown) = (double.MaxValue, false);
        var (beside, tight) = (false, true);
        double? dropCap = null, over = null;
        // The object furthest to the right, and whether another one with text at both sides reaches into it.
        (double Left, double Right, double Bottom, bool Both, bool Shared)? last = null;
        foreach (var e in exclusions)
        {
            // Objects beside the column leave it alone, also those kept free above and below (measured with
            // docx/external/libreoffice/extras-layout/fdo43573-2-min: an image wrapped top and bottom in the left column
            // of a page, the right column's text beside it); an empty frame at its edge does not
            // (extras-ooxmlexport/fdo78904). From Word 2013 on a drawing reaches into a line where it reaches its text, from
            // the line's top to the bottom of its text: not into what more than single spacing adds below the text (measured
            // with docx/local/wbd-*: Calibri 11 pt spaced 1.08, 1.15 and 1.5 times, a picture wrapped square whose top
            // reaches 1, 2 and 6 pt up into a line leaves it whole, 2, 3 and 9 pt not; into a line spaced once already 0.5
            // pt; its bottom 0.5 pt down into a line's top at every spacing; npe-15-*: a rectangle wrapped top and bottom
            // 0.9 and 5 pt above its paragraph, within what the empty line before it, spaced 1.5 times, has below its text,
            // leaves that line above it); before, the whole line counts (npe-14-*: that line goes below the rectangle; fmw-a,
            // fmw-f; LibreOffice's extras-layout/fdo43573-2-min).
            // The space before a paragraph's first line counts with it, before Word 2013 not beside an object wrapped along its polygon.
            var above = e.Polygon == null || e.ReachesText ? slot.Above : 0;
            var top = lineTop - above;
            var reach = (e.ReachesText ? Math.Min(height, slot.TextBottom) : height) + above;
            if (top >= e.Bottom - 0.01 || top + reach <= e.Top + 0.01 || e.Right < columnLeft - 0.01 || e.Left > columnLeft + columnWidth + 0.01)
                continue;
            nextBottom = Math.Min(nextBottom, e.Bottom - paragraphTop);
            lineDown |= e.Polygon != null;
            var (l, r) = (e.Left - columnLeft, e.Right - columnLeft);
            // A wrap polygon keeps free what of it lies beside the line's text.
            if (e.Polygon != null)
            {
                // Its distances above and below widen the line's band (found by agents AG and CD in Word's PDFs: LibreOffice's
                // extras-ooxmlexport/tdf143219ContourWrap_glow_rotate, wrapped through 8.95 pt above and 9 pt below, 19 line
                // starts within 0.2 pt).
                if (Span(e.Polygon, top + (above > 0 ? 0 : slot.TextTop) - e.DistanceBottom, lineTop + slot.TextBottom + e.DistanceTop) is not { } span)
                    continue;
                (l, r) = (span.Min - e.DistanceLeft - columnLeft, span.Max + e.DistanceRight - columnLeft);
            }
            beside = true;
            tight &= e.Polygon != null;
            if (e.DropCap)
                dropCap = Math.Max(dropCap ?? 0, r);
            // Objects kept free above and below, and after a break with w:clear those of the side it clears (an
            // object on the left half of the column is on the left), take the whole line: it moves below them.
            var center = (e.Left + e.Right) / 2 - columnLeft;
            if (e.TopAndBottom || slot.Clear == "all" || slot.Clear == "left" && center < columnWidth / 2 || slot.Clear == "right" && center >= columnWidth / 2)
            {
                segments.Clear();
                skipTo = Math.Max(skipTo, e.Bottom - paragraphTop);
                continue;
            }
            if (slot.Outermost != null)
            {
                var both = e.Side is not ("left" or "right");
                var shared = last is { } other && both && other.Both && l < other.Right - 0.05 && r > other.Left + 0.05;
                last = last is { } known && known.Right >= r ? known with { Shared = known.Shared || shared } : (l, r, e.Bottom - paragraphTop, both, shared);
            }
            var next = new List<(double Start, double End)>();
            foreach (var (start, end) in segments)
            {
                var before = (start, Math.Min(end, l));
                var after = (Math.Max(start, r), end);
                // What is narrower than a twip is no room for LibreOffice, which counts in them (measured: an empty line beside a frame as wide as
                // the text goes below it, beside one a twip or 0.2 mm narrower it does not).
                var none = slot.Outermost != null && Math.Max(0, before.Item2 - before.start) + Math.Max(0, after.end - after.Item1) < 0.025;
                var keepBefore = !none && before.Item2 > before.start;
                var keepAfter = !none && after.end > after.Item1;
                // The room beside a frame counts as if it stood a twip further left (see FrameRoom).
                if (e.NarrowestRoom > 0)
                {
                    keepBefore &= before.Item2 - before.start - 0.05 >= e.NarrowestRoom - 0.001;
                    keepAfter &= after.end - after.Item1 + 0.05 >= e.NarrowestRoom - 0.001;
                }
                switch (e.Side)
                {
                    case "left": keepAfter = e.OtherSide && !keepBefore; break;
                    case "right": keepBefore = false; break;
                    case "largest":
                        if (keepBefore && keepAfter)
                        {
                            if (before.Item2 - before.start >= after.end - after.Item1) keepAfter = false;
                            else keepBefore = false;
                        }
                        break;
                }
                if (r <= start || l >= end)
                {
                    next.Add((start, end));
                    continue;
                }
                if (slot.Outermost is { } place && place > start - 0.05 && place < r - 0.05 && (l < place + 0.05 || !keepBefore))
                    over = Math.Max(over ?? 0, r);
                if (keepBefore) next.Add(before);
                if (keepAfter) next.Add(after);
            }
            segments = next;
        }
        // Where the line tries again when its room is too narrow: below the first object beside it to end.
        // LibreOffice goes below the one furthest to the right where they leave nothing at all, also when another one ends before
        // it (measured, but not for objects over each other that both have text at either side).
        if (skipTo == 0 && nextBottom < double.MaxValue)
            skipTo = last is { Shared: false } final && segments.TrueForAll(s => s.End - s.Start < 0.1) ? final.Bottom : lineDown ? slot.Offset + slot.Height : nextBottom;
        return new LineRoom(segments, skipTo) { Tight = beside && tight, DropCap = dropCap, Over = over };
    }

    /// <summary>
    /// The narrowest room beside a text frame that takes text: before Word 2013 an inch, counted as if the frame stood a
    /// twip further left (measured with docx/local/frw-*, frx-*, fry-*: 1441 twips between the left margin and a frame's
    /// hSpace take text, 1440 not, 1439 between its hSpace and the right margin, 1438 not, whatever the frame's width,
    /// its hSpace and the margins, in modes 12 and 14; hfs-12-*: beside the frames of headers too), from then on any
    /// room its line's first word fits in (hfs-15-*: "The body" in 62.65 pt left of a frame; see
    /// ParagraphLayout.MinimumSegment).
    /// </summary>
    double FrameRoom => context.Profile.FrameRoomFromInch ? 72 : 0;

    /// <param name="from">The checkpoint the run goes on from (see Resume), or null for the run from the beginning.</param>
    List<PageBox> PaginateOnce(List<Block> blocks, SectionProperties lastSection, Dictionary<string, List<Block>>? footnotes = null,
        List<(int Section, List<Block> Blocks)>? endnotes = null, List<Block>? endnoteSeparator = null, Checkpoint? from = null)
    {
        // The paragraphs this run lays out ask it whether their page breaks go unseen (a story's run in between asks
        // its own).
        var outer = settings.BreakUnseen;
        settings = settings with { BreakUnseen = BreakUnseen };
        try
        {
            return PaginateRun(blocks, lastSection, footnotes, endnotes, endnoteSeparator, from);
        }
        finally
        {
            settings = settings with { BreakUnseen = outer };
        }
    }

    List<PageBox> PaginateRun(List<Block> blocks, SectionProperties lastSection, Dictionary<string, List<Block>>? footnotes,
        List<(int Section, List<Block> Blocks)>? endnotes, List<Block>? endnoteSeparator, Checkpoint? from)
    {
        this.footnotes = footnotes;
        pagedDrawings = context.Profile.PagedDrawings
            ? blocks.OfType<ParagraphBlock>().SelectMany(p => p.Content).OfType<AnchorInline>().Where(a => a.Page != null).GroupBy(a => a.Page!.Value).ToDictionary(g => g.Key, g => g.ToList())
            : null;
        // The pages of this run so far, which the fields of a header look back into (STYLEREF).
        if (layout.Evaluator != null)
            layout.Evaluator.Current = pages;
        // Each section's properties are given at its end.
        var sections = new List<(List<Block> Blocks, SectionProperties Properties)>();
        var starts = 0;
        foreach (var end in knownEnds ?? Ends(blocks))
        {
            sections.Add((blocks.GetRange(starts, end + 1 - starts), ((ParagraphBlock)blocks[end]).EndsSection!));
            starts = end + 1;
        }
        sections.Add((starts == 0 ? blocks : blocks.GetRange(starts, blocks.Count - starts), lastSection));
        // Pages for the endnotes alone are a section without any text of its own.
        if (endnotes is { Count: > 0 } && lastSection.NotePages is { } notePages)
            sections.Add(([], notePages));
        // What sections have from the ones before them (see below) and which section names each story first are given
        // anew in each run: the sections may have changed since an earlier run gave them (a break taken away left the
        // last section with the first one's footer, found with docx/local/ifw-a-14).
        foreach (var (_, own) in sections)
            own.Uninherit();
        storyOwners.Clear();
        // The headers and footers are read in the order of their sections, so that their blocks' ids do not follow the
        // order of the pages they are first laid out on (a growing layout finishes pages step by step, see Paginate);
        // within a section in Word's order of its stories, in which their lists count on (see ModelReader.Story). Read
        // before in another order where that counts (sections came or went since), they are read anew in this one, and
        // the pages that show them finished anew.
        var storyParts = new List<string>();
        foreach (var own in sections.SelectMany(s => Styles(s.Properties)))
        {
            var order = new[] { own.Headers.GetValueOrDefault("even"), own.Headers.GetValueOrDefault("default"), own.Footers.GetValueOrDefault("even"),
                own.Footers.GetValueOrDefault("default"), own.Headers.GetValueOrDefault("first"), own.Footers.GetValueOrDefault("first") };
            foreach (var part in order.OfType<string>().Concat(own.Headers.Values).Concat(own.Footers.Values))
            {
                if (storyOwners.TryAdd(part, own))
                    storyParts.Add(part);
            }
        }
        if (reader?.Order(storyParts) is { Count: > 0 } reordered)
        {
            refinish = new HashSet<string>(refinish ?? [], StringComparer.OrdinalIgnoreCase);
            var gone = new HashSet<ParagraphBlock>(ReferenceEqualityComparer.Instance);
            foreach (var (part, before) in reordered)
            {
                refinish.Add(part);
                foreach (var block in before)
                    Paragraphs(block, gone);
            }
            layout.Forget(gone);
        }
        // A section without a header or footer of a type has the previous section's (ISO/IEC 29500 17.10.5).
        for (var s = 1; s < sections.Count; s++)
        {
            var (before, own) = (sections[s - 1].Properties, sections[s].Properties);
            foreach (var (type, part) in before.Headers)
            {
                if (own.Headers.TryAdd(type, part))
                    own.InheritedHeaders.Add(type);
            }
            foreach (var (type, part) in before.Footers)
            {
                if (own.Footers.TryAdd(type, part))
                    own.InheritedFooters.Add(type);
            }
        }

        for (var s = from?.Section ?? 0; s < sections.Count; s++)
        {
            var (sectionBlocks, properties) = sections[s];
            sectionIndex = s;
            // Vertical text is laid out on the page turned a quarter (catalog: paragraph.bidi).
            if (properties.Vertical)
                properties = properties.Turned();
            // A run resumed from a checkpoint goes on in the section the checkpoint was taken in.
            if (from == null || s > from.Section)
            {
                StartSection(properties, s == 0);
                // Below columns with notes at their feet there is no room on their page (measured with LibreOffice).
                if (filled && page!.Number == notedPage && !(sectionBlocks.Count > 0 && sectionBlocks[0] is ParagraphBlock begins && (begins.Format.PageBreakBefore == true || LeadingBreak(begins) is { Type: "page" }
                    || s == sections.Count - 1 && sectionBlocks.Count == 1 && begins is { Content.Count: 0, Format: { LineRule: "exact", Line: <= 20 } })))
                {
                    NewPage(section);
                    (columnEmpty, top) = (true, Top.Break);
                }
                filled = false;
            }
            nextContinuous = s + 1 < sections.Count && sections[s + 1].Properties.Start == "continuous";
            if (from == null || s > from.Section)
                levelled = Levels(sectionBlocks, section, sections.ElementAtOrDefault(s + 1).Properties) ? Level(sectionBlocks) : null;
            // Endnotes follow the document's last paragraph, after their separator, or each section's where the
            // settings put them at the end of sections (w:endnotePr/w:pos sectEnd), unless the section has none
            // (w:noEndnote; catalog: note.endnotes): after the text of the paragraph that ends the section, an empty
            // one taking no line before them (measured with docx/local/fnpages-c and -e).
            var atSectionEnds = context.Settings.Child("endnotePr").Child("pos").Val() == "sectEnd" && properties.Element.Child("noEndnote").OnOff() != true;
            var due = endnotes?.Where(n => n.Section >= endnotesFrom && (s == sections.Count - 1 || atSectionEnds && n.Section <= s)).ToList();
            var emptyEnd = due is { Count: > 0 } && sectionBlocks.Count > 0 && sectionBlocks[^1] is ParagraphBlock { EndsSection: not null } end
                && end.Content.All(c => c is BookmarkInline or PermissionInline);
            documentEnd = s == sections.Count - 1 && due is not { Count: > 0 } && sectionBlocks.Count > 0 ? sectionBlocks[^1] : null;
            // A checkpoint knows the block it stands before (the one before looked ahead at it), but for the first, which
            // stands before all of them.
            if (from != null && s == from.Section && (from.Section, from.Block) != (0, 0) && (from.Block >= sectionBlocks.Count || sectionBlocks[from.Block].Id != from.Id))
                throw new ArgumentException("The checkpoint's block is not where the blocks have it.", nameof(from));
            for (var i = from != null && s == from.Section ? from.Block : 0; i < sectionBlocks.Count - (emptyEnd ? 1 : 0); i++)
            {
                // A run resumed within a table takes up its placing at the checkpoint's row (see PlaceTable).
                var within = from?.Table is { } run && s == from.Section && i == from.Block ? run : null;
                // A checkpoint on each page, before the first block placed there that no parts of floating tables wait for.
                if (checkpoints != null && page!.Number != checkpointPage && floatingRests.Count == 0 && within == null)
                {
                    // A run laying edited blocks out again stops where its flow stands as the run before did (see Relayout).
                    if (stops != null && stops.TryGetValue((s, i, -1), out var stop) && stop.Id == sectionBlocks[i].Id && SameFlow(stop))
                    {
                        stoppedAt = stop;
                        break;
                    }
                    Keep(s, i, sectionBlocks[i].Id);
                    // A run laying edited blocks out again pauses after so many pages (see Relayout).
                    if (pauseAt is { } limit && page!.Number >= limit && checkpointPage == page.Number)
                    {
                        (stoppedAt, pausedHere) = (checkpoints![^1], true);
                        break;
                    }
                }
                Begin(sectionBlocks[i]);
                if (sectionBlocks[i] is TableBlock)
                {
                    PlaceTable(sectionBlocks, i, keeps: true, within);
                    if (stoppedAt != null)
                        break;
                }
                else if (sectionBlocks[i] is ParagraphBlock { Format.Frame: not null, EndsSection: null })
                    i = PlaceFrame(sectionBlocks, i) - 1;
                else
                    Place(sectionBlocks, i);
            }
            if (stoppedAt != null)
                break;
            if (due is { Count: > 0 })
            {
                endnotesFrom = s + 1;
                // Footnotes beneath the text come right after it, before the endnotes, which follow below them
                // (docx/external/libreoffice/extras-ooxmlexport/fdo79062: three footnotes, then the endnotes' separator);
                // from Word 2013 on below the endnotes (measured with docx/local/fbt-14, fbt-15: the footnote above the
                // endnote in mode 14, below it in mode 15).
                if (context.Profile.FootnotesAboveEndnotes && page?.Section.Element.Child("footnotePr").Child("pos").Val() == "beneathText"
                    && (pageNotes.Count > 0 || carriedHere != null))
                {
                    y = PlaceNotes();
                    (pendingAfter, pendingOwnAfter) = (0, 0);
                }
                var trailing = new List<Block>();
                trailing.AddRange(endnoteSeparator ?? []);
                foreach (var note in due)
                    trailing.AddRange(note.Blocks);
                var (pitch, rows) = (settings.LinePitch, settings.Grid);
                for (var i = 0; i < trailing.Count; i++)
                {
                    // The separator's paragraphs keep off the line grid (see Note), all notes off a text grid.
                    settings = settings with { LinePitch = i < (endnoteSeparator?.Count ?? 0) ? null : pitch, Grid = null };
                    continuedEndnotes = i < (endnoteSeparator?.Count ?? 0) ? null : EndnoteContinuation;
                    if (trailing[i] is TableBlock)
                        PlaceTable(trailing, i);
                    else
                        Place(trailing, i);
                }
                continuedEndnotes = null;
                settings = settings with { LinePitch = pitch, Grid = rows };
            }
            if (emptyEnd)
                Place(sectionBlocks, sectionBlocks.Count - 1);
            // A continuous section break balances the columns above it, before Word 2013 unless w:noColumnBalance
            // (measured with docx/local/colsect-h, -i: mode 12 leaves the lines in the first column, mode 15 balances).
            // Columns that stay as they are filled have what follows them below the longest (measured with Word 365, modes 12
            // and 14 with w:noColumnBalance: on the next page where the first column is full; LibreOffice's likewise).
            if (s + 1 < sections.Count && sections[s + 1].Properties.Start == "continuous" && section.Columns > 1)
            {
                if (noteColumn != null)
                    PlaceNotes();
                if (notedPage == page!.Number)
                    filled = true;
                else if (Levelled)
                {
                    levelledTo = (Math.Max(columnsBottom, y + pendingAfter), column);
                    (y, column, balanced) = (levelledTo.Value.Bottom, 0, true);
                }
                else if (context.Profile.BalancesColumns && section.Element?.Child("cols")?.Attribute(Wml.Own + "unbalanced") == null)
                    Balance();
                else if (column > 0 && columnsBottom > y)
                    y = columnsBottom;
            }
            CloseColumns();
            levelled = null;
        }
        if (stoppedAt != null)
        {
            // From where the run stopped on, its pages are those the run before laid out (see Relayout), none where the
            // layout grows (see Paginate).
            pages.RemoveAt(pages.Count - 1);
            pages.AddRange(stopPages?.Skip(pages.Count) ?? []);
            page = pages[^1];
            settings = stopSettings ?? settings;
        }
        else
        {
            if (pages.Count == 0)
                NewPage(lastSection, firstOfSection: true);
            // The parts of floating tables the text did not reach take pages of their own (see PlaceFloatingTable).
            for (var extra = 0; extra < 100 && floatingRests.Count > 0; extra++)
                NewPage(section);
            PlaceNotes();
            // Notes that go on past the last page of text fill pages of their own.
            for (var extra = 0; extra < 20 && (carried != null || deferredNotes.Count > 0); extra++)
            {
                NewPage(section);
                PlaceNotes();
            }
            // So do drawings that stand on pages the text does not reach.
            var last = pagedDrawings is { Count: > 0 } ? pagedDrawings.Keys.Max() : 0;
            for (var extra = 0; extra < 2000 && PageBox.Count(pages, context.Profile) < last; extra++)
                NewPage(section);
        }
        return FinishPages();
    }

    /// <summary>
    /// The pages of the run finished (see below), which it returns.
    /// </summary>
    List<PageBox> FinishPages()
    {
        // The pages as laid out stay as they are, for a run resumed from a checkpoint to go on from; the pages it returns
        // are copies, aligned, mirrored and with their headers and footers, whose fields look back on them (STYLEREF). A
        // run laying edited blocks out again or going on where a growing layout paused takes the pages it shares with the
        // run before as that one returned them, where they are finished by themselves and the counts (see Finished) and
        // show no counts or those they were finished with, and where the run paused: the pages after it are not laid out
        // yet, the counts not final (see Relayout, Paginate); so where it stopped before the place the layout it lays out
        // again for stays paused (see pausedBeyond: found with scratchpad b4/kp on real10k, a key on page 80 while it grew,
        // which finished all its 7 000 pages anew for their footers' page count, 230 ms).
        // NUMPAGES counts the blank pages, SECTIONPAGES does not (measured with docx/local/hf-parity).
        var countsLater = pausedHere || stoppedAt != null && pausedBeyond != null && Position(stoppedAt).CompareTo(Position(pausedBeyond)) <= 0;
        // Where the counts can wait, the first pages it shares with the run before go as they are, not one by one: a step of a
        // growing layout is not to take time by all its pages.
        var same = 0;
        if (countsLater && refinish == null && stopFinished != null && stopPages != null)
        {
            var these = CollectionsMarshal.AsSpan(pages);
            var those = CollectionsMarshal.AsSpan(stopPages);
            for (var most = Math.Min(Math.Min(these.Length, those.Length), stopFinished.Count); same < most && ReferenceEquals(these[same], those[same]);)
                same++;
        }
        var sectionPages = sectionCounts = stopCounts is { } counted && same > 0 ? CountsAfter(counted) : Counts(pages);
        var finished = new List<PageBox>(pages.Count);
        var parts = new Dictionary<string, bool?>(StringComparer.Ordinal);
        if (same > 0)
        {
            finished.AddRange(CollectionsMarshal.AsSpan(stopFinished!)[..same]);
            taken = new bool[pages.Count];
            taken.AsSpan(0, same).Fill(true);
        }
        for (var k = same; k < pages.Count; k++)
        {
            if (stopFinished != null && stopPages != null && k < stopPages.Count && k < stopFinished.Count && ReferenceEquals(pages[k], stopPages[k])
                && (countsLater || k < countsFrom || k >= countsTo || Finished(pages[k], parts) is { } counts
                    && (!counts || stopFinished[k].Counted == (PageBox.Count(pages, context.Profile), sectionPages.GetValueOrDefault(pages[k].SectionIndex)))))
            {
                if (!Refinishes(pages[k]))
                {
                    finished.Add(stopFinished[k]);
                    (taken ??= new bool[pages.Count])[k] = true;
                    continue;
                }
                // A page that shows a story read anew is finished anew, as it was laid out (see StoriesKept).
                (refinished ??= new bool[pages.Count])[k] = true;
            }
            finished.Add(pages[k].Copy());
        }
        if (layout.Evaluator != null)
            layout.Evaluator.Current = finished;
        for (var k = same; k < finished.Count; k++)
        {
            if (taken?[k] == true)
                continue;
            var p = finished[k];
            AlignVertically(p);
            if (p.Section is { Upright: not null, LinesFromLeft: true })
                Mirror(p);
        }
        for (var k = same; k < finished.Count; k++)
        {
            if (taken?[k] != true)
                finished[k].Counted = (PageBox.Count(finished, context.Profile), sectionPages.GetValueOrDefault(finished[k].SectionIndex));
        }
        if (reader != null)
        {
            // Headers and footers are finished by their page alone, whichever section the run stands in by then: the
            // drawings of their cells sized relative to the page or the margins take its section's page area (see
            // TableLayout.PageArea). One without fields and drawings placed on the page stands alike on pages alike (of
            // one section, place and side): laid out once for them. A page finished anew for a story read anew takes the
            // other story's items as the run before finished it (see refinished).
            var area = tables.PageArea;
            var plain = new Dictionary<List<Block>, bool>(ReferenceEqualityComparer.Instance);
            var alike = new Dictionary<(string Part, bool Header, SectionProperties Section, double Left, double Width, double Top, double Bottom, bool Even), StoryBox>();
            StoryBox Finish(string part, PageBox on, PageFields fields, bool header)
            {
                var blocks = reader.Story(part);
                if (!(plain.TryGetValue(blocks, out var known) ? known : plain[blocks] = !blocks.Any(PageDependent)))
                    return Story(part, on, fields, header);
                var key = (part, header, on.Section, on.TextLeft, on.TextWidth, on.BodyTop, on.BodyBottom, on.DisplayNumber % 2 == 0);
                if (!alike.TryGetValue(key, out var box))
                    alike[key] = box = Story(part, on, fields, header);
                return box;
            }
            for (var k = same; k < finished.Count; k++)
            {
                if (taken?[k] == true)
                    continue;
                var p = finished[k];
                var fields = new PageFields(p.DisplayNumber, p.Section.PageNumberFormat, PageBox.Count(finished, context.Profile), sectionPages.GetValueOrDefault(p.SectionIndex)) { Chapter = p.ChapterPrefix, On = p };
                // Headers and footers of pages of vertical text stand upright (measured with docx/local/vertical2).
                var on = p.Upright ?? p;
                tables.PageArea = AreaOf(on.Section);
                var before = refinished?[k] == true && (stopFinished![k].Upright ?? stopFinished[k]) is { Stories: { } items } old ? (Page: old, Items: items) : default((PageBox Page, (PageBox.StoryItems Header, PageBox.StoryItems Footer, PageBox.StoryItems End) Items)?);
                var header = PageBox.StoryItems.Of(on);
                if (p.Header != null)
                {
                    if (before is { } was && !refinish!.Contains(p.Header))
                        was.Items.Header.Copy(was.Page, was.Items.Footer, on);
                    else
                        Finish(p.Header, on, fields, header: true).AddTo(on);
                }
                var footer = PageBox.StoryItems.Of(on);
                if (p.Footer != null)
                {
                    if (before is { } was && !refinish!.Contains(p.Footer))
                        was.Items.Footer.Copy(was.Page, was.Items.End, on);
                    else
                        Finish(p.Footer, on, fields, header: false).AddTo(on);
                }
                on.Stories = (header, footer, PageBox.StoryItems.Of(on));
            }
            tables.PageArea = area;
        }
        return finished;

        static Dictionary<int, int> Counts(List<PageBox> run)
        {
            var counts = new Dictionary<int, int>();
            foreach (var p in run)
            {
                if (!p.Blank)
                    counts[p.SectionIndex] = counts.GetValueOrDefault(p.SectionIndex) + 1;
            }
            return counts;
        }

        // The run before's counts, which no one needs after it, made this run's: its pages after those they share taken back, this run's put.
        Dictionary<int, int> CountsAfter(Dictionary<int, int> counts)
        {
            for (var k = same; k < stopPages!.Count; k++)
            {
                if (!stopPages[k].Blank)
                    counts[stopPages[k].SectionIndex]--;
            }
            for (var k = same; k < pages.Count; k++)
            {
                if (!pages[k].Blank)
                    counts[pages[k].SectionIndex] = counts.GetValueOrDefault(pages[k].SectionIndex) + 1;
            }
            return counts;
        }
    }

    /// <summary>The first section whose endnotes are still to come.</summary>
    int endnotesFrom;

    /// <summary>Whether the section after the one being placed begins on the same page (continuous).</summary>
    bool nextContinuous;

    /// <summary>
    /// Whether a paragraph at <paramref name="index"/> of its section is an empty one holding the section break after
    /// other text of its section, which takes no room before a continuous section (see Place).
    /// </summary>
    bool TakesNoRoom(ParagraphBlock paragraph, int index) =>
        paragraph is { EndsSection: not null, Format.Frame: null } && index > 0 && nextContinuous && HoldsNothing(paragraph, context.Profile.SectionEndsPassHidden);

    /// <summary>
    /// Whether a paragraph that ends a section holds nothing but its mark: no list number, no characters. Before a continuous section hidden text
    /// and the codes of fields are characters from Word 2013 on, before it not, and before a new page never (measured with fields begun, ended and
    /// whole, hidden text, runs without text, bookmarks and marks of the spelling in modes 12, 14 and 15; docx/external/tika/testWORD_2006ml: an
    /// index whose field begins in such a paragraph).
    /// </summary>
    static bool HoldsNothing(ParagraphBlock paragraph, bool unseen) =>
        paragraph.Label is not { Own.Length: > 0 }
        && paragraph.Content.All(c => c is BookmarkInline or BookmarkEndInline or PermissionInline or TextInline { Text.Length: 0 } || unseen && c.Format.Vanish == true)
        && (unseen || !paragraph.Element.Descendants(Wml.W + "fldChar").Any());

    /// <summary>
    /// Whether a paragraph is an empty one holding the break before a section on a new page, which stays where it is
    /// at a page's end, no page of its own (see Place).
    /// </summary>
    bool MarkBeforePage(ParagraphBlock paragraph) =>
        paragraph is { EndsSection: not null, Format.Frame: null } && !nextContinuous && HoldsNothing(paragraph, unseen: true);

    /// <summary>
    /// Whether line <paramref name="k"/> of a paragraph that ends a section is its last and holds nothing but the
    /// paragraph's mark, after a line break: it stays at a page's end, past the bottom too, and the lines before it need
    /// no room for it (measured with docx/local/sbe-br, sbe-brc: "Line 29" and a line break end a full page whether
    /// the next section begins on a new page or goes on; sbe-brp: a paragraph without the break goes on whole with
    /// widow control; sbe-brt: one with "tail" after the break too; docx/external/libreoffice/extras-ooxmlexport/
    /// tdf126287).
    /// </summary>
    static bool MarkLine(ParagraphBlock paragraph, List<Line> lines, int k) =>
        paragraph is { EndsSection: not null, Format.Frame: null } && k > 0 && k == lines.Count - 1
        && lines[k].Pieces.All(p => p.Drawing == null && !p.IsLabel && string.IsNullOrWhiteSpace(p.Text));

    /// <summary>A section's own properties and those of the page styles behind it.</summary>
    static IEnumerable<SectionProperties> Styles(SectionProperties properties)
    {
        for (var style = properties; style != null; style = style.Then)
            yield return style;
    }

    /// <summary>The number of the last chapter heading placed (section.pageNumbers).</summary>
    string chapter = "";

    /// <summary>The page area of a section's pages: the width and height within its margins, and of the page (see TableLayout.PageArea).</summary>
    static (double TextWidth, double TextHeight, double PageWidth, double PageHeight) AreaOf(SectionProperties properties) =>
        (properties.PageWidth - properties.Left - properties.Right - properties.Gutter, properties.PageHeight - properties.Top - properties.Bottom,
            properties.PageWidth, properties.PageHeight);

    /// <summary>Goes on in a section: in its columns, on its lines and with its page area.</summary>
    /// <param name="turns">Whether its own columns begin, which may run from the right.</param>
    void Enter(SectionProperties properties, bool turns = true)
    {
        section = properties;
        if (turns)
            columnsRightToLeft = properties.Element?.Child("bidi").OnOff() == true;
        tables.PageArea = AreaOf(properties);
        settings = Under(properties, context, settings);
    }

    /// <summary>The settings the text of a section is laid out under: its grids, its direction, its ground.</summary>
    internal static TextSettings Under(SectionProperties properties, DocumentContext context, TextSettings settings)
    {
        var rows = GridOf(properties);
        var docGrid = rows == null ? properties.Element.Child("docGrid") : null;
        return settings with
        {
            Vertical = properties.Upright != null,
            TurnEastAsian = properties.TurnEastAsian,
            LinePitch = rows == null ? GridPitch(properties) : null,
            Grid = rows,
            Background = (string?)properties.Element?.Attribute(Wml.Own + "ground") is { } ground ? FreeSlate.Drawing.RgbColor.FromHex(ground) : null,
            CharacterExtra = docGrid?.Attr("type") is "linesAndChars" or "snapToChars" ? (docGrid.Number("charSpace") ?? 0) / 4096 : 0,
            CharacterExtraEastAsian = docGrid?.Attr("type") == "snapToChars",
            GridCell = context.Profile.CharacterGridCells && docGrid?.Attr("type") is "linesAndChars" or "snapToChars"
                ? (context.Styles.Run(null, null, null).Size ?? 10) + (docGrid.Number("charSpace") ?? 0) / 4096 : null,
            SnapCell = docGrid?.Attr("type") == "snapToChars"
                ? (context.Styles.Run(null, null, null).Size ?? 10) + (docGrid.Number("charSpace") ?? 0) / 4096 : null,
        };
    }

    /// <summary>The text grid of a section's pages in an OpenDocument text of another program, null without one (see <see cref="TextGrid"/>).</summary>
    static TextGrid? GridOf(SectionProperties properties) =>
        properties.Element.Child("docGrid") is { } grid && grid.OwnNumber("ruby") is { } ruby && GridPitch(properties) is { } pitch
            ? new TextGrid(pitch, ruby / 20, grid.OwnNumber("below") == 1) : null;

    /// <summary>How far down a paragraph that would begin at a place of the page begins on its text grid.</summary>
    double ToGrid(double top, ParagraphFormat format) => settings.Grid is { } grid && format.SnapToGrid != false ? grid.Next(top - page!.BodyTop) : 0;

    /// <summary>How many page styles lie between the one the section begins with and that of the page in hand (see SectionProperties.Then).</summary>
    int behind;

    void StartSection(SectionProperties properties, bool first)
    {
        // What goes on on the page goes on in the page style the text has come to, what a page break alone begins in the one behind it.
        var start = properties.Start;
        if (start is "continuous" or "nextColumn" || properties.GoesOn)
        {
            for (var step = 0; step < behind && properties.Then is { } then; step++)
                properties = then;
            if (start is not ("continuous" or "nextColumn"))
                start = properties.Start;
        }
        else
            behind = 0;
        if (first)
            start = "nextPage";
        // A section whose text runs another way begins a new page.
        if (page != null && (page.Section.Upright != null) != (properties.Upright != null))
            start = "nextPage";
        // A section on the next column with another number of columns than the section before begins a new page
        // (measured with docx/local/ncs-13-12, -14, -15: three columns after one begin page 2, the next three in its
        // second column; ncs-22-15; docx/external/libreoffice/extras-ooxmlexport/tdf135343_columnSectionBreak_c14v2;
        // _c14, _c15: three after three on a page that two columns began go on in its columns).
        if (start == "nextColumn" && page != null && section.Columns != properties.Columns)
            start = "nextPage";
        // So does a continuous section on paper of another size (docx/external/libreoffice/core-doc/
        // header-footer-delete: a Letter section after an A4 one on page 3).
        if (start is "continuous" or "nextColumn" && page != null
            && (Math.Abs(page.Section.PageWidth - properties.PageWidth) > 0.5 || Math.Abs(page.Section.PageHeight - properties.PageHeight) > 0.5))
            start = "nextPage";
        // A continuous section on a page a page break began that holds nothing yet takes that page as its own, its
        // headers too (LibreOffice's core-unocore/tdf149555: a page break ending section 1, HEADER 2 on page 2).
        if (start == "continuous" && !first && breakPage && page is { Lines.Count: 0 } && pageNotes.Count == 0 && pages.Count > 1
            && ReferenceEquals(pages[^1], page))
            start = "nextPage";
        Enter(properties, turns: start != "nextColumn");
        if (page == null || start != "continuous" && start != "nextColumn")
        {
            // A page a page break began that holds nothing yet is the section's first page (measured with
            // docx/local/pbs-*: a page break right before a section break on a new page leaves no empty page, also
            // where the section is landscape or the break ends a paragraph with text, one of two page breaks does).
            if (!first && breakPage && page is { Lines.Count: 0 } && pageNotes.Count == 0 && pages.Count > 1 && ReferenceEquals(pages[^1], page))
            {
                passedOver.AddRange(page.Passed);
                pages.RemoveAt(pages.Count - 1);
                page = pages[^1];
            }
            // Odd page numbers are right-hand pages: an odd or even page section leaves a blank page where the next
            // number has the wrong parity, and with different odd and even headers or mirrored margins so does any
            // section whose first number has the parity of the page before (measured with docx/local/hf-oddpage,
            // hf-restart-*: page numbers decide, not the sheets).
            var passes = false;
            if (!first && pages.Count > 0)
            {
                var previousNumber = pages[^1].DisplayNumber;
                var next = properties.PageNumberStart ?? previousNumber + 1;
                var sides = context.Profile.OpenDocument || context.Settings.Child("evenAndOddHeaders").OnOff() == true || context.Settings.Child("mirrorMargins").OnOff() == true;
                passes = start == "oddPage" && next % 2 == 0 || start == "evenPage" && next % 2 == 1 || sides && next % 2 == previousNumber % 2;
                if (passes && !context.Profile.OpenDocument)
                {
                    NewPage(pages[^1].Section, blank: true);
                    passes = false;
                }
            }
            NewPage(properties, firstOfSection: true, passes: passes || first && properties.Start == "evenPage" && context.Profile.OpenDocument && properties.PageNumberStart == null);
            sectionShown = true;
            top = first ? Top.Document : Top.Section;
            return;
        }
        // A section on the next column goes on in the columns of the one before, at the top of the column after the
        // current one, on the next page after the last (measured with docx/local/ncs-22-15: "Next" level with "Two" in
        // the second column, "Again" at the top of page 2; ncs-13-*: the second three-column section in the second
        // column).
        if (start == "nextColumn")
        {
            sectionShown = false;
            top = Top.Continuous;
            flow.Clear();
            NextColumn(natural: false);
            return;
        }
        // A continuous section goes on below what the page holds already and the space after its last paragraph,
        // where all its columns begin; its first paragraph adds what its space before has more (measured with
        // docx/local/colsp-*: a second column begins level with the first below 12 pt after, without 24 pt before;
        // balanced columns above hold that space already; at the top of a page nothing, docx/local/pbs-4).
        if (!balanced && !columnEmpty)
            y += pendingAfter;
        columnTop = columnsBottom = y;
        columnBroken = null;
        column = 0;
        columnEmpty = true;
        sectionShown = false;
        top = Top.Continuous;
        flow.Clear();
    }

    /// <param name="blank">A page left blank before a section: it has a number but no header or footer.</param>
    /// <param name="passes">Whether a blank page before it counts without being there.</param>
    void NewPage(SectionProperties properties, bool firstOfSection = false, bool blank = false, bool passes = false)
    {
        breakPage = false;
        CloseColumns();
        PlaceNotes();
        var next = !firstOfSection && !blank && properties.Then != null && ReferenceEquals(properties, section);
        if (next)
        {
            Enter(properties.Then!);
            properties = section;
            behind++;
        }
        // A document whose first section begins on an even page begins at page 2, an even page, with no blank page
        // before it (docx/external/libreoffice/core-header_footer/tdf135216_evenOddFooter: four pages numbered 2 to 5,
        // the first with the even footer; extras-ooxmlexport/A019_min: margins mirrored for an even page).
        var number = firstOfSection && properties.PageNumberStart is { } restart ? restart
            : pages.Count == 0 ? properties.Start == "evenPage" ? 2 : 1 : pages[^1].DisplayNumber + (passes ? 2 : 1);
        // A page of a style made for one side only passes over a number of the other side (measured with LibreOffice).
        if (!firstOfSection && !blank && (next ? properties.Start switch { "evenPage" => "left", "oddPage" => "right", _ => null } : properties.Side) is { } side && side == "left" == (number % 2 == 1))
        {
            passes = true;
            number++;
        }
        // The first page of a section with a title page has the first header, also the page a continuous section
        // begins at the top of (measured with docx/local/hfc-0t: not where lines of the section stand on the page
        // before, hfc-2t); with different odd and even pages (w:evenAndOddHeaders) even pages have the even one; a
        // type the sections do not give is an empty header.
        var type = (firstOfSection || !sectionShown || next) && properties.TitlePage ? "first"
            : number % 2 == 0 && context.Settings.Child("evenAndOddHeaders").OnOff() == true ? "even" : "default";
        // Mirrored margins swap the left and right margins of even pages; the gutter is on the inside, at the top
        // (w:gutterAtTop) or on the right (w:rtlGutter).
        var (left, width) = TextArea(properties, number);
        var gutterAtTop = context.Settings.Child("gutterAtTop").OnOff() == true;
        page = new PageBox
        {
            Number = pages.Count + 1,
            Section = properties,
            DisplayNumber = number,
            SectionIndex = sectionIndex,
            FirstOfSection = firstOfSection || next,
            Blank = blank,
            Passes = passes,
            Chapter = chapter,
            Header = reader != null && !blank ? properties.Headers.GetValueOrDefault(type) : null,
            Footer = reader != null && !blank ? properties.Footers.GetValueOrDefault(type) : null,
            TextLeft = left,
            TextWidth = Math.Max(1, width),
        };
        if (!blank)
        {
            page.Passed.AddRange(passedOver);
            passedOver.Clear();
        }
        settings = settings with { ColumnWidth = OwnColumn() };
        // A header that reaches below the top margin pushes the body down, a footer above the bottom margin pushes
        // its end up, each with the space before and after its paragraphs, unless the margin is negative (fixed;
        // measured with docx/local/hf-tall, hf-short).
        // Two pages per sheet (w:printTwoOnOne) swap the top and bottom margins of odd pages (measured with
        // docx/local/print-twoonone: their text starts at the bottom margin's distance; book fold keeps them).
        var swapped = number % 2 == 1 && context.Settings.Child("printTwoOnOne").OnOff() == true;
        page.BodyTop = (swapped ? properties.Bottom : properties.Top) + (gutterAtTop ? properties.Gutter : 0);
        page.BodyBottom = properties.PageHeight - (swapped ? properties.Top : properties.Bottom);
        if (properties.Upright is { } upright)
        {
            var (uprightLeft, uprightWidth) = TextArea(upright, number);
            page.Upright = new PageBox
            {
                Number = page.Number, Section = upright, DisplayNumber = number, SectionIndex = sectionIndex, FirstOfSection = firstOfSection || next,
                Blank = blank, Chapter = chapter, Header = page.Header, Footer = page.Footer, TextLeft = uprightLeft, TextWidth = uprightWidth,
                BodyTop = upright.Top, BodyBottom = upright.PageHeight - upright.Bottom,
            };
        }
        else
        {
            if (page.Header != null && !properties.TopFixed)
            {
                // The header's fields that look at the page's paragraphs (STYLEREF) see this page.
                if (layout.Evaluator != null)
                    layout.Evaluator.Laying = page;
                var headerBox = Story(page.Header, page, null, header: true);
                page.HeaderBottom = headerBox.Bottom;
                page.BodyTop = Math.Max(page.BodyTop, Math.Max(headerBox.Bottom, (RoomOf(page.Header) ?? 0) / 20));
                // What a header or footer keeps free above or below the body's text leaves it alone, also the lines
                // there that go on on the next page (docx/external/libreoffice/core-ooxml-pass/fdo78904_fileHang: a
                // footer's page number framed below the body leaves the line breaks of the paragraph at its end).
                page.FloatingTables.AddRange(headerBox.Floats.Where(f => f.Bottom > page.BodyTop + 0.01));
                page.FloatingTables.AddRange(StoryObstacles(headerBox));
                if (layout.Evaluator != null)
                    layout.Evaluator.Laying = null;
            }
            if (page.Footer != null && !properties.BottomFixed)
            {
                var footerBox = Story(page.Footer, page, null, header: false);
                page.FooterTop = footerBox.Top;
                page.BodyBottom = Math.Min(page.BodyBottom, footerBox.Top);
                page.FloatingTables.AddRange(footerBox.Floats.Where(f => f.Top < page.BodyBottom - 0.01));
                page.FloatingTables.AddRange(StoryObstacles(footerBox));
            }
            // A margin that no header or footer moves is still that of the page's own style.
            if (properties.TopFixed && page.Header != null && RoomOf(page.Header) is { } above)
                page.BodyTop = Math.Max(page.BodyTop, above / 20);
            if (properties.BottomFixed && page.Footer != null && RoomOf(page.Footer) is { } below)
                page.BodyBottom = Math.Min(page.BodyBottom, properties.PageHeight - below / 20);
            // Headers and footers leave the text of OpenDocument files a fifth of what the page's margins leave: the footer takes its
            // room first, all but what the header has at least, the header what is left (measured with LibreOffice).
            if (context.Profile.OpenDocument && (page.Header != null || page.Footer != null))
            {
                var end = properties.PageHeight - ((page.Footer == null ? null : context.Load(page.Footer).Root?.OwnNumber("edge") / 20) ?? properties.Footer);
                var least = (end - properties.Header) / 5;
                if (page.BodyBottom - page.BodyTop < least - 0.01)
                {
                    page.BodyBottom = Math.Max(page.BodyBottom, Math.Min(properties.Top + least, end));
                    page.BodyTop = Math.Min(page.BodyTop, page.BodyBottom - least);
                }
            }
        }
        // The text of a page with a text grid ends with the last line of the grid, the most the page has room for, and stands in the middle of
        // the room, what keeps off the grid too (measured with LibreOffice; not in texts with footnotes).
        if (GridOf(properties) is { } grid && properties.Element.Child("docGrid") is { } said && said.OwnNumber("rows") is { } rows)
        {
            var room = page.BodyBottom - page.BodyTop;
            var height = Math.Max(1, Math.Min(rows, Math.Floor(room / grid.Pitch + 1e-4))) * grid.Pitch;
            if (room > height && !Noted(footnotes))
                page.BodyTop += (room - height) / 2;
            page.GridBottom = page.BodyTop + height;
        }
        page.Border = PageBorders.Layout(page.Upright ?? page, context.Settings);
        pages.Add(page);
        column = 0;
        y = page.BodyTop;
        columnTop = columnsBottom = y;
        columnBroken = null;
        columnEmpty = true;
        flow.Clear();
        if (!blank && pagedDrawings != null)
        {
            // What stands on this page, or on one before it that is not there, comes before all of the text.
            var count = PageBox.Count(pages, context.Profile);
            for (var on = count - (passes ? 1 : 0); on <= count; on++)
            {
                foreach (var drawing in pagedDrawings.GetValueOrDefault(on) ?? [])
                    page.Drawings.Add(PlaceAnchor(drawing, page, y, y, page.TextLeft, page.TextWidth));
            }
        }
        if (!blank)
            ContinueNotes();
        // Endnotes that go on to a page have their continuation separator at its top (found by agent BE in Word's PDFs
        // of docx/external/libreoffice/core-layout/endnote-cont-separator and inline-endnote-section-delete: a rule
        // from the left indent to the right margin above the first line of each such page, a line of the separator's
        // mark high).
        if (!blank && continuedEndnotes is { Count: > 0 } continuation)
        {
            var (lines, fills, strokes, height) = tables.Blocks(continuation, page.TextWidth, settings with { LinePitch = null, Grid = null }, null);
            foreach (var line in lines)
                page.Lines.Add(line with { Left = page.TextLeft + line.Left, Top = y + line.Top });
            foreach (var fill in fills)
                page.Borders.Add(fill with { X = page.TextLeft + fill.X, Y = y + fill.Y });
            page.Strokes.AddRange(strokes.Select(s => s.Offset(page.TextLeft, y)));
            y += height;
        }
        // (Bands are known of pages whose notes stand in columns, which a section begun on them may set up.)
        if (settled.NoteBands.TryGetValue(page.Number, out var band))
        {
            if (NotesBelow || context.Profile.OpenDocument && NoteColumns().Count == 1)
                spare = Math.Max(0, band - notesHeight);
            notesHeight = Math.Max(notesHeight, band);
        }
        // The next parts of floating tables the text went on beside stand at the top of the new page (see
        // PlaceFloatingTable).
        for (var waiting = blank ? 0 : floatingRests.Count; waiting > 0; waiting--)
            floatingRests.Dequeue()();
        // A page that notes going on fill has no text.
        if (!blank && (carried != null || deferredNotes.Count > 0))
        {
            sectionShown = true;
            if (OwnNotes)
                NextColumn(natural: true);
            else
                NewPage(properties);
        }
    }

    /// <summary>
    /// A header or footer laid out on a page of a section (catalog: headerFooter.parts): across the text area, a
    /// header from w:header below the page's top edge, a footer ending w:footer above its bottom edge; where its
    /// content begins and ends.
    /// </summary>
    /// <summary>
    /// The text area across a page of a section: mirrored margins swap the left and right margins of even pages; the
    /// gutter is on the inside, at the top (w:gutterAtTop) or on the right (w:rtlGutter).
    /// </summary>
    (double Left, double Width) TextArea(SectionProperties properties, int number)
    {
        var even = number % 2 == 0 && context.Settings.Child("mirrorMargins").OnOff() == true && properties.Mirrors;
        var gutterAtTop = context.Settings.Child("gutterAtTop").OnOff() == true;
        var rightGutter = properties.Element.Child("rtlGutter").OnOff() == true;
        var gutterLeft = !gutterAtTop && (even ? rightGutter : !rightGutter);
        var left = (even ? properties.Right : properties.Left) + (gutterLeft ? properties.Gutter : 0);
        var width = properties.PageWidth - properties.Left - properties.Right - (gutterAtTop ? 0 : properties.Gutter);
        return (left, Math.Max(1, width));
    }

    /// <summary>
    /// A page of vertical text whose lines stack from the left (tbRlV, tbLrV): laid out from the right like the others,
    /// its lines, fills and strokes are mirrored across the turned page, each line keeping its own way up.
    /// </summary>
    static void Mirror(PageBox p)
    {
        var across = p.Height;
        for (var i = 0; i < p.Lines.Count; i++)
            p.Lines[i] = p.Lines[i] with { Top = across - p.Lines[i].Top - p.Lines[i].Line.Height, Line = p.Lines[i].Line.Flipped() };
        foreach (var fills in new[] { p.Shading, p.Borders })
        {
            for (var i = 0; i < fills.Count; i++)
                fills[i] = fills[i] with { Y = across - fills[i].Y - fills[i].Height };
        }
        for (var i = 0; i < p.Strokes.Count; i++)
            p.Strokes[i] = p.Strokes[i] with { Y1 = across - p.Strokes[i].Y1, Y2 = across - p.Strokes[i].Y2 };
        for (var i = 0; i < p.ColumnLines.Count; i++)
            p.ColumnLines[i] = (p.ColumnLines[i].X, across - p.ColumnLines[i].Bottom, across - p.ColumnLines[i].Top);
    }

    /// <summary>
    /// Whether a paragraph of an OpenDocument text keeps the hyphen at the end of a line from ending the column being filled (see
    /// <see cref="ParagraphFormat.HyphenKeep"/>), by moving on the line or, with <paramref name="word"/>, the word alone (measured with
    /// LibreOffice: two columns with each of its values; the page's last column ends a page, a right page's a spread).
    /// </summary>
    bool KeepsHyphen(ParagraphFormat format, bool word)
    {
        if (format.HyphenKeep is not { Length: > 0 } keep || keep.EndsWith(" word", StringComparison.Ordinal) != word)
            return false;
        return keep.StartsWith("column", StringComparison.Ordinal) || column == section.Columns - 1 && (keep.StartsWith("page", StringComparison.Ordinal) || page!.DisplayNumber % 2 != 0);
    }

    /// <summary>
    /// How far down a baseline goes to stand on the lines the page keeps for the paragraphs that ask for it (the section's
    /// <c>register</c>, see <see cref="Wml.Own"/>; measured with LibreOffice): the first as far below the top of the page's text as the
    /// letters of the page's reference style reach, the others that style's line height apart.
    /// </summary>
    double ToRegister(double baseline)
    {
        if ((string?)section.Element?.Attribute(Wml.Own + "register") is not { } style)
            return 0;
        if (!registers.TryGetValue(style, out var register))
            registers[style] = register = layout.Register(style);
        if (register.Pitch < 1)
            return 0;
        var from = baseline - page!.BodyTop - register.First;
        return Math.Max(0, Math.Ceiling((from - 0.02) / register.Pitch) * register.Pitch - from);
    }

    readonly Dictionary<string, (double First, double Pitch)> registers = new(StringComparer.Ordinal);

    /// <summary>The line pitch of a section's line grid (w:docGrid), or null where it has none.</summary>
    internal static double? GridPitch(SectionProperties properties) =>
        properties.Element.Child("docGrid") is { } grid && grid.Attr("type") is "lines" or "linesAndChars" or "snapToChars" && grid.Twips("linePitch") is { } pitch && pitch > 0
            ? pitch : null;

    /// <summary>
    /// How much of a page the header or footer of an OpenDocument text keeps from its edge at least, in twips: the margin of its own pages
    /// where the section's is less (see Wml.Own).
    /// </summary>
    double? RoomOf(string part) => context.Load(part).Root is { HasAttributes: true } root ? root.OwnNumber("room") : null;

    StoryBox Story(string part, PageBox on, PageFields? fields, bool header)
    {
        // Headers and footers do not snap to the body's grid, and their text runs across the page: their rules too, not
        // across the body's column (see ParagraphLayout.RuleShare).
        var body = settings;
        settings = body with { LinePitch = null, Grid = null, CharacterExtra = 0, Vertical = false, TurnEastAsian = false, GridCell = null, SnapCell = null, ColumnWidth = null, PastObjects = context.Profile.OpenDocument && !context.Profile.FormerWrapping };
        try
        {
            return StoryOf(part, on, fields, header);
        }
        finally
        {
            settings = settings with
            {
                LinePitch = body.LinePitch, Grid = body.Grid, CharacterExtra = body.CharacterExtra, Vertical = body.Vertical, TurnEastAsian = body.TurnEastAsian,
                GridCell = body.GridCell, SnapCell = body.SnapCell, ColumnWidth = body.ColumnWidth, PastObjects = body.PastObjects,
            };
        }
    }

    /// <summary>The section whose header and footer references name each story first.</summary>
    readonly Dictionary<string, SectionProperties> storyOwners = new(StringComparer.Ordinal);

    /// <param name="marginInStory">Where the bottom margin begins in the footer (0: at its top), for its own drawings placed
    /// from it that push its lines; null: they push none.</param>
    StoryBox StoryOf(string part, PageBox on, PageFields? fields, bool header, double? marginInStory = null)
    {
        var s = on.Section;
        // A footer's own drawings placed from the bottom margin push its lines where the footer reaches above the
        // margin, whose top is then the footer's own (see PlaceAnchor): laid out so first, kept where the footer
        // then does reach above it (measured with docx/local/fbq-6-square: a rule 20 pt below the top of a footer of six
        // lines over a margin of 56.7 pt, its text beside it; LibreOffice's extras-layout/tdf164905: the footer's text
        // below a rule wrapped square across its width 20.25 pt down, the footer 64.8 pt high, the body ending above it).
        if (!header && marginInStory == null
            && reader!.Story(part).OfType<ParagraphBlock>().Any(p => p.Content.OfType<AnchorInline>().Any(MarginPushes))
            && StoryOf(part, on, fields, header, 0) is { } reaching && reaching.Top < s.PageHeight - s.Bottom - 0.01)
            return reaching;
        var box = new StoryBox();
        var left = on.TextLeft;
        var width = on.TextWidth;
        // Tables of a header or footer a section has from one before it are as wide as in that one's text, from the
        // margin of the page's (measured with docx/local/ifw-*: a table of 100 % in a footer of a section 468 pt wide,
        // floating or not, 468 pt wide from the left margin of the next section, 252 pt wide, where its own footer of
        // the same content has it 252 pt wide; paragraphs, tabs and alignment follow the page's margins;
        // docx/external/libreoffice/extras-uiwriter/tdf157131, found by agent BG).
        var tableWidth = storyOwners.GetValueOrDefault(part) is { } owner && !ReferenceEquals(owner, s) ? Math.Max(1, TextArea(owner, on.DisplayNumber).Width) : width;
        var anchors = new List<CellAnchor>();
        // The drawings of floating tables standing on the page, already placed from its top.
        var fixedAnchors = new List<CellAnchor>();
        var y = 0.0;
        double after = 0;
        var first = true;
        var blocks = Standing(reader!.Story(part));
        // Paragraph borders and shading as in the body: paragraphs with the same frame share one box.
        Frame? previousFrame = null;
        // Lines of text frames placed on the page itself (vAnchor margin or page), not moving with the story.
        var placed = new List<PlacedLine>();
        // Floating tables placed on the page itself, and those that move with the story, with the room they keep free.
        var fixedBox = new StoryBox();
        var floats = new List<(Exclusion Area, bool Moves, int Anchor)>();
        for (var b = 0; b < blocks.Count; b++)
        {
            var block = blocks[b];
            // A text frame (w:framePr) takes no room in the story, as in the body (see PlaceFrame): it stands aligned in
            // or at w:x from the column, the margin or the page, w:y below the top of the paragraph after it, the
            // margin or the page (measured with docx/external/libreoffice/extras-ooxmlexport/tdf168017: a footer's
            // page number framed centered 1 twip below the next paragraph's top stands on its line).
            if (block is ParagraphBlock { Format.Frame: { } properties } framed && properties.Attr("dropCap") is null or "none")
            {
                var group = new List<ParagraphBlock> { framed };
                var end = b + 1;
                while (end < blocks.Count && blocks[end] is ParagraphBlock { Format.Frame: { } other } p && XNode.DeepEquals(other, properties))
                {
                    group.Add(p);
                    end++;
                }
                double Twips(string name) => properties.Twips(name) ?? 0;
                // As wide as its paragraph, an empty one as its mark, or as its column with several (see PlaceFrame).
                var frameWidth = properties.Twips("w") is { } w && w > 0 ? w : group.Count > 1 ? width
                    : layout.Widths(framed, settings, fields, pictures: true).Max is var max && max > 0 ? Math.Min(max, width)
                    : layout.Styles.Mark(framed.MarkFormat) is var mark ? mark.Font.Data.Width("¶", false) * mark.Size : 0;
                // Turned text, the paragraphs' borders and shading and the first paragraph's space before as in the body
                // (see PlaceFrame; docx/external/libreoffice/extras-ooxmlexport/fdo76979: a header's frame of btLr text
                // 42.55 by 85 pt, bordered and shaded black, beside the body).
                var turn = framed.Format.TextDirection is "tbRl" or "btLr" && properties.Twips("h") is { } along && along > 0 ? framed.Format.TextDirection : null;
                var laid = Turned(turn != null, () => group.Select(p => layout.Layout(p, turn != null ? properties.Twips("h")!.Value : frameWidth, settings, fields)).ToList());
                var content = 0.0;
                for (var k = 0; k < group.Count; k++)
                    content += (k > 0 ? Between(group[k - 1], group[k]) : 0) + laid[k].Sum(l => l.Height);
                var frameBorders = Frame.Read(framed.Format, context.Profile.OpenDocument);
                var borderTop = BorderLine.Room(frameBorders?.Top);
                var spaceTop = framed.Format.Before ?? 0;
                content += spaceTop + borderTop + (BorderLine.Room(frameBorders?.Bottom));
                var frameHeight = properties.Twips("h") is { } h && h > 0 ? properties.Attr("hRule") == "exact" ? h : Math.Max(h, content) : content;
                var next = end < blocks.Count ? blocks[end] as ParagraphBlock : null;
                var textTop = y + (first ? next?.Format.Before ?? 0 : context.Between(after, next?.Format.Before ?? 0));
                var (spanLeft, span) = properties.Attr("hAnchor") switch
                {
                    "page" => (0.0, on.Width),
                    "margin" => (on.TextLeft, on.TextWidth),
                    _ => (left, width),
                };
                var x = (properties.Attr("x") != null ? null : properties.Attr("xAlign")) switch
                {
                    "left" or "inside" => spanLeft,
                    "right" or "outside" => spanLeft + span - frameWidth,
                    "center" => spanLeft + (span - frameWidth) / 2,
                    _ => spanLeft + Twips("x"),
                };
                var onPage = VerticalAnchor(properties) is "page" or "margin";
                var (areaTop, areaHeight) = VerticalAnchor(properties) switch
                {
                    "page" => (0.0, s.PageHeight),
                    "margin" => (s.Top, s.PageHeight - s.Top - s.Bottom),
                    _ => (textTop, 0.0),
                };
                var frameTop = ((onPage || VerticalAnchor(properties) != "text") && properties.Attr("y") == null ? properties.Attr("yAlign") : null) switch
                {
                    "top" or "inside" => areaTop,
                    "bottom" or "outside" => areaTop + areaHeight - frameHeight,
                    "center" => areaTop + (areaHeight - frameHeight) / 2,
                    _ => areaTop + Twips("y"),
                };
                var lineTop = frameTop + spaceTop + borderTop;
                var parts = new List<(double Start, double Glyph)>();
                for (var k = 0; k < group.Count; k++)
                {
                    if (k > 0)
                        lineTop += Between(group[k - 1], group[k]);
                    parts.Add((lineTop - frameTop, laid[k].Count > 0 ? GlyphStart(laid[k][0], group[k].Format, frameHeight) : 0));
                    foreach (var line in laid[k])
                    {
                        (onPage ? placed : box.Lines).Add(turn switch
                        {
                            "tbRl" => new PlacedLine(line, x + frameWidth - (lineTop - frameTop), frameTop) { Angle = 90, TurnedFrame = (x, frameWidth, 0, frameHeight) },
                            "btLr" => new PlacedLine(line, x + (lineTop - frameTop), frameTop + frameHeight)
                            {
                                Angle = -90, TurnedFrame = (x, frameWidth, -frameHeight, frameHeight),
                            },
                            _ => new PlacedLine(line, x, lineTop),
                        });
                        lineTop += line.Height;
                    }
                }
                var frameBox = onPage ? fixedBox : box;
                var given = properties.Twips("h") is { } fh && fh > 0 ? fh : 0;
                if (turn != null && frameBorders != null)
                    DrawTurned(frameBorders, frameBox.Shading, frameBox.Borders, turn, x, frameWidth, frameTop, frameHeight, spaceTop, frameWidth, parts);
                else
                    frameBorders?.Draw(frameBox.Shading, frameBox.Borders, x, frameWidth, frameTop + (frameBorders.OpenAbove ? 0 : spaceTop), frameTop + Math.Max(given, frameHeight),
                        top: true, bottom: true, between: null);
                // The body's text goes around a frame standing on the page, as around a floating table there (measured
                // with docx/local/fh-1: a header's frame on the top margin in mode 15 puts the body's first line beside it),
                // and around one standing with the story's text, as far as it reaches below the story, which ends where
                // its text does, the story's own text going over it (measured with docx/local/hfr-*, hfs-*: the body's
                // first four lines at the top margin beside a header's frame 72 pt high from 51.3 pt down, right of it in
                // modes 12 and 14, on both sides in mode 15, as beside the body's own frames, one 20 pt high above the
                // margin leaving them; openxml-sdk/complex0: a table below such a frame, the header's picture and
                // rule over it).
                if (properties.Attr("wrap") != "none")
                    floats.Add((new Exclusion(x - Twips("hSpace"), frameTop - Twips("vSpace"), x + frameWidth + Twips("hSpace"),
                        frameTop + frameHeight + Twips("vSpace"), properties.Attr("wrap") == "notBeside", "bothSides")
                    {
                        Story = true, NarrowestRoom = FrameRoom,
                    }, !onPage, -1));
                b = end - 1;
                continue;
            }
            // A floating table stands as in the body (see PlaceFloatingTable), taking no room in the story; the body text
            // goes around it (measured with docx/external/libreoffice/extras-ooxmlexport/tdf162746: a header's table of
            // the text's width 62.4 pt below the page's top edge pushes the body below it).
            if (block is TableBlock { Table.Format.Floating: { } position } floating)
            {
                double Twips(string name) => position.Twips(name) ?? 0;
                var laid = tables.Layout(floating.Table, tableWidth, settings, fields);
                var height = laid.Rows.Sum(r => r.Height) + (laid.Rows.Count > 0 ? laid.Rows[^1].BottomBorderWidth : 0);
                var (spanLeft, span) = position.Attr("horzAnchor") switch
                {
                    "page" => (0.0, on.Width),
                    "margin" => (on.TextLeft, on.TextWidth),
                    _ => (left, width),
                };
                var x = position.Attr("tblpXSpec") switch
                {
                    "left" or "inside" => spanLeft,
                    "right" or "outside" => spanLeft + span - laid.Width,
                    "center" => spanLeft + (span - laid.Width) / 2,
                    _ => spanLeft + Twips("tblpX") + (context.Profile.FloatingTablesByText ? (floating.Table.Format.Indent ?? 0) - laid.TextInsets.Left : 0),
                };
                var onPage = VerticalAnchor(position, "vertAnchor") is "page" or "margin";
                var (areaTop, areaHeight) = VerticalAnchor(position, "vertAnchor") switch
                {
                    "page" => (0.0, s.PageHeight),
                    "margin" => (s.Top, s.PageHeight - s.Top - s.Bottom),
                    _ => (y + (first ? 0 : after), 0.0),
                };
                // Placed on the page above its top it stands at it, as in the body (PlaceFloatingTable); one placed from
                // the story's text stands where it is, above its paragraph too (docx/external/libreoffice/
                // extras-ooxmlexport/tdf149089: a header's table 1.35 pt above the header's first paragraph).
                var tableTop = position.Attr("tblpYSpec") switch
                {
                    "top" or "inside" => areaTop,
                    "bottom" or "outside" => areaTop + areaHeight - height,
                    "center" => areaTop + (areaHeight - height) / 2,
                    _ => areaTop + Twips("tblpY"),
                };
                if (onPage)
                    tableTop = Math.Max(0, tableTop);
                var target = onPage ? fixedBox : box;
                var rowTop = tableTop;
                foreach (var row in laid.Rows)
                {
                    TableLayout.Draw(row, row.Height, x - laid.Left, rowTop, target.Lines, target.Shading, target.Borders, target.Strokes, onPage ? fixedAnchors : anchors);
                    rowTop += row.Height;
                }
                if (laid.Rows.Count > 0)
                {
                    var last = laid.Rows[^1];
                    target.Borders.AddRange(last.BottomBorders.Select(f => f with { X = x - laid.Left + f.X, Y = rowTop + f.Y }));
                    target.Strokes.AddRange(last.BottomStrokes.Select(st => st.Offset(x - laid.Left, rowTop)));
                }
                TableLayout.Frame(laid, x - laid.Left, tableTop, tableTop + height, target.Borders);
                var (keptLeft, keptRight) = laid.Kept(context.Profile, x, Twips("leftFromText"), Twips("rightFromText"));
                floats.Add((new Exclusion(keptLeft, tableTop - Twips("topFromText"), keptRight, tableTop + height + Twips("bottomFromText"), false, "bothSides") { Story = true },
                    !onPage, b + 1));
                continue;
            }
            if (block is ParagraphBlock paragraph)
            {
                // The paragraph begins below the space after the one before; its own space before lies inside it.
                var paragraphTop = y + (first ? 0 : after);
                // HTML auto spacing counts here as in the body: 14 pt, none before the first paragraph (docx/external/
                // libreoffice/extras-ooxmlexport/fdo80997: a header of auto spacing 14 pt above the body, a footer's
                // text 14 pt above the page's bottom).
                var storyBefore = paragraph.Format.BeforeAuto == true && !context.Profile.AddsSpacing ? first ? 0 : 14
                    : context.Profile.OpenDocument && b > 0 && blocks[b - 1] is ParagraphBlock above && Joins(paragraph, above) ? 0 : paragraph.Format.Before ?? 0;
                y += first ? storyBefore : context.Between(after, storyBefore);
                var (afterAbove, ownAbove) = (first ? 0 : after, y - paragraphTop);
                double TopOf(AnchorInline anchor) => FromParagraph(context.Profile, anchor, paragraphTop, afterAbove, ownAbove);
                var frame = Frame.Read(paragraph.Format, context.Profile.OpenDocument);
                var continues = frame != null && frame.Follows(previousFrame);
                var nextContinues = frame != null && b + 1 < blocks.Count && blocks[b + 1] is ParagraphBlock following && Frame.Read(following.Format, context.Profile.OpenDocument)?.Follows(frame) == true;
                double? betweenAt = null;
                var boxTop = continues || frame is { OpenAbove: true } ? paragraphTop : y + (frame?.TopShadow ?? 0);
                if (frame != null && !continues)
                    y += frame.TopShadow + (BorderLine.Room(frame.Top));
                else if (frame?.Between is { Visible: true } between)
                {
                    betweenAt = y + between.Space;
                    y += 2 * between.Space + between.Total;
                }
                var lineTops = new Dictionary<AnchorInline, (double Top, double X)>(ReferenceEqualityComparer.Instance);
                // The paragraph a floating table is anchored to goes below it where the table begins above it, the
                // story's other text over it (measured with docx/external/libreoffice/extras-ooxmlexport/tdf149089: a
                // header's bordered paragraph below a table 1.35 pt above it; poi/PageSpecificHeadFoot: a footer's
                // text over a table 1 twip below its top; core-header_footer/tdf79639).
                var linesTop = y;
                var around = floats.Where(f => f.Moves && f.Anchor == b && f.Area.Bottom > linesTop && f.Area.Top < paragraphTop - 0.01).Select(f => f.Area).ToList();
                // A header's text goes around its floating tables placed from the page or the margin, which stand on
                // the page as its own text does, from the header's top (measured with docx/external/libreoffice/
                // writerfilter-dmapper/floattable-header-overlap: the ninth empty paragraph below a table 343 pt down,
                // the body below the header then).
                if (header)
                    around.AddRange(floats.Where(f => !f.Moves && f.Area.Bottom - s.Header > linesTop)
                        .Select(f => f.Area with { Top = f.Area.Top - s.Header, Bottom = f.Area.Bottom - s.Header }));
                // The paragraph's own floating drawings placed from it push its lines as in the body (docx/external/
                // libreoffice/extras-layout/footer-nowrap-object: a footer's line below its own picture top and bottom,
                // which reaches 7.5 pt into the paragraph, the footer as much higher; Cool15691_headerTextWrapsAroundImage:
                // a header's text beside its picture wrapped square).
                foreach (var own in paragraph.Content.OfType<AnchorInline>())
                {
                    if ((string?)own.Anchor.Element(Docx.Drawings.Wp + "positionV")?.Attribute("relativeFrom") == "paragraph"
                        && ExclusionOf(PlaceAnchor(own, on, TopOf(own), linesTop, left, width), own: true) is { } area && area.Bottom > linesTop + 0.01)
                        around.Add(area);
                    else if (marginInStory is { } storyMargin && MarginPushes(own)
                        && ExclusionOf(PlaceAnchor(own, on, TopOf(own), linesTop, left, width, marginTop: storyMargin), own: true) is { } margined && margined.Bottom > linesTop + 0.01)
                        around.Add(margined);
                }
                if (settings.PastObjects)
                    around.Clear();
                var laid = around.Count > 0
                    ? layout.Layout(paragraph, width, settings, fields, room: slot => Room(around, linesTop, slot, left, width))
                    : layout.Layout(paragraph, width, settings, fields);
                foreach (var line in laid)
                {
                    y += line.Skip;
                    foreach (var anchor in line.Anchors ?? [])
                        lineTops[anchor] = (y, left + (line.AnchorX?.GetValueOrDefault(anchor) ?? 0));
                    box.Lines.Add(new PlacedLine(line, left, y));
                    y += line.Height;
                }
                if (frame != null)
                {
                    if (!nextContinues)
                        y += BorderLine.Room(frame.Bottom);
                    frame.Draw(box.Shading, box.Borders, left, width, boxTop, y + (nextContinues || frame.OpenBelow ? OwnAfter(paragraph) : 0)
                            - (context.Profile.OpenDocument && !nextContinues && laid.Count > 0 ? laid[^1].Overhang : 0),
                        top: !continues, bottom: !nextContinues, between: betweenAt, joint: (continues && laid.Count > 0 ? linesTop - boxTop - BorderLine.Room(frame.Top) : 0, nextContinues ? OwnAfter(paragraph) : 0));
                    if (!nextContinues)
                        y += frame.BottomShadow;
                }
                previousFrame = frame;
                foreach (var anchor in paragraph.Content.OfType<AnchorInline>())
                {
                    var (lineTop, x) = lineTops.GetValueOrDefault(anchor, (paragraphTop, left));
                    anchors.Add(new CellAnchor(anchor, TopOf(anchor), lineTop) { CharacterX = x });
                }
                after = context.Profile.OpenDocument && b + 1 < blocks.Count && blocks[b + 1] is ParagraphBlock below ? SpaceAfter(paragraph, below) : OwnAfter(paragraph);
            }
            else if (block is TableBlock table)
            {
                y += first ? 0 : after;
                var laid = tables.Layout(table.Table, tableWidth, settings, fields);
                var tableTop = y;
                foreach (var row in laid.Rows)
                {
                    TableLayout.Draw(row, row.Height, left, y, box.Lines, box.Shading, box.Borders, box.Strokes, anchors);
                    y += row.Height;
                }
                if (laid.Rows.Count > 0)
                {
                    var last = laid.Rows[^1];
                    box.Borders.AddRange(last.BottomBorders.Select(f => f with { X = left + f.X, Y = y + f.Y }));
                    box.Strokes.AddRange(last.BottomStrokes.Select(st => st.Offset(left, y)));
                    y += last.BottomBorderWidth;
                }
                TableLayout.Frame(laid, left, tableTop, y, box.Borders);
                after = 0;
                previousFrame = null;
            }
            first = false;
        }
        // The headers and footers of OpenDocument texts end with their last letters, without the extra of that line (measured with
        // LibreOffice: one and two lines at 80, 100, 150 and 200 %).
        if (context.Profile.OpenDocument && box.Lines.Count > 0 && reader.Story(part) is [.., ParagraphBlock])
            y -= box.Lines[^1].Line.Overhang;
        y += after;
        var top = header ? s.Header : s.PageHeight - s.Footer - y;
        // A footer of an OpenDocument text begins at the top of its room (see Wml.Own).
        if (!header && RoomOf(part) is { } room)
            top = s.PageHeight - Math.Max((context.Load(part).Root!.OwnNumber("edge") ?? 0) / 20 + y, room / 20);
        box.Move(top);
        box.Lines.AddRange(placed);
        box.Lines.AddRange(fixedBox.Lines);
        box.Shading.AddRange(fixedBox.Shading);
        box.Borders.AddRange(fixedBox.Borders);
        box.Strokes.AddRange(fixedBox.Strokes);
        box.Floats.AddRange(floats.Select(f => f.Moves ? f.Area with { Top = f.Area.Top + top, Bottom = f.Area.Bottom + top } : f.Area));
        box.Top = top;
        box.Bottom = top + y;
        // Floating tables anchored to the story's text reach as far as the story does (measured with docx/external/
        // libreoffice/extras-ooxmlexport/tdf149089: the body begins below a header's floating table 1.35 pt above its
        // paragraph), its frames not (see above).
        foreach (var (area, _, _) in floats.Where(f => f.Moves && f.Anchor >= 0))
        {
            box.Top = Math.Min(box.Top, area.Top + top);
            box.Bottom = Math.Max(box.Bottom, area.Bottom + top);
        }
        // Floating drawings of headers and footers (watermarks among them) stand on the page like the body's.
        // Those of floating tables on the page stand where their tables do, not again below the story's top
        // (docx/external/libreoffice/extras-ooxmlexport/tdf105688: a picture in a header table placed from the page).
        // A footer that reaches above the bottom margin moves the margin's top up to its own for its drawings (measured
        // with docx/local/fbq-6-*: a rule 20 pt below the bottom margin's top stands 20 pt below the top of a footer of six
        // lines over a margin of 56.7 pt, of one line 20 pt below the margin's; LibreOffice's extras-layout/tdf164905).
        double? marginTop = header ? null : Math.Min(s.PageHeight - s.Bottom, box.Top);
        foreach (var anchor in anchors.Select(a => a.Offset(0, top)).Concat(fixedAnchors))
            box.Drawings.Add(PlaceAnchor(anchor.Anchor, on, anchor.ParagraphTop, anchor.LineTop, left, width, anchor, anchor.CharacterX, box.Drawings, marginTop));
        return box;
    }

    /// <summary>Whether a drawing is placed from the bottom margin and text goes around it.</summary>
    static bool MarginPushes(AnchorInline anchor) =>
        (string?)anchor.Anchor.Element(Docx.Drawings.Wp + "positionV")?.Attribute("relativeFrom") == "bottomMargin"
        && new DrawingBox(anchor.Anchor).Wraps;

    /// <summary>A header or footer laid out: its lines, table fills and strokes, and where its content begins and ends.</summary>
    /// <summary>
    /// The drawings of a header or footer that text goes around, which keep the body's text off them as the body's own
    /// do (by agent AE in Word's PDFs: LibreOffice's core-layout/table-fly-overlap, a header picture wrapped square
    /// from 34.25 to 164.75 pt with the body's table below it; core-objectpositioning/floattable-footer-object).
    /// </summary>
    IEnumerable<Exclusion> StoryObstacles(StoryBox story) =>
        story.Drawings.Select(ExclusionOf).OfType<Exclusion>().Select(e => e with { Story = true });

    sealed class StoryBox
    {
        public List<PlacedLine> Lines { get; } = [];
        public List<FillRect> Shading { get; } = [];
        public List<FillRect> Borders { get; } = [];
        public List<Stroke> Strokes { get; } = [];
        public List<PlacedDrawing> Drawings { get; } = [];

        /// <summary>What the story's floating tables keep free of the body's text, on the page.</summary>
        public List<Exclusion> Floats { get; } = [];
        public double Top, Bottom;

        public void Move(double dy)
        {
            for (var i = 0; i < Lines.Count; i++)
                Lines[i] = Lines[i] with { Top = Lines[i].Top + dy };
            for (var i = 0; i < Shading.Count; i++)
                Shading[i] = Shading[i] with { Y = Shading[i].Y + dy };
            for (var i = 0; i < Borders.Count; i++)
                Borders[i] = Borders[i] with { Y = Borders[i].Y + dy };
            for (var i = 0; i < Strokes.Count; i++)
                Strokes[i] = Strokes[i].Offset(0, dy);
        }

        public void AddTo(PageBox page)
        {
            page.Lines.AddRange(Lines.Select(l => l with { Story = true }));
            page.Shading.AddRange(Shading);
            page.Borders.AddRange(Borders);
            page.Strokes.AddRange(Strokes);
            page.Drawings.AddRange(Drawings);
        }
    }

    LineCount? Counted(ParagraphFormat format, int column, bool first)
    {
        if (format.SuppressLineNumbers == true)
            return null;
        var (left, width) = Column(column);
        var from = first && format.LineNumber is > 0 and var number ? number : (int?)null;
        return lineCount is { } last && last.Right == left + width && last.From == from ? last : lineCount = new(left + width, from);
    }

    /// <summary>The last of those, which lines of a column share.</summary>
    LineCount? lineCount;

    /// <summary>The width of each of a section's columns where they are alike.</summary>
    double EqualWidth(SectionProperties s, double textWidth)
    {
        var width = (textWidth - s.ColumnSpace * (s.Columns - 1)) / s.Columns;
        // In OpenDocument texts all but the last are cut to whole twips (measured with LibreOffice: a line that just fits).
        return context.Profile.OpenDocument ? Math.Floor(width * 20 + 0.02) / 20 : width;
    }

    (double Left, double Width) Column(int index)
    {
        var s = section;
        // A continuous section that begins on the page has its own left and right margins (measured with
        // docx/local/csm-1, csm-cols: its text 144 pt from the page's left edge below a section's at 72 pt, its two
        // columns to its 36 pt right margin; docx/external/libreoffice/extras-ooxmlexport/fdo52208).
        var (left, textWidth) = ReferenceEquals(s, page!.Section) || s.Vertical ? (page.TextLeft, page.TextWidth) : TextArea(s, page.DisplayNumber);
        var (areaLeft, columnLeft, columnWidth) = (left, left, 0.0);
        if (s.ColumnWidths is { Count: > 0 } widths)
        {
            for (var k = 0; k < index && k < widths.Count; k++)
                columnLeft += widths[k].Width + widths[k].Space;
            columnWidth = widths[Math.Min(index, widths.Count - 1)].Width;
        }
        else
        {
            columnWidth = EqualWidth(s, textWidth);
            columnLeft = left + index * (columnWidth + s.ColumnSpace);
            if (context.Profile.OpenDocument && index == s.Columns - 1)
                columnWidth = left + textWidth - columnLeft;
        }
        // The columns of a right-to-left section (w:bidi) run from the right (LibreOffice's extras-ooxmlexport/
        // tdf135343_columnSectionBreak_c12v3: "RTL 1" centered in the right-hand first column); a section on the next
        // column keeps the direction of the section whose columns it goes on in (_c14: its w:bidi changes nothing).
        return columnsRightToLeft && s.Columns > 1 ? (areaLeft + textWidth - (columnLeft - areaLeft) - columnWidth, columnWidth) : (columnLeft, columnWidth);
    }

    /// <summary>Whether the current columns run from the right: the w:bidi of the section that set them up.</summary>
    bool columnsRightToLeft;

    /// <summary>Where the body text ends: above the footnotes the page holds, or where a note continued past it filled it.</summary>
    double Bottom => Math.Min(page!.BodyBottom - notesHeight, BodyEnd);

    /// <summary>Where the page's text ends at the latest, whatever notes it has; columns that end level end there (see Level).</summary>
    double BodyEnd => Math.Min(PageEnd, Levelled ? levelled!.Value.Bottom : double.MaxValue);

    /// <summary>Where the page's text ends at the latest, its columns level or not.</summary>
    double PageEnd => Math.Min(bodyEnd ?? double.MaxValue, page!.GridBottom ?? double.MaxValue);

    /// <summary>How high the page's text can be.</summary>
    double PageHeight => Math.Min(page!.BodyBottom - notesHeight, PageEnd) - page.BodyTop;

    /// <summary>
    /// Where the columns of the section in hand end level on the last page that holds them: the page's number and how far down (see Level).
    /// </summary>
    (int Page, double Bottom)? levelled;

    /// <summary>Whether the columns in hand end level on this page.</summary>
    bool Levelled => levelled is { } level && page!.Number == level.Page;

    /// <summary>
    /// Whether something stands in the columns that end level which they have no room for: a row or paragraph cut that is not to be, or a line
    /// below their end.
    /// </summary>
    bool overfull;


    Dictionary<string, List<Block>>? footnotes;

    /// <summary>Whether a text has footnotes, beside the lines above them.</summary>
    static bool Noted(Dictionary<string, List<Block>>? footnotes) =>
        footnotes?.Keys.Any(k => k is not ("separator" or "continuationSeparator" or "continuationNotice")) == true;

    /// <summary>The footnotes referenced on the current page and the height they take (with the separator).</summary>
    readonly List<string> pageNotes = [];
    double notesHeight;

    /// <summary>
    /// The section the first of the current page's notes is referred to in, whose columns the notes take (see
    /// NoteColumns); null while the page has none.
    /// </summary>
    SectionProperties? noteSection;

    /// <summary>
    /// The column whose notes are being gathered, where each column has those of its own lines at its foot (SectionProperties.ColumnNotes); null
    /// where they are the page's.
    /// </summary>
    (double Left, double Width)? noteColumn;

    /// <summary>The number of the last page one of whose columns has notes at its foot, 0 without any.</summary>
    int notedPage;

    /// <summary>Whether the section before filled its page, for the notes at the feet of its columns: what follows begins the next one.</summary>
    bool filled;

    /// <summary>
    /// How much of the notes' height is kept for notes still to come: what the run before found those of a page to take that stand below all
    /// of its columns (Settled.NoteBands), so that the first columns leave room for the notes of the later ones.
    /// </summary>
    double spare;

    /// <summary>The number of the last page with text in a later column above notes that stand across the page, 0 without any.</summary>
    int columnedPage;

    /// <summary>Whether the notes of the page stand below all of its columns in the text of an OpenDocument file.</summary>
    bool NotesBelow => context.Profile.OpenDocument && section.Columns > 1 && !OwnNotes && NoteColumns().Count == 1;

    /// <summary>Whether the notes of the lines to come stand at the foot of their column: not where the page holds notes of text above the columns.</summary>
    bool OwnNotes => section.ColumnNotes && section.Columns > 1 && (noteSection == null || noteColumn != null);

    /// <summary>
    /// A note split at the bottom of the current page: its id and the part shown here; what continues of it (and of
    /// the notes after it on its line) on the next page; the part of such a continuation the current page shows; and
    /// where the body text had to end once the note filled the page.
    /// </summary>
    (string Id, NoteBox Shown)? splitNote;
    NoteBox? carried, carriedHere;
    double? bodyEnd;

    /// <summary>
    /// Lines no page break may come between (a unit: the lines of a paragraph that keeps them together, the first two
    /// and the last two of one under widow control, the last line of a paragraph kept with the next and that one's
    /// first) make room only for the notes the page held when the unit began, set here while it is placed: the notes
    /// referred to in it take no room from it (measured with docx/local/fnkeep-*: a keep chain fills the page as
    /// without them, a widow-controlled pair of lines stays above its note, which shows what fits below the text and
    /// goes on to the next page).
    /// </summary>
    (PageBox Page, double Height)? keptNotes;

    /// <summary>The notes the lines of the unit in hand referred to, in order.</summary>
    readonly List<string> unitNotes = [];

    /// <summary>Whether kept lines ran into the current page's notes, which then yield (YieldNotes).</summary>
    bool notesYield;

    /// <summary>
    /// Whether what begins the page in hand leaves its notes too little room though it cannot go on to the next page: they yield then, as
    /// those of kept lines do (measured with own probes: two notes of 260 words each in a page's first line, the second after the first on
    /// the pages after).
    /// </summary>
    bool NotesYield => page != null && NoteColumns().Count == 1 && y > page.BodyBottom - notesHeight + 0.01;

    /// <summary>Notes kept lines left no room for, whole, which go first on the next page.</summary>
    readonly List<string> deferredNotes = [];

    /// <summary>A footnote (or a separator) laid out in a width: its lines and fills from its top, and its height.</summary>
    sealed record NoteBox(List<PlacedLine> Lines, List<FillRect> Fills, List<Stroke> Strokes, double Height)
    {
        /// <summary>
        /// How much of the height may hang past the bottom of the page where the note is the last there: in OpenDocument texts the space
        /// below its last paragraph and the extra of its last line (measured with LibreOffice: notes of one paragraph with either and with
        /// both end with their letters at the bottom).
        /// </summary>
        public double Hangs { get; init; }

        /// <summary>Whether lines need only the room of their letters at the bottom of a page.</summary>
        public bool Open { get; init; }

        double Needs(PlacedLine line) => line.Top + (Open ? line.Line.FitHeight : line.Line.Height);

        /// <summary>
        /// The note cut where <paramref name="room"/> points end, between lines: the lines that end within them, and the
        /// rest moved up to begin at the top; no part shown where not even the first line fits, no rest where all fit.
        /// Widow control keeps two lines of a paragraph on each side of the cut, else the paragraph goes on whole
        /// (measured with docx/local/fna-z-12, fna-w-4 to -12: a note of one paragraph of two lines with room for one
        /// does not show, and the lines kept with its reference go to the next page with it; fnkeep-z: a note of
        /// single-line paragraphs shows what fits).
        /// </summary>
        public (NoteBox? Shown, NoteBox? Remainder) Cut(double room)
        {
            if (Height - Hangs <= room + 0.01)
                return (this, null);
            var cut = Lines.Select(l => l.Top).Where(t => t > 0.01 && Lines.Where(l => l.Top < t - 0.01).All(l => Needs(l) <= room + 0.01))
                .DefaultIfEmpty(0).Max();
            var k = Lines.FindIndex(l => l.Top >= cut - 0.01);
            if (cut > 0.01 && k > 0 && Lines[k].Widow && !Lines[k].Line.First)
            {
                var first = k;
                while (first > 0 && !Lines[first].Line.First)
                    first--;
                var last = k;
                while (last + 1 < Lines.Count && !Lines[last].Line.Last)
                    last++;
                var (above, below) = (k - first, last - k + 1);
                if (below < 2 && above >= 3)
                    k--;
                else if (above < 2 || below < 2)
                    k = first;
                cut = Lines[k].Top;
            }
            // Nothing shown where the cut came back to the first line, which may begin below the note's top (space before
            // it; docx/external/libreoffice/extras-ooxmlexport/defaultStyle with a footnote put in).
            var shown = Lines.Where(l => l.Top < cut - 0.01).ToList();
            if (cut <= 0.01 || shown.Count == 0)
                return (null, this);
            var height = shown.Max(l => l.Top + l.Line.Height);
            return (new NoteBox(shown, Fills.Where(f => f.Y < cut).ToList(), Strokes.Where(s => s.Y1 < cut).ToList(), height) { Hangs = height - shown.Max(Needs), Open = Open },
                new NoteBox(Lines.Where(l => l.Top >= cut - 0.01).Select(l => l with { Top = l.Top - cut }).ToList(),
                    Fills.Where(f => f.Y >= cut).Select(f => f with { Y = f.Y - cut }).ToList(),
                    Strokes.Where(s => s.Y1 >= cut).Select(s => s.Offset(0, -cut)).ToList(), Height - cut) { Hangs = Hangs, Open = Open });
        }
    }

    readonly Dictionary<(string, double), NoteBox> noteBoxes = [];

    /// <summary>Which notes hold fields that show the page they stand on, or their section, or none of the text's sequences: those are laid out for every page they come to.</summary>
    readonly Dictionary<string, bool> pagedNotes = new(StringComparer.Ordinal);

    bool Paged(string id) => pagedNotes.TryGetValue(id, out var paged) ? paged : pagedNotes[id] = footnotes?.GetValueOrDefault(id)?.Any(b => Counts(b, pages: false)) == true;

    /// <summary>Whether a block shows the number of its page or how many there are, or only the latter.</summary>
    static bool Counts(Block block, bool pages) => block switch
    {
        ParagraphBlock paragraph => paragraph.Content.Any(i => i is FieldInline field && Of(field, pages)),
        TableBlock table => table.Table.Rows.Any(r => r.Cells.Any(c => c.Blocks.Any(b => Counts(b, pages)))),
        _ => false,
    };

    static bool Of(FieldInline field, bool pages) => field.Type is "NUMPAGES" or "SECTIONPAGES" || !pages && field.Type is "PAGE" or "SECTION" or "SEQ" || field.Nested?.Any(n => Of(n.Field, pages)) == true;

    static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

    /// <summary>
    /// The columns footnotes stand in (measured with docx/local/fnpages-h): a page of several columns has its notes in
    /// columns too, under one separator at the left; on a page of sections with other columns, those of the section the
    /// notes are referred to in, until the page has notes the section being laid out (measured with docx/local/fnc-*:
    /// one column, then two continuous, notes referred to in the second: in two columns; referred to in the first: across
    /// the page; the same with two columns first). The section's w15:footnoteColumns gives the notes a number of columns
    /// of their own, 1 across the page (docx/external/libreoffice/extras-ooxmlexport/tdf124637_sectionMargin: two
    /// columns of text, the note across the page); other numbers than the section's in equal columns.
    /// </summary>
    List<(double Left, double Width)> NoteColumns()
    {
        if (noteColumn is { } gathered)
            return [gathered];
        if (OwnNotes)
            return [Column(column)];
        var s = noteSection ?? section;
        var count = (string?)s.Element?.Element(W15 + "footnoteColumns")?.Attribute(Wml.W + "val") is { } value
            && int.TryParse(value, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out var own) && own >= 1
            ? own : s.Columns;
        if (count <= 1)
            return [(page!.TextLeft, page.TextWidth)];
        if (count != s.Columns)
        {
            var width = (page!.TextWidth - s.ColumnSpace * (count - 1)) / count;
            return [.. Enumerable.Range(0, count).Select(k => (page.TextLeft + k * (width + s.ColumnSpace), width))];
        }
        var columns = new List<(double Left, double Width)>();
        var left = page!.TextLeft;
        for (var k = 0; k < s.Columns; k++)
        {
            var (width, space) = s.ColumnWidths is { Count: > 0 } widths ? widths[Math.Min(k, widths.Count - 1)]
                : (EqualWidth(s, page.TextWidth), s.ColumnSpace);
            columns.Add((left, width));
            left += width + space;
        }
        return columns;
    }

    /// <summary>
    /// The columns the notes of a page fall into, whole, in order: each column takes notes until those so far reach its
    /// share of their height (seven notes of two lines in two columns: four and three).
    /// </summary>
    List<List<string>> NoteSpread(IEnumerable<string> ids, int columns)
    {
        var list = ids.ToList();
        var total = list.Sum(id => Note(id).Height);
        var spread = Enumerable.Range(0, columns).Select(_ => new List<string>()).ToList();
        var (c, sum) = (0, 0.0);
        foreach (var id in list)
        {
            spread[c].Add(id);
            sum += Note(id).Height;
            if (c < columns - 1 && sum >= total * (c + 1) / columns - 0.01)
                c++;
        }
        return spread;
    }

    /// <summary>The height the notes of a page of columns take: their tallest column and the separator.</summary>
    double Band(IEnumerable<string> ids)
    {
        var columns = NoteColumns().Count;
        var spread = NoteSpread(ids, columns);
        return spread.Any(c => c.Count > 0) ? SeparatorHeight + spread.Max(c => c.Sum(id => Note(id).Height) - (c.Count > 0 ? Note(c[^1]).Hangs : 0)) : 0;
    }

    /// <summary>A footnote laid out in the current page's text width (or its first column's).</summary>
    NoteBox Note(string id)
    {
        var width = NoteColumns()[0].Width;
        // Fields of pages show the page the note, the separator or the notice stands on (measured with Word: "= { PAGE } + 1" in each).
        var fields = page != null && Paged(id) ? new PageFields(page.DisplayNumber, page.Section.PageNumberFormat, 0, 0) { Chapter = page.ChapterPrefix, On = page } : null;
        var key = fields != null ? id + "\u0001" + page!.Number.ToString(System.Globalization.CultureInfo.InvariantCulture) : id;
        if (noteBoxes.TryGetValue((key, width), out var box))
            return box;
        var blocks = footnotes != null && footnotes.TryGetValue(id, out var found) ? found : null;
        // Separators keep off the section's line grid (LibreOffice's extras-ooxmlexport/tdf143399: lines of 15.6 pt,
        // the separator's paragraph 12.07 pt high in Word).
        var (pitch, rows) = (settings.LinePitch, settings.Grid);
        if (id is "separator" or "continuationSeparator")
            settings = settings with { LinePitch = null };
        settings = settings with { Grid = null };
        var (lines, fills, strokes, height) = blocks != null ? tables.Blocks(blocks, width, settings, fields) : ([], [], [], 0);
        settings = settings with { LinePitch = pitch, Grid = rows };
        // A note's last paragraph keeps its HTML auto space after below it, the separator's too (measured with
        // docx/local/fau-both, fau-after: notes 14 pt apart, the last 14 pt above the bottom margin, the first 14 pt
        // below the separator's paragraph; fau-note: the separator's own paragraph without it; docx/external/
        // libreoffice/extras-ooxmlexport/tdf104354_firstParaInSection).
        var hangs = context.Profile.OpenDocument && lines.Count > 0 && blocks?.LastOrDefault() is ParagraphBlock last ? OwnAfter(last) + lines[^1].Line.Overhang : 0;
        return noteBoxes[(key, width)] = new NoteBox(lines, fills, strokes, height) { Hangs = hangs, Open = context.Profile.OpenDocument };
    }

    /// <summary>
    /// The separator above the first footnote of a page; before Word 2013 also the room of the continuation notice
    /// below the last one where the settings list it, whether a note goes on or not (measured with docx/local/fnd-l,
    /// fnd-n: an empty notice of 12 pt Courier New listed in w:footnotePr puts the separator 13.68 pt higher in modes 14
    /// and 12, fnd-g not in mode 15, fnd-m not where only the separators are listed; docx/external/libreoffice/
    /// extras-ooxmlexport/tdf141660).
    /// </summary>
    double SeparatorHeight => footnotes == null ? 0
        : (footnotes.ContainsKey(Separator) ? Note(Separator).Height : 0) + (context.Profile.CountsContinuationNotice ? NoticeHeight : 0);

    /// <summary>
    /// What stands above the notes of the page in hand: before Word 2013 the continuation separator with all it says where the first goes on
    /// from the page before, else and from Word 2013 on the separator (measured with own probes: a continuation separator of its line and
    /// a paragraph with the page's number, or of nothing but text, printed in mode 14, in mode 15 the 144 pt line of the separator).
    /// </summary>
    string Separator => carriedHere != null && context.Profile.ContinuesUnderOwnSeparator && footnotes!.ContainsKey("continuationSeparator") ? "continuationSeparator" : "separator";

    double NoticeHeight => footnotes != null && footnotes.ContainsKey("continuationNotice") ? Note("continuationNotice").Height : 0;

    /// <summary>
    /// The room of the notice below a note that goes on on the next page, which from Word 2013 on is only there on such pages (measured with
    /// own probes: notices of a line and of two, and an empty one, which takes its line too).
    /// </summary>
    double GoingOn => context.Profile.CountsContinuationNotice ? 0 : NoticeHeight;

    /// <summary>
    /// The height footnotes need below the text (catalog: note.footnotes): their content in the text width, and the
    /// separator above the first footnote of a page.
    /// </summary>
    double NotesHeight(List<string>? ids)
    {
        if (ids == null || footnotes == null || page == null)
            return 0;
        if (NoteColumns().Count > 1)
        {
            var fresh = ids.Where(id => footnotes.ContainsKey(id) && !pageNotes.Contains(id)).Distinct().ToList();
            return fresh.Count == 0 ? 0 : Math.Max(0, Band(pageNotes.Concat(fresh)) - notesHeight);
        }
        var needed = Math.Max(0, Needed(ids) - spare);
        // Those of a later column do not reach into the text of the columns before it, which has left them the room the run before found.
        return needed > 0.01 && column > 0 && settled.Banded && NotesBelow && page.BodyBottom - notesHeight - needed < columnsBottom - 0.01 ? page.BodyBottom : needed;
    }

    /// <summary>The height more notes need that stand in one column.</summary>
    double Needed(List<string> ids)
    {
        var held = ids.Where(footnotes!.ContainsKey).ToList();
        var height = held.Sum(id => Note(id).Height);
        if (height > 0 && pageNotes.Count == 0 && carriedHere == null)
            height += SeparatorHeight;
        // Only what stands below the last of them all may hang past the bottom.
        if (held.Count > 0)
            height += (pageNotes.Count > 0 ? Note(pageNotes[^1]).Hangs : carriedHere?.Hangs ?? 0) - Note(held[^1]).Hangs;
        return height;
    }

    /// <summary>Takes the notes of a line or row onto the current page.</summary>
    void AddNotes(IEnumerable<string>? ids)
    {
        if (ids == null || footnotes == null)
            return;
        var added = ids.Where(id => footnotes.ContainsKey(id) && !pageNotes.Contains(id)).Distinct().ToList();
        if (page != null && NoteColumns().Count == 1)
        {
            var needed = Needed(added);
            notesHeight += Math.Max(0, needed - spare);
            spare = Math.Max(0, spare - needed);
        }
        else
            notesHeight += NotesHeight(added);
        if (pageNotes.Count == 0 && added.Count > 0)
        {
            if (OwnNotes)
                noteColumn = Column(column);
            noteSection ??= section;
        }
        pageNotes.AddRange(added);
    }

    /// <summary>How much less room the part of the page's last note takes that it shows.</summary>
    double Shortened(string id, NoteBox shown) => Note(id) is var whole ? whole.Height - whole.Hangs - (shown.Height - shown.Hangs) : 0;

    /// <summary>The height of the current page's notes again, after notes left it.</summary>
    void RecountNotes()
    {
        var kept = pageNotes.ToList();
        pageNotes.Clear();
        spare = 0;
        notesHeight = carriedHere != null ? SeparatorHeight + carriedHere.Height - carriedHere.Hangs : 0;
        notesHeight += page != null && footnotes != null && NoteColumns().Count == 1 ? Needed(kept) : NotesHeight(kept);
        pageNotes.AddRange(kept);
        if (splitNote is { } split)
            notesHeight -= Shortened(split.Id, split.Shown);
        if (carried != null)
            notesHeight += GoingOn;
        if (NotesBelow && settled.NoteBands.TryGetValue(page!.Number, out var band) && band > notesHeight)
            (spare, notesHeight) = (band - notesHeight, band);
    }

    /// <summary>
    /// A line whose notes do not fit below it with the text above (measured with docx/local/fnpages-a and -d): it
    /// stays on the page where its notes but the last fit and the last shows a line at least; that note shows as many
    /// lines as the page holds, the rest continues on the next page under the separator before that page's own
    /// notes, and the page takes no more text.
    /// </summary>
    bool SplitNotes(List<string> ids, double room)
    {
        if (footnotes == null || NoteColumns().Count > 1)
            return false;
        ids = ids.Where(id => footnotes.ContainsKey(id) && !pageNotes.Contains(id)).Distinct().ToList();
        if (ids.Count == 0)
            return false;
        room += spare;
        if (column > 0 && settled.Banded && NotesBelow)
            room = Math.Min(room, page!.BodyBottom - notesHeight + spare - columnsBottom);
        room -= pageNotes.Count == 0 && carriedHere == null ? SeparatorHeight : 0;
        var whole = ids.Take(ids.Count - 1).Sum(id => Note(id).Height) + (pageNotes.Count > 0 ? Note(pageNotes[^1]).Hangs : carriedHere?.Hangs ?? 0);
        if (whole > room + 0.01)
            return false;
        if (Note(ids[^1]) is var last && last.Height - last.Hangs <= room - whole + 0.01)
            return false;
        var (shown, rest) = Note(ids[^1]).Cut(room - whole - GoingOn);
        if (shown == null || rest == null)
            return false;
        AddNotes(ids);
        splitNote = (ids[^1], shown);
        notesHeight -= Shortened(ids[^1], shown) - GoingOn;
        carried = rest;
        return true;
    }

    /// <summary>The current page's footnotes at its bottom, above the bottom margin, under their separator.</summary>
    /// <returns>Where the notes end on the page.</returns>
    double PlaceNotes()
    {
        if (notesYield)
            YieldNotes();
        notesYield = false;
        if (page == null || pageNotes.Count == 0 && carriedHere == null || footnotes == null)
        {
            pageNotes.Clear();
            (notesHeight, spare) = (0, 0);
            (splitNote, carriedHere, bodyEnd, noteSection, noteColumn) = (null, null, null, null, null);
            return y;
        }
        (notesHeight, spare) = (notesHeight - spare, 0);
        // A section that puts its footnotes beneath the text (its own w:footnotePr/w:pos; the settings' alone leave
        // them at the page's bottom) has them follow its last line (measured with docx/local/fnpages-f and -g) and that
        // line's paragraph's space after (fbt2-14, fbt2-15: 12 pt after put the separator 12 pt lower; fbt3-15).
        var at = page.Section.Element.Child("footnotePr").Child("pos").Val() == "beneathText"
            ? Math.Min(y + (columnEmpty ? 0 : pendingAfter), page.BodyBottom - notesHeight) : page.BodyBottom - notesHeight;
        var x = noteColumn?.Left ?? page.TextLeft;
        if (noteColumn != null)
            notedPage = page.Number;
        else if (columnedPage == page.Number && NoteColumns().Count == 1)
            page.NoteBand = notesHeight;
        void Put(NoteBox box)
        {
            foreach (var line in box.Lines)
                page.Lines.Add(line with { Left = x + line.Left, Top = at + line.Top });
            foreach (var fill in box.Fills)
                page.Borders.Add(fill with { X = x + fill.X, Y = at + fill.Y });
            page.Strokes.AddRange(box.Strokes.Select(s => s.Offset(x, at)));
            at += box.Height;
        }
        if (footnotes.ContainsKey(Separator))
            Put(Note(Separator));
        if (carriedHere != null)
            Put(carriedHere);
        page.Footnotes.AddRange(pageNotes);
        var columns = NoteColumns();
        if (columns.Count > 1)
        {
            // Notes in columns, each column's from the top of the band.
            page.NoteBand = Band(pageNotes);
            var bandTop = at;
            var spread = NoteSpread(pageNotes, columns.Count);
            for (var c = 0; c < columns.Count; c++)
            {
                (x, at) = (columns[c].Left, bandTop);
                foreach (var id in spread[c])
                    Put(Note(id));
            }
        }
        else
        {
            foreach (var id in pageNotes)
                Put(splitNote is { } split && split.Id == id ? split.Shown : Note(id));
        }
        // Below notes that go on on the next page stands the notice of that.
        if (carried != null && footnotes.ContainsKey("continuationNotice"))
            Put(Note("continuationNotice"));
        pageNotes.Clear();
        notesHeight = 0;
        (splitNote, carriedHere, bodyEnd, noteSection, noteColumn) = (null, null, null, null, null);
        return at;
    }

    /// <summary>
    /// The part of a note continued from the page before that a new page shows: as much of it as the page has room for, of which it leaves
    /// the text nothing where it goes on further (measured with own probes: a note of 500 words over five small pages, none of the text on
    /// those between).
    /// </summary>
    void ContinueNotes()
    {
        if (page == null)
            return;
        var from = page.BodyTop;
        if (OwnNotes)
        {
            from = columnTop;
            if (carried != null || deferredNotes.Count > 0)
                noteColumn = Column(column);
        }
        if (carried != null)
        {
            var whole = carriedHere = carried;
            var room = page.BodyBottom - from - SeparatorHeight;
            var (shown, rest) = whole.Cut(room);
            if (rest != null)
                (shown, rest) = whole.Cut(Math.Max(room - GoingOn, whole.Lines.Count > 0 ? whole.Lines[0].Top + whole.Lines[0].Line.Height : 0));
            (carriedHere, carried) = (shown ?? whole, shown == null ? null : rest);
            notesHeight = SeparatorHeight + carriedHere.Height - carriedHere.Hangs + (carried != null ? GoingOn : 0);
        }
        // Notes kept lines left no room for follow, before the page's own, as many as there is room for: the first that does not fit goes on
        // on the next page with those after it.
        while (deferredNotes.Count > 0 && carried == null)
        {
            var id = deferredNotes[0];
            var room = page.BodyBottom - from - notesHeight - (pageNotes.Count == 0 && carriedHere == null ? SeparatorHeight : 0);
            if (Note(id).Height - Note(id).Hangs > room + 0.01 && NoteColumns().Count == 1)
            {
                var (shown, rest) = Note(id).Cut(room - GoingOn);
                if (shown == null && (pageNotes.Count > 0 || carriedHere != null))
                    break;
                if (shown != null && rest != null)
                    (splitNote, carried) = ((id, shown), rest);
            }
            deferredNotes.RemoveAt(0);
            AddNotes([id]);
            if (carried != null)
                RecountNotes();
        }
    }

    /// <summary>
    /// Whether notes referred to in a unit of kept lines ending at <paramref name="bottom"/> show below it, under the
    /// notes the page held before it (<paramref name="before"/>): all but the last whole and the last with a line at
    /// least, as a line's notes (SplitNotes); a unit whose notes do not show goes to the next page unless it began
    /// its page (measured with docx/local/fnkeep-y4: a widow-controlled pair of lines at the bottom of the page moves
    /// on with its note; fnkeep-q2: a keep chain below other text too).
    /// </summary>
    bool NotesShow(double bottom, double before, List<string> ids)
    {
        if (ids.Count == 0 || footnotes == null || page == null)
            return true;
        var room = page.BodyBottom - bottom - before - (before <= 0.01 ? SeparatorHeight : 0);
        for (var i = 0; i + 1 < ids.Count; i++)
            room -= Note(ids[i]).Height;
        if (room < -0.01)
            return false;
        var last = Note(ids[^1]);
        return last.Height - last.Hangs <= room + 0.01 || last.Cut(room).Shown != null;
    }

    /// <summary>
    /// The notes of a page whose kept lines left them too little room below the text (keptNotes): those that fit stay,
    /// the first that does not shows the lines that fit, if any, and continues on the next page, where the notes after
    /// it go whole (measured with docx/local/fnkeep-*: the next page shows them under the separator, before its own).
    /// </summary>
    void YieldNotes()
    {
        if (page == null || footnotes == null || splitNote != null)
            return;
        var room = page.BodyBottom - y - (carriedHere != null ? SeparatorHeight + carriedHere.Height : pageNotes.Count > 0 ? SeparatorHeight : 0);
        var stays = new List<string>();
        for (var i = 0; i < pageNotes.Count; i++)
        {
            var note = Note(pageNotes[i]);
            if (note.Height - note.Hangs <= room + 0.01)
            {
                stays.Add(pageNotes[i]);
                room -= note.Height;
                continue;
            }
            var (shown, rest) = note.Cut(room - GoingOn);
            if (shown != null && rest != null)
            {
                stays.Add(pageNotes[i]);
                splitNote = (pageNotes[i], shown);
                carried = rest;
            }
            else
                deferredNotes.Add(pageNotes[i]);
            deferredNotes.AddRange(pageNotes.Skip(i + 1));
            break;
        }
        pageNotes.Clear();
        pageNotes.AddRange(stays);
        if (stays.Count == 0)
            noteSection = null;
        RecountNotes();
    }

    void NextColumn(bool natural)
    {
        if (column + 1 < section.Columns)
        {
            var noted = OwnNotes;
            if (noted)
                PlaceNotes();
            else if (NotesBelow)
                columnedPage = page!.Number;
            column++;
            // Columns that end level hold the space after their last paragraph too (as in Balance).
            columnsBottom = Math.Max(columnsBottom, y + (Levelled && !columnEmpty ? pendingAfter : 0));
            if (!natural && context.Profile.BreaksKeepColumns)
                columnBroken ??= columnTop;
            y = columnTop;
            if (noted)
            {
                ContinueNotes();
                if (keptNotes is { } kept && kept.Page == page)
                    keptNotes = (page!, notesHeight);
                // A column that notes going on fill has no text.
                if (carried != null || deferredNotes.Count > 0)
                    NextColumn(natural);
            }
        }
        else
            NewPage(section);
        columnEmpty = true;
        top = Top.Break;
    }

    /// <summary>
    /// Places a table row by row (catalog: table.rows): a row that does not fit goes to the next column or page,
    /// where the table's header rows are repeated first; where the table breaks, the line below the last row of the
    /// page closes it. The paragraph before keeps its space after above the table.
    /// </summary>
    /// <remarks>
    /// Measured with docx/local/tblhdr-*: header rows that leave no room for the first row below them (all of it where
    /// it may not split, else its first line) go with it to the next column or page, unless the table starts there.
    /// They repeat only where the row that goes on fits below them in the same way; where they do not, the rows stand
    /// at the top without them, and Word still counts them: what follows the table goes to the next page. A row that
    /// may not split moves on whole and splits only at the top of a page that cannot hold it.
    /// </remarks>
    /// <summary>
    /// A table does not stand beside the floating objects and frames placed before it: it begins below those its part
    /// on the page would overlap, from Word 2013 on whatever their wrapping, before only those kept free above and
    /// below and those that leave it less than half its width right of them (measured with docx/local/fx-1 to fx-11 and ft-1 to ft-5: below a
    /// 40 pt shape wrapped square or top and bottom, also one beside a 70-row table's last rows on the page, and below a
    /// frame not beside text; a shape right of the table, one without wrapping and in mode 14 one wrapped square leave
    /// it, 340 pt beside it; docx/external/libreoffice/core-ooxml-pass/fdo78904_fileHang; extras-ooxmlexport/tdf162746:
    /// in mode 12 below a header's floating table that leaves 5 pt; tfh-*-14: below a shape wrapped square at the column's
    /// right, in the header or the body, that leaves 50, 65 or 85 % of a full-width table left of it; core-layout/
    /// table-fly-overlap, found by agent BI; core-layout/table-fly-overlap-spacing: a picture whose own box ends right
    /// of a narrow table, only its distance over it, leaves it). From Word 2013 on also below the objects anchored
    /// after it on the page, where the run before placed them (docx/local/tbo-*: a shape anchored in the paragraph
    /// after a table or later, over its last or first row, wrapped square or top and bottom; one without wrapping
    /// leaves it; openxml-sdk/Document: a cover page's text box over the last row of a table above a chart, the cover
    /// then on the next page). Known deviation: in mode 14 Word moves only the row such an object overlaps (tbo-14),
    /// ours leaves the table.
    /// </summary>
    /// <returns>
    /// How far the table moves across into the room beside a floating table of the text that it fits beside and would
    /// stand across, aligned there as in its column (measured with docx/local/ib-1, ib-2: a 90 pt table beside a
    /// 350 pt one at its right distance, centered in the room beside it; docx/external/libreoffice/extras-uiwriter/
    /// tdf134227).
    /// </returns>
    double BelowFloats(TableBox box, double left, XElement element, string? justification)
    {
        var (from, to) = (left + box.Left, left + box.Left + box.Width);
        var height = box.Rows.Sum(r => r.Height);
        var (columnLeft, columnWidth) = Column(column);
        // A floating table of the text the table fits beside, or whose own box it does not reach, leaves it there
        // (measured with docx/local/ib-1 to ib-7: a table of 90 pt beside one of 350 pt, of 468 pt below it;
        // docx/external/libreoffice/writerfilter-dmapper/floattable-then-table, extras-layout/tdf167526,
        // floattable-center-inline-overlap; extras-ooxmlexport/tdf92157: a table into the distance of a floating table
        // in the right margin stays).
        bool Beside(Exclusion e) => !e.Frame && !e.Story && (Math.Max(e.Left - columnLeft, columnLeft + columnWidth - e.Right) >= box.Width - 0.01
            || e.Left + e.DistanceLeft >= to - 0.01 || e.Right - e.DistanceRight <= from + 0.01);
        // So do the floating tables after it on the page whose places the run before settled where they reached it
        // (see PlaceFloatingTable; measured with docx/local/nfp-5: a table of 300 pt beside one of 100 pt at the
        // margin's left placed after it).
        var floatingTables = page!.FloatingTables.Concat(settled.Floats.TryGetValue(page.Number, out var known)
            ? known.Where(e => e.Banded != null && !page.FloatingTables.Any(f => Math.Abs(f.Left - e.Left) < 0.01 && Math.Abs(f.Top - e.Top) < 0.01))
            : []).ToList();
        var placed = page.Drawings.Select(ExclusionOf).OfType<Exclusion>().ToList();
        var later = context.Profile.TablesBelowAllFloats && settled.Floats.TryGetValue(page.Number, out var before)
            // (Those in a table's cells stand with it: measured with tables of one row with a VML picture each, the first
            // going on on the page of the second.)
            ? before.Where(e => e.Source is { } source && !e.Frame && !placed.Any(p => ReferenceEquals(p.Source, source))
                && !Docx.Vml.Written(source).Ancestors(Wml.W + "tc").Any())
            : [];
        var floats = placed.Concat(later).Concat(floatingTables.Where(e => !Beside(e)))
            .Where(e => (context.Profile.TablesBelowAllFloats || e.TopAndBottom
                         || to - e.Right < box.Width / 2 && e.Left + e.DistanceLeft < to - 0.01 && e.Right - e.DistanceRight > from + 0.01)
                        && e.Left < to - 0.01 && e.Right > from + 0.01).ToList();
        for (var moved = true; moved;)
        {
            moved = false;
            foreach (var e in floats)
            {
                if (e.Top < Math.Min(y + height, Bottom) - 0.01 && e.Bottom > y + 0.01)
                {
                    y = e.Bottom;
                    moved = true;
                }
            }
        }
        foreach (var e in floatingTables.Where(Beside))
        {
            if (e.Frame || e.Story || e.Top >= Math.Min(y + height, Bottom) - 0.01 || e.Bottom <= y + 0.01
                || e.Left + e.DistanceLeft >= to - 0.01 || e.Right - e.DistanceRight <= from + 0.01)
                continue;
            var (roomLeft, roomRight) = e.Left - columnLeft >= columnLeft + columnWidth - e.Right
                ? (columnLeft, e.Left) : (e.Right, columnLeft + columnWidth);
            if (roomRight - roomLeft < box.Width - 0.01)
                continue;
            var target = justification switch
            {
                "center" => roomLeft + (roomRight - roomLeft - box.Width) / 2,
                "right" or "end" => roomRight - box.Width,
                _ => roomLeft,
            };
            return target - from;
        }
        return 0;
    }

    /// <summary>
    /// A table of an OpenDocument text, or what is left of it from a row on, where frames stand on the page: most it runs across, those that keep
    /// the text off both of their sides it begins below, and beside those aligned to the left or right that have text at their other side it
    /// moves or gets narrower, all of it on the page, whichever of its rows they stand beside (measured with LibreOffice; a frame that leaves no
    /// room it runs across too). The box laid out for the room it then has.
    /// </summary>
    TableBox Cleared(TableBlock table, TableBox box, int row, double left, double width)
    {
        // Those in its own cells stand with it.
        var frames = PageExclusions().Where(e => e.Tables != null && e.Left < left + width - 0.01 && e.Right > left + 0.01
            && !(e.Source is { } source && Docx.Vml.Written(source).Ancestors(Wml.W + "tbl").Contains(table.Element))).ToList();
        if (frames.Count == 0 && box.Room == null)
            return box;
        for (var again = 0; again < frames.Count + 3; again++)
        {
            var end = Math.Min(y + (row > 0 ? box.Rows.TakeWhile(r => r.Header).Sum(r => r.Height) : 0) + box.Rows.Skip(row).Sum(r => r.Height), Bottom);
            var met = frames.Where(e => e.Top < end - 0.01 && e.Bottom > y + 0.01).ToList();
            if (met.FirstOrDefault(e => e.Tables == "below") is { } above)
            {
                y = above.Bottom;
                continue;
            }
            var room = (Left: met.Where(e => e.Tables == "left").Select(e => e.Right - left).DefaultIfEmpty(0).Max(), Right: met.Where(e => e.Tables == "right").Select(e => e.Left - left).DefaultIfEmpty(width).Min());
            (double, double)? wanted = met.Count == 0 || room.Right - room.Left < 1 ? null : room;
            if (Equals(wanted, box.Room))
                break;
            box = tables.Layout(table.Table, width, settings, before: stylePrevious != null ? context.Styles.ParagraphStyleOf(stylePrevious.Format.Style) : TableLayout.NoParagraph, room: wanted);
        }
        return box;
    }

    /// <param name="keeps">Whether the table is a block of the body (section <c>sectionIndex</c>, block
    /// <paramref name="index"/>), which keeps a checkpoint on each page it goes on to (see Keep).</param>
    /// <param name="resume">Where a run resumed from such a checkpoint takes the table's placing up again.</param>
    void PlaceTable(List<Block> blocks, int index, bool keeps = false, TableRun? resume = null)
    {
        var table = (TableBlock)blocks[index];
        var (left, width) = Column(column);
        if (resume != null)
        {
            PlaceRows(blocks, index, table, resume.Box, left, width, resume.BreakAfter, keeps, resume);
            return;
        }
        // A table right after another one continues it (TableLayout.Layout's joined).
        var joined = index > 0 && blocks[index - 1] is TableBlock { Table.Format.Floating: null } prior && table.Table.Format.Floating == null
                     && previousTable is { } p && ReferenceEquals(p.Block, prior) ? p.Box.BottomEdges : null;
        var box = LaidTable(table, width, stylePrevious, keep: false, joined);
        if (table.Table.Format.Floating == null)
            previousTable = (table, box);
        // A floating table that ends the document, no paragraph after it to anchor it, stands in the text (LibreOffice's
        // extras-ooxmlimport/table_width: at the body's top, not at its tblpY 513 pt).
        if (table.Table.Format.Floating is { } floating && box.Rows.Count > 0 && !ReferenceEquals(table, documentEnd))
        {
            PlaceFloatingTable(blocks, index, floating, box, left, width);
            return;
        }
        if (!columnEmpty)
            y += context.Led(pendingAfter, pendingExtra, 0);
        // A table whose first cell's first paragraph breaks the page before it (w:pageBreakBefore, its own or its
        // style's) begins on a new page, unless the page is still empty (docx/external/libreoffice/extras-ooxmlexport/
        // tdf89377_tableWithBreakBeforeParaStyle: two tables on pages of their own).
        if (table.Table.Rows.FirstOrDefault()?.Cells.FirstOrDefault()?.Blocks.FirstOrDefault() is ParagraphBlock { Format.PageBreakBefore: true }
            && !(columnEmpty && column == 0 && page!.Lines.Count == 0))
        {
            NewPage(section);
            top = Top.Break;
            (left, width) = Column(column);
        }
        // A table whose first row is kept with the next one begins a keep chain, unless it continues one (measured
        // with docx/local/tk1, tk4, tk7, tk9: such rows go to the next page with the paragraphs kept with them).
        var chained = previous != null ? previous.Format.KeepNext == true : tableKept;
        var moved = false;
        if (!columnEmpty && !chained && (RowKept(table.Table, 0) || Follows(table.Table) || Undivided(table.Table)) && ChainBreaks(blocks, index, null, width, y)
            || !columnEmpty && chained && Undivided(table.Table) && y + box.Rows.Sum(r => r.Height) > Bottom + 0.01)
        {
            NextColumn(natural: true);
            (left, width) = Column(column);
            moved = true;
        }
        if (context.Profile.OpenDocument)
            box = Cleared(table, box, 0, left, width);
        // A table whose cells' paragraphs have frame properties stands in that frame (docx/local/lb-1 to lb-4: Word
        // sets such a table at the margin's outside top, beside the frame before it, without them below it).
        else if (table.Table.Rows.FirstOrDefault()?.Cells.FirstOrDefault()?.Blocks.FirstOrDefault() is not ParagraphBlock { Format.Frame: not null })
            left += BelowFloats(box, left, table.Element, table.Table.Format.Justification);
        var breakAfter = BelowOwnDrawings(box, left, index + 1 < blocks.Count);
        tableKept = RowKept(table.Table, box.Rows.Count - 1);
        PlaceRows(blocks, index, table, box, left, width, breakAfter, keeps, null, moved);
    }

    /// <summary>
    /// A table's rows placed (see PlaceTable): from its first, or from where a run resumed within it takes its placing
    /// up again (<paramref name="resume"/>); in the body a checkpoint at the first row boundary on each page the table
    /// goes on to, where a run laying edited blocks out again stops if it stands as there before.
    /// </summary>
    void PlaceRows(List<Block> blocks, int index, TableBlock table, TableBox box, double left, double width, bool breakAfter, bool keeps, TableRun? resume, bool moved = false)
    {
        // On a text grid a table begins at a line of it, whatever its cells say (measured with LibreOffice).
        if (resume == null && settings.Grid is { } lineGrid)
            y += lineGrid.Next(y - page!.BodyTop);
        var headers = box.Rows.TakeWhile(r => r.Header).ToList();
        var headersHeight = headers.Sum(h => h.Height);
        // Whether the header rows were left off this column or page.
        var omitted = resume?.Omitted ?? false;
        var last = resume?.Last;
        var tableTop = resume?.TableTop ?? y;
        var tablePart = resume?.Part ?? new TablePart(true);
        // The table's alternative text, for the part of it on each page.
        var alternative = string.Join(": ", new[] { table.Table.Format.Caption, table.Table.Format.Description }.Where(t => !string.IsNullOrWhiteSpace(t)));
        void Describe()
        {
            if (alternative.Length > 0 && y > tableTop)
                page!.Alternatives.Add((alternative, left + box.Left, tableTop, box.Width, y - tableTop));
        }
        // Where the table breaks, the line below the page's last row closes it, and a frame (cell spacing) ends. True where the rows were laid
        // out again for the room there.
        bool Break(int row)
        {
            var before = box;
            if (last != null)
            {
                Lend(tablePart.Lent(last, box.Rows[^1], y, cut: true), left);
                Below(last, left, cut: true);
                tablePart = new TablePart(false);
            }
            overfull |= Levelled && last != null && Undivided(table.Table);
            Describe();
            // A table that moves whole leaves no frame behind (docx/external/poi/bib-chernigovka.netdo.ru_download_docs_17459: a
            // zero-height frame line at page 1's bottom, the cell-spacing table on page 2).
            if (y > tableTop + 0.01)
                TableLayout.Frame(box, left, tableTop, y, page!.Borders);
            NextColumn(natural: true);
            (left, width) = Column(column);
            // The part that goes on begins below the floating objects and frames there that it would overlap, as the
            // table does where it begins (openxml-sdk/complex0: rows going on below a header's frame on page 4).
            if (context.Profile.OpenDocument)
            {
                box = Cleared(table, box, row, left, width);
                if (!ReferenceEquals(box, before))
                {
                    headers = box.Rows.TakeWhile(r => r.Header).ToList();
                    headersHeight = headers.Sum(h => h.Height);
                }
            }
            else
                BelowFloats(box, left, table.Element, table.Table.Format.Justification);
            tableTop = y;
            // A part that goes on below rows of the page before begins below its frame's top line and the spacing; a
            // table that moves whole has them in its first row.
            if (last != null)
                y += box.ContinuationTop;
            return !ReferenceEquals(box, before);
        }
        // Footnotes of a row's cells need room below it as a paragraph's do.
        List<string> NotesOf(RowBox row) => row.Lines.SelectMany(l => l.Line.Notes ?? []).ToList();
        // Where the row's part in this column ends above a drawing of its own, and how far its content went down below
        // such drawings (see Around).
        double? partEnd = null;
        var down = 0.0;
        // Whether a row, all of it or its split, fits below a position in this column (as the loop below places it):
        // with the line that closes the table below it where the table breaks (measured with docx/local/tblbottom-*).
        bool Fits(RowBox row, double top) => top + row.Height + row.BottomBorderWidth <= Math.Min(Bottom - NotesHeight(NotesOf(row)), partEnd ?? double.MaxValue) + 0.01;
        (RowBox Head, RowBox Tail)? Split(RowBox row, double top, bool force = false)
        {
            (RowBox Head, RowBox Tail)? Cut(double end) => end - top > row.TopWidth + 1
                ? row.Split(end - top - row.CutRoom, force, page: context.Profile.OpenDocument ? PageHeight : double.MaxValue, level: Levelled) : null;
            var end = Math.Min(Bottom, partEnd ?? double.MaxValue);
            var parts = Cut(end);
            if (!context.Profile.OpenDocument || parts is not { } whole || footnotes == null || whole.Head.Lines.All(l => l.Line.Notes is not { Count: > 0 }))
                return parts;
            // In an OpenDocument text the lines before the cut leave room for the notes they refer to. A line whose last note does not find
            // room is the last before the cut, the note going on on the next page; where the note has room for more of its lines without the
            // cell's margin and line below the cut than with them, the line goes on too (measured with LibreOffice).
            var notes = new List<string>();
            int Shown(List<string> own, double room)
            {
                var (count, before) = (0, notes.ToList());
                foreach (var id in own)
                {
                    before.Add(id);
                    var left = room - NotesHeight(before);
                    if (left < -0.01)
                        return count + (Note(id).Cut(left + Note(id).Height - Note(id).Hangs - GoingOn).Shown?.Lines.Count ?? 0);
                    count += Note(id).Lines.Count;
                }
                return count;
            }
            foreach (var (line, margin) in whole.Head.Cells.SelectMany(c => c.Lines.Where(l => l.Line.Notes is { Count: > 0 }).Select(l => (Line: l, c.BottomMargin))).OrderBy(l => l.Line.Top))
            {
                var letters = top + line.Top + line.Line.FitHeight;
                var below = letters + margin + row.CutRoom;
                if (below > end + 0.01)
                    break;
                var own = line.Line.Notes!.Where(id => footnotes.ContainsKey(id) && !pageNotes.Contains(id) && !notes.Contains(id)).Distinct().ToList();
                if (below <= Bottom - NotesHeight([.. notes, .. own]) + 0.01)
                {
                    notes.AddRange(own);
                    end = Math.Min(end, Bottom - NotesHeight(notes));
                    continue;
                }
                end = Math.Min(end, 0.02 + (Shown(own, Bottom - below) == Shown(own, Bottom - letters) ? below : top + line.Top + below - letters));
                break;
            }
            return Cut(end) ?? (force ? parts : null);
        }
        // In an OpenDocument text a row that finds room itself, but not with the line below the table, is divided where it can be (measured with
        // LibreOffice: rows of four lines with lines of 1 to 6 points below the table's last row; rows of one line stay).
        bool Parts(RowBox row, double top) => row.CutRoom > row.BottomBorderWidth + 0.01 && top + row.Height + row.CutRoom > Bottom + 0.01 && Split(row, top) != null;
        bool Takes(RowBox row, double top) => Fits(row, top) || Split(row, top) != null;
        // The header rows of OpenDocument texts stand on every page of their table: a row that has no room below them there and cannot be
        // divided runs over the page's end (measured with LibreOffice).
        bool RunsOver(RowBox row) => context.Profile.OpenDocument && !row.Header && headers.Count > 0 && y <= page!.BodyTop + headersHeight + 0.01;
        // In OpenDocument texts a row that may not split does where it stands if no page has room for all of it below
        // the header rows (measured with LibreOffice's Cool16066_headlineAndUnsplittableRow). Where something else stands above it LibreOffice
        // looks only as far as the paragraph after the first that does not fit here: a row that is not higher than a page up to there goes on
        // to the next one first, unless the whole table has moved on before (measured with 84 rows of 36 lines in paragraphs of 1 to 36;
        // Cool16072_rowTallerThanPageStillSplits).
        bool Tall(RowBox row) => context.Profile.OpenDocument && row.CantSplit && !row.Header && row.Height + headersHeight > PageHeight + 0.01
            && (moved || y <= page!.BodyTop + headersHeight + 0.01 || row.Known(Bottom - y) + headersHeight > PageHeight + 0.01);
        // Before Word 2013 a row's own drawings of layoutInCell 0 that text goes around stand from the top of its part on
        // the page, however its content moves (CellAnchor.FromRowTop). Where one stands over the content of the row's part
        // here, the content goes below it, each cell's top margin below the drawing, if the line of its anchor then stays
        // on the page; where not even the first line or the row's at-least height would fit below it, the part ends above
        // it, the rest going on in the next; else the text runs over it (measured with docx/local/rpd-*, rpe-*: a
        // rectangle of 150 x 100 pt 410 pt below the part's top, lines of 20 pt; the content below it where the anchor's
        // line then stays, rpd-a, -d, -m, -n, on page 1 too, rpd-g; the text over it where that line would go off the
        // page, rpd-b, -c, -e, whatever the paragraphs, keeps, widow control, distances or margins, rpd-h to -l, -q to
        // -y, and where 21 pt or more are left below it, rpe-h145; the part ending above it with 19 pt or less left,
        // rpe-h147 to -h180, rpd-o, -p, or with less than the row's at-least height of 70 or 80 pt, rpe-l70, -l80, not
        // of 60, rpe-l60; mode 15 lays them out in the cell, rpd-a15, -b15; LibreOffice's core-objectpositioning/
        // tdf154863-img-move-crash and its copies docx/local/t154-*: seven pictures in a row of ten pages at least 118
        // pt high, mode 12, the content of pages 16 and 19 below them, page 18 ending above one with 81.3 or 110 pt left
        // below it, not 125, t154-r110, -r125, nor without the at-least height, t154-noleast).
        RowBox Around(RowBox row)
        {
            (partEnd, down) = (null, 0.0);
            if (!context.Profile.HonorsLayoutInCell || !row.Cells.Any(c => c.Anchors.Any(a => a.FromRowTop)))
                return row;
            static bool Holds(RowBox part, XElement source) => part.Cells.Any(c => c.Anchors.Any(a => ReferenceEquals(a.Anchor.Anchor, source)));
            RowBox? Here(RowBox candidate) => Fits(candidate, y) ? candidate : Split(candidate, y, force: columnEmpty)?.Head;
            var seen = new HashSet<XElement>(ReferenceEqualityComparer.Instance);
            while (Here(row) is { } part && part.Cells.SelectMany(c => c.Lines).ToList() is { Count: > 0 } lines)
            {
                var (top, bottom) = (y + lines.Min(l => l.Top), y + lines.Max(l => l.Top + l.Line.Height));
                var (anchor, area) = part.Cells.SelectMany(c => c.Anchors).Where(a => a.FromRowTop && !seen.Contains(a.Anchor.Anchor)).OrderBy(a => a.LineTop)
                    .Select(a => a.Offset(left, y))
                    .Select(a => (Anchor: a, Area: ExclusionOf(PlaceAnchor(a.Anchor, page!, a.ParagraphTop, a.LineTop, left, page!.TextWidth, a, a.CharacterX))))
                    .FirstOrDefault(o => o.Area is { } e && e.Top < bottom - 0.01 && e.Bottom > top + 0.01
                        && e.Left < left + box.Left + box.Width - 0.01 && e.Right > left + box.Left + 0.01);
                if (area == null)
                    break;
                var source = anchor!.Anchor.Anchor;
                seen.Add(source);
                var extra = area.Bottom - (y + row.TopWidth + down);
                if (extra <= 0.01)
                    continue;
                var lowered = row.Lowered(extra);
                var below = Bottom - area.Bottom >= row.Least - 0.01 ? Here(lowered) : null;
                if (below != null && Holds(below, source))
                {
                    (row, down) = (lowered, down + extra);
                    continue;
                }
                if (below == null)
                {
                    partEnd = area.Top;
                    if (Split(row, y, force: columnEmpty) is { } ends && Holds(ends.Head, source))
                        break;
                    partEnd = null;
                }
            }
            return row;
        }
        // A table of header rows only moves where they do not all fit, whether or not they fit a page (docx/external/
        // libreoffice/extras-ooxmlexport/tdf138020_all_rows_tblHeader: eight rows after a line go to the next page and
        // break there). Before Word 2013 header rows stand where they fit as other rows do, repeat after a break below
        // all of them and not after one between them (measured with docx/local/hk-*: in modes 11, 12 and 14 a header
        // row with room for no row below it stays and repeats on the next page; of two the first stays alone and the
        // second goes on with the table; docx/external/poi/bug57031).
        if (resume == null && headers.Count > 0 && !columnEmpty && context.Profile.HeaderRowsGoOn
            && (headers.Count < box.Rows.Count ? !Takes(box.Rows[headers.Count], y + headersHeight) : !Fits(headers[^1], y + headersHeight - headers[^1].Height)))
        {
            NextColumn(natural: true);
            (left, width) = Column(column);
            tableTop = y;
        }
        // On a text grid a row is laid out for the place it comes to stand at: the text of its cells begins at lines of the grid.
        RowBox OnGrid(RowBox row, int r)
        {
            if (settings.Grid is not { } grid || row.GridTop is not { } laidAt || (y - page!.BodyTop) % grid.Pitch is var from && Math.Abs(from - laidAt % grid.Pitch) < 0.02)
                return row;
            box = tables.Layout(table.Table, width, settings, before: stylePrevious != null ? context.Styles.ParagraphStyleOf(stylePrevious.Format.Style) : TableLayout.NoParagraph, room: box.Room, onGrid: (r, from));
            return box.Rows[r];
        }
        mergedDown.Clear();
        for (var r = resume?.Row ?? 0; r < box.Rows.Count; r++)
        {
            // A checkpoint on each page the table goes on to, at its first row boundary there, but where lines of cells
            // merged down go on into the row (see Keep); a run laying edited blocks out again stops there where it
            // stands as the run before stood (see Relayout).
            if (keeps && r > 0 && checkpoints != null && page!.Number != checkpointPage && floatingRests.Count == 0 && mergedDown.Count == 0)
            {
                var here = new TableRun(r, box, omitted, tableTop, last, breakAfter, tablePart);
                if (stops != null && stops.TryGetValue((sectionIndex, index, r), out var stop) && stop.Id == table.Id && stop.Table is { } then
                    && then.Holds(here) && SameFlow(stop))
                {
                    stoppedAt = stop;
                    return;
                }
                Keep(sectionIndex, index, table.Id, here);
            }
            var row = OnGrid(box.Rows[r], r);
            // Lines of cells merged down from the row before go on with this one (RowBox.Overflow).
            if (mergedDown.Count > 0)
            {
                row = row.With(mergedDown);
                mergedDown.Clear();
            }
            var (broke, noteSplit, whole) = (false, false, true);
            // A row kept with the next one that begins a keep chain inside the table goes to the next column with it
            // where the chain does not fit here (measured with docx/local/tkr-e, tkr-g; docx/external/libreoffice/
            // extras-ooxmlexport/tdf104061_tableSectionColumns: a heading row before a row of 173 pt at least).
            var moves = r > 0 && last != null && !columnEmpty && !Follows(table.Table) && RowKept(table.Table, r) && !RowKept(table.Table, r - 1)
                        && ChainBreaks(blocks, index, null, width, y, fromRow: r);
            row = Around(row);
            while (moves || !Fits(row, y) || Parts(row, y))
            {
                // A row stays where it fits itself and its last note shows a line at least, as a line of text does (see SplitNotes; measured
                // with own probes: rows with notes of 300 and 420 words in modes 14 and 15).
                if (!moves && NotesOf(row) is { Count: > 0 } notes && Math.Min(Bottom, partEnd ?? double.MaxValue) - y - row.Height - row.BottomBorderWidth is > -0.01
                    && SplitNotes(notes, Bottom - y - row.Height - row.BottomBorderWidth))
                {
                    noteSplit = true;
                    break;
                }
                // A row that does not fit splits at a line of each cell (unless it may not split, measured with
                // docx/local/tbl-autofit), else moves on; one that may not split splits at the top of a column it
                // does not fit either, and one that cannot split at all overflows. What goes on begins at its cells'
                // content top again, however far its part here went below its drawings.
                if (!moves && Split(row, y, force: columnEmpty || Tall(row)) is { } parts)
                {
                    overfull |= Levelled && (row.CantSplit && !Tall(row) || y + parts.Head.Height > Bottom + 0.01);
                    tablePart = tablePart.With(parts.Head, y);
                    PlaceRow(parts.Head, left, table.Id);
                    AddNotes(NotesOf(parts.Head));
                    notesYield |= context.Profile.OpenDocument && NotesYield;
                    last = parts.Head;
                    whole = false;
                    row = down > 0 ? parts.Tail.Lowered(-down) : parts.Tail;
                }
                else if (columnEmpty && carriedHere == null || !moves && RunsOver(row))
                {
                    overfull |= Levelled;
                    break;
                }
                else if (down > 0)
                    row = row.Lowered(-down);
                (partEnd, down) = (null, 0.0);
                if (Break(r) && whole)
                    row = box.Rows[r];
                moved |= r == 0 && whole;
                broke = true;
                omitted = !row.Header && headers.Count > 0 && !context.Profile.OpenDocument && !Takes(row, y + headersHeight);
                if (!row.Header && !omitted)
                {
                    foreach (var header in headers)
                    {
                        tablePart = tablePart.With(header, y, repeated: true);
                        PlaceRow(header, left, table.Id, repeated: true);
                        last = header;
                    }
                }
                if (whole)
                    row = OnGrid(row, r);
                else if (settings.Grid is { } grid && row.Cells.Count > 0)
                    row = row.Lowered(grid.Next(y - page!.BodyTop + row.Cells.Min(c => c.ContentTop)));
                if (row.Header || omitted || headers.Count == 0)
                    row = row.AtPageTop();
                else
                    row = row.UnderHeads();
                moves = false;
                row = Around(row);
            }
            partEnd = null;
            if (broke)
                row = row.Continued();
            // A cell merged down over rows that the page or column breaks is laid out along its part before the break:
            // its turned text along that part from its end (btLr) or its top (tbRl), its text aligned to the middle or
            // the bottom of that part, the rest of it going on as before (measured with docx/local/vmt-*: a cell merged
            // over rows of 102, 150.45 and 121.5 pt at least, the third on the next page, btLr and tbRl text in two lines
            // along the first two from their bottom or top, centered text from their top as it does not fit, in modes 11
            // and 15; LibreOffice's extras-layout/tdf127118).
            foreach (var cell in row.Cells.ToList())
            {
                if (cell.Along is not { } along)
                    continue;
                var (reach, k) = (y, r);
                for (var end = Math.Min(box.Rows.Count, r + along.Rows); k < end && Fits(k == r ? row : box.Rows[k], reach); k++)
                    reach += (k == r ? row : box.Rows[k]).Height;
                if (k > r && k < Math.Min(box.Rows.Count, r + along.Rows))
                    row = row.With(cell, along.Part(reach - y - row.TopWidth));
            }
            var began = columnEmpty;
            tablePart = tablePart.With(row, y);
            PlaceRow(row, left, table.Id);
            if (noteSplit)
                bodyEnd = y;
            else
            {
                AddNotes(NotesOf(row));
                notesYield |= began && NotesYield;
            }
            last = row;
        }
        // Lines merged down past the last row stand below it.
        if (mergedDown.Count > 0)
        {
            var from = page!.Lines.Count;
            TableLayout.Draw(new RowBox().With(mergedDown), 0, left, y, page.Lines, page.Shading, page.Borders, page.Strokes);
            Begin(page, from);
        }
        mergedDown.Clear();
        if (last != null)
            Lend(tablePart.Lent(last, box.Rows[^1], y, cut: false), left);
        // A table that another table follows directly continues in it: Word joins them, one line between (measured
        // with docx/local/tbl-geom); a floating table after it or before it joins nothing (docx/external/libreoffice/
        // extras-layout/floattable-not-wrapped-by-table: the bottom line before a floating table drawn).
        if (last != null && !(table.Table.Format.Floating == null && index + 1 < blocks.Count && blocks[index + 1] is TableBlock { Table.Format.Floating: null }))
        {
            Below(last, left);
            y += last.BottomBorderWidth;
        }
        Describe();
        TableLayout.Frame(box, left, tableTop, y, page!.Borders);
        if (omitted)
            y += headersHeight;
        pendingAfter = 0;
        pendingOwnAfter = 0;
        pendingExtra = 0;
        page!.TrailingSpace = 0;
        previous = null;
        stylePrevious = LastParagraph(table.Table);
        paragraphNumber++;
        if (breakAfter)
            NextColumn(natural: true);
    }

    /// <summary>
    /// Before Word 2013 a table's own drawings of layoutInCell 0 that text goes around, placed from their paragraph, the page
    /// or a margin, stand where the table's first layout puts them, and the table goes below those over it; where it then does not
    /// fit, it stays and what follows it goes on in the next column or page (measured with docx/local/nlm-12-0-*,
    /// nlm-14-0-*: a rectangle of 100 x 50 pt wrapped through in the last row's cell, aligned left in the column 0.05 pt
    /// below its paragraph, at the column's left at that row's top, the table below it; layoutInCell 1 and mode 15 not,
    /// nlm-12-1-*, nlm-15-*; cig-noin14, cig-noin12, ccl-out14: shapes placed from the column across; nlc-*: copies of
    /// LibreOffice's extras-ooxmlexport/tdf162541_notLayoutInCell_paraLeft, a picture wrapped through, square or top and
    /// bottom of 50 or 103.5 pt, the table staying at the page's top, the paragraphs after it on page 2 whatever the room
    /// left; unwrapped or without the picture they stay). True where what follows goes on so.
    /// </summary>
    bool BelowOwnDrawings(TableBox box, double left, bool followed)
    {
        if (!context.Profile.HonorsLayoutInCell || box.Rows.Count == 0)
            return false;
        var (lines, fills, borders, strokes) = (new List<PlacedLine>(), new List<FillRect>(), new List<FillRect>(), new List<Stroke>());
        var anchors = new List<CellAnchor>();
        var rowTop = y;
        foreach (var row in box.Rows)
        {
            TableLayout.Draw(row, row.Height, left, rowTop, lines, fills, borders, strokes, anchors);
            rowTop += row.Height;
        }
        var height = rowTop - y;
        if (y + height > Bottom + 0.01)
            return false;
        var over = new List<(XElement Source, PlacedDrawing Placed, double Bottom)>();
        foreach (var anchor in anchors)
        {
            var element = anchor.Anchor.Anchor;
            if ((string?)element.Attribute("layoutInCell") is not ("0" or "false")
                || (string?)element.Element(Docx.Drawings.Wp + "positionV")?.Attribute("relativeFrom") is null or "line" or "character")
                continue;
            var placed = PlaceAnchor(anchor.Anchor, page!, anchor.ParagraphTop, anchor.LineTop, left, page!.TextWidth, anchor, anchor.CharacterX);
            if (ExclusionOf(placed) is { } area && area.Left < left + box.Left + box.Width - 0.01 && area.Right > left + box.Left + 0.01
                && area.Top < y + height - 0.01 && area.Bottom > y + 0.01)
                over.Add((element, placed, area.Bottom));
        }
        if (over.Count == 0)
            return false;
        var below = over.Max(o => o.Bottom);
        if (below + height > Bottom + 0.01)
            return followed;
        foreach (var (source, placed, _) in over)
            heldInTable[source] = (page!.Number, placed.X, placed.Y);
        y = below;
        return false;
    }

    /// <summary>
    /// Where a floating drawing stands (catalog: drawing.anchor): its offset from, or its alignment in, the frame its
    /// wp:positionH and wp:positionV name (page, margin, column, the margins on either side, the paragraph, the
    /// line), or a percentage of it (wp14:pctPosHOffset); wp:simplePos gives the page position directly.
    /// </summary>
    /// <remarks>
    /// The paragraph's top lies above its own space before, below the space after the paragraph before it (where
    /// the larger of the two separates them, what the space before has more); the line's top is that of the line
    /// holding the anchor (measured with docx/local/anchor-rules, all within 0.05 pt).
    /// </remarks>
    /// <summary>
    /// An anchored drawing placed (Anchored), a text box that resizes to its text (a:spAutoFit) or does not wrap fitted
    /// to it as it is drawn, so that text goes around the box Word shows, not its saved or relative height (powertools/
    /// DB-GlossaryDocuments/HeaderContent-built, DB010-Template: boxes saved 69.85 and 110.55 pt high, 52.9 and 33.4
    /// pt with their text, one 20 % of the page high; openxml-sdk/Complex01: the object after a box saved 110.6 pt high
    /// stands 3.6 pt below its 30.4 pt).
    /// </summary>
    /// <param name="marginTop">Where the bottom margin begins for the drawings of a footer that reaches above it (see StoryOf), else null.</param>
    /// <summary>
    /// The height a drawing counts from that is placed from its paragraph, in an OpenDocument text (measured with LibreOffice): from below the
    /// room the paragraph before has below it, or from above that where the text says so; one placed from the paragraph's letters from these,
    /// whatever of the paragraph's own distance above them, which its place has within it for Word, is there.
    /// </summary>
    /// <param name="top">Where the paragraph begins, below the room the one before has below it.</param>
    /// <param name="after">The room the one before has below it.</param>
    /// <param name="own">What stands above the paragraph's letters from there on.</param>
    internal static double FromParagraph(LayoutProfile profile, AnchorInline anchor, double top, double after, double own)
    {
        if (!profile.OpenDocument || anchor.Anchor.Element(Docx.Drawings.Wp + "positionV") is not { } position || (string?)position.Attribute("relativeFrom") != "paragraph")
            return top;
        return position.OwnNumber("above") is { } above ? top + own - above / 20 : profile.DrawingsFromBefore ? top - after : top;
    }

    PlacedDrawing PlaceAnchor(AnchorInline anchor, PageBox page, double paragraphTop, double lineTop, double columnLeft, double columnWidth,
        CellAnchor? cell = null, double? character = null, IReadOnlyList<PlacedDrawing>? before = null, double? marginTop = null) =>
        Clear(Placed(anchor, page, paragraphTop, lineTop, columnLeft, columnWidth, cell, character, marginTop), before ?? page.Drawings, page.Section.PageWidth,
            context.Profile.OverlapStepsDown ? (page.BodyBottom, page.Section.PageHeight) : null);

    /// <summary>
    /// A floating drawing that may not overlap the drawings placed before it, or that one of them may not overlap
    /// (wp:anchor allowOverlap 0), moves right of the one it overlaps where it fits across the page, else below it
    /// (measured with docx/local/aov-*: a 200 pt rectangle over half of one before it right of that one, wrapped or not,
    /// placed from the page or its paragraph, whichever of the two forbids it, in either order; aov2-wide: of 400 pt
    /// below it; aov2-marg: right of it past the margin up to the page's edge; docx/external/libreoffice/extras-layout/
    /// tdf124600, extras-ooxmlexport/tdf124600b: a header's second text box below the first, one behind the text and
    /// wrapped square). Drawings behind the text without wrapping take no part (tdf120760_ZOrderInHeader: a page's
    /// background picture behind a header's band stays).
    /// </summary>
    /// <param name="legacy">
    /// Before Word 2013 the body's bottom and the page's height, where a drawing that moves with its paragraph or line
    /// first goes its own height down: still beside the one it overlaps and then past the body's bottom it stands there
    /// right of that one, else below that one where it fits on the page, else right of it as low as the page lets it
    /// (measured with docx/local/aoy-*-14, -12, aoz-*: in mode 14 a rectangle 112.82 pt wide and 60 to 120 pt high,
    /// centred on the column 14.2 pt below its paragraph, over one 63.21 x 94.39 pt centred on the margin: of 64 and 68
    /// pt below it, of 72 to 92 pt right of it and its own height down, of 96 to 110 pt below it, of 120 pt right of it
    /// at the page's bottom; with that one 70 to 130 pt high, 30 pt down, the bottom margin 2 cm less, in a paragraph of
    /// its own or the first of the two alike; placed from the page right only, aoy-page-14; LibreOffice's
    /// extras-ooxmlexport/tdf134114_allowOverlap; known deviation: without text beside the one it overlaps Word leaves
    /// it its own height down, aoz-short).
    /// </param>
    static PlacedDrawing Clear(PlacedDrawing drawing, IReadOnlyList<PlacedDrawing> before, double pageWidth, (double BodyBottom, double PageHeight)? legacy = null)
    {
        static bool Forbids(PlacedDrawing d) => (string?)d.Drawing.Attribute("allowOverlap") is "0" or "false";
        static bool Background(PlacedDrawing d) => d.Behind && new DrawingBox(d.Drawing).Wrap?.Name.LocalName == "wrapNone";
        if (Background(drawing))
            return drawing;
        var withText = legacy is { } &&
            (string?)drawing.Drawing.Element(Docx.Drawings.Wp + "positionV")?.Attribute("relativeFrom") is "paragraph" or "line";
        var planned = drawing.Y;
        for (var round = 0; round < 8; round++)
        {
            var hit = before.FirstOrDefault(p => !ReferenceEquals(p.Drawing, drawing.Drawing) && !Background(p) && (Forbids(p) || Forbids(drawing))
                && p.X < drawing.X + drawing.Width - 0.01 && drawing.X < p.X + p.Width - 0.01 && p.Y < drawing.Y + drawing.Height - 0.01 && drawing.Y < p.Y + p.Height - 0.01);
            if (hit == null)
                break;
            var right = hit.X + hit.Width + drawing.Width <= pageWidth + 0.01;
            if (withText && legacy is var (bodyBottom, pageHeight))
            {
                var (own, below) = (planned + drawing.Height, hit.Y + hit.Height);
                drawing = own < below - 0.01 && own + drawing.Height > bodyBottom + 0.01 && right ? drawing with { X = hit.X + hit.Width, Y = own }
                    : below + drawing.Height <= pageHeight + 0.01 ? drawing with { Y = below }
                    : drawing with { X = right ? hit.X + hit.Width : drawing.X, Y = Math.Min(own, pageHeight - drawing.Height) };
                continue;
            }
            drawing = right ? drawing with { X = hit.X + hit.Width } : drawing with { Y = hit.Y + hit.Height };
        }
        return drawing;
    }

    PlacedDrawing Placed(AnchorInline anchor, PageBox page, double paragraphTop, double lineTop, double columnLeft, double columnWidth,
        CellAnchor? cell, double? character, double? marginTop)
    {
        var placed = Unpinned(anchor, page, paragraphTop, lineTop, columnLeft, columnWidth, cell, character, marginTop);
        if (heldInTable.TryGetValue(anchor.Anchor, out var held) && held.Page == page.Number)
            return placed with { X = held.X, Y = held.Y };
        return settled.Pins.TryGetValue(anchor.Anchor, out var pin) && pin.Page == page.Number ? placed with { X = pin.X, Y = pin.Y } : placed;
    }

    PlacedDrawing Unpinned(AnchorInline anchor, PageBox page, double paragraphTop, double lineTop, double columnLeft, double columnWidth,
        CellAnchor? cell, double? character, double? marginTop)
    {
        var placed = Anchored(anchor, page, paragraphTop, lineTop, columnLeft, columnWidth, cell, character, context.Profile.AnchorsAsWord2010, marginTop);
        placed = placed with { Order = context.StackingOrder(anchor.Anchor) };
        // From Word 2013 on the shapes of a drawing in a cell that text goes around are cut at the cell's inside, between
        // the inner edges of its side lines and from its content's top to its bottom, its text box's text not (measured
        // with docx/local/cdr-pager, ccl-mar, ccl-thick, ccl-col: a 387 pt box in a 200 pt cell ends at it, margins of
        // 10 pt above and 15 pt below cut it there, those across not; ccl-14 not cut, ccl-none and ccl-behind unwrapped
        // not; docx/external/powertools/WC/WC048-Text-Box-in-Cell).
        if (context.Profile.CellsCutWrappedDrawings && cell?.Inside is { } inside && cell.Content is { } content
            && new DrawingBox(anchor.Anchor) is { Wraps: true, LeavesCell: false })
            placed = placed with { Clip = (inside.Left, content.Top, Math.Max(0, inside.Right - inside.Left), content.Height) };
        if (TextBoxLayout.GroupHeight(placed.Drawing, placed.Part, placed.ChildText, placed.Width, placed.Height,
            new PageFields(page.DisplayNumber, page.Section.PageNumberFormat, 0, 0) { Chapter = page.ChapterPrefix }, tables, settings, context.Theme) is { } high)
            placed = placed with { Height = high };
        return Held(Fitted(placed, anchor, page, tables, settings, context.Theme));

        // From Word 2013 on a drawing of the text that text goes around, placed from its paragraph or line, stays
        // between the margins with its effect extents, as high as it is drawn: past the bottom margin it moves up to end
        // there, above the top margin down to begin there, which wins (measured with docx/local/wrm-15, wrm-behind: 20
        // pt above the first paragraph at the margin, wrapped square or behind the text tight; wrm-14 above it in mode
        // 14, wrm-none unwrapped above it; eff-15: 20 pt above to 1 pt below a paragraph at the margin with 1.5 pt of
        // effect extent above it 1.5 pt below the margin, with 6 pt 6 pt below, its distance from the text not counted;
        // 60 pt high 20 to 30 pt below a paragraph lower down, with 6 pt of effect extent above and 3 pt below, ending at
        // the bottom margin; efd-15, efe-15, efi-15: unwrapped or placed from the margin or the page they stay, in mode
        // 14 too, efd-14; docx/external/libreoffice/extras-ooxmlimport/tdf60351, extras-ooxmlexport/
        // tdf160049_anchorMargin15).
        PlacedDrawing Held(PlacedDrawing drawing)
        {
            var box = new DrawingBox(anchor.Anchor);
            // OpenDocument texts say themselves where a drawing stays (measured with LibreOffice: frames, pictures and rectangles 170 pt high
            // at paragraphs 110 pt above the page's end and 28 pt above the first one, with three ways to wrap): on the page as a whole, its
            // paragraph where it is, or in the room of the text; in footers in theirs, in headers where they are.
            if ((string?)anchor.Anchor.Attribute(Wml.Own + "stays") is { } stays)
            {
                var celled = cell?.Text != null;
                var (first, last) = stays != "text" || celled ? (0, page.Section.PageHeight) : anchor.Part == context.MainPart ? (page.BodyTop, page.BodyBottom)
                    : marginTop is { } footer ? (footer, page.Section.PageHeight - page.Section.Footer) : (0, page.Section.PageHeight);
                return stays == "free" || stays == "text" && celled || (string?)anchor.Anchor.Element(Docx.Drawings.Wp + "positionV")?.Attribute("relativeFrom") is not ("paragraph" or "line") ? drawing
                    : drawing with { Y = Math.Max(Math.Min(drawing.Y, last - drawing.Height), first), Lifted = drawing.Y > last - drawing.Height + 0.01 };
            }
            if (!context.Profile.KeepsDrawingsInMargins || cell != null || anchor.Part != context.MainPart
                || (string?)anchor.Anchor.Element(Docx.Drawings.Wp + "positionV")?.Attribute("relativeFrom") is not ("paragraph" or "line")
                || !box.Wraps)
                return drawing;
            var (_, above, _, below) = DrawingBox.Outward(box.Effect);
            var s = page.Section;
            var lowest = s.PageHeight - s.Bottom - below - drawing.Height;
            return drawing with { Y = Math.Max(Math.Min(drawing.Y, lowest), s.Top + above), HeldUp = drawing.Y > lowest + 0.01 };
        }
    }

    /// <summary>A box of text that goes by its text (see TextBoxLayout.FitToText) as large as that makes it, at its place.</summary>
    internal static PlacedDrawing Fitted(PlacedDrawing placed, AnchorInline anchor, PageBox page, TableLayout tables, TextSettings settings, FreeSlate.Drawing.Theme? theme)
    {
        if (anchor.Text is not { Count: > 0 } text || placed.Body is not { } body)
            return placed;
        var shape = placed.Drawing.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Docx.Drawings.Wps + "wsp");
        var fitted = TextBoxLayout.FitToText(placed, text, body, shape, page, tables, settings, theme);
        // A box that grows or shrinks to its text is aligned as it then is (LibreOffice's core-doc/
        // text-box-word-wrap: a header box without wrapping saved 34.95 pt wide, 103.1 pt with its text, ends at the
        // page's right edge).
        var grown = fitted.Width - placed.Width;
        // One of an OpenDocument text says itself at which side it stands.
        if (Math.Abs(grown) > 0.01 && (string?)anchor.Anchor.Element(Docx.Drawings.Wp + "positionH")?.Attribute(Wml.Own + "held") is { } held)
            return fitted with { X = held == "r" ? placed.X - grown : placed.X };
        if (Math.Abs(grown) > 0.01 && anchor.Anchor.Element(Docx.Drawings.Wp + "positionH")?.Element(Docx.Drawings.Wp + "align")?.Value.Trim() is { } align)
        {
            var odd = page.DisplayNumber % 2 == 1;
            var move = align switch
            {
                "right" => grown,
                "center" => grown / 2,
                "inside" => odd ? 0 : grown,
                "outside" => odd ? grown : 0,
                _ => 0,
            };
            fitted = fitted with { X = fitted.X - move };
        }
        return fitted;
    }

    internal static PlacedDrawing Anchored(AnchorInline anchor, PageBox page, double paragraphTop, double lineTop, double columnLeft, double columnWidth,
        CellAnchor? cell = null, double? character = null, bool legacy = false, double? marginTop = null)
    {
        var element = anchor.Anchor;
        var alignedAcross = false;
        var box = new DrawingBox(element);
        var (w, h) = box.Extent;
        // The effect extents count outward only, for sizes relative to the page or the margins and for alignment.
        var effect = DrawingBox.Outward(box.Effect);
        var s = page.Section;
        // Sizes relative to the page or its margins (wp14:sizeRelH, wp14:sizeRelV; 0 % keeps the extent): shapes take
        // them as they are, pictures only both together, scaled evenly to fit them (measured with
        // docx/local/size-rel-shape and docx/local/size-rel), each less the effect extents across it (measured with
        // docx/local/relsz-*: 40 % of a 451.3 pt margin with 1.8 pt of effect extent right is 178.7 pt wide, with 1 pt
        // all round 178.5; 20 % of 697.9 pt high with 1 pt above and below 137.6; a picture fits into what is left;
        // scratch: powertools/WC/WC065-Textbox, DB-GlossaryDocuments/FooterContent-built).
        var oddPage = page.DisplayNumber % 2 == 1;
        var rightMargin = s.PageWidth - page.TextLeft - page.TextWidth;
        // Groups and canvases sized relative to the page go by their effect extents as shapes do and draw their
        // content as much larger as their own extent (a:xfrm a:ext) is than the anchor's (measured with
        // docx/local/gr-*: a group 50 % of the page wide with 1.2 pt of effect extent right 296.45 pt wide, centered as
        // 297.65 pt, in modes 14 and 15; docx/external/libreoffice/extras-ooxmlimport/groupshape-relsize: 90.9 % of
        // the page high, 10.55 pt of effect extent below, an own extent of 730.1 pt over an anchor's of 719.9 pt drawn
        // 765.4 pt high, centered as its share; core-ooxml-pass/fdo69616, extras-layout/tdf69648).
        var grouped = element.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Elements().FirstOrDefault()?.Name.LocalName is "wgp" or "wpc";
        double? Relative(string name, string percent, bool horizontal)
        {
            if (element.Element(Docx.Drawings.Wp14 + name) is not { } relative
                || !double.TryParse(relative.Element(Docx.Drawings.Wp14 + percent)?.Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var share)
                || share <= 0)
                return null;
            var frame = ((string?)relative.Attribute("relativeFrom"), horizontal) switch
            {
                ("page", true) => s.PageWidth,
                ("page", false) => s.PageHeight,
                ("leftMargin", _) => page.TextLeft,
                ("rightMargin", _) => rightMargin,
                ("topMargin", _) => s.Top,
                ("bottomMargin", _) => s.Bottom,
                // Across, Word takes the width of the margin on the other side than the one the drawing stands in
                // (measured with docx/local/srm-in, srm-out: margins of 127.6 and 72 pt, the inside on odd pages 72 pt
                // wide at the left, on even ones 127.6 pt at the right, the outside the other way round; docx/external/
                // libreoffice/extras-ooxmlexport/tdf133861_RelativeAnchorWidthFromInsideOutsideMargin, mirrored).
                ("insideMargin", true) => oddPage ? rightMargin : page.TextLeft,
                ("outsideMargin", true) => oddPage ? page.TextLeft : rightMargin,
                ("insideMargin", false) => oddPage ? s.Top : s.Bottom,
                ("outsideMargin", false) => oddPage ? s.Bottom : s.Top,
                (_, true) => page.TextWidth,
                (_, false) => s.PageHeight - s.Top - s.Bottom,
            };
            return Math.Max(0, frame * share / 100000 - (horizontal ? effect.Left + effect.Right : effect.Top + effect.Bottom));
        }
        var (relativeWidth, relativeHeight) = (Relative("sizeRelH", "pctWidth", true), Relative("sizeRelV", "pctHeight", false));
        if (element.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Element(Docx.Drawings.Pic + "pic") != null)
        {
            if (relativeWidth is { } rw && relativeHeight is { } rh && w > 0 && h > 0)
            {
                var scale = Math.Min(rw / w, rh / h);
                (w, h) = (w * scale, h * scale);
            }
        }
        else
            (w, h) = (relativeWidth ?? w, relativeHeight ?? h);
        double x, y;
        if ((string?)element.Attribute("simplePos") is "1" or "true" && element.Element(Docx.Drawings.Wp + "simplePos") is { } simple)
        {
            x = DrawingBox.Points((string?)simple.Attribute("x"));
            y = DrawingBox.Points((string?)simple.Attribute("y"));
        }
        else
        {
            var odd = page.DisplayNumber % 2 == 1;
            var positionH = element.Element(Docx.Drawings.Wp + "positionH");
            var fromH = (string?)positionH?.Attribute("relativeFrom");
            var (x0, xw) = fromH switch
            {
                "character" when character is { } at => (at, 0.0),
                // In a table cell: its text area, or the cell inside its lines for the page and the page margins.
                "page" or "leftMargin" or "rightMargin" or "insideMargin" or "outsideMargin" when cell?.Cell is { } inCell && !box.LeavesCell => inCell,
                _ when cell?.Text is { } text && (!box.LeavesCell || fromH is null or "column" or "character") => text,
                "page" => (0.0, s.PageWidth),
                "column" or "character" => (columnLeft, columnWidth),
                "leftMargin" => (0.0, page.TextLeft),
                "rightMargin" => (page.TextLeft + page.TextWidth, s.PageWidth - page.TextLeft - page.TextWidth),
                "insideMargin" => odd ? (0.0, page.TextLeft) : (page.TextLeft + page.TextWidth, s.PageWidth - page.TextLeft - page.TextWidth),
                "outsideMargin" => odd ? (page.TextLeft + page.TextWidth, s.PageWidth - page.TextLeft - page.TextWidth) : (0.0, page.TextLeft),
                _ => (page.TextLeft, page.TextWidth),
            };
            // Before Word 2013 an alignment in the column counts from the paragraph's indents, centering not, and an
            // aligned drawing placed down by an offset stands its effect extent lower (measured by agent AG in Word's
            // PDFs of LibreOffice's extras-ooxmlexport/tdf160049_anchorMargin14, mode 14: left aligned at a left indent
            // of 1701 twips, right aligned at a right indent of 1134, centered on the column, each 1.5 pt of effect
            // extent lower; offsets across not; tdf160049_anchorMargin2, tdf160077_layoutInCell).
            alignedAcross = legacy && positionH?.Element(Docx.Drawings.Wp + "align") != null;
            if (alignedAcross && fromH == "column")
                (x0, xw) = positionH!.Element(Docx.Drawings.Wp + "align")!.Value.Trim() switch
                {
                    "left" => (x0 + anchor.Indents.Left, xw - anchor.Indents.Left),
                    "right" => (x0, xw - anchor.Indents.Right),
                    _ => (x0, xw),
                };
            // Alignment places the shape with its effect extent (measured with docx/local/sa-d1, sa-d2: 80 pt left and
            // 36 pt above take a shape centered at the page's top 40 pt right and 36 pt down, with or without an effect;
            // sb-*, sc-*: each side counts where its alignment meets it, across the page and the margins), shapes sized
            // relative to the page or the margins too (relsz-3, -4, -5, -7: centered and right aligned with their
            // effect extents, the whole as wide as the share; docx/external/libreoffice/extras-ooxmlimport/
            // groupshape-relsize, powertools/DB-GlossaryDocuments/FooterContent-built).
            // A turned VML shape by its swapped box or its turned outline (see Vml.TurnedBox), with its effect extents.
            var turned = Docx.Vml.TurnedSides(element);
            // Another VML shape with its line (Vml.LineReachBox), in whole pixels from its box's corner: its left and
            // top pixel the first its line touches, its right and bottom the first past it (measured with
            // docx/local/vlh-*: 75 pt squares with lines of 0.75 and 3 pt 1 and 2 px from the page's right and bottom
            // edges; vlg-*: a 100 x 50 pt rectangle with a 3 pt line 2.67 and 2.33 pt; LibreOffice's
            // extras-ooxmlimport/n820504: a plaque centered on the page 0.375 pt right and 1.5 pt down of its box's
            // place, 89.8 → 99.8 %; core-objectpositioning/vml-vertical-alignment).
            static double Pixels(double points, bool up) => (up ? Math.Ceiling(points / 0.75 - 0.01) : Math.Floor(points / 0.75 + 0.01)) * 0.75;
            var line = Docx.Vml.LineReach(element);
            var (lineL, lineR) = line is { } across && positionH?.Element(Docx.Drawings.Wp + "align") != null
                ? (Pixels(across.L, up: true), Pixels(w + across.R, up: true) - w) : (0, 0);
            x = Position(positionH, x0, xw, w, odd, horizontal: true, (turned?.L ?? 0) + effect.Left + lineL, (turned?.R ?? 0) + effect.Right + lineR);
            // Before Word 2013 a drawing aligned left or right on the page stands in the margin beside the text, its
            // right edge at the left margin or its left edge at the right margin, as far as the page lets it, whatever
            // its effect extent (measured with docx/local/pgr-14, pgr2-12-*, pgr2-14-*: rectangles of 30, 61.5 and 100 pt,
            // right margins of 70.85 and 36 pt, effect extents of 0 to 3 pt and distances of 0 and 9 pt; on the page
            // from Word 2013 on, pgr-15, pgr2-15-*; docx/external/libreoffice/extras-ooxmlexport/tdf113183, found by
            // agent BG).
            if (legacy && fromH == "page" && cell?.Text == null
                && positionH?.Element(Docx.Drawings.Wp + "align")?.Value.Trim() is "left" or "right")
                x = positionH.Element(Docx.Drawings.Wp + "align")!.Value.Trim() == "left"
                    ? Math.Max(0, page.TextLeft - w) : Math.Min(page.TextLeft + page.TextWidth, s.PageWidth - w);
            var positionV = element.Element(Docx.Drawings.Wp + "positionV");
            var (y0, yh) = ((string?)positionV?.Attribute("relativeFrom")) switch
            {
                not ("paragraph" or "line") when cell?.Content is { } content && !box.LeavesCell => content,
                "page" => (0.0, s.PageHeight),
                "paragraph" => (paragraphTop, 0.0),
                "line" => (lineTop, 0.0),
                "topMargin" => (0.0, s.Top),
                "bottomMargin" => marginTop is { } footerMargin ? (footerMargin, s.PageHeight - footerMargin) : (s.PageHeight - s.Bottom, s.Bottom),
                "insideMargin" => odd ? (0.0, s.Top) : (s.PageHeight - s.Bottom, s.Bottom),
                "outsideMargin" => odd ? (s.PageHeight - s.Bottom, s.Bottom) : (0.0, s.Top),
                _ => (s.Top, s.PageHeight - s.Top - s.Bottom),
            };
            var (lineT, lineB) = line is { } down && positionV?.Element(Docx.Drawings.Wp + "align") != null
                ? (Pixels(down.T, up: true), Pixels(h + down.B, up: true) - h) : (0, 0);
            y = Position(positionV, y0, yh, h, odd, horizontal: false, (turned?.T ?? 0) + effect.Top + lineT, (turned?.B ?? 0) + effect.Bottom + lineB);
            // Before Word 2013 such a shape aligned one way and placed by an offset the other stands that way as far
            // past its offset as the offset is past the first pixel its line touches, counted from where the offset
            // counts from (measured with docx/local/vld-12, vld-14, vld-none: a triangle with a 3 pt line top aligned
            // 100 pt right of the page 104.75 pt right, not aligned at 100 pt, in mode 15 at 100 pt; vle-*: 100 to
            // 101.25 pt in steps of 0.25 pt, rectangles and triangles; vlj-12: 100 pt down from the page 101 pt down with
            // a 0.75 pt line, 101.75 pt with a 3 pt line, shapes in percent of the margins; n820504's plaque centered
            // across 36 pt down 39.75 pt down; extras-ooxmlexport/docxopenhyperlinkbox: a text box in percent 0 pt below
            // its paragraph's top at 70.85 pt 0.75 pt below it).
            if (legacy && line is { } reach)
            {
                if (positionH?.Element(Docx.Drawings.Wp + "posOffset") != null && positionV?.Element(Docx.Drawings.Wp + "align") != null)
                    x = x0 + 2 * (x - x0) - Pixels(x - x0 - reach.L, up: false);
                if (positionV?.Element(Docx.Drawings.Wp + "posOffset") != null && positionH?.Element(Docx.Drawings.Wp + "align") != null)
                    y = y0 + 2 * (y - y0) - Pixels(y - y0 - reach.T, up: false);
            }
            // In a cell a drawing that text goes around, aligned or placed by a percentage on the page or its margins,
            // stands at the cell's inside left and its content's top, the alignment and the percentage unseen (measured
            // with docx/local/cdr-pagec, cdr-pagecf: centered on the page at the cell's left line; cdr-pager: right of
            // the page and 2.5 % down at the cell's top left; docx/external/powertools/WC/WC048-Text-Box-in-Cell); one
            // without wrapping keeps its place (docx/external/libreoffice/extras-ooxmlimport/tdf97038: a picture behind
            // the text right and at the top of the cell's room).
            var wrapsInCell = cell != null && box is { Wraps: true, LeavesCell: false };
            var room = wrapsInCell ? DrawingBox.Outward(Room(element, w, h)) : default;
            if (wrapsInCell && cell?.Cell != null && fromH is "page" or "leftMargin" or "rightMargin" or "insideMargin" or "outsideMargin"
                && positionH?.Element(Docx.Drawings.Wp + "posOffset") == null)
                x = x0 + room.Left;
            if (wrapsInCell && cell?.Content != null && (string?)positionV?.Attribute("relativeFrom") is not ("paragraph" or "line")
                && positionV?.Element(Docx.Drawings.Wp + "posOffset") == null)
                y = y0 + room.Top;
            // There it also stays within the cell: across between the inner edges of its side lines, ending at the right
            // one or else beginning at the left one, and down not above its content's top (measured with
            // docx/local/ccl-col, ccl-left, ccl-up in modes 15 and 14: 150 pt boxes 120 pt right of and 50 pt left of the
            // column in a 200 pt cell end at its right and begin at its left, one 30 pt above its paragraph stands at the
            // cell's top; ccl-none, ccl-behind: without wrapping it keeps its place), its effect extents with it (measured
            // with extents of 1.5 and 4 pt left and right in modes 12, 14 and 15; docx/external/poi/drawing), a VML shape the
            // pixels its line takes (Room; measured with lines of 0.75, 3 and 6 pt).
            if (wrapsInCell && cell?.Inside is { } inside)
                x = Math.Max(inside.Left + room.Left, Math.Min(x, inside.Right - w - room.Right));
            if (wrapsInCell && cell?.Content is { } within)
                y = Math.Max(y, within.Top + room.Top);
            // A drawing that the text wraps around and that stands down from its paragraph or line stays on the page
            // across: past the right edge it ends there, past the left edge it begins there, wider than the page at its
            // left edge (measured with docx/local/clp-*: a 200 pt rectangle 450 pt right of the column or 500 pt right of
            // the page, wrapped square or top and bottom, ends at the page's edge, in modes 14 and 15; one 150 pt left of
            // the column begins at the page's edge, one of 700 pt there too; without wrapping or placed down from the
            // margin or the page it stays past the edge; docx/external/libreoffice/extras-ooxmlexport/tdf170908_delText).
            if (cell == null && (string?)positionV?.Attribute("relativeFrom") is null or "paragraph" or "line" && box.Wraps)
            {
                x = Math.Max(0, Math.Min(x, s.PageWidth - w));
                // Before Word 2013 it stays on the page down too: above the page's top it begins there, past its bottom
                // it ends there (measured with docx/local/vc-*: a 200 pt square 1000 pt above or 700 pt below its
                // paragraph, DrawingML or VML, wrapped square, at the page's top or ending at its bottom in modes 12 and
                // 14, unwrapped off the page; from Word 2013 the margins hold it; docx/external/libreoffice/
                // extras-ooxmlexport/tdf78902).
                if (legacy)
                    y = Math.Max(0, Math.Min(y, s.PageHeight - h));
            }
        }
        if (grouped && (relativeWidth != null || relativeHeight != null)
            && element.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData")?.Elements().FirstOrDefault()?.Elements()
                .FirstOrDefault(e => e.Name.LocalName == "grpSpPr")?.Element(Ns.A + "xfrm")?.Element(Ns.A + "ext") is { } own
            && Docx.Drawings.Extent(element) is var (anchorWidth, anchorHeight) && anchorWidth > 0 && anchorHeight > 0)
        {
            if (relativeWidth != null)
                w *= DrawingBox.Points((string?)own.Attribute("cx")) / anchorWidth;
            if (relativeHeight != null)
                h *= DrawingBox.Points((string?)own.Attribute("cy")) / anchorHeight;
        }
        return new PlacedDrawing(element, anchor.Part, x, y, w, h)
        {
            Behind = (string?)element.Attribute("behindDoc") is "1" or "true",
            Order = long.TryParse((string?)element.Attribute("relativeHeight"), out var order) ? order : 0,
            Text = anchor.Text,
            ChildText = anchor.ChildText,
        };

        double Position(XElement? position, double origin, double size, double extent, bool odd, bool horizontal, double before, double after)
        {
            // An offset places the extent, but the effect extent where the drawing is sized relative to the page or
            // margins in that direction, before Word 2013 in one or both (measured with docx/local/relsz-2, -6, -9 to -11:
            // 1 pt of effect extent all round puts a shape 40 % of the margin wide at offset 0 1 pt right; with boxes of
            // 40 % across alone and of 20 % down alone and 10 pt all round: 10 pt right and down each in modes 12 and 14,
            // right alone and down alone in mode 15; a shape of its own size stands at the offset).
            if (position?.Element(Docx.Drawings.Wp + "posOffset")?.Value is { } offset)
                return origin + DrawingBox.Points(offset) + ((horizontal ? relativeWidth : relativeHeight) != null || legacy && (relativeWidth ?? relativeHeight) != null
                    || !horizontal && alignedAcross ? before : 0);
            // A percentage places the extent with its effect extent before it, sized relative or not (measured with
            // docx/local/pcp-*: 20 % of the page across and 10 % down with 10 pt of effect extent left and top, from the
            // page and the margin, 10 pt right and down; docx/external/libreoffice/extras-ooxmlexport/
            // content-control-shape).
            if (position?.Element(Docx.Drawings.Wp14 + (horizontal ? "pctPosHOffset" : "pctPosVOffset"))?.Value is { } percent)
                return origin + size * DrawingBox.Points(percent) * 12700 / 100000 + before;
            var whole = before + extent + after;
            // Inside is the left or the top of the area on odd pages, the right or the bottom on even ones, whichever
            // margin the area is (measured with docx/local/vio-*: relative to the top and the bottom margin, the
            // margin and the page; libreoffice/core-objectpositioning/inside-outside-vert-align).
            return before + position?.Element(Docx.Drawings.Wp + "align")?.Value switch
            {
                "right" or "bottom" => origin + size - whole,
                "center" => origin + (size - whole) / 2,
                "inside" => odd ? origin : origin + size - whole,
                "outside" => odd ? origin + size - whole : origin,
                _ => origin,
            };
        }
    }

    /// <summary>A paragraph's borders and shading (w:pBdr, w:shd).</summary>
    internal sealed class Frame
    {
        public BorderLine? Top, Left, Bottom, Right, Between;
        public RgbColor? Fill;

        /// <summary>What it is filled with instead of its color (see <see cref="Shading.Ground"/>).</summary>
        XElement? ground;

        XElement? borders;
        double indentLeft, indentRight;

        /// <summary>
        /// Whether the box is as OpenDocument has it: just as far off the text as its sides say, those without a line too, its shading
        /// under all of it (measured with LibreOffice: boxes with lines, shading and shadows, alone and two in a row).
        /// </summary>
        bool exact;

        /// <summary>The shadow such a box casts: how far right and down, less than nothing left and up, and its color.</summary>
        (double X, double Y, RgbColor Color)? cast;

        /// <summary>Whether no paragraph after it goes on with it, however alike its own box is.</summary>
        bool alone;

        /// <summary>The stretch of the text it stands in (see ParagraphFormat.Stretch): boxes of two are never one (measured with LibreOffice).</summary>
        int stretch;

        public static Frame? Read(ParagraphFormat format, bool openDocument)
        {
            var fill = Shading.Color(format.Shading);
            var ground = openDocument ? Shading.Ground(format.Shading) : null;
            if (format.Borders == null && fill == null && ground == null)
                return null;
            var b = format.Borders;
            var frame = new Frame
            {
                Top = BorderLine.Read(b.Child("top")),
                Left = BorderLine.Read(b.Child("left") ?? b.Child("start")),
                Bottom = BorderLine.Read(b.Child("bottom")),
                Right = BorderLine.Read(b.Child("right") ?? b.Child("end")),
                Between = BorderLine.Read(b.Child("between")),
                Fill = fill,
                ground = ground,
                borders = b,
                // From a hanging first line's start (measured with docx/local/pbh-*: hanging 360 to 1080 twips with and
                // without a number, borders and shading alone, in modes 14 and 15; paragraphs of the same left indent
                // but other first lines in boxes of their own).
                indentLeft = format.BoxFrom ?? Math.Min(format.Left ?? 0, (format.Left ?? 0) + (format.FirstLine ?? 0)),
                indentRight = format.Right ?? 0,
                exact = openDocument,
                stretch = format.Stretch?.Number ?? 0,
            };
            if (openDocument && ((string?)b?.Attribute(Wml.Own + "shadow"))?.Split(' ') is [var x, var y, var color]
                && double.TryParse(x, NumberStyles.Float, CultureInfo.InvariantCulture, out var across) && double.TryParse(y, NumberStyles.Float, CultureInfo.InvariantCulture, out var down))
                frame.cast = (across, down, Shading.Value(color) ?? RgbColor.Black);
            if (openDocument && b?.Attribute(Wml.Own + "alone") != null)
            {
                (frame.alone, frame.borders) = (true, new XElement(b));
                frame.borders.SetAttributeValue(Wml.Own + "alone", null);
            }
            return frame.Top is { Visible: true } || frame.Left is { Visible: true } || frame.Bottom is { Visible: true }
                || frame.Right is { Visible: true } || frame.Between is { Visible: true } || fill != null || ground != null || frame.cast != null
                || openDocument && (frame.Top?.Kept > 0 || frame.Left?.Kept > 0 || frame.Bottom?.Kept > 0 || frame.Right?.Kept > 0) ? frame : null;
        }

        /// <summary>
        /// The room a shadowed top line keeps above the box, its width; a shadowed bottom line's band below it (measured
        /// with docx/local/psh-*: 3 and 1 pt lines on all sides, the top or the bottom alone, around one or two
        /// paragraphs; docx/external/libreoffice/extras-ooxmlexport/para-shadow).
        /// </summary>
        public double TopShadow => exact ? Math.Max(0, -(cast?.Y ?? 0)) : Top is { Visible: true, Shadow: true } t ? t.Total : 0;

        public double BottomShadow => exact ? Math.Max(0, cast?.Y ?? 0) : Bottom is { Visible: true, Shadow: true } b ? b.Total : 0;

        /// <summary>
        /// Whether the side lines run through the paragraph's space before, and through its space after: without shading they do where no
        /// top line, or bottom line, closes the box; with shading they are as long as it (measured with a hundred paragraphs of one to
        /// four lines, with and without shading and spaces, alone, two alike and beside others, in cells, frames and text boxes and at the
        /// ends of pages; at a page's top they reach above it by what the space before has more than the space after above it).
        /// </summary>
        public bool OpenAbove => !exact && Fill == null && Top is not { Visible: true };

        public bool OpenBelow => !exact && Fill == null && Bottom is not { Visible: true };

        /// <summary>Whether the frame has a line to show.</summary>
        bool Lined => Top is { Visible: true } || Left is { Visible: true } || Bottom is { Visible: true } || Right is { Visible: true }
                      || Between is { Visible: true };

        /// <summary>The frame of an HTML division at its indents (the margins of it and the divisions around it).</summary>
        public static Frame Division(HtmlDiv div, double indentLeft, double indentRight) => new()
        {
            Top = div.Top, Left = div.LeftLine, Bottom = div.Bottom, Right = div.RightLine,
            indentLeft = indentLeft, indentRight = indentRight,
        };

        /// <summary>
        /// Whether another paragraph's frame continues this one: the same borders and indents, whatever their shading
        /// (measured with docx/local/bordergroup-b1, -b3, -b4: bordered paragraphs with different fills or none share
        /// their lines, the between line too; docx/external/libreoffice/extras-ooxmlexport/
        /// tdf153964_topMarginAfterBreak15); paragraphs without borders where both are shaded, in whatever colors: the space between them
        /// is shaded too, the space after one in its color, what the space before the next has more in that one's (measured in modes 14
        /// and 15; other indents end the box).
        /// </summary>
        /// <param name="above">The box of the paragraph before this one's, which alone says in an OpenDocument text whether it ends with it (measured with LibreOffice).</param>
        public bool Follows(Frame? above) =>
            above is { alone: false } && stretch == above.stretch && XNode.DeepEquals(borders, above.borders) && (Lined || (exact ? Fill == above.Fill : Fill != null && above.Fill != null))
            && Math.Abs(indentLeft - above.indentLeft) < (exact ? 0.06 : 0.01) && Math.Abs(indentRight - above.indentRight) < 0.01;

        /// <summary>
        /// The box from <paramref name="boxTop"/> to <paramref name="boxBottom"/>: shading, then the sides, the top or
        /// between line and the bottom line. The shading reaches 1.4 pt left and 1.55 pt right of the text, the side
        /// lines stand their space outside it (measured with docx/local/pbdr). It goes on to a right line, but to a left one
        /// only where there is a right one too; else a gap as wide as the line's space stays (measured: the fifteen
        /// combinations of lines, spaces of 0 to 31 pt, lines of 0.5 to 6 pt, indented and hanging paragraphs).
        /// </summary>
        public void Draw(PageBox page, double columnLeft, double columnWidth, ParagraphFormat format, double boxTop, double boxBottom, bool top, bool bottom, double? between,
            IReadOnlyList<(double Top, double Bottom, List<(double Start, double End)> Segments)>? cuts = null, (double Above, double Below) joint = default) =>
            Draw(page.Shading, page.Borders, columnLeft, columnWidth, boxTop, boxBottom, top, bottom, between, cuts, joint);

        /// <summary>The shading alone, as a paragraph without borders has it: 1.4 pt left and 1.55 pt right of the text.</summary>
        public void DrawBare(PageBox page, double columnLeft, double columnWidth, double top, double bottom)
        {
            if (Fill is { } fill && bottom > top + 0.01)
                page.Shading.Add(exact ? new FillRect(columnLeft + indentLeft, top, columnWidth - indentLeft - indentRight, bottom - top, fill)
                    : new FillRect(columnLeft + indentLeft - 1.4, top, columnWidth - indentLeft - indentRight + 2.95, bottom - top, fill));
        }

        /// <param name="cuts">
        /// The lines that floating objects cut, top to bottom, whose shading covers only their segments, from 1.4 pt
        /// before a cut start to 1.55 pt after a cut end (measured with docx/local/psl-square, psl-behind: a yellow
        /// paragraph beside a rectangle wrapped square, or behind the text tight, shaded left and right of it line by
        /// line; docx/external/libreoffice/extras-ooxmlimport/tdf60351).
        /// </param>
        /// <param name="joint">How much of the box joins it to that of the paragraph above and below: the spaces between them.</param>
        public void Draw(List<FillRect> shadings, List<FillRect> lines, double columnLeft, double columnWidth, double boxTop, double boxBottom, bool top, bool bottom, double? between,
            IReadOnlyList<(double Top, double Bottom, List<(double Start, double End)> Segments)>? cuts = null, (double Above, double Below) joint = default)
        {
            var (near, far) = exact ? (0, 0) : (1.4, 1.55);
            var innerLeft = columnLeft + indentLeft - near - (Left is { Visible: true } il ? il.Space : Left?.Kept ?? 0);
            var innerRight = columnLeft + columnWidth - indentRight + far + (Right is { Visible: true } ir ? ir.Space : Right?.Kept ?? 0);
            var left = innerLeft - (Left is { Visible: true } l ? l.Total : 0);
            var right = innerRight + (Right is { Visible: true } r ? r.Total : 0);
            if (ground != null)
            {
                if (boxBottom > boxTop + 0.01)
                    shadings.Add(new FillRect(left, boxTop, right - left, boxBottom - boxTop, Fill ?? RgbColor.White) { Ground = ground, Joint = joint });
            }
            else if (Fill is { } fill)
            {
                var (fillLeft, fillRight) = (exact ? left : Right is { Visible: true } ? innerLeft : columnLeft + indentLeft - near, exact ? right : innerRight);
                // Between the top and the bottom line, which leave their strokes' gaps unshaded (measured with
                // docx/local/bsp2-other: a double line's 3 pt between its strokes white).
                var from = boxTop + (!exact && top && Top is { Visible: true } shadedTop ? shadedTop.Total : 0);
                var to = boxBottom - (!exact && bottom && Bottom is { Visible: true } shadedBottom ? shadedBottom.Total : 0);
                foreach (var (cutTop, cutBottom, segments) in cuts ?? [])
                {
                    if (cutTop > from + 0.01)
                        shadings.Add(new FillRect(fillLeft, from, fillRight - fillLeft, cutTop - from, fill));
                    foreach (var (start, end) in segments)
                    {
                        var segmentLeft = start <= indentLeft + 0.01 ? fillLeft : columnLeft + start - near;
                        var segmentRight = end >= columnWidth - indentRight - 0.01 ? fillRight : columnLeft + end + far;
                        if (segmentRight > segmentLeft)
                            shadings.Add(new FillRect(segmentLeft, cutTop, segmentRight - segmentLeft, cutBottom - cutTop, fill));
                    }
                    from = Math.Max(from, cutBottom);
                }
                if (to > from + 0.01)
                    shadings.Add(new FillRect(fillLeft, from, fillRight - fillLeft, to - from, fill));
            }
            // The shadow of a box of OpenDocument is the box again, moved: what of it stands out at the right or left and below or above.
            if (cast is { } shade)
            {
                var (from, to) = (boxTop + (top ? shade.Y : 0), boxBottom + (bottom ? shade.Y : 0));
                if (shade.X != 0)
                    lines.Add(new FillRect(shade.X > 0 ? right : left + shade.X, from, Math.Abs(shade.X), to - from, shade.Color));
                if (shade.Y != 0 && (shade.Y > 0 ? bottom : top))
                    lines.Add(new FillRect(Math.Max(left, left + shade.X), shade.Y > 0 ? boxBottom : boxTop + shade.Y, right - left - Math.Abs(shade.X), Math.Abs(shade.Y), shade.Color));
            }
            // Double and thin-and-thick lines in their strokes, as tables draw them (docx/external/poi/FancyFoot: a
            // thin-thick top line, 3 pt above 0.75 pt).
            // Embossed and engraved lines in their shades (docx/local/b3d-*). At the corners the strokes of both lines meet as
            // frames in one another (measured: boxes of double and of thick and thin lines).
            void Across(BorderLine line, double y, bool bottomLine = false)
            {
                var strokes = TableLayout.Painted(line).ToList();
                for (var i = 0; i < strokes.Count; i++)
                {
                    var (offset, thickness, color) = strokes[i];
                    var stroke = bottomLine ? strokes.Count - 1 - i : i;
                    var (from, to) = (left + Inside(Left, stroke, strokes.Count, false), right - Inside(Right, stroke, strokes.Count, true));
                    lines.Add(new FillRect(from, y + offset, to - from, thickness, color) { Reach = double.MaxValue });
                }
            }
            void Down(BorderLine line, double x, bool rightLine = false)
            {
                var strokes = TableLayout.Painted(line).ToList();
                for (var i = 0; i < strokes.Count; i++)
                {
                    var (offset, thickness, color) = strokes[i];
                    var stroke = rightLine ? strokes.Count - 1 - i : i;
                    var (from, to) = (boxTop + Inside(top ? Top : null, stroke, strokes.Count, false), boxBottom - Inside(bottom ? Bottom : null, stroke, strokes.Count, true));
                    lines.Add(new FillRect(x + offset, from, thickness, to - from, color) { Reach = double.MaxValue });
                }
            }
            // How far inside the box's edge a line's stroke, counted from outside, begins where another line crosses it.
            static double Inside(BorderLine? across, int stroke, int count, bool atEnd)
            {
                if (stroke == 0 || across is not { Visible: true })
                    return 0;
                var strokes = TableLayout.Painted(across).ToList();
                var k = strokes.Count == count ? stroke : strokes.Count - 1;
                var (offset, thickness, _) = strokes[atEnd ? strokes.Count - 1 - k : k];
                return atEnd ? across.Total - offset - thickness : offset;
            }
            // Shadows under the lines, black bands of a line's width as page borders have them: right of a shadowed
            // right line from below the top line down through the bottom line's width, below a shadowed bottom line from
            // inside the left line to the right shadow's edge (docx/local/psh-all, psh-right, psh-bottom).
            var topWidth = top && Top is { Visible: true } shadowTop ? shadowTop.Total : 0;
            if (cast == null && Right is { Visible: true, Shadow: true } shadowRight)
                lines.Add(new FillRect(right, boxTop + topWidth, shadowRight.Total, boxBottom + (bottom ? BottomShadow : 0) - boxTop - topWidth, RgbColor.Black));
            if (cast == null && bottom && Bottom is { Visible: true, Shadow: true } shadowBottom)
            {
                var from = left + (Left is { Visible: true } shadowLeft ? shadowLeft.Total : 0);
                lines.Add(new FillRect(from, boxBottom, right + (Right is { Visible: true } r2 ? r2.Total : 0) - from, shadowBottom.Total, RgbColor.Black));
            }
            if (Left is { Visible: true } leftLine)
                Down(leftLine, left);
            if (Right is { Visible: true } rightLine)
                Down(rightLine, right - rightLine.Total, rightLine: true);
            if (top && Top is { Visible: true } topLine)
                Across(topLine, boxTop);
            if (between is { } betweenY && Between is { Visible: true } betweenLine)
                Across(betweenLine, betweenY);
            if (bottom && Bottom is { Visible: true } bottomLine)
                Across(bottomLine, boxBottom - bottomLine.Total, bottomLine: true);
        }
    }

    /// <summary>
    /// A paragraph's box of an OpenDocument text that the next paragraph goes on with, as it was drawn: the page's place among the pages,
    /// the paragraph, the column's left edge and width, the box's top and the bottom of its last line, whether it has a top line and where
    /// its between line stands, and the rectangles it drew on the page.
    /// </summary>
    sealed record OpenBox(int Page, ParagraphBlock Block, double Left, double Width, double Top, double Bottom, bool Opens, double? Between, int Shading, int Shadings, int Borders, int Bordered);

    /// <summary>The box the paragraph before left open for the next one.</summary>
    OpenBox? openBox;

    /// <summary>
    /// Closes the box the paragraph before left open where the next one begins another page or column: the box ends there with its bottom
    /// line below the last line, without the space after the paragraph (measured with LibreOffice).
    /// </summary>
    void CloseBox()
    {
        if (openBox is not { } box)
            return;
        openBox = null;
        var there = pages[box.Page];
        if (Frame.Read(box.Block.Format, openDocument: true) is not { } frame || there.Shading.Count != box.Shading + box.Shadings || there.Borders.Count != box.Borders + box.Bordered)
            return;
        there.Shading.RemoveRange(box.Shading, box.Shadings);
        there.Borders.RemoveRange(box.Borders, box.Bordered);
        var below = BorderLine.Room(frame.Bottom);
        frame.Draw(there, box.Left, box.Width, box.Block.Format, box.Top, box.Bottom + below, box.Opens, bottom: true, box.Between);
        if (flow.FindLast(f => f.Boxed is { } p && p.Shading == box.Shading && p.Borders == box.Borders) is { Boxed: { } part } line)
        {
            line.Boxed = part with { Below = below, Reach = below, Bottom = true, Shadings = there.Shading.Count - box.Shading, Bordered = there.Borders.Count - box.Borders };
        }
    }

    /// <summary>
    /// How far a paragraph with mirrored indents (w:mirrorIndents) moves on an even page: its left indent becomes the
    /// inside one, its right the outside, the two trading places where page numbers are even; its lines break as they
    /// would (measured with docx/local/mirror).
    /// </summary>
    double Mirror(ParagraphFormat format) =>
        format.MirrorIndents == true && page!.DisplayNumber % 2 == 0 ? (format.Right ?? 0) - (format.Left ?? 0) : 0;

    /// <summary>A table's row placed at the current position, from the column's left; the page knows it as the table's (see PlacedRow).</summary>
    void PlaceRow(RowBox row, double left, int table, bool repeated = false)
    {
        // Lines of cells merged down that end below a table row go on with the next (RowBox.Overflow).
        if (!row.Header)
        {
            var (own, below) = row.Overflow();
            if (below.Count > 0)
            {
                row = own;
                mergedDown.AddRange(below);
            }
        }
        var anchors = new List<CellAnchor>();
        var from = page!.Lines.Count;
        TableLayout.Draw(row, row.Height, left, y, page.Lines, page.Shading, page.Borders, page.Strokes, anchors);
        if (!repeated)
            Begin(page, from);
        else
            Repeat(page, from);
        if (row.Place is { } place)
            page.TableRows.Add(new PlacedRow(table, place.Row, [.. place.Lines.Select(x => left + x)], y, row.Height, place.Extra, repeated, place.Uprights, place.Over, place.Under));
        foreach (var anchor in anchors)
            page.Drawings.Add(PlaceAnchor(anchor.Anchor, page, anchor.ParagraphTop, anchor.LineTop, left, page.TextWidth, anchor, anchor.CharacterX) is var drawing && repeated
                ? drawing with { Tag = Rendering.TagKey.Decoration } : drawing);
        y += row.Height;
        columnEmpty = false;
        sectionShown = true;
        breakPage = false;
    }

    /// <summary>The lines of a page from one on belong to a head row it repeats.</summary>
    static void Repeat(PageBox page, int from)
    {
        for (var k = from; k < page.Lines.Count; k++)
            page.Lines[k] = page.Lines[k] with { Repeated = true };
    }

    /// <summary>
    /// A page takes in the paragraphs of tables and frames that begin in its lines from one on: fields read which page they stand on
    /// and headers' STYLEREF their text as of the body's other paragraphs, and their bookmarks are the page's (measured with Word on
    /// fields saved with wrong results: PAGE and SECTIONPAGES in cells, PAGEREF of bookmarks in cells and nested tables, a header
    /// naming the headings in cells; a head row repeated on later pages keeps the number of its first).
    /// </summary>
    static void Begin(PageBox page, int from)
    {
        for (var k = from; k < page.Lines.Count; k++)
        {
            var placed = page.Lines[k];
            if (placed.Line is not { First: true, Paragraph: { } paragraph })
                continue;
            page.Beside.Add(paragraph);
            foreach (var name in FieldEvaluator.BookmarksOf(paragraph))
                page.Bookmarks.Add((name, placed.Left, placed.Top));
        }
    }

    /// <summary>Lines of cells merged down below the table row placed last, for the next (RowBox.Overflow).</summary>
    readonly List<CellPart> mergedDown = [];

    /// <summary>
    /// The lines below a row at the current position: where the page or column cuts the table after it, those that close
    /// its part there (RowBox.CutBottom).
    /// </summary>
    void Below(RowBox row, double left, bool cut = false)
    {
        var (borders, strokes, _) = cut ? row.CutBottom : (row.BottomBorders, row.BottomStrokes, row.BottomBorderWidth);
        foreach (var fill in borders)
            page!.Borders.Add(fill with { X = left + fill.X, Y = y + fill.Y });
        page!.Strokes.AddRange(strokes.Select(s => s.Offset(left, y)));
    }

    /// <summary>Draws the lines a part of a table has of the table's first and last row (see TablePart).</summary>
    void Lend(IEnumerable<((List<FillRect> Borders, List<Stroke> Strokes) Lines, double Y)> lent, double left)
    {
        foreach (var ((borders, strokes), top) in lent)
        {
            page!.Borders.AddRange(borders.Select(f => f with { X = left + f.X, Y = top + f.Y }));
            page.Strokes.AddRange(strokes.Select(s => s.Offset(left, top)));
        }
    }

    /// <summary>
    /// A part of a paragraph in one column or page as its drawings stand from it: the page, the part's top (for the
    /// paragraph's first part its own top where its first line stands as planned, else that line's) and the column.
    /// </summary>
    readonly record struct ParagraphPart(PageBox Page, double Top, double Left, double Width);

    /// <summary>
    /// What a floating drawing anchored in a paragraph stands from (see PlaceAnchor): the part of the paragraph its
    /// anchor's line is in, that line's top before floating objects pushed it down, the anchor's place across, how far
    /// those objects pushed the line down and where its room begins after them, and whether the line holds nothing
    /// (for drawings text does not go around, see LayoutProfile.PushedLinesMoveDrawings).
    /// </summary>
    readonly record struct AnchorFrame(ParagraphPart Part, double LineTop, double Character, double Push, double? RoomStart, bool EmptyLine);

    void Place(List<Block> blocks, int index)
    {
        var paragraph = (ParagraphBlock)blocks[index];
        // An empty paragraph that holds a section break after other text of its section takes no room before a
        // continuous section, no line and no space (measured with docx/local/colsect-*: sections of one or two columns,
        // in balanced columns too, in modes 12 and 15); alone in its section, before a section on a new page (whose
        // first paragraph its space after still shortens) or with text it is a line as any other
        // (docx/external/libreoffice/extras-ooxmlexport/tdf64372_continuousBreaks, tdf170003_bottomSpacing), except at
        // the top of a page a page break began, which the section after it takes (docx/local/pbs-1).
        // Text before it means text of the flow: a table in a frame alone before it leaves it a line, and an empty one in
        // a frame takes none (measured with docx/local/frsb-12, -14, -15: after a table in a frame an empty paragraph
        // ending the section takes a line, framed as the table's paragraphs none; docx/external/libreoffice/
        // extras-ooxmlexport/tdf164474).
        if (paragraph is { EndsSection: not null } && (paragraph.Format.Frame == null || index > 0)
            && (FlowBefore(blocks, index) && nextContinuous || paragraph.Format.Frame != null || breakPage && !nextContinuous && page!.Lines.Count == 0)
            && HoldsNothing(paragraph, context.Profile.SectionEndsPassHidden || !nextContinuous))
        {
            foreach (var bookmark in paragraph.Content.OfType<BookmarkInline>())
                page!.Bookmarks.Add((bookmark.Name, Column(column).Left, y));
            // At the top of a page its space after is the section's last, which the next paragraph's space before
            // has to exceed (measured with docx/local/sbb-a, sbb-b, sbb-c: after a page break, 200 pt after leave
            // nothing of 150 pt before, none all of it, in modes 14 and 15; docx/external/libreoffice/
            // extras-ooxmlexport/tdf170119_bottomSpacing).
            // Before a section on a new page its space after still shortens the next paragraph's space before and its
            // style still counts for contextual spacing (measured with docx/local/secb-b, secb-e in modes 12, 14 and 15:
            // a heading with 24 pt before 18 pt down below 6 pt after, at the top after one of its style with contextual
            // spacing; docx/external/libreoffice/extras-ooxmlexport/tdf170602_exportContext).
            sectionBreakAfter = SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null);
            if (columnEmpty && nextContinuous || !nextContinuous)
            {
                pendingAfter = SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null);
                pendingOwnAfter = OwnAfter(paragraph);
            }
            if (!nextContinuous)
            {
                stylePrevious = paragraph;
                page!.Passed.Add(paragraph);
            }
            return;
        }
        // A page or column break that begins a paragraph comes before it where the rest of the paragraph goes on in
        // the next page or column (LeadingBreak): its number, its space before and its text go there (measured with
        // docx/external/libreoffice/extras-ooxmlexport/wDateValueFormat: "1 Status" after a page break at the start of
        // its heading stands at the top of the next page, 12 pt down).
        var led = false;
        if (LeadingBreak(paragraph) is { } leading && !(leading.Type == "page" && BreakUnseen(paragraph)))
        {
            // The line of the break keeps the paragraph's shading where it stands, without its borders, below the space
            // after the paragraph before and without its own space before (measured with docx/local/bsp-lead-15, -14:
            // 12.7 pt of shading 8 pt below the box before, which closes; docx/external/libreoffice/extras-ooxmlexport/
            // tdf153964_topMarginAfterBreak14, -15).
            if (!context.Profile.OpenDocument && Frame.Read(paragraph.Format, context.Profile.OpenDocument) is { Fill: not null } bareFrame)
            {
                var (bareLeft, bareWidth) = Column(column);
                var bareTop = y + (columnEmpty ? 0 : pendingAfter);
                bareFrame.DrawBare(page!, bareLeft + Mirror(paragraph.Format), bareWidth, bareTop, bareTop + layout.Layout(paragraph, bareWidth, settings)[0].Height);
            }
            led = true;
            if (leading.Type == "page")
                NewPage(section);
            else
            {
                // The break takes no line of the column it ends in an OpenDocument text (measured with LibreOffice).
                if (column + 1 < section.Columns && section.LevelColumns)
                    columnBroken = Math.Max(columnBroken ?? 0, y);
                else if (column + 1 < section.Columns && context.Profile.BreaksKeepColumns)
                    columnBroken = Math.Max(columnBroken ?? 0, y + (columnEmpty ? 0 : pendingAfter) + layout.Layout(paragraph, Column(column).Width, settings)[0].Height);
                NextColumn(natural: false);
            }
            top = Top.Leading;
            paragraph = paragraph with { Content = paragraph.Content.Where(i => !ReferenceEquals(i, leading)).ToList(), TextOffset = paragraph.TextOffset + 1 };
        }
        var next = index + 1 < blocks.Count ? blocks[index + 1] as ParagraphBlock : null;
        var format = paragraph.Format;
        var (left, width) = Column(column);
        var lines = layout.Layout(paragraph, width, settings);

        var brokeBefore = false;
        if (format.PageBreakBefore == true && !(columnEmpty && column == 0 && page!.Lines.Count == 0))
        {
            NewPage(section);
            top = Top.Break;
            brokeBefore = true;
            (left, width) = Column(column);
        }
        // A paragraph pushed off the page its drawing goes back and forth on (see Paginate) begins the next column, a
        // new page in a section of one column (LibreOffice's extras-layout/fdo43573-2-min: two columns, the second of
        // the page filled as in Word, not left empty).
        else if (settled.ForcedBreaks.Contains(blocks[index].Id) && (section.Columns > 1 ? !columnEmpty : !(columnEmpty && column == 0 && page!.Lines.Count == 0)))
        {
            NextColumn(natural: true);
            (left, width) = Column(column);
        }

        // A boxed or shaded paragraph whose first line holds only a page or column break draws that line's shading
        // alone, without its borders and its space before (measured with docx/local/bsp-only-15, -14: 20.7 pt of
        // shading, the line and the space after, 8 pt below the box before, which closes).
        var bare = lines.Count > 0 && BreakOnly(lines[0]) && Frame.Read(format, context.Profile.OpenDocument) != null;
        // Each part of a box that a page's or column's end cuts is a box of its own in an OpenDocument text, with its top and its bottom
        // line and their distances, which every line leaves room for (measured with LibreOffice: paragraphs alone and joined to one box).
        var parted = context.Profile.OpenDocument && !bare ? Frame.Read(format, openDocument: true) : null;
        var closing = parted != null ? BorderLine.Room(parted.Bottom) + parted.BottomShadow : 0;
        var opening = parted != null ? parted.TopShadow + BorderLine.Room(parted.Top) : 0;
        // Where a section of such a text begins, and where it goes on in another page or column or behind a section within it, the room of
        // the first box's top stands above the box once more (measured with LibreOffice: boxes with lines, shading and shadows, in one and
        // two columns, over two pages, before and behind sections within others and tables of contents with titles; not in cells).
        var again = parted != null && format.Stretch is { Number: > 0 } ? opening : 0;

        // Space between this paragraph and the previous one.
        // A paragraph that begins a page of an OpenDocument text by its own wish has no neighbour above it (measured with LibreOffice).
        var before = bare ? 0 : context.Profile.OpenDocument && (led || brokeBefore) ? OwnBefore(paragraph) : SpaceBefore(paragraph);
        var spacing = SpaceAbove(before, brokeBefore);
        var gap = spacing.Here;
        if (!columnEmpty && (previous != null || context.Profile.OpenDocument) && lines.Count > 0)
            gap = context.Led(gap, pendingExtra, lines[0].LeadAbove);
        // All columns of an OpenDocument text's section begin below what its first paragraph has above it (measured with LibreOffice).
        if (section.LevelColumns && section.Columns > 1 && columnEmpty && column == 0 && gap > 0 && top is Top.Document or Top.Section or Top.Continuous)
        {
            y += gap;
            columnTop = columnsBottom = y;
            gap = 0;
        }
        balanced = false;
        // A continuous section that finds no room on the page any more begins the next one with the space it would have had above it (measured
        // in modes 12, 14 and 15: 30 pt before after 0 and 12 pt leave 30 and 18 pt at the top of the page, the break in the last paragraph of
        // the full page or in an empty one behind it; LibreOffice's extras-ooxmlexport/tdf90697_complexBreaksHeaders).
        var begins = !context.Profile.OpenDocument && columnEmpty && top == Top.Continuous;

        // Keep with next and keep lines together: move the paragraph to the next column when its keep chain has to
        // break here (ChainBreaks), when it keeps its lines together and they do not fit, also more than a column of
        // them (measured with docx/local/kc7, kc9), or when its first lines do not fit but would in an empty column. A
        // paragraph the one before it is kept with continues that one's chain, which was decided at its start: at the
        // top of a column a chain taller than the rest of it breaks where it must (docx/local/kc1, kc4), not at the top
        // of the columns of a section that begins below other text of the page, where it moves on as elsewhere, column
        // by column (docx/local/kcs-2-*, kcs-3-*: a heading kept with a paragraph, two lines from the page's end, takes
        // a section of two or three columns to the next page).
        while (!columnEmpty || columnTop > page!.BodyTop + 0.01 || Levelled)
        {
            var chained = previous != null ? previous.Format.KeepNext == true : tableKept;
            // A paragraph that goes on with a unit of kept lines needs room only for the notes before the unit.
            var bottom = chained && keptNotes is { } open && open.Page == page ? Math.Min(page!.BodyBottom - open.Height, BodyEnd) : Bottom;
            bool moves;
            var counted = MarkLine(paragraph, lines, lines.Count - 1) ? lines.Take(lines.Count - 1).ToList() : lines;
            var framed = parted != null ? closing + (parted.Follows(previous != null ? Frame.Read(previous.Format, openDocument: true) : null) ? 0 : opening + (format.Stretch is { First: true } ? again : 0)) : 0;
            if (format.KeepNext == true && index + 1 < blocks.Count && blocks[index + 1] is ParagraphBlock or TableBlock && !chained)
                moves = ChainBreaks(blocks, index, lines, width, y + gap + framed);
            else if (format.KeepLines == true)
                moves = y + gap + framed + Needed(context.Profile.OpenDocument ? Beside(paragraph, counted, left, width, y + gap + framed, PageExclusions()) : counted) > bottom + 0.01;
            else
            {
                var needed = gap + framed + FirstLines(counted, format);
                moves = y + needed > bottom + 0.01 && needed - gap <= PageHeight + 0.01;
            }
            if (!moves || MarkBeforePage(paragraph))
                break;
            CloseBox();
            NextColumn(natural: true);
            var laid = width;
            (left, width) = Column(column);
            // In a column of another width (w:cols with w:equalWidth 0) the paragraph breaks its lines anew before it
            // is measured there (measured with docx/local/cc-*: openxml-sdk/complex0's heading, two lines in a 264 pt
            // column, needs four in the 132 pt one beside it and goes to the next page; in one 216 pt wide, cc-equal,
            // or shortened to a word, cc-short, it stays in that column).
            if (Math.Abs(width - laid) > 0.01)
                lines = layout.Layout(paragraph, width, settings);
            gap = begins ? spacing.Here : BelowPageTop ? spacing.Excess : 0;
        }

        // Paragraph borders and shading (catalog: paragraph.borders): paragraphs with the same borders form one box,
        // the top line above the first, the bottom line below the last, the between line between them; a line and
        // its space take room in the paragraph.
        // A paragraph goes on with the box of the one before it in another column or page too, without a top line
        // there; one that begins with a page or column break opens a box of its own after it, and the box before it
        // closes (measured with docx/local/bsp-end-15, -14, bsp-lead-*, bsp-only-*, bsp2-flow, bsp2-flowc).
        var frame = Frame.Read(format, context.Profile.OpenDocument);
        var continues = frame != null && !led && previous != null && (!columnEmpty || top == Top.Break && parted == null) && frame.Follows(Frame.Read(previous.Format, context.Profile.OpenDocument));
        var nextContinues = frame != null && next != null && !StartsWithBreak(next) && Frame.Read(next.Format, context.Profile.OpenDocument)?.Follows(frame) == true;
        if (!continues)
            CloseBox();
        // The box of a paragraph that goes on with the one before begins below that one's space after, which lies in
        // the box before (bsp2-gap: 8 pt after "A" in its shading, the 22 pt more before "B" in B's); at the top of a
        // column the space before it dropped lies above the column (bsp-end, bsp2-flow: "B" at the top margin, its
        // shading 22 pt above it). So do side lines without shading and a top line (see Frame.OpenAbove).
        var fromAbove = continues || !bare && frame is { OpenAbove: true };
        var boxTop = !fromAbove ? y : columnEmpty ? y - Math.Max(0, spacing.Between - pendingAfter - gap) : y + pendingAfter;
        // The paragraph's top for drawings placed relative to it: its own space before lies inside it.
        var ownBefore = columnEmpty ? gap : Math.Max(0, gap - pendingAfter);
        // HTML divisions with borders frame their paragraphs like paragraph borders, at the division's indents; a
        // division's top line and space come before its first paragraph, its bottom line after its last (measured with
        // docx/local/html-divs).
        var divisions = Divisions(format.DivId);
        var previousDivisions = previous != null ? context.Divs.Chain(previous.Format.DivId).Select(d => d.Id).ToHashSet() : [];
        var nextDivisions = next != null ? context.Divs.Chain(next.Format.DivId).Select(d => d.Id).ToHashSet() : [];
        var divisionTops = new double[divisions.Count];
        for (var d = 0; d < divisions.Count; d++)
            divisionTops[d] = y;
        y += gap;
        for (var d = 0; d < divisions.Count; d++)
        {
            if (!columnEmpty && previousDivisions.Contains(divisions[d].Div.Id))
                continue;
            divisionTops[d] = y;
            y += BorderLine.Room(divisions[d].Frame.Top);
        }
        var paragraphTop = (Page: page!, Top: y - ownBefore);
        var (afterAbove, ownAbove) = (columnEmpty ? 0 : pendingAfter, ownBefore);
        double TopOf(AnchorInline anchor) => FromParagraph(context.Profile, anchor, paragraphTop.Top, afterAbove, ownAbove);
        var betweenAt = y;
        double? betweenLine = null;
        var aboveBox = y;
        if (frame != null)
        {
            if (bare)
                boxTop = y;
            else if (!continues)
            {
                y += frame.TopShadow + (columnEmpty || format.Stretch is { First: true } ? again : 0);
                if (!fromAbove)
                    boxTop = y;
                y += BorderLine.Room(frame.Top);
            }
            else if (frame.Between is { Visible: true } between)
            {
                // The between line has its space above and below it (measured with docx/local/pbdr), the one above it in the paragraph
                // above (see FinishBox): at the top of a column or page, where the box goes on, it stands as a top line does (measured:
                // paragraphs of the same box over a column's and a page's end).
                betweenAt = y;
                betweenLine = y;
                y += between.Total + between.Space;
            }
        }
        var boxRoom = y - aboveBox;
        // An object kept free above and below that reaches down to its paragraph's place pushes the lines already in
        // the column that it overlaps below it, the page laid out again with it; where the paragraph would then no
        // longer begin in the column, it takes the paragraph to the next, where the object then stands (measured with
        // docx/local/uc-1 to uc-5, ud-*: lines before an anchor paragraph go below a rectangle at the top margin of 100
        // or 650 pt, before one of 690 pt they stay and the anchor goes to the next page with it; docx/generated/
        // wrapping, docx/local/compat11-wrapping: a rectangle ending above the anchor, the rest of the page stays
        // empty; tall-t: one ending above the anchor, which stays, a picture line before it going below it;
        // docx/external/libreoffice/extras-layout/fdo43573-2-min).
        var wasEmpty = columnEmpty;
        // Drawings anchored after a page or column break of the paragraph stand with its later part (see the placing
        // below), not beside its first lines (found by agent BE in Word's PDF of docx/external/libreoffice/
        // extras-ooxmlexport/tdf153613_anchoredAfterPgBreak6: a picture wrapped square after "x" and a page break
        // only on the second page, "x" at the first page's top).
        var firstPart = FirstPartAnchors(paragraph);
        // How far below the first line's top the line of an anchor ends, the paragraph's space after below its last.
        double LineBottom(AnchorInline anchor)
        {
            var at = Math.Max(0, lines.FindIndex(l => l.Anchors?.Any(a => ReferenceEquals(a, anchor)) == true));
            return lines.Take(at + 1).Sum(l => l.Height) + (at >= lines.Count - 1 ? SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null) : 0);
        }
        if (!columnEmpty && firstPart.Any(anchor =>
                ExclusionOf(PlaceAnchor(anchor, page!, TopOf(anchor), y, left, width)) is { TopAndBottom: true } e && e.Top < y - 0.01 && e.Bottom > page!.BodyTop
                && Pushed(e) is { } top && e.Bottom + y - top + (lines.Count > 0 ? lines[0].FitHeight : 0) > Bottom + 0.01))
        {
            NextColumn(natural: true);
            (left, width) = Column(column);
        }
        // An object that wraps text and moves with its paragraph, moved up by the bottom margin (see Unpinned), takes the
        // paragraph to the next page where it then reaches with its effect extent above the bottom of its line, the
        // paragraph's space after below a last line, from Word 2013 (measured with docx/local/af-over, af-over-tb,
        // af-huge: a text box 330 or 700 pt high, square or top and bottom, at the top of a paragraph 500 pt down a
        // Letter page goes to the next page with it; af-fit, 180 pt, stays; af-over-none in front of the text,
        // af-over-page and af-over-margin placed from the page or the margin stay; af-over-14 in Word 2010 stays; efg-15,
        // efh-15: 50 pt below a line from 125.35 to 136.85 pt rectangles of 60 to 71 pt stay, ending at the margin, of
        // 71.5 pt and more go, below a line of 20 pt text one of 60 pt; efi-15: one of 68 pt with 3 pt of effect extent
        // above it goes, with 4 pt of distance from the text stays, 12 pt of space after take one of 65 pt along, a line
        // of 1.5 lines not; docx/external/libreoffice/extras-ooxmlexport/tdf123243, tdf115719).
        else if (!columnEmpty && context.Profile.HeldDrawingsTakeParagraph && firstPart.Any(anchor =>
                     lines.FindIndex(l => l.Anchors?.Any(a => ReferenceEquals(a, anchor)) == true) <= 0
                     && PlaceAnchor(anchor, page!, TopOf(anchor), y, left, width) is { HeldUp: true } placed && ExclusionOf(placed) != null
                     && placed.Y - Math.Max(0, new DrawingBox(placed.Drawing).Effect.Top) < y + LineBottom(anchor) - 0.01))
        {
            NextColumn(natural: true);
            (left, width) = Column(column);
        }
        // Moved on before its first line, the paragraph begins at the top of the new column, where from Word 2013 on the
        // drawings placed from it stand (measured with docx/local/af-over-tb: a text box wrapped top and bottom at the
        // next page's top, the paragraph's line below it); before, they stand as far down as they did (docx/external/
        // libreoffice/extras-layout/fdo43573-2-min, mode 14: a picture 2.7 pt below an empty paragraph moved to the right
        // column stands where it stood in the left; so do drawings that go back and forth, np-a14, np-a15). So does its
        // box.
        if (!wasEmpty && columnEmpty && context.Profile.DrawingsFollowMovedParagraph)
            (paragraphTop, afterAbove, ownAbove) = ((page!, y), 0, 0);
        if (frame != null && !bare && !wasEmpty && columnEmpty)
        {
            boxTop = fromAbove ? y - spacing.Excess : y + again + frame.TopShadow;
            if (!fromAbove)
                y = boxTop + (BorderLine.Room(frame.Top));
            betweenLine = null;
        }
        // Lines beside floating objects of the page are laid out again in the room the objects leave; the paragraph's
        // own objects, placed after its lines, count where they will stand (not where the run before put them).
        var exclusions = PageExclusions();
        // From Word 2013 on an object of the paragraph taller than the page's body, its effect extents with it, leaves
        // the paragraph's first line where it would stand without it and takes the lines after it below it, whatever its
        // wrapping (measured with docx/local/tlw-15: rectangles of 201 pt, and of 190 pt with a bottom effect extent of
        // 12 pt, on a body of 200 pt, wrapped square or top and bottom: the first line over them, the second on the next
        // page; 199 pt, and 190 pt 12 pt apart from the text, wrap; tlw-14, tlw-12 wrap; bhy-*: docx/external/
        // libreoffice/extras-ooxmlexport/tdf160049_anchorMargin15, a picture of 117.75 pt and 2.25 pt of effect extents
        // on a body of 118 pt, wrapped through on its left), before only where it is wrapped through or tight
        // (docx/local/bwr-14-*: a square of 117.75 pt with those effect extents wrapped through on its left leaves the
        // line over it, behind the text or in front of it, wrapped square it does not, nor one of 100 pt;
        // tdf160049_anchorMargin14).
        var tall = new List<Exclusion>();
        var owned = new Dictionary<AnchorInline, Exclusion>(ReferenceEqualityComparer.Instance);
        // Those of them the bottom margin moved up, with how far down they and their effect extents then begin.
        var held = new Dictionary<AnchorInline, double>(ReferenceEqualityComparer.Instance);
        // Those an OpenDocument text moved up into the page, where they do not fit.
        var lifted = new HashSet<AnchorInline>(ReferenceEqualityComparer.Instance);
        // Each where it then stands, clear of the paragraph's drawings before it (see Clear; docx/local/aox-*, aoy-*:
        // the text beside a rectangle that may not overlap where it moved, not where it was placed).
        void Own()
        {
            var placedOwn = new List<PlacedDrawing>();
            foreach (var anchor in firstPart)
            {
                var placed = PlaceAnchor(anchor, page!, TopOf(anchor), y, left, width, before: [.. page!.Drawings, .. placedOwn]);
                placedOwn.Add(placed);
                if (ExclusionOf(placed) is { } own)
                {
                    owned[anchor] = own;
                    if (placed.Lifted)
                        lifted.Add(anchor);
                    if (placed.HeldUp)
                        held[anchor] = placed.Y - Math.Max(0, new DrawingBox(placed.Drawing).Effect.Top);
                    if ((own.TopAndBottom || !context.Profile.OpenDocument && own.Left < left + width - 0.01 && own.Right > left + 0.01) && Above(anchor.Anchor)
                        && page!.Lines.Any(l => !l.Story && l.Left > left - 0.01 && l.Left < left + width - 0.01
                            && l.Top < own.Bottom - 0.01 && l.Top + l.Line.Height > own.Top + 0.01))
                        reaching.TryAdd(anchor.Anchor, (page.Number, placed.X, placed.Y));
                    // LibreOffice has no such rule: the text stands below the object, on the next page (measured).
                    if (!context.Profile.OpenDocument && (context.Profile.TallDrawingsTakeLines || new DrawingBox(placed.Drawing).Tight)
                        && ExtentHeight(placed) > page!.BodyBottom - page.BodyTop + 0.01)
                    {
                        own = own with { TopAndBottom = true };
                        tall.Add(own);
                    }
                    exclusions.RemoveAll(e => e.Source != null && ReferenceEquals(e.Source, own.Source));
                    exclusions.Add(own);
                }
            }
        }
        Own();
        // Before Word 2013 a paragraph's space after counts against the floating table it stands with (the one before
        // it): where it reaches the table, the paragraph goes below it (measured with docx/local/fla-16-*-14: an empty
        // paragraph and "Anchor", 13.8 pt high with 8 pt after, above a table 16 pt below their top go below it; without
        // space after, or with the table 24 pt down, they stay; from Word 2013 on, fla-*-15, they stay; LibreOffice's
        // core-text/floattable-overlap and floattable-wrap-empty-para-legacy, found by agents BK and BM; uitest/
        // tdf124675: a later paragraph of two lines keeps its first above the table).
        var raisedAfter = 0.0;
        if (context.Profile.SpaceAfterMeetsFloats && SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null) is var spaceAfter and > 0.01)
        {
            for (var i = 0; i < exclusions.Count; i++)
            {
                if (!exclusions[i].Frame && !exclusions[i].Story && exclusions[i].Anchor?.Id == paragraph.Id)
                {
                    exclusions[i] = exclusions[i] with { Top = exclusions[i].Top - spaceAfter };
                    raisedAfter = spaceAfter;
                }
            }
        }
        // So does the space after of the paragraphs before a table the lines before it go around, for their last line, where
        // that stands below another object too (docx/local/ftb-12-narrow: 8 pt after the last line reaching 43 twips above the
        // table put that line beside it, the line before it not; measured with tables standing with the text or the page over
        // the third and the second paragraph before them; writerfilter-dmapper/floattable-outer-nonsplit-inner).
        bool MeetsBanded()
        {
            if (!context.Profile.SpaceAfterMeetsFloats || !exclusions.Any(e => e.Banded != null))
                return false;
            var (linesBottom, after, met) = (y + lines.Sum(l => l.Skip + l.Height), SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null), false);
            for (var i = 0; i < exclusions.Count; i++)
            {
                if (exclusions[i].Banded != null && exclusions[i].Top >= linesBottom - 0.01 && exclusions[i].Top < linesBottom + after - 1)
                    (exclusions[i], met) = (exclusions[i] with { Top = linesBottom - 0.1 }, true);
            }
            return met;
        }
        MeetsBanded();
        // Before Word 2013 a paragraph whose floating table (the one standing with it) reaches beside its first line has
        // that line below the page frames over the column's edges it meets, wrapped around or not (measured with
        // docx/local/fwa-g-14, fwa-l-14, fwa-n-14, fwa-p-14, fwa-r-14: a frame 109.75 pt wide over the right or the left
        // margin, its text 8.5 pt high 13.25 pt below the paragraph's top, and a table 28.8 pt below it: the empty or
        // "Text" 36 pt line below the frame; fwa-a-14: without the table, fwa-q-14: the table below the line, fwa-k-14,
        // fwa-h-14: a frame inside the column, fwa-g-15: in mode 15, beside it; LibreOffice's extras-ooxmlexport/
        // tdf164500_framePrBeforeTable2, found by agent CC).
        if (context.Profile.FramesLowerTableParagraphs && lines.Count > 0
            && exclusions.Any(e => !e.Frame && !e.Story && e.Anchor?.Id == paragraph.Id && e.Top < y + lines[0].Height - 0.01))
        {
            for (var i = 0; i < exclusions.Count; i++)
            {
                var e = exclusions[i];
                if (e is { Frame: true, WithText: false, DropCap: false, TopAndBottom: false } && (e.Left < left - 0.01 || e.Right > left + width + 0.01)
                    && e.Top < y + lines[0].Height - 0.01 && e.Bottom > y + 0.01)
                    exclusions[i] = e with { TopAndBottom = true };
            }
        }
        // Whether the lines were broken beside floating objects, which another column or page may not have.
        var laidAround = false;
        // Whether the box begins below a first line pushed below objects (see LayAround).
        var pushedBox = false;
        void LayAround()
        {
            if (exclusions.Count == 0)
                return;
            var linesTop = y + ToGrid(y, format);
            var bottom = linesTop + lines.Sum(l => l.Height);
            // A paragraph whose box begins with it keeps its top border too above a first line pushed below
            // objects, the box beginning below them (docx/external/libreoffice/core-ooxml-pass/tdf108272: a
            // bordered heading below a header's floating table, its top line at the table's bottom).
            var opening = frame != null && !bare && !continues ? BorderLine.Room(frame.Top) : 0;
            // Its own space before counts with the first line (see LineSlot.Above).
            var aboveLine = context.Profile.OpenDocument ? 0 : ownBefore + opening;
            if (exclusions.Any(e => e.Top < Math.Max(bottom, linesTop + 1) && e.Bottom > linesTop - aboveLine))
            {
                var (columnLeft, columnWidth) = (left, width);
                // At a column's top, where the paragraph's space before was dropped, a first line pushed below its own
                // objects has it below them, no longer beginning the column (measured with docx/local/psk-15, psk-14: 12
                // pt below a rectangle wrapped top and bottom at the page's top after a page break before, and after the
                // page before filled; efd-15: wrapped top and bottom after a page break before); below other objects not
                // (docx/external/libreoffice/core-objectpositioning/do-not-capture-draw-objs-on-page-draw-wrap-none: a
                // page's first line below another paragraph's shape at the top margin; writerfilter-dmapper/
                // framepr-pagebreak-style, extras-layout/tdf170846_1, _2: below frames).
                var dropped = SpaceAbove(before, brokeBefore).Dropped && lines.Count > 0
                              && owned.Values.Any(e => e.Top < linesTop + lines[0].Height - 0.01 && e.Bottom > linesTop + 0.01);
                // LibreOffice only moves the line down, with what its line spacing sets between two lines, in some files with the paragraph's
                // space before once more, and the paragraph's box holds the room beside the object (measured).
                settings = settings with
                {
                    SpaceAbove = aboveLine,
                    PushedSpace = !context.Profile.OpenDocument ? (dropped ? spacing.Between : ownBefore) + opening
                        : lines.Count == 0 ? 0 : Math.Max(lines[0].LeadAbove, lines[0].Overhang) + (context.Profile.PushedKeepsSpace ? ownBefore : 0),
                };
                try
                {
                    double? firstOffset = null;
                    var untall = tall.Count > 0 ? exclusions.Where(e => !tall.Contains(e)).ToList() : exclusions;
                    lines = layout.Layout(paragraph, width, settings, room: slot =>
                    {
                        firstOffset ??= slot.Offset;
                        return Room(slot.Offset <= firstOffset.Value + 0.01 ? untall : exclusions, linesTop, slot, columnLeft, columnWidth);
                    });
                    laidAround = true;
                }
                finally
                {
                    settings = settings with { PushedSpace = 0, SpaceAbove = 0 };
                }
                // So does its shading, drawn line by line, which leaves the room the line skipped white (measured with
                // docx/local/psk-15, psk-14: a yellow paragraph below a rectangle wrapped top and bottom, shaded from
                // its line's top, one going on with the shading of the paragraph before at a page's top too;
                // bwr-15-*-sql-100); a box going on from the paragraph above keeps its part above the line.
                pushedBox = frame != null && !bare && !context.Profile.OpenDocument && (!continues || columnEmpty) && lines.Count > 0 && lines[0].Skip > 0.01;
                if (pushedBox)
                    boxTop = linesTop + lines[0].Skip - opening;
            }
        }
        // So does it against any drawing, for the last line alone: below one wrapped top and bottom that begins within the
        // space after it (docx/local/saw-14-*: "Second" and an empty paragraph with 10 pt after, 2 pt above a rectangle
        // anchored in the paragraph before, go below it, 12 pt above it they stay; in mode 15 they stay, saw-15-*;
        // docx/external/libreoffice/extras-ooxmlexport/shape-theme-preservation), beside one the text goes around at its
        // sides, its distance and effect extent above counted (measured with 1, 1½ and 2 lines before shapes at the next
        // paragraph's top or 4 to 30 pt above it, with 3.6 and 10 pt of distance or 3 pt of effect extent above and VML ones
        // with a line, 2 and 8 pt after, in modes 12 and 14; in mode 15 it does not).
        bool MeetsDrawings()
        {
            if (!context.Profile.SpaceAfterMeetsFloats || lines.Count == 0 || !exclusions.Any(e => e.Source != null && !e.Frame && !e.Story))
                return false;
            var (linesBottom, after, met) = (y + ToGrid(y, format) + lines.Sum(l => l.Skip + l.Height), SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null), false);
            for (var i = 0; i < exclusions.Count; i++)
            {
                if (exclusions[i] is { Source: not null, Frame: false, Story: false } next && next.Top >= linesBottom - 0.01 && next.Top < linesBottom + after - 0.01)
                {
                    (exclusions[i], met) = (next with { Top = linesBottom - 0.1 }, true);
                    if (next.TopAndBottom)
                        raisedAfter = after;
                }
            }
            return met;
        }
        LayAround();
        if (laidAround && MeetsBanded())
            LayAround();
        if (MeetsDrawings())
            LayAround();
        // An object anchored in a line that goes on in another column or page stands with the paragraph's part there,
        // the lines before it not beside it (LibreOffice's extras-layout/shape-anchored-in-follow: a rectangle anchored
        // late in a paragraph that fills three columns stands on the next page, the first column's lines go straight
        // on below the 81 pt it is placed down from the paragraph's top).
        var takenAlong = -1;
        // Anchored in a later line, a drawing the bottom margin moved up over that line takes the line to the next page, with
        // the lines after it; those before stay as if it were not there (measured with probes of a page of 184 pt: pictures of
        // 100 pt anchored in the fifth line of a paragraph below three others and in the seventh of one at the page's top, wrapped
        // square or top and bottom; one of 170 pt in the second of two or eight lines; anchored in the fifth line, which ends above
        // it, one stays, and so does one that ends at the margin by itself, its line beside it).
        if (context.Profile.HeldDrawingsTakeParagraph && held.Count > 0)
        {
            var kept = (Lines: lines, laidAround, pushedBox, boxTop);
            void Without(IEnumerable<AnchorInline> anchors)
            {
                foreach (var anchor in anchors)
                {
                    exclusions.Remove(owned[anchor]);
                    tall.Remove(owned[anchor]);
                }
                lines = layout.Layout(paragraph, width, settings);
                (laidAround, pushedBox, boxTop) = (false, false, kept.boxTop);
                LayAround();
            }
            var before1 = (Exclusions: exclusions.ToList(), Tall: tall.ToList());
            Without(held.Keys);
            var (taken, lineBottom) = (new List<AnchorInline>(), y);
            for (var at = 0; at < lines.Count && (at == 0 || lines[at - 1].EndBreak is not ("page" or "column")); at++)
            {
                lineBottom += lines[at].Skip + lines[at].Height;
                var reach = lineBottom + (at == lines.Count - 1 ? SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null) : 0);
                if (at > 0 && lines[at].Anchors?.Where(a => held.TryGetValue(a, out var top) && top < reach - 0.01).ToList() is { Count: > 0 } over)
                {
                    taken.AddRange(over);
                    if (takenAlong < 0)
                        takenAlong = at;
                }
            }
            if (taken.Count < held.Count)
            {
                (exclusions, lines, laidAround, pushedBox, boxTop) = (before1.Exclusions, kept.Lines, kept.laidAround, kept.pushedBox, kept.boxTop);
                tall.Clear();
                tall.AddRange(before1.Tall);
                if (taken.Count > 0)
                    Without(taken);
            }
        }
        if (takenAlong < 0 && laidAround && owned.Count > 0)
        {
            // The lines there is room for, the first one always (it stands on a page of its own where there is none for it), those after
            // a page or column break all.
            int Fitting()
            {
                var (top, fit) = (y, 0);
                while (fit < lines.Count && (fit == 0 || top + lines[fit].Skip + lines[fit].Height <= Bottom + 0.01))
                {
                    if (lines[fit].EndBreak is "page" or "column")
                        return lines.Count;
                    top += lines[fit].Skip + lines[fit++].Height;
                }
                return fit;
            }
            var later = lines.Skip(Fitting()).SelectMany(l => l.Anchors ?? []).Where(owned.ContainsKey).ToList();
            if (later.Count > 0)
            {
                foreach (var anchor in later)
                {
                    exclusions.Remove(owned[anchor]);
                    tall.Remove(owned[anchor]);
                }
                lines = layout.Layout(paragraph, width, settings);
                laidAround = false;
                LayAround();
                // Without it the anchor's line has room here, with it not: the line goes to the next page with it, those
                // before stay (measured with probes of two pictures on a page of 184 pt: one 144 pt high, anchored in the last
                // of 13 lines and moved up by the bottom margin, takes that line and by widow control the one before along).
                takenAlong = lines.Take(Fitting()).ToList().FindIndex(l => l.Anchors?.Any(later.Contains) == true);
            }
        }
        var firstLineTop = (Page: page!, Top: y);
        var firstColumn = column;
        var widow = format.WidowControl ?? true;
        // The rest of a paragraph that goes on in a column of another width (w:cols with w:equalWidth 0) breaks its
        // lines anew there (measured with docx/local/uc-7, uc-8: 400 words from a 132 pt column on in a 264 pt one).
        var laidWidth = width;
        // In another column or page the rest goes on beside the floating objects there (measured with docx/external/
        // libreoffice/extras-layout/fdo43573-2-min: the last line of a paragraph begun on the page before goes below an
        // image at the top of the column); true where the lines are laid out again so.
        var laidAt = (Page: page!, Column: column);
        bool Relayout(int k)
        {
            if (k >= lines.Count)
                return false;
            var fresh = !ReferenceEquals(laidAt.Page, page) || laidAt.Column != column;
            laidAt = (page!, column);
            var (columnLeft, columnWidth, linesTop) = (left, width, y);
            var around = fresh
                ? PageExclusions().Where(e => e.Left < columnLeft + columnWidth - 0.01 && e.Right > columnLeft + 0.01 && e.Bottom > linesTop + 0.01).ToList()
                : [];
            // Lines broken beside objects of the page before break anew in a column without them (measured with
            // docx/external/libreoffice/extras-ooxmlexport/tdf154703_framePrWrapSpacing: the lines a frame narrowed at
            // the bottom of page 1 go on across the whole width of page 2).
            if (Math.Abs(width - laidWidth) < 0.01 && around.Count == 0 && !(fresh && laidAround))
                return false;
            laidAround = around.Count > 0;
            lines = [.. lines.Take(k), .. around.Count > 0
                ? layout.Layout(paragraph, width, settings, room: slot => Room(around, linesTop, slot, columnLeft, columnWidth), from: lines[k].TextStart)
                : layout.Layout(paragraph, width, settings, from: lines[k].TextStart)];
            laidWidth = width;
            return around.Count > 0;
        }
        // The lines from line k on with that line broken before the word it would hyphenate, beside the page's objects.
        List<Line> Unhyphenated(int k)
        {
            var (columnLeft, columnWidth, linesTop) = (left, width, y);
            var around = PageExclusions().Where(e => e.Left < columnLeft + columnWidth - 0.01 && e.Right > columnLeft + 0.01 && e.Bottom > linesTop + 0.01).ToList();
            return around.Count > 0
                ? layout.Layout(paragraph, width, settings, room: slot => Room(around, linesTop, slot, columnLeft, columnWidth), from: lines[k].TextStart, unhyphenated: true)
                : layout.Layout(paragraph, width, settings, from: lines[k].TextStart, unhyphenated: true);
        }
        // Lines no page break may come before (Bound) or after (Binds), which form units with their neighbours
        // (keptNotes), on pages of one column: a paragraph's lines where it keeps them together, its second and last
        // under widow control, its first after a paragraph kept with it, its last where it is kept with the next.
        var keepsNext = format.KeepNext == true && index + 1 < blocks.Count && blocks[index + 1] is ParagraphBlock or TableBlock;
        var chainedHere = previous != null ? previous.Format.KeepNext == true : tableKept;
        var units = section.Columns == 1 && footnotes != null;
        bool Bound(int k) => units && (k > 0
            ? lines[k - 1].EndBreak is not ("page" or "column") && (format.KeepLines == true || widow && (k == 1 || k == lines.Count - 1))
            : chainedHere);
        bool Binds(int k) => k + 1 < lines.Count ? Bound(k + 1) : units && keepsNext;
        if (!chainedHere || keptNotes is not { } going || going.Page != page)
            keptNotes = null;
        // Where the unit in hand began in the paragraph (-1: before it), and whether it began its page.
        var unitStart = keptNotes != null ? -1 : 0;
        var unitAtTop = false;
        // Lines of this paragraph in the current column, and whether it began the column there.
        var here = 0;
        var hereAtTop = columnEmpty;
        // What the paragraph's drawings stand from: its first part with how far floating objects pushed its first line
        // down, its part in the column or page being filled, and each anchor's frame (see AnchorFrame).
        (ParagraphPart Part, double Push)? paragraphStart = null;
        ParagraphPart? currentPart = null;
        var anchorFrames = new Dictionary<AnchorInline, AnchorFrame>(ReferenceEqualityComparer.Instance);
        var boxPage = page!;
        // The lines on this page that floating objects cut, for the paragraph's shading (Frame.Draw).
        var cuts = new List<(double Top, double Bottom, List<(double Start, double End)> Segments)>();
        var cutsPage = page!;
        // The box's part in each column or page: from the box's top in the first, the column's top in the others, to
        // the bottom of the part's last line; the parts before the last have no bottom line, those after the first no
        // top line (measured with docx/local/bsp-nat-15, -14, bsp-col-15, bsp-pbr-*, bsp-cbr-*: a paragraph broken by
        // the page's end, a column's or a page or column break, its shading and side lines in both parts).
        var (partTop, partFirst, partPage, partLeft, partWidth) = (boxTop, true, page!, left, width);
        // At least spacing's extra above a first line goes above the box too, its top line the extra lower (measured
        // with docx/local/abx-*: a top border of space 6 over 8.5 pt Verdana at least 12 and 24 pt 1.68 and 13.68 pt
        // lower, its text where it was; exact and auto lines keep it at the top; docx/external/powertools/
        // DB-HeadersFooters-Dest/Fax (content control)).
        if (frame != null && !bare && !fromAbove && format.LineRule == "atLeast" && lines.Count > 0)
            partTop += Math.Max(0, lines[0].Height - lines[0].Above - lines[0].Below - lines[0].RaisedAbove - lines[0].LoweredBelow);
        var partBottoms = new List<double>();
        var boxDone = false;
        // Whether the box's part in hand begins with a top line (see parted).
        var partOpens = !continues;
        void ClosePart()
        {
            if (partFirst && partBottoms.Count == 0)
                CloseBox();
            if (frame != null && !bare && partBottoms.Count > 0)
            {
                var drawn = (partPage.Shading.Count, partPage.Borders.Count);
                frame.Draw(partPage, partLeft + Mirror(format), partWidth, format, partTop, partBottoms[^1] + (parted != null ? BorderLine.Room(frame.Bottom) : 0),
                    top: parted != null ? partOpens : partFirst && !continues, bottom: parted != null, between: partFirst ? betweenLine : null, cuts: cutsPage == partPage ? cuts : null, joint: (JointAbove(), 0));
                NoteBox(drawn, 0, 0, bottom: false);
                partFirst = false;
            }
            partBottoms.Clear();
        }
        // What of the box's part in hand stands above its first line only to join it to the box above, without the room its own top line would take: that counts, also
        // where it reaches into the part of the one above (measured with LibreOffice).
        double JointAbove() => continues && !partOpens && partFirst && partBottoms.Count > 0 && partPage == page && flow.Count >= partBottoms.Count && flow[^partBottoms.Count] is { } line && line.Paragraph == paragraphNumber
            && line.Index < page!.Lines.Count ? page.Lines[line.Index].Top - partTop - BorderLine.Room(frame?.Top) : 0;
        // What a part of the box took and drew, kept with its last line for balancing the section's columns (Balance).
        void NoteBox((int Shading, int Borders) drawn, double below, double reach, bool bottom)
        {
            if (partBottoms.Count == 0 || partPage != page || flow.Count < partBottoms.Count || flow[^1].Paragraph != paragraphNumber || flow[^1].Index >= page!.Lines.Count)
                return;
            var firstTop = page.Lines[flow[^partBottoms.Count].Index].Top;
            flow[^1].Boxed = new BoxPart(partFirst ? firstTop - partTop : 0, partFirst ? boxRoom : 0, below, reach, partFirst && betweenLine is { } line ? firstTop - line : null,
                bare, partFirst && !continues, bottom, drawn.Shading, page.Shading.Count - drawn.Shading, drawn.Borders, page.Borders.Count - drawn.Borders);
        }
        // After a part with no line the box begins in the new column as it would have in the first.
        void OpenPart()
        {
            (partTop, partPage, partLeft, partWidth) = (y, page!, left, width);
            (cuts, cutsPage) = ([], page!);
            if (parted != null)
            {
                (betweenLine, partOpens) = (null, true);
                partTop = y + again + parted.TopShadow;
                y += again + opening;
                return;
            }
            if (frame == null || bare || !partFirst)
                return;
            betweenLine = null;
            if (fromAbove)
            {
                partTop = y - spacing.Excess;
                if (continues && frame.Between is { Visible: true } between)
                {
                    betweenLine = y;
                    y += between.Total + between.Space;
                }
            }
            else
            {
                partTop = y + frame.TopShadow;
                y = partTop + (BorderLine.Room(frame.Top));
            }
        }
        // The last part, with the bottom line where the box closes; where the next paragraph goes on with the box, it
        // reaches the paragraph's space after (bsp2-gap, bsp2-flow: 8 pt below the last line, past the bottom margin).
        void FinishBox()
        {
            boxDone = true;
            if (frame == null)
                return;
            var reach = nextContinues || frame.OpenBelow ? SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null) : 0;
            var (drawn, ended) = ((page!.Shading.Count, page.Borders.Count), y);
            if (bare)
            {
                frame.DrawBare(page, left + Mirror(format), width, partTop, y + reach);
                NoteBox(drawn, 0, reach, bottom: false);
                return;
            }
            if (!nextContinues)
                y += BorderLine.Room(frame.Bottom);
            else if (frame.Between is { Visible: true } between)
                y += between.Space;
            // What the spacing of the last line adds below its letters lies below the box in an OpenDocument text (measured with LibreOffice).
            reach += y - ended - (parted != null && !nextContinues && lines.Count > 0 && here > 0 ? lines[^1].Overhang : 0);
            frame.Draw(page, left + Mirror(format), width, format, partTop, ended + reach, top: parted != null ? partOpens : partFirst && !continues, bottom: !nextContinues,
                between: partFirst ? betweenLine : null, cuts: cutsPage == page ? cuts : null, joint: (JointAbove(), nextContinues ? reach : 0));
            openBox = parted != null && nextContinues ? new OpenBox(pages.Count - 1, paragraph, left + Mirror(format), width, partTop, partBottoms.Count > 0 ? partBottoms[^1] : ended, partOpens, partFirst ? betweenLine : null,
                drawn.Item1, page.Shading.Count - drawn.Item1, drawn.Item2, page.Borders.Count - drawn.Item2) : null;
            if (!nextContinues)
                y += frame.BottomShadow;
            NoteBox(drawn, y - ended, reach, bottom: !nextContinues);
        }
        // LibreOffice leaves the objects of a paragraph where it begins on the page when only their room takes its first line to the next one: its
        // text goes on there without them, and an empty paragraph stays with them, its line below the page's end. Those anchored to a letter go
        // with it, and all of them where one does not fit on the page (measured: 130 texts with frames, pictures and shapes at paragraphs
        // of one and several lines, in lists, columns and cells, alone, kept with others and at the top of a page).
        bool Apart(double limit)
        {
            var (line, top) = (lines[0], firstLineTop.Top);
            if (!context.Profile.OpenDocument || page != firstLineTop.Page || column != firstColumn || line.Skip < 0.01 || !columnEmpty && top + line.FitHeight + closing > limit + 0.01)
                return false;
            var over = owned.Where(o => o.Value.Top < top + line.Height - 0.01 && o.Value.Bottom > top + 0.01).ToList();
            return over.Count > 0 && (columnEmpty || !lifted.Contains(over[0].Key) && over[0].Value.Bottom <= limit + 0.01) && (Wordless(paragraph) || !over.Any(o => AtLetter(o.Key)));
        }
        // Where the paragraph's objects stay so, with what they count from.
        (ParagraphPart Part, double LineTop, double After, double Own)? remained = null;
        // Whether the paragraph went on in another column or page, where the objects that pushed its lines down here
        // are not in their way.
        var moved = false;
        for (var k = 0; k < lines.Count; k++)
        {
            // Goes on to the next column or page with line k; whether the lines were laid out beside objects there.
            bool GoOn(double limit)
            {
                if (k == 0 && Apart(limit))
                {
                    remained = (new ParagraphPart(page!, paragraphTop.Top, left, width), firstLineTop.Top, afterAbove, ownAbove);
                    // What they leave of the column holds no line.
                    y = Math.Max(y, limit);
                }
                ClosePart();
                NextColumn(natural: true);
                (left, width) = Column(column);
                if (k == 0 && BelowPageTop)
                    y += spacing.Excess;
                var partAt = y;
                OpenPart();
                // A paragraph whose first line its own objects push past the column's end goes on in the next with
                // them: they stand from its top there, the line below them with its space before (measured with
                // docx/local/psk-15, psk-14: a rectangle wrapped top and bottom 40 pt high at the next page's top, the
                // line 12 pt below it).
                if (k > 0 || owned.Count == 0)
                    return Relayout(k);
                (firstLineTop, firstColumn) = ((page!, y), column);
                exclusions = PageExclusions();
                tall.Clear();
                held.Clear();
                lifted.Clear();
                takenAlong = -1;
                if (remained != null)
                {
                    exclusions.RemoveAll(e => owned.Values.Any(o => ReferenceEquals(o.Source, e.Source)));
                    owned.Clear();
                }
                else
                {
                    // In an OpenDocument text they count from the box of a paragraph with lines around it (measured with LibreOffice).
                    (paragraphTop, afterAbove, ownAbove) = ((page!, parted != null ? partAt : y), 0, 0);
                    owned.Clear();
                    Own();
                }
                lines = layout.Layout(paragraph, width, settings);
                laidAround = false;
                LayAround();
                if (pushedBox)
                    partTop = boxTop;
                (laidAt, laidWidth) = ((page!, column), width);
                return laidAround;
            }
            if (Relayout(k))
                moved = false;
            var line = lines[k];
            // A line with footnote references needs room for their notes too; a note too long for the rest of the page
            // continues on the next. A kept line needs room only for the notes before its keep unit.
            if (!Bound(k) && !Binds(k))
                keptNotes = null;
            else if (!Bound(k) || keptNotes is not { } unit || unit.Page != page)
            {
                keptNotes = (page!, notesHeight);
                unitNotes.Clear();
                (unitStart, unitAtTop) = (k, columnEmpty);
            }
            var keptLine = keptNotes != null;
            var notesNeeded = NotesHeight(line.Notes);
            var limit = keptNotes is { } unitBefore ? Math.Min(page!.BodyBottom - unitBefore.Height, BodyEnd) : Bottom - notesNeeded;
            var (split, began) = (false, columnEmpty);
            // A column's last line breaks anew without its automatic hyphen (LayoutProfile.HyphenBreaksAnew).
            if (line.AutoHyphenated && k + 1 < lines.Count && (context.Profile.HyphenBreaksAnew || KeepsHyphen(format, word: true)) && y + (moved ? 0 : line.Skip) is var lineTop
                && lineTop + line.FitHeight <= limit + 0.01 && lineTop + line.Height + lines[k + 1].FitHeight > limit + 0.01)
            {
                lines = [.. lines.Take(k), .. Unhyphenated(k)];
                line = lines[k];
            }
            // A line that ends with a hyphen does not end a column: it goes on with the line after it (measured with
            // docx/local/hyph-d).
            var fitHeight = line.Hyphenated && k + 1 < lines.Count && (context.Profile.HyphenMoves || KeepsHyphen(format, word: false)) ? line.Height + lines[k + 1].FitHeight : line.FitHeight;
            // Above footnotes a paragraph's last line needs its whole height and the paragraph's space after, from Word
            // 2013 on (measured with docx/local/fbn-*, fbm-*, fbo-*: a line of 24.15 pt with 10 pt after fits where
            // 34.15 pt are left above the notes, not 33 pt, without notes where 16.1 pt are; mode 14 as without;
            // docx/external/libreoffice/extras-ooxmlexport/tdf90810short).
            if (context.Profile.NotesNeedSpaceAfter && k == lines.Count - 1 && (notesHeight > 0.01 || notesNeeded > 0.01))
                fitHeight = Math.Max(fitHeight, line.Height + SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null));
            // Any other line above footnotes needs its whole height too: the extra space of multiple line spacing hangs
            // past the bottom margin, not into the notes (measured with docx/local/fno-m-*: the seventh of eight lines of
            // Calibri 11 at 1.08 goes on where its whole height reaches 0.15 pt into the notes, its text not; fno-n-*
            // without notes stays where its whole height reaches 1 pt past the bottom margin; the bench's thesis300,
            // page 34: a paragraph's first two lines go on).
            else if (context.Profile.NotesNeedSpaceAfter && (notesHeight > 0.01 || notesNeeded > 0.01))
                fitHeight = Math.Max(fitHeight, line.Height);
            // Before Word 2013 a last line that the paragraph's space after took below a floating table needs room for
            // that space too (measured with docx/local/fas-160-14: a line fitting below the table only without its 8 pt
            // after goes to the next page, fas-0-14 without space after stays; LibreOffice's core-text/
            // floattable-wrap-empty-para-legacy).
            if (raisedAfter > 0 && k == lines.Count - 1 && line.Skip > 0.01)
                fitHeight = Math.Max(fitHeight, line.Height + raisedAfter);
            // A line a floating object pushes down has to fit below it, else it goes to the next column or page, with
            // the paragraph's own objects (measured with docx/local/anchorpush-*: a paragraph whose full-width object
            // leaves it no room on the page moves to the next with it, and the lines above keep their places).
            fitHeight += closing;
            var skip = moved ? 0 : line.Skip;
            var register = format.Register == true ? ToRegister(y + skip + line.Baseline) : k == 0 ? ToGrid(y + skip, format) : 0;
            skip += register;
            var apart = k == 0 && y + skip + fitHeight > limit + 0.01 && Apart(limit);
            if (!keptLine && y + skip + line.FitHeight + closing > limit + 0.01 && notesNeeded > 0 && y + skip + line.FitHeight + closing <= Bottom + 0.01
                && SplitNotes(line.Notes!, Bottom - y - skip - closing - Math.Max(line.FitHeight, k == lines.Count - 1
                    ? line.Height + SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null) : 0)))
                split = true;
            // A line of nothing but a page or column break stays where it is, past the bottom too: it moves nothing on
            // (measured with docx/external/libreoffice/extras-ooxmlexport/FDO77715: headings that begin with a column
            // break, after a full page, stand at the top of the next page, no empty page between). A line that a
            // floating table on the page pushes past the bottom moves on, though no text stands above it
            // (docx/external/libreoffice/extras-layout/floattable-footer-object-nofit: "After the table." below the
            // last part of a table that fills its page). An empty paragraph that holds the break before a section on a
            // new page stays too, no page of its own (measured with docx/local/sbe-15, sbe-14, sbe-after: after a full
            // page, in modes 14 and 15, also below space after; sbe-text: one with text moves; docx/external/
            // libreoffice/extras-ooxmlexport/section_break_after_table, tdf136589_paraHadField).
            else if ((y + skip + fitHeight > limit + 0.01 || k == takenAlong && page == firstLineTop.Page && column == firstColumn) && (!columnEmpty || carriedHere != null || apart || skip > 0.01 && (page!.FloatingTables.Count > 0 || pagedDrawings != null)) && !BreakOnly(line)
                     && !MarkBeforePage(paragraph) && !MarkLine(paragraph, lines, k) && !(apart && Wordless(paragraph)))
            {
                // Widow and orphan control: no single first line at the bottom, no single last line at the top
                // (a paragraph that began the column stays, there is no better place for it). The lines beside large letters stay together.
                if ((widow || lines[0].Together > 1) && lines.Count > 1)
                {
                    var back = 0;
                    if (k < lines[0].Together)
                        back = k;
                    else if (!widow)
                        back = 0;
                    else if (k == 1)
                        back = 1;
                    else if (context.Profile.OpenDocument && section.Columns > 1 && Column(column + 1 < section.Columns ? column + 1 : 0).Width is var wide && Math.Abs(wide - width) > 0.01)
                    {
                        // LibreOffice counts the lines that go on as they break in the column they go to (measured: 28 paragraphs that go
                        // on from narrow columns in wide ones and the other way).
                        while (k - back >= 2 && layout.Layout(paragraph, wide, settings, from: lines[k - back].TextStart).Count < 2)
                            back++;
                        if (k - back < 2)
                            back = k;
                    }
                    else if (lines.Count - k == 1 && k >= 2)
                        back = k >= 3 ? 1 : k;
                    if (back > 0 && back <= here && !(hereAtTop && back == here))
                    {
                        page!.Lines.RemoveRange(page.Lines.Count - back, back);
                        flow.RemoveAll(f => f.Index >= page.Lines.Count);
                        // The notes of the lines that move go with them.
                        for (var m = k - back; m < k; m++)
                        {
                            foreach (var id in lines[m].Notes ?? [])
                            {
                                pageNotes.Remove(id);
                                if (splitNote?.Id == id)
                                    (splitNote, carried, bodyEnd) = (null, null, null);
                            }
                        }
                        RecountNotes();
                        k -= back;
                        line = lines[k];
                        partBottoms.RemoveRange(Math.Max(0, partBottoms.Count - back), Math.Min(back, partBottoms.Count));
                    }
                    else
                        overfull |= Levelled && back > 0;
                }
                overfull |= Levelled && k > 0 && format.KeepLines == true;
                var relaid = GoOn(limit);
                // At the top of the next page the objects may leave the line no room either, and stay there (measured).
                if (k == 0 && remained == null && !Wordless(paragraph) && Apart(Bottom) && y + lines[0].Skip + lines[0].FitHeight + closing > Bottom + 0.01)
                    relaid = GoOn(Bottom);
                line = lines[k];
                here = 0;
                hereAtTop = true;
                moved = !relaid;
                skip = relaid ? line.Skip : 0;
                register = format.Register == true ? ToRegister(y + skip + line.Baseline) : k == 0 ? ToGrid(y + skip, format) : 0;
                skip += register;
                // The unit goes on below the notes the new page begins with.
                keptNotes = Bound(k) || Binds(k) ? (page!, notesHeight) : null;
                unitNotes.Clear();
                (unitStart, unitAtTop) = (k, true);
            }
            y += skip;
            overfull |= Levelled && y + line.FitHeight + closing > BodyEnd + 0.01;
            // Where the first line stands as planned the paragraph begins above it; moved to another column or page,
            // it begins with the line.
            var planned = page == paragraphTop.Page && page == firstLineTop.Page && Math.Abs(y - skip - firstLineTop.Top) < 0.01;
            if (paragraphStart == null && !planned)
                (afterAbove, ownAbove) = (0, 0);
            paragraphStart ??= (new ParagraphPart(page!, planned ? paragraphTop.Top : y, left, width), planned ? skip : 0);
            if (currentPart is not { } part || !ReferenceEquals(part.Page, page) || Math.Abs(part.Left - left) > 0.01)
                currentPart = ReferenceEquals(paragraphStart.Value.Part.Page, page) && Math.Abs(paragraphStart.Value.Part.Left - left) < 0.01
                    ? paragraphStart.Value.Part : new ParagraphPart(page!, y, left, width);
            // A drawing placed from its line stands where the line stood before floating objects pushed it down, as the
            // room around it was measured (docx/external/libreoffice/writerfilter-dmapper/textbox-textline-top,
            // textbox-textline: text boxes wider than the column at their line's top, the text below them).
            foreach (var anchor in line.Anchors ?? [])
                anchorFrames[anchor] = new AnchorFrame(currentPart!.Value, y - skip, left + (line.AnchorX?.GetValueOrDefault(anchor) ?? 0), skip, line.Start,
                    line.Pieces.Count == 0);
            if (page!.Lines.Count == 0 && column == 0 && TopTrim(line, format) is var trim and > 0)
                line = line.Trimmed(trim);
            flow.Add(new FlowLine(page!.Lines.Count, k == 0 ? spacing.Between : 0, k == 0 && here == 0 ? gap : 0, paragraphNumber, k, lines.Count,
                widow, format.KeepNext == true, format.KeepLines == true) { Block = paragraph, Excess = k == 0 ? spacing.Excess : 0 });
            if (cutsPage != page)
                (cuts, cutsPage) = ([], page!);
            // The room a later line skipped below objects stays unshaded (docx/local/psk-15, psk-14: the third of nine
            // lines below a rectangle wrapped top and bottom, white between the second and it), the first line's too
            // where the box began above it.
            if (skip - register > 0.01 && (k > 0 || !pushedBox))
                cuts.Add((y - skip, y, []));
            if (line.Cut is { } cut)
                cuts.Add((y, y + line.Height, cut));
            page!.Lines.Add(new PlacedLine(line, left + Mirror(format), y)
            {
                Numbered = Counted(format, column, first: k == 0),
                HangTop = k == 0 && paragraphStart?.Part.Page == page ? Math.Min(y, paragraphStart.Value.Part.Top) : null,
                SectionMark = paragraph.EndsSection != null && !paragraph.Shows,
            });
            if (k == 0)
                page.Paragraphs.Add(paragraph);
            // A chapter heading numbers its page and the pages after it (measured with docx/local/chapter: a page with
            // the end of one chapter and the start of the next has the next's number).
            if (k == 0 && paragraph.Label is { Own.Length: > 0 } chapterLabel && section.ChapterLevel is { } chapterLevel && format.OutlineLevel == chapterLevel - 1)
                page.Chapter = chapter = chapterLabel.Own;
            here++;
            y += line.Height;
            partBottoms.Add(parted != null ? y - line.Overhang : y);
            columnEmpty = false;
            sectionShown = true;
            breakPage = false;
            if (split)
                bodyEnd = y;
            else
            {
                var had = pageNotes.Count;
                AddNotes(line.Notes);
                if (line.Notes is { Count: > 0 } && began && keptNotes == null)
                    notesYield |= NotesYield;
                if (keptNotes != null)
                {
                    unitNotes.AddRange(pageNotes.Skip(had));
                    notesYield |= y - (context.Profile.NotesNeedSpaceAfter ? 0 : line.Overhang) > page!.BodyBottom - notesHeight + 0.01;
                }
            }
            // A unit whose notes do not show below it goes to the next page with them, unless it began the page. From
            // Word 2013 on its last line's whole height stands above them, and where it ends its paragraph the paragraph's
            // space after too, as above the notes of a line not kept (measured with docx/local/fna-w-*: the last two lines
            // of a paragraph under widow control, a note of two lines referred to in the last, 8 pt after, go on where
            // the note's room is 0.8 pt short with them; fna-z-*: without space after where it is 0.8 pt short with
            // the line's extra spacing; the bench's thesis300, page 15).
            var unitBottom = !context.Profile.NotesNeedSpaceAfter ? y - line.Overhang
                : k == lines.Count - 1 ? y + SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null) : y;
            if (keptNotes is { } ending && !Binds(k) && unitStart >= 0 && !unitAtTop && line.EndBreak is not ("page" or "column")
                && !NotesShow(unitBottom, ending.Height, unitNotes))
            {
                var count = k - unitStart + 1;
                page!.Lines.RemoveRange(page.Lines.Count - count, count);
                flow.RemoveAll(f => f.Index >= page.Lines.Count);
                foreach (var id in unitNotes)
                    pageNotes.Remove(id);
                RecountNotes();
                notesYield = false;
                if (unitStart == 0)
                    page.Paragraphs.Remove(paragraph);
                partBottoms.RemoveRange(Math.Max(0, partBottoms.Count - count), Math.Min(count, partBottoms.Count));
                ClosePart();
                NextColumn(natural: true);
                (left, width) = Column(column);
                OpenPart();
                here = 0;
                hereAtTop = true;
                moved = true;
                keptNotes = null;
                unitNotes.Clear();
                k = unitStart - 1;
                continue;
            }
            // A break that ends the paragraph's last line ends its box there: nothing of it goes on in the next column
            // or page (bsp-end-15, -14, bsp2-other: the box before the page break with the space after "A" in it, the
            // next paragraph at the top of the next page).
            // A page break that ends the document begins no page (measured with docx/local/trail-text-15, -14,
            // trail-only-*: "A" and a page break in the last paragraph, or a last paragraph of only a page break, one
            // page; trail-two-15: of two page breaks after "A" the second begins none; docx/external/libreoffice/
            // extras-ooxmlexport/tdf153964_topMarginAfterBreak14).
            var paged = line.EndBreak is "page" && !BreakUnseen(paragraph) && !(k == lines.Count - 1 && ReferenceEquals(blocks[index], documentEnd));
            var breaks = paged || line.EndBreak is "column";
            if (breaks && k == lines.Count - 1)
                FinishBox();
            else if (breaks)
                ClosePart();
            if (paged)
            {
                NewPage(section);
                breakPage = true;
                top = Top.Break;
                (left, width) = Column(column);
                here = 0;
                hereAtTop = true;
            }
            else if (line.EndBreak is "column")
            {
                NextColumn(natural: false);
                (left, width) = Column(column);
                here = 0;
                hereAtTop = true;
            }
            if (breaks && !boxDone)
                OpenPart();
        }
        if (!boxDone)
            FinishBox();
        for (var d = divisions.Count - 1; d >= 0; d--)
        {
            var (div, divisionFrame) = divisions[d];
            var opens = !previousDivisions.Contains(div.Id);
            var closes = !nextDivisions.Contains(div.Id);
            if (closes)
                y += BorderLine.Room(divisionFrame.Bottom);
            var divisionTop = boxPage != page ? page!.BodyTop : divisionTops[d];
            divisionFrame.Draw(page!, left, width, format, divisionTop, y, top: opens || boxPage != page, bottom: closes, between: null);
        }
        foreach (var name in FieldEvaluator.BookmarksOf(paragraph))
        {
            var (bookmarkPage, bookmarkTop, bookmarkLeft, _) = paragraphStart?.Part ?? new ParagraphPart(page!, y, left, width);
            bookmarkPage.Bookmarks.Add((name, bookmarkLeft, bookmarkTop));
        }
        // Floating drawings anchored in the paragraph, placed relative to its page, column, paragraph or line.
        foreach (var anchor in paragraph.Content.OfType<AnchorInline>().Where(a => a.Page == null))
        {
            // An object anchored in a part of the paragraph in a later column or page stands relative to that part
            // (measured with docx/external/libreoffice/extras-layout/shape-anchored-in-follow: a rectangle anchored at
            // the end of a paragraph going on in the second column of the next page stands 92 pt right of that column
            // and 81 pt below the paragraph's top there).
            var inLine = anchorFrames.TryGetValue(anchor, out var at);
            if (remained is { } there && firstPart.Any(a => ReferenceEquals(a, anchor)))
            {
                var (staying, stayingTop, stayingLeft, stayingWidth) = there.Part;
                staying.Drawings.Add(PlaceAnchor(anchor, staying, FromParagraph(context.Profile, anchor, stayingTop, there.After, there.Own), there.LineTop, stayingLeft, stayingWidth,
                    character: stayingLeft + (inLine ? at.Character - at.Part.Left : 0)));
                continue;
            }
            var (anchorPage, anchorTop, columnLeft, columnWidth) = inLine ? at.Part : paragraphStart?.Part ?? new ParagraphPart(page!, y, left, width);
            var (lineTop, character) = inLine ? (at.LineTop, at.Character) : (anchorTop, columnLeft);
            // Before Word 2013 a drawing that text does not go around stands from the paragraph's first line and its own
            // line where the floating objects text goes around pushed them: down, and right for the column and the
            // character (measured with docx/local/np-*: in modes 12 and 14 an unwrapped rectangle 28.35 pt from the
            // column and the paragraph, or the character and the line, stands 28.35 pt right of and below its line
            // pushed below one wrapped rectangle and right of another, from the margin where it was; one wrapped square
            // stays where the line was planned, as in mode 15; docx/external/libreoffice/extras-uiwriter/tdf98987). Only
            // the paragraph's own wrapped drawings so move it, and the indent is no push (extras-layout/tdf123651: an
            // unwrapped arrow of an indented paragraph whose lines other floats push stays where it was planned).
            static bool Wrapped(AnchorInline a) => new DrawingBox(a.Anchor).Wraps;
            if (context.Profile.PushedLinesMoveDrawings && inLine && !Wrapped(anchor)
                && paragraph.Content.OfType<AnchorInline>().Any(Wrapped))
            {
                // Down only where one of them covers the paragraph's top, which then moves (docx/local/np2-a, -c: a
                // drawing kept free above and below 8.3 pt under the top leaves the unwrapped one where it was, one from
                // 20 pt above takes it below; np2-b: one wrapped square beside the line takes it right all the same).
                var plannedTop = anchorTop;
                var covered = paragraph.Content.OfType<AnchorInline>().Where(Wrapped)
                    .Select(a => ExclusionOf(PlaceAnchor(a, anchorPage, plannedTop, at.LineTop, columnLeft, columnWidth)))
                    .Any(e => e is { } area && area.Top <= plannedTop + 0.01 && area.Bottom > plannedTop + 0.01);
                if (covered && paragraphStart is { } first && first.Part.Page == anchorPage)
                    anchorTop += first.Push;
                if (covered)
                    lineTop += at.Push;
                var indent = Math.Max(0, (format.Left ?? 0) + (lines.FirstOrDefault()?.First == true ? format.FirstLine ?? 0 : 0));
                if (at.RoomStart is { } start && start > indent + 0.01)
                {
                    if (at.EmptyLine)
                        character = Math.Max(character, columnLeft + start);
                    (columnLeft, columnWidth) = (columnLeft + start - indent, Math.Max(0, columnWidth - start + indent));
                }
            }
            anchorTop = !inLine || paragraphStart is { } beginning && at.Part.Equals(beginning.Part)
                ? FromParagraph(context.Profile, anchor, anchorTop, afterAbove, ownAbove) : FromParagraph(context.Profile, anchor, anchorTop, 0, 0);
            anchorPage.Drawings.Add(PlaceAnchor(anchor, anchorPage, anchorTop, lineTop, columnLeft, columnWidth, character: character));
        }
        pendingAfter = SpaceAfter(paragraph, index + 1 < blocks.Count ? blocks[index + 1] : null);
        pendingOwnAfter = OwnAfter(paragraph);
        pendingExtra = lines[^1].Overhang;
        if (paragraph.EndsSection != null)
            sectionBreakAfter = pendingAfter;
        // Bar tabs reach down through the space after the paragraph (measured with docx/generated/tabs).
        if (lines[^1].Bars != null)
            lines[^1].BarExtension = pendingAfter;
        if (flow.Count > 0 && flow[^1].Paragraph == paragraphNumber)
            flow[^1].After = pendingAfter;
        page!.TrailingSpace = pendingAfter;
        previous = paragraph;
        stylePrevious = paragraph;
        paragraphNumber++;
    }

    /// <summary>
    /// Balances the columns of the current section on this page (catalog: section.columns): the least column height in
    /// whole lines of the section's least line height that holds all its lines, each column filled as far as that
    /// height lets it by the rules of page breaks (widows and orphans, keep with next, keep lines together), the first
    /// column with the space before its first paragraph, a column's last line with its text but not the extra space of
    /// multiple line spacing below it, the space after its paragraph needing no room; the next section begins below the
    /// longest column. Measured with docx/local/cb-*: a line with 60 pt after and ten lines go 3 / 8, ten lines and a
    /// line with 60 pt after 6 / 5, four lines of 24 pt and eight of 12 pt 4 / 8, a line with 60 pt after and 14 lines in
    /// three columns 1 / 7 / 7 as a single first line would be an orphan; docx/local/cbx-*, cbs-*: ten lines of 13.6 pt
    /// below X before go 5 / 5 up to X = 13.6 pt, which counts as shown (less the space after above a new page);
    /// docx/local/cbp-*: four paragraphs of four lines of 13.6 pt with A after, X before the first, move two lines of the
    /// second into the second column where the first column would end below the least multiple of 13.6 pt that holds
    /// the second with them (at X = 27.2, 36.8, 46.4, 42.4, 52.0, 48.0 and 57.6 pt for A = 0 to 24 pt); docx/local/cbq-*:
    /// lines of 15.75 pt at 1.16 lines, their text 2.15 pt less, multiples of 15.75 pt; docx/local/cbr*-*: of 13.6 pt
    /// where one line of 27.2 pt begins or ends the section, where the lines that move or most lines are 20.4 or
    /// 27.2 pt; docx/generated/page-setup: a heading and 60 lines go 31 / 30 where moving two lines would make the
    /// longest column 0.3 pt shorter, not where 4 pt (docx/local/ps-h*); docx/local/colsp-*, cols-balance.
    /// </summary>
    void Balance()
    {
        if (page == null || flow.Count == 0)
            return;
        if (columnBroken is { } broken)
        {
            foreach (var item in flow)
                broken = Math.Max(broken, page.Lines[item.Index].Top + page.Lines[item.Index].Line.Height + (item.Boxed?.Below ?? 0) + item.After);
            y = broken;
            column = 0;
            balanced = true;
            return;
        }
        // The equal columns of an OpenDocument text are whole twips wide, one of them one twip more than another.
        if (Enumerable.Range(1, Math.Max(0, section.Columns - 1)).Any(c => Math.Abs(Column(c).Width - Column(0).Width) > (context.Profile.OpenDocument ? 0.06 : 0.01)) && flow.All(f => f.Block != null))
        {
            BalanceUnequal();
            return;
        }
        var items = flow;
        var heights = items.Select(f => page.Lines[f.Index].Line.Height).ToList();
        var fits = items.Select(f => page.Lines[f.Index].Line.FitHeight).ToList();
        var columns = section.Columns;
        // The lines of the paragraphs' borders take room above the paragraph's first line and below its last one.
        var boxes = TakeBoxes();
        double Over(int i) => boxes.TryGetValue(items[i].Paragraph, out var box) && (i == 0 || items[i - 1].Paragraph != items[i].Paragraph) ? box.Room : 0;
        double Under(int i) => boxes.TryGetValue(items[i].Paragraph, out var box) && (i + 1 == items.Count || items[i + 1].Paragraph != items[i].Paragraph) ? box.Below : 0;

        // Where a column may end before item b, moved back by the page break rules; -1 when the column began there.
        int BreakBefore(int b, int columnStart)
        {
            var moved = true;
            while (moved && b > columnStart)
            {
                moved = false;
                var item = items[b];
                if (item.Widows && item.Lines > 1)
                {
                    // A single last line goes with the line before it; a single first line goes with its paragraph.
                    if (item.Line == item.Lines - 1 && item.Line >= 1)
                    {
                        b -= item.Line >= 2 ? 1 : item.Line;
                        moved = true;
                        continue;
                    }
                    if (item.Line == 1)
                    {
                        b -= 1;
                        moved = true;
                        continue;
                    }
                }
                if (item.KeepLines && item.Line > 0)
                {
                    b -= item.Line;
                    moved = true;
                    continue;
                }
                // The paragraph before keeps with this one.
                if (item.Line == 0 && b > 0 && items[b - 1].KeepNext)
                {
                    b -= items[b - 1].Line + 1;
                    moved = true;
                }
            }
            return b > columnStart ? b : -1;
        }

        // The columns filled up to a height, or null where they do not hold all lines.
        List<(int Column, double Top)>? Place(double limit)
        {
            var placement = new List<(int Column, double Top)>();
            var c = 0;
            var used = 0.0;
            var columnStart = 0;
            var bottom = Math.Min(limit, Bottom - columnTop);
            for (var i = 0; i < items.Count; i++)
            {
                var g = (i == 0 ? items[0].FirstGap : used > 0 ? items[i].Gap : 0) + Over(i);
                // Word tells heights 0.006 pt apart (docx/local/cbx-272: 13.6 pt and five lines of 13.594 pt exceed six).
                if (used > 0 && used + g + fits[i] + Under(i) > bottom + 0.001)
                {
                    var b = BreakBefore(i, columnStart);
                    // Where the rules of page breaks cannot hold in the column, a greater height is tried (measured
                    // with docx/local/kcs-3-4: the last two lines of a paragraph stand together in the first of three
                    // columns, not one in each); the page's height breaks them as it must, and before Word 2013 so does
                    // any height where the section's columns begin at the page's top (see BalanceBreaksAtPageTop).
                    if (b < 0 && bottom < Bottom - columnTop - 0.001 && !BalanceBreaksHere())
                        return null;
                    if (b < 0)
                        b = i;
                    c++;
                    if (c >= columns)
                        return null;
                    placement.RemoveRange(b, placement.Count - b);
                    i = b;
                    columnStart = b;
                    used = 0;
                    g = (BelowPageTop ? items[i].Excess : 0) + Over(i);
                }
                placement.Add((c, used + g));
                used += g + heights[i] + Under(i);
            }
            return placement;
        }

        // Whole lines of the least line height from a height no balance goes below, up to the least that holds all
        // lines or the page's.
        var unit = heights.Min();
        List<(int Column, double Top)>? result = null;
        if (unit > 0.01)
        {
            var room = Bottom - columnTop;
            for (var k = Math.Max(1, (int)Math.Floor(Math.Max(fits.Max(), fits.Sum() / columns) / unit)); result == null && (k - 1) * unit <= room; k++)
                result = Place(k * unit);
        }
        if (result == null)
        {
            DrawBoxes(boxes, null);
            return;
        }
        // Before Word 2013 the space after the paragraph that ends the section is shared out among the columns, where the
        // paragraph has text (docx/external/libreoffice/extras-ooxmlimport/tdf103931: an empty one alone in its section
        // keeps it whole).
        var shared = context.Profile.SharesSectionEndSpace && items[^1].Block is { EndsSection: not null } && !page.Lines[items[^1].Index].SectionMark;
        var bottom = columnTop;
        var (moved, at) = (0.0, -1);
        for (var i = 0; i < items.Count; i++)
        {
            var (c, offset) = result[i];
            var old = page.Lines[items[i].Index];
            if (c != at)
                (moved, at) = (0, c);
            // The lines the page keeps for its text are the same in every column (style:register-true; measured with LibreOffice).
            if (items[i].Block?.Format.Register == true)
                moved += ToRegister(columnTop + offset + moved + old.Line.Baseline);
            offset += moved;
            page.Lines[items[i].Index] = old with { Left = Column(c).Left + (items[i].Block is { } block ? Mirror(block.Format) : 0), Top = columnTop + offset };
            // A column ends below its last line and the space after its paragraph (measured with page-setup: the
            // next section's heading stands its space after and its own space before below the longest column).
            var columnEnds = i + 1 == items.Count || result[i + 1].Column != c;
            bottom = Math.Max(bottom, columnTop + offset + old.Line.Height + Under(i) + (columnEnds && !(shared && i + 1 == items.Count) ? items[i].After : 0));
        }
        DrawBoxes(boxes, [.. result.Select(r => r.Column)]);
        // Before Word 2013 the next section begins below the longest column, where the paragraph that ends the section
        // ends it without its space after, or, where that is lower, a column's share of all the section's lines and
        // spaces and that space after (measured with docx/local/cbl-12,
        // cbl-14: 15 lines of 15.44 pt in three columns end 77.2, 80.53 and 87.2 pt down with 0, 10 and 30 pt after, 18
        // lines 95.97 with 10 pt, 16 lines at their longest column of six whatever the space after; cbl-15 below the
        // longest column and the space after; docx/external/libreoffice/extras-ooxmlexport/tdf121670_columnsInSectionsOnly).
        if (shared)
        {
            var total = items[0].FirstGap + heights.Sum() + items.Skip(1).Sum(f => f.Gap) + items[^1].After;
            bottom = Math.Max(bottom, columnTop + total / columns);
        }
        y = bottom;
        column = 0;
        balanced = true;
    }

    /// <summary>
    /// Where columns that ended level end, and the last of them that holds anything, until the lines between them are drawn (see CloseColumns).
    /// </summary>
    (double Bottom, int Column)? levelledTo;

    /// <summary>
    /// Whether a section has columns that end level and hold more than lines of text, tables or objects beside its lines, which
    /// <see cref="Balance"/> cannot move.
    /// </summary>
    bool Levels(List<Block> blocks, SectionProperties properties, SectionProperties? next) =>
        properties.Columns > 1 && next?.Start == "continuous" && context.Profile.BalancesColumns
        && properties.Element?.Child("cols")?.Attribute(Wml.Own + "unbalanced") == null
        && blocks.Any(b => b is TableBlock || b is ParagraphBlock p && p.Content.Any(c => c is AnchorInline { Page: null } anchor && new DrawingBox(anchor.Anchor).Wraps))
        && !blocks.OfType<ParagraphBlock>().Any(p => p.Content.Any(c => c is BreakInline { Type: "column" }));

    /// <summary>Whether a section of the text is so (see Levels): its columns are shared out anew with every change.</summary>
    bool AnyLevels(List<Block> blocks, SectionProperties lastSection)
    {
        var starts = 0;
        var ends = Ends(blocks);
        for (var s = 0; s < ends.Count; s++)
        {
            var own = ((ParagraphBlock)blocks[ends[s]]).EndsSection!;
            if (own.Columns > 1 && Levels(blocks.GetRange(starts, ends[s] + 1 - starts), own, s + 1 < ends.Count ? ((ParagraphBlock)blocks[ends[s + 1]]).EndsSection : lastSection))
                return true;
            starts = ends[s] + 1;
        }
        return false;
    }

    /// <summary>
    /// Where the columns of such a section, in which the run now stands, end on the last page that holds them: at the least height at which
    /// what stands on that page finds room in them: the lines, with those that objects push down, and the rows of tables, cut at any of their
    /// lines where they may be. Objects beside the lines may reach lower, the text after the section going round them (measured with
    /// LibreOffice: 22 sections with tables, head rows and frames; where the columns cannot be equally high it leaves all in the first and what
    /// follows on the next page, which is not followed here; and with Word's prints of LibreOffice's extras-layout/fdo43573-2-min and
    /// extras-ooxmlimport/floating-table-section-columns). Found by laying the section out in copies of this run; null where the columns do not
    /// end level or the run cannot be copied here.
    /// </summary>
    (int Page, double Bottom)? Level(List<Block> blocks)
    {
        static bool Copies(Paginator run) => run.floatingRests.Count == 0 && run.mergedDown.Count == 0 && ReferenceEquals(run.page, run.pages[^1])
            && !(run.frameStack is { } stack && !ReferenceEquals(stack.Page, run.page)) && !(run.keptNotes is { } kept && !ReferenceEquals(kept.Page, run.page));
        if (page == null || !Copies(this))
            return null;
        var fields = layout.Evaluator?.Take(null);
        Paginator Copy(Paginator from, (int Page, double Bottom)? level = null)
        {
            var copy = new Paginator(context, layout, reader) { EndnoteContinuation = EndnoteContinuation, pagedDrawings = pagedDrawings };
            copy.Take(from, CollectionsMarshal.AsSpan(from.pages)[..^1]);
            (copy.settled, copy.levelled) = (from.settled.Copy(), level);
            return copy;
        }
        // The copies of the run before the first block placed on each page, for the trials to begin with the page before the last.
        void Run(Paginator run, int from, List<(Paginator Run, int From, int Page)>? starts = null)
        {
            for (var i = from; i < blocks.Count; i++)
            {
                if (starts != null && run.page!.Number != starts[^1].Page && Copies(run))
                    starts.Add((Copy(run), i, run.page.Number));
                run.Begin(blocks[i]);
                if (blocks[i] is TableBlock)
                    run.PlaceTable(blocks, i);
                else if (blocks[i] is ParagraphBlock { Format.Frame: not null, EndsSection: null })
                    i = run.PlaceFrame(blocks, i) - 1;
                else
                    run.Place(blocks, i);
                if (starts == null && run.overfull)
                    return;
            }
        }
        (int Page, double Bottom)? result = null;
        var first = page.Number;
        var starts = new List<(Paginator Run, int From, int Page)> { (Copy(this), 0, first) };
        var whole = Copy(this);
        Run(whole, 0, starts);
        var last = whole.page!.Number;
        if (whole.notedPage != last)
        {
            var start = starts.FindLast(s => s.Page < last);
            if (start.Run == null)
                start = starts[0];
            // Whether all of it stands on that page in columns that end there.
            bool Holds(double bottom)
            {
                var run = Copy(start.Run, (last, bottom));
                Run(run, start.From);
                return run.page!.Number == last && !run.overfull;
            }
            var (low, high) = (last == first ? columnTop : whole.page.BodyTop, whole.Bottom);
            var end = high;
            while (high - low > 0.05)
            {
                var middle = (low + high) / 2;
                if (Holds(middle))
                    high = middle;
                else
                    low = middle;
            }
            if (high < end)
                result = (last, high);
        }
        if (fields != null)
            layout.Evaluator!.Restore(fields);
        return result;
    }

    /// <summary>
    /// The boxes of the section's paragraphs on this page (their borders and shading), by the number of the paragraph, taken off the page:
    /// what they need above their first line and below their last, before the columns are balanced.
    /// </summary>
    Dictionary<int, BoxPart> TakeBoxes()
    {
        var result = new Dictionary<int, BoxPart>();
        foreach (var line in flow)
        {
            if (line.Boxed is { } part)
                result[line.Paragraph] = result.TryGetValue(line.Paragraph, out var first) ? first with { Below = part.Below, Reach = part.Reach, Bottom = part.Bottom } : part;
        }
        foreach (var line in Enumerable.Reverse(flow))
        {
            if (line.Boxed is not { } part || part.Shading + part.Shadings > page!.Shading.Count || part.Borders + part.Bordered > page.Borders.Count)
                continue;
            page.Shading.RemoveRange(part.Shading, part.Shadings);
            page.Borders.RemoveRange(part.Borders, part.Bordered);
            line.Boxed = null;
        }
        return result;
    }

    /// <summary>
    /// Draws the boxes of the section's paragraphs around their lines where these stand now, a part in each column that holds lines of
    /// theirs, as the placing of a paragraph does: the first with the top line, the last with the bottom line (measured with a paragraph
    /// shaded and one bordered in balanced columns). <paramref name="columns"/>: the column of each line, null where they stay.
    /// </summary>
    void DrawBoxes(Dictionary<int, BoxPart> boxes, IReadOnlyList<int>? columns)
    {
        int ColumnOf(int i) => columns != null ? columns[i] : Enumerable.Range(0, section.Columns).MinBy(c => Math.Abs(Column(c).Left - page!.Lines[flow[i].Index].Left));
        for (var i = 0; i < flow.Count;)
        {
            var from = i;
            while (i < flow.Count && flow[i].Paragraph == flow[from].Paragraph)
                i++;
            if (!boxes.TryGetValue(flow[from].Paragraph, out var box) || flow[from].Block is not { Format: var format } || Frame.Read(format, context.Profile.OpenDocument) is not { } frame)
                continue;
            for (var k = from; k < i;)
            {
                var (first, c) = (k, ColumnOf(k));
                while (k < i && ColumnOf(k) == c)
                    k++;
                var (opens, closes) = (first == from, k == i);
                var (columnLeft, columnWidth) = Column(c);
                var top = page!.Lines[flow[first].Index].Top;
                var last = page.Lines[flow[k - 1].Index];
                var (boxTop, boxBottom) = (top - (opens ? box.Above : 0), last.Top + last.Line.Height + (closes ? box.Reach : 0));
                if (box.Bare)
                    frame.DrawBare(page, columnLeft + Mirror(format), columnWidth, boxTop, boxBottom);
                else
                    frame.Draw(page, columnLeft + Mirror(format), columnWidth, format, boxTop, boxBottom, top: opens && box.Top, bottom: closes && box.Bottom,
                        between: opens && box.Between is { } between ? top - between : null);
            }
        }
    }

    /// <summary>
    /// Whether balancing breaks a paragraph where it must, at any height, where the rules of page breaks find no place
    /// for a column's end, as they do at the top of a page: before Word 2013 where the section's columns begin at the
    /// page's top (measured with docx/local/hbs-*, mode 12: a heading or text of two lines in a section of two
    /// columns holding nothing else, at the page's top, has one line in each column, widow control on or off, the
    /// heading kept with the next or not, the columns equally wide or not; below other text, hbs-below, and in mode 15,
    /// hbs-m15, both stay in the first column; a paragraph of four lines keeps its last two together, hbs-four; one of
    /// two whose rest would take two lines in the narrow column stays whole, hbs-three; openxml-sdk/complex0: the
    /// heading "Format Columns: Line Between" with "Between" at the top of the narrow column of page 3).
    /// </summary>
    bool BalanceBreaksHere() => context.Profile.BalanceBreaksAtPageTop && columnTop <= page!.BodyTop + 0.01;

    /// <summary>
    /// Balances columns of different widths (w:cols with w:equalWidth 0) as Balance does, a paragraph that goes on in
    /// another column breaking its rest anew at that column's width (measured with docx/local/uc-1 to uc-6: 90 words
    /// in columns of 132 and 264 pt, either first; docx/external/openxml-sdk/complex0).
    /// </summary>
    void BalanceUnequal()
    {
        var columns = section.Columns;
        // The section's paragraphs on the page, each from where its first line here begins.
        var groups = new List<(ParagraphBlock Block, int From, double Gap, double Excess, double After, int Before, bool Widows, bool KeepNext, bool KeepLines)>();
        for (var i = 0; i < flow.Count; i++)
        {
            var f = flow[i];
            if (i == 0 || f.Paragraph != flow[i - 1].Paragraph)
                groups.Add((f.Block!, page!.Lines[f.Index].Line.TextStart, f.Gap, f.Excess, 0, f.Line, f.Widows, f.KeepNext, f.KeepLines));
            if (i + 1 == flow.Count || flow[i + 1].Paragraph != f.Paragraph)
                groups[^1] = groups[^1] with { After = f.After };
        }
        var firstGap = flow[0].FirstGap;
        // The paragraphs' borders and shading, by the group, and what their lines need (as in Balance).
        var taken = TakeBoxes();
        var boxes = new Dictionary<int, BoxPart>();
        for (var (i, k) = (0, -1); i < flow.Count; i++)
        {
            if (i == 0 || flow[i].Paragraph != flow[i - 1].Paragraph)
                k++;
            if (taken.TryGetValue(flow[i].Paragraph, out var box))
                boxes[k] = box;
        }
        double Over(int group, bool first) => first && boxes.TryGetValue(group, out var box) ? box.Room : 0;
        double Under(int group, bool last) => last && boxes.TryGetValue(group, out var box) ? box.Below : 0;

        // Where a column must end before the line after the placed ones, by the rules of page breaks (as in Balance);
        // -1 where the column began there.
        int BreakBefore(List<(int Group, Line Line, int Column, double Top, int Number, int Count)> placed, (int Group, int Number, int Count) next, int columnStart)
        {
            (int Group, int Number, int Count) At(int i) => i < placed.Count ? (placed[i].Group, placed[i].Number, placed[i].Count) : next;
            var b = placed.Count;
            var moved = true;
            while (moved && b > columnStart)
            {
                moved = false;
                var (group, number, count) = At(b);
                if (groups[group].Widows && count > 1)
                {
                    if (number == count - 1 && number >= 1)
                    {
                        b -= number >= 2 ? 1 : number;
                        moved = true;
                        continue;
                    }
                    if (number == 1)
                    {
                        b -= 1;
                        moved = true;
                        continue;
                    }
                }
                if (groups[group].KeepLines && number > 0)
                {
                    b -= number;
                    moved = true;
                    continue;
                }
                if (number == 0 && b > 0 && groups[At(b - 1).Group].KeepNext)
                {
                    b -= At(b - 1).Number + 1;
                    moved = true;
                }
            }
            return b > columnStart ? b : -1;
        }

        // The columns filled up to a height, each paragraph's rest laid out anew in the column it goes on in; null
        // where they do not hold it all.
        List<(int Group, Line Line, int Column, double Top, int Number, int Count)>? Place(double limit)
        {
            var placed = new List<(int Group, Line Line, int Column, double Top, int Number, int Count)>();
            var (c, used, columnStart) = (0, 0.0, 0);
            var bottom = Math.Min(limit, Bottom - columnTop);
            var (g, from) = (0, groups[0].From);
            for (var steps = 0; g < groups.Count; steps++)
            {
                if (steps > 10000)
                    return null;
                var group = groups[g];
                var lines = layout.Layout(group.Block, Column(c).Width, settings, from: from);
                var number = group.Before + placed.Count(p => p.Group == g);
                var count = number + lines.Count;
                var broke = false;
                for (var j = 0; j < lines.Count; j++)
                {
                    var line = lines[j];
                    var gap = (placed.Count == 0 ? firstGap : j == 0 && from == group.From ? used > 0 ? group.Gap : BelowPageTop ? group.Excess : 0 : 0) + Over(g, j == 0 && from == group.From);
                    if (used > 0 && used + gap + line.FitHeight + Under(g, j == lines.Count - 1) > bottom + 0.001)
                    {
                        var b = BreakBefore(placed, (g, number + j, count), columnStart);
                        if (b < 0 && bottom < Bottom - columnTop - 0.001 && !BalanceBreaksHere())
                            return null;
                        if (b < 0)
                            b = placed.Count;
                        if (++c >= columns)
                            return null;
                        if (b < placed.Count)
                        {
                            (g, from) = (placed[b].Group, placed[b].Line.TextStart);
                            placed.RemoveRange(b, placed.Count - b);
                        }
                        else
                            from = line.TextStart;
                        columnStart = placed.Count;
                        used = 0;
                        broke = true;
                        break;
                    }
                    placed.Add((g, line, c, used + gap, number + j, count));
                    used += gap + line.Height + Under(g, j == lines.Count - 1);
                }
                if (broke)
                    continue;
                if (++g < groups.Count)
                    from = groups[g].From;
            }
            return placed;
        }

        // Whole lines of the least line height from a height no balance goes below (the lines laid out in the widest
        // column, shared out) up to the least that holds all lines or the page's.
        var unit = flow.Min(f => page!.Lines[f.Index].Line.Height);
        if (unit <= 0.01)
        {
            DrawBoxes(taken, null);
            return;
        }
        var widest = Enumerable.Range(0, columns).Max(c => Column(c).Width);
        var least = groups.Sum(group => layout.Layout(group.Block, widest, settings, from: group.From).Sum(l => l.Height)) / columns;
        var room = Bottom - columnTop;
        List<(int Group, Line Line, int Column, double Top, int Number, int Count)>? result = null;
        for (var k = Math.Max(1, (int)Math.Floor(Math.Max(least, flow.Max(f => page!.Lines[f.Index].Line.FitHeight)) / unit)); result == null && (k - 1) * unit <= room; k++)
            result = Place(k * unit);
        if (result == null)
        {
            DrawBoxes(taken, null);
            return;
        }
        // The balanced lines take the place of the section's lines on the page.
        var indices = flow.Select(f => f.Index).ToHashSet();
        var at = flow[0].Index;
        var others = page!.Lines.Where((_, i) => !indices.Contains(i) && i >= at).ToList();
        page.Lines.RemoveRange(at, page.Lines.Count - at);
        var bottomEdge = columnTop;
        var rebuilt = new List<FlowLine>();
        for (var i = 0; i < result.Count; i++)
        {
            var (group, line, c, top, number, count) = result[i];
            var block = groups[group].Block;
            var last = number == count - 1;
            rebuilt.Add(new FlowLine(page.Lines.Count, 0, 0, group, number, count, groups[group].Widows, groups[group].KeepNext, groups[group].KeepLines)
            {
                Block = block,
                After = last ? groups[group].After : 0,
            });
            page.Lines.Add(new PlacedLine(line, Column(c).Left + Mirror(block.Format), columnTop + top)
            {
                Numbered = Counted(block.Format, c, first: number == 0),
                HangTop = number == 0 ? columnTop + top : null,
            });
            var columnEnds = i + 1 == result.Count || result[i + 1].Column != c;
            bottomEdge = Math.Max(bottomEdge, columnTop + top + line.Height + Under(group, last) + (columnEnds && last ? groups[group].After : 0));
        }
        page.Lines.AddRange(others);
        flow.Clear();
        flow.AddRange(rebuilt);
        DrawBoxes(boxes, [.. result.Select(r => r.Column)]);
        y = bottomEdge;
        column = 0;
        balanced = true;
    }

    /// <summary>
    /// The lines between the columns of the current section on this page (w:cols/@sep): in the middle of each space
    /// between columns, from the columns' top to the bottom of the longest column (measured with page-setup, page 5).
    /// Only beside a column that text goes on in: none after the last column holding lines (Word 365's PDF of two columns
    /// with a line whose text all stands in the first: no line). The columns' lines are done with either way, so that a
    /// section with lines between its columns beginning on a new page draws none along the text of the section before
    /// on the page before (Word 365's PDF of a section of one column followed by one of two with a line, on the next
    /// page: none on the first page; scratchpad gaps/C).
    /// </summary>
    void CloseColumns()
    {
        var level = levelledTo;
        levelledTo = null;
        if (page == null || flow.Count == 0 && level == null || !section.ColumnSeparator || section.Columns < 2)
        {
            flow.Clear();
            return;
        }
        var bottom = level?.Bottom ?? flow.Max(f => page.Lines[f.Index].Top + page.Lines[f.Index].Line.Height);
        // The last column holding lines: the one whose room a line begins in, or nearest to it (a line hanging out of it); one beginning
        // where the column before ends begins in the next, columns without space between them meeting there (docx/external/libreoffice/
        // extras-ooxmlimport/tdf103931: three columns with no space between, Word's PDF has both lines).
        int ColumnAt(double x) => Enumerable.Range(0, section.Columns).MinBy(c => Column(c) is var (left, width)
            ? (x >= left - 0.01 && x < left + width - 0.01 ? 0 : 1, Math.Max(0, Math.Max(left - x, x - left - width))) : (1, 0.0));
        var used = level?.Column ?? flow.Max(f => ColumnAt(page.Lines[f.Index].Left));
        for (var c = 0; c + 1 < section.Columns && c < used; c++)
        {
            var (left, width) = Column(c);
            var next = Column(c + 1).Left;
            page.ColumnLines.Add(((left + width + next) / 2, columnTop, bottom));
        }
        flow.Clear();
    }

    /// <summary>The height a paragraph needs at least: its first two lines with widow control, else its first.</summary>
    /// <summary>
    /// The height the first lines of a paragraph need together: two with widow control, one without; a first line
    /// that ends in a page or column break stands alone, the lines after it go on in the next column anyway (measured
    /// with docx/external/libreoffice/extras-ooxmlexport/FDO77715: headings that begin with a column break near the
    /// bottom of a page leave no empty page).
    /// </summary>
    static double FirstLines(List<Line> lines, ParagraphFormat format) => Needed(lines.Take(FirstLineCount(lines, format)).ToList());

    /// <summary>
    /// How many first lines of a paragraph go together: two under widow control, all three of a paragraph of three (the
    /// third would stand alone; measured with docx/local/kcw-a-70: a heading kept with three lines of which two fit goes
    /// to the next page with them, kcw-c-70: with four it keeps two), else one.
    /// </summary>
    static int FirstLineCount(List<Line> lines, ParagraphFormat format) =>
        lines is [{ Together: > 2 and var together }, ..] ? together : !(format.WidowControl ?? true) || lines.Count < 2 || lines[0].EndBreak is "page" or "column" ? 1
        : lines.Count == 3 && lines[1].EndBreak is not ("page" or "column") ? 3 : 2;

    /// <summary>The height lines need on a page: all of them with what they skip beside objects, the last without what may hang past the bottom.</summary>
    static double Needed(List<Line> lines) => lines.Count == 0 ? 0 : lines.Sum(l => l.Skip + l.Height) - lines[^1].Overhang;

    /// <summary>Whether a paragraph holds nothing but objects beside its text and marks, so that its line shows nothing.</summary>
    static bool Wordless(ParagraphBlock paragraph) =>
        paragraph.Label is not { Own.Length: > 0 } && paragraph.Content.All(i => i is AnchorInline or BookmarkInline or BookmarkEndInline or PermissionInline);

    /// <summary>Whether an object of an OpenDocument text is anchored to a letter, with which it goes to another page, not to its paragraph.</summary>
    internal static bool AtLetter(AnchorInline anchor) => anchor.Anchor.OwnNumber("letter") == 1;

    /// <summary>
    /// The lines of a paragraph of an OpenDocument text as the objects beside them push and break them, were it to begin at a height of this page:
    /// their room counts where paragraphs are kept with each other or keep their lines together (measured with LibreOffice: a paragraph
    /// with a picture and the one with its caption, a heading before both).
    /// </summary>
    /// <param name="around">The objects known on the page, to which those of the paragraph are added.</param>
    List<Line> Beside(ParagraphBlock paragraph, List<Line> lines, double left, double width, double top, List<Exclusion> around)
    {
        foreach (var anchor in FirstPartAnchors(paragraph))
        {
            // One that does not fit where it is placed takes no part: its paragraph goes on with it whatever stands before (measured).
            around.RemoveAll(e => ReferenceEquals(e.Source, anchor.Anchor));
            if (PlaceAnchor(anchor, page!, top, top, left, width) is { Lifted: false } placed && ExclusionOf(placed) is { } own && own.Bottom <= Bottom + 0.01)
                around.Add(own);
        }
        var height = Math.Max(1, lines.Sum(l => l.Height));
        if (lines.Count == 0 || !around.Any(e => e.Top < top + height && e.Bottom > top + 0.01))
            return lines;
        var pushed = settings with { PushedSpace = Math.Max(lines[0].LeadAbove, lines[0].Overhang) + (context.Profile.PushedKeepsSpace ? OwnBefore(paragraph) : 0) };
        return layout.Layout(paragraph, width, pushed, room: slot => Room(around, top, slot, left, width));
    }

    /// <summary>
    /// Whether the paragraph at <paramref name="index"/>, kept with the next one and beginning at <paramref name="top"/>
    /// below other content of the column, moves to the next column with its keep chain: laid on from here, the chain's
    /// paragraphs (those kept with the next one and the first one that is not) reach one that does not fit and cannot
    /// break here (a line or two, too few lines for widow control, lines kept together) and must begin the next column;
    /// the paragraphs kept with it go along back to this one unless one of them can break and give its last lines (as
    /// Word pushes paragraphs back, measured with docx/local/kc2 … kc12: chains taller than a column move too, a
    /// paragraph that can break keeps its start here). Lays out no more than a column of paragraphs, so long chains
    /// (docx/external/powertools/LIR*: 3500 list items kept with each other) cost little. A chain that begins inside
    /// the table at <paramref name="index"/> begins at its row <paramref name="fromRow"/>.
    /// </summary>
    bool ChainBreaks(List<Block> blocks, int index, List<Line>? lines, double width, double top, int fromRow = 0)
    {
        var y = top;
        // Whether a paragraph of the chain placed so far could break and give its last lines to the next column.
        var gives = false;
        // The notes the chain refers to, which must show below a chain that cannot break (NotesShow).
        var notes = new List<string>();
        // The objects the chain's lines stand beside in an OpenDocument text (see Beside).
        var around = context.Profile.OpenDocument ? PageExclusions() : null;
        for (var k = index; k < blocks.Count; k++)
        {
            if (blocks[k] is TableBlock table)
            {
                if (table.Table.Format.Floating != null)
                    return false;
                if (k > index && blocks[k - 1] is ParagraphBlock before)
                    y += SpaceAfter(before, table);
                // Rows kept with the next one do not break for a chain: each must fit, and carries the chain on,
                // through the table to the block after it where all are; the first row that is not kept needs only to
                // begin here, all of it where it may not split (docx/local/tk10, tk11, tk13: a heading goes along with
                // a first row that does not fit below it; tkr-a, tkr-e, tkr-g, tkr-h: a kept row stays above the start
                // of a row that splits, goes on with one that may not split or is kept itself).
                var box = LaidTable(table, width, k > index ? blocks[k - 1] as ParagraphBlock ?? LastParagraph(blocks, k - 1) : stylePrevious, keep: true);
                for (var r = k == index ? fromRow : 0; r < box.Rows.Count; r++)
                {
                    var row = box.Rows[r];
                    var kept = RowKept(table.Table, r);
                    if (y + row.Height + row.BottomBorderWidth > Bottom + 0.01 && Undivided(table.Table))
                        return !gives;
                    // One that may be divided is where it has no room, whatever is to follow it (measured with LibreOffice).
                    if (y + row.Height + row.BottomBorderWidth > Bottom + 0.01 && Follows(table.Table) && (r > 0 || k == index))
                        return false;
                    if (y + row.Height + row.BottomBorderWidth > Bottom + 0.01)
                        return kept && !Follows(table.Table) || Bottom - y <= row.TopWidth + 1 || row.Split(Bottom - y - row.CutRoom) == null ? !gives : false;
                    y += row.Height;
                    if (!kept && (r == box.Rows.Count - 1 || !Follows(table.Table) && !Undivided(table.Table)))
                        return false;
                }
                continue;
            }
            if (blocks[k] is not ParagraphBlock paragraph)
                return false;
            if (k > index)
            {
                if (paragraph.Format.PageBreakBefore == true)
                    return false;
                // The chain ends at an empty paragraph that holds a continuous section break and takes no room
                // (measured with docx/local/keepsect-k1: a heading kept with it stays at the bottom of the page, the
                // next section's text goes to the next one; with "x" in it or without the break the heading goes too).
                if (TakesNoRoom(paragraph, k))
                    return !gives && section.Columns == 1 && !NotesShow(y, notesHeight, notes);
                y += blocks[k - 1] switch
                {
                    ParagraphBlock before => Between(before, paragraph),
                    TableBlock before => context.Between(0, SpaceBefore(paragraph, LastParagraph(before.Table), false, afterTable: true), 0),
                    _ => 0,
                };
            }
            var own = k == index && lines != null ? lines : KeptLines(paragraph, width);
            if (around != null)
                own = Beside(paragraph, own, Column(column).Left, width, y, around);
            // A paragraph that ends with a page or column break ends the chain: what follows begins anew anyway
            // (docx/external/libreoffice/extras-ooxmlexport/testPageref: a page break kept with the next paragraph,
            // through its style, made an empty page).
            var last = paragraph.Format.KeepNext != true || k + 1 >= blocks.Count || blocks[k + 1] is not (ParagraphBlock or TableBlock)
                       || own.Count > 0 && own[^1].EndBreak is "page" or "column";
            var room = Bottom - y;
            // The last paragraph needs its first lines here, all of them where it keeps them together.
            var needed = last && paragraph.Format.KeepLines != true ? FirstLines(own, paragraph.Format) : Needed(own);
            // The line of an empty paragraph hangs below the page's end where its objects take the room (see Apart).
            if (around != null && last && own.Count > 0 && own[0].Skip > 0.01 && Wordless(paragraph))
                return false;
            if (needed <= room + 0.01)
            {
                var counted = last && paragraph.Format.KeepLines != true ? own.Take(FirstLineCount(own, paragraph.Format)) : own;
                foreach (var id in counted.SelectMany(l => l.Notes ?? []))
                {
                    if (footnotes != null && footnotes.ContainsKey(id) && !pageNotes.Contains(id) && !notes.Contains(id))
                        notes.Add(id);
                }
                // Above the notes the lines take their whole height from Word 2013 on, and the paragraph's space after
                // where they end it, as where they are placed (measured with docx/local/kcw-b-40, -50: a heading kept
                // with three lines whose last refers to a note of two goes on with them where the note fits below them
                // only without the 8 pt after; kcw-b-30 stays; kcn-f, -l, -t: on a page that holds notes already, a heading
                // goes on with lines whose extra space or space after would reach into the notes; the bench's science5k,
                // where the heading stayed alone: a page short of Word's 5 010).
                if (last && context.Profile.NotesNeedSpaceAfter && (notesHeight > 0.01 || notes.Count > 0))
                {
                    var taken = counted.ToList();
                    needed = taken.Sum(l => l.Height) + (taken.Count == own.Count ? SpaceAfter(paragraph, k + 1 < blocks.Count ? blocks[k + 1] : null) : 0);
                }
                if (last)
                    return !gives && section.Columns == 1 && (needed > room + 0.01 || !NotesShow(y + needed, notesHeight, notes));
                gives |= Breaks(own, paragraph.Format, double.MaxValue);
                y += own.Sum(l => l.Skip + l.Height);
                continue;
            }
            if (!last && Breaks(own, paragraph.Format, room))
                return false;
            return !gives;
        }
        return false;
    }

    /// <summary>
    /// Whether a table's row (of those that show) is kept with the next row or block: its first cell's first
    /// paragraph is kept with the next one (measured with docx/local/tk4, tk6, tk8, tk9: the other cells and
    /// paragraphs do not count).
    /// </summary>
    /// <remarks>
    /// Tables of OpenDocument texts say themselves whether they are kept with what follows and whether they may be divided; the paragraphs
    /// in their cells count only where the text says so (measured with LibreOffice: 88 texts of tables before, over and behind a page's end).
    /// </remarks>
    bool RowKept(TableModel table, int row)
    {
        if (context.Profile.OpenDocument && table.Format is { Follows: true } or { Undivided: true } && row == table.Rows.Count(r => !r.Format.Hidden) - 1)
            return table.Format.Follows;
        return context.Profile.RowsKeep
            && table.Rows.Where(r => !r.Format.Hidden).ElementAtOrDefault(row)?.Cells.FirstOrDefault()?.Blocks.FirstOrDefault() is ParagraphBlock { Format.KeepNext: true };
    }

    /// <summary>Whether a table of an OpenDocument text is kept with what follows it, and whether it may not be divided.</summary>
    bool Follows(TableModel table) => context.Profile.OpenDocument && table.Format.Follows;

    bool Undivided(TableModel table) => context.Profile.OpenDocument && table.Format.Undivided;

    /// <summary>Whether a block is kept with the next one: a paragraph by w:keepNext, a table by its last row (see RowKept).</summary>
    bool KeptWithNext(Block block) => block switch
    {
        ParagraphBlock paragraph => paragraph.Format.KeepNext == true,
        TableBlock table => table.Table.Rows.Count(r => !r.Format.Hidden) is var rows and > 0 && RowKept(table.Table, rows - 1),
        _ => false,
    };

    /// <summary>Whether the last table placed ends with a row kept with the next block.</summary>
    bool tableKept;

    /// <summary>The last paragraph of the block before a position, if it is a table.</summary>
    static ParagraphBlock? LastParagraph(List<Block> blocks, int index) =>
        index >= 0 && blocks[index] is TableBlock table ? LastParagraph(table.Table) : null;

    /// <summary>
    /// A table laid out at a width below a paragraph (whose style counts for its spacing); one the keep chain
    /// look-ahead laid out (<paramref name="keep"/>) is kept for the placement, which takes it.
    /// </summary>
    TableBox LaidTable(TableBlock table, double width, ParagraphBlock? prior, bool keep, IReadOnlyList<(double From, double To, BorderLine? Line)>? joined = null)
    {
        var before = prior != null ? context.Styles.ParagraphStyleOf(prior.Format.Style) : TableLayout.NoParagraph;
        if (laidTables.Remove(table, out var laid) && joined == null && laid.Width == width && laid.Before == before)
        {
            if (keep)
                laidTables[table] = laid;
            return laid.Box;
        }
        var box = tables.Layout(table.Table, width, settings, before: before, joined: joined);
        if (keep && joined == null)
            laidTables[table] = (width, before, box);
        return box;
    }

    /// <summary>The last table of the flow placed and its layout, which a table right after it continues.</summary>
    (TableBlock Block, TableBox Box)? previousTable;

    /// <summary>Tables the keep chain look-ahead laid out, with the width and the paragraph style before them.</summary>
    readonly Dictionary<TableBlock, (double Width, string? Before, TableBox Box)> laidTables = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// Whether a paragraph's lines can break between columns with <paramref name="room"/> points here: not kept
    /// together, and as many lines as widow and orphan control leave at least on each side (two, else one).
    /// </summary>
    static bool Breaks(List<Line> lines, ParagraphFormat format, double room)
    {
        if (format.KeepLines == true)
            return false;
        var least = format.WidowControl ?? true ? 2 : 1;
        if (lines.Count < 2 * least)
            return false;
        var (fit, height) = (0, 0.0);
        foreach (var line in lines)
        {
            if (height + line.Skip + line.FitHeight > room + 0.01)
                break;
            height += line.Skip + line.Height;
            fit++;
        }
        return fit >= least;
    }

    /// <summary>
    /// The page or column break a paragraph begins with (after marks that take no room) where the rest of the
    /// paragraph goes on in the next page or column: always after a column break, also one that ends the page, whose
    /// paragraph mark goes along and takes a line there with floating objects anchored to it; after a page break
    /// where text or an inline drawing follows, or where w:splitPgBreakAndParaMark takes the mark along, which Word
    /// 2013 and later ignore (compatibility mode 15); null otherwise (measured with docx/local/breakmark-* in modes 11,
    /// 14 and 15, breakmark4-*; docx/external/libreoffice/extras-ooxmlexport/tdf153613_anchoredAfterPgBreak, -2, -3: a picture
    /// anchored after a page break stays on the page before unless text follows or the option is on;
    /// tdf153592_columnBreaks). The start of a content control is a mark that does take its place: the break then
    /// ends the paragraph's first line like any other (ControlStartsBefore).
    /// </summary>
    /// <summary>
    /// Whether a page break in the paragraph goes unseen: before Word 2013 in the paragraph that ends a section where
    /// the next section goes on on the same page (measured with docx/local/pb14*, pb12*: "A", a page break holding a
    /// continuous section break and "B" stand on one page, in mode 15 on two; of a page break holding one and a page
    /// break after it only the second begins a page; docx/external/libreoffice/extras-uiwriter/tdf131963), unless
    /// w:splitPgBreakAndParaMark moves the paragraph's mark and its section break after the page break (docx/local/
    /// pbsp14*, pbsp12*; extras-ooxmlexport/tdf97648_relativeWidth).
    /// </summary>
    bool BreakUnseen(ParagraphBlock paragraph) =>
        context.Profile.ContinuousSectionsHidePageBreaks && paragraph.EndsSection != null && nextContinuous;

    BreakInline? LeadingBreak(ParagraphBlock paragraph)
    {
        var k = 0;
        while (k < paragraph.Content.Count && paragraph.Content[k] is BookmarkInline or BookmarkEndInline or PermissionInline or CommentInline
               or TextInline { Text.Length: 0 })
            k++;
        if (k >= paragraph.Content.Count || paragraph.Content[k] is not BreakInline { Type: "page" or "column" } leading)
            return null;
        if (ControlStartsBefore(paragraph.Element))
            return null;
        if (leading.Type == "column")
            return leading;
        var rest = paragraph.Content.Skip(k + 1).ToList();
        if (rest.Any(i => i is TextInline { Text.Length: > 0 } or DrawingInline))
            return leading;
        // A paragraph of nothing else that begins a page in an OpenDocument text stands on that page (measured).
        return context.Profile.SplitPageBreak || context.Profile.OpenDocument ? leading : null;
    }

    /// <summary>
    /// Whether a content control starts in a paragraph before its first page or column break: a block control whose
    /// first paragraph it is, or a control in the paragraph around or before the break (measured with docx/local/
    /// leadbreak-j, -m, -n, -o, -p, -q: there the space before and the number stay with the break on the page
    /// before, the text goes on at the top of the next page; in a control's second paragraph they go with the text,
    /// as docx/external/libreoffice/extras-ooxmlexport/tdf154478's TOC heading shows).
    /// </summary>
    static bool ControlStartsBefore(XElement element)
    {
        var w = Docx.Wml.W;
        for (var a = element.Parent; a != null && a.Name != w + "body" && a.Name != w + "tc" && a.Name != w + "txbxContent"; a = a.Parent)
            if (a.Name == w + "sdtContent" && a.Descendants(w + "p").FirstOrDefault() == element)
                return true;
        var first = element.Descendants(w + "br").FirstOrDefault(b => b.Attr("type") is "page" or "column");
        if (first == null)
            return false;
        return first.Ancestors(w + "sdt").Any(c => c.Ancestors().Contains(element))
               || element.Descendants(w + "sdt").Any(c => c.IsBefore(first));
    }

    /// <summary>Whether a paragraph's first line ends with a page or column break before anything that takes room.</summary>
    static bool StartsWithBreak(ParagraphBlock paragraph)
    {
        var first = paragraph.Content.FirstOrDefault(i => i is not (BookmarkInline or BookmarkEndInline or PermissionInline or CommentInline
            or TextInline { Text.Length: 0 } or AnchorInline));
        return first is BreakInline { Type: "page" or "column" } && !ControlStartsBefore(paragraph.Element);
    }

    /// <summary>Whether a line holds nothing but a page or column break (and marks that take no room).</summary>
    static bool BreakOnly(Line line) =>
        line.EndBreak is "page" or "column" && line.Pieces.All(p => p.Drawing == null && !p.IsLabel && string.IsNullOrWhiteSpace(p.Text));

    /// <summary>The lines of a paragraph in a keep chain, laid out once for the width they were laid out at.</summary>
    List<Line> KeptLines(ParagraphBlock paragraph, double width)
    {
        if (!keptLines.TryGetValue(paragraph, out var kept) || kept.Width != width)
            keptLines[paragraph] = kept = (width, layout.Layout(paragraph, width, settings));
        return kept.Lines;
    }

    /// <summary>The lines of paragraphs in keep chains and the width they were laid out at.</summary>
    readonly Dictionary<ParagraphBlock, (double Width, List<Line> Lines)> keptLines = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// How much less room the first line on a page has above its text (catalog: settings.compatibility): where the
    /// document says w:suppressTopSpacing, an exact line has its baseline 9.6 pt below its top and an at-least line
    /// loses its height less 9.6 pt, whatever its text (measured with docx/local/c5-top and c6-top in modes 15 and
    /// 12: Arial from 8 to 40 pt, Times New Roman and Calibri at 15 to 40 pt high lines, the text of large fonts above
    /// the page's margin then); before Word 2013, where it says w:suppressSpacingAtTopOfPage, an at-least line or one
    /// on the document grid has its natural ascent above the baseline (measured with docx/local/c4-misc12, c5-top12
    /// and c6-top12).
    /// </summary>
    double TopTrim(Line line, ParagraphFormat format)
    {
        var rule = format.LineRule ?? "auto";
        if (context.Profile.SuppressTopSpacing && rule is "exact")
            return line.Baseline - 9.6;
        if (context.Profile.SuppressTopSpacing && rule is "atLeast")
            return (format.Line ?? 240) / 20 - 9.6;
        if (context.Profile.SuppressSpacingAtTop && (rule is "atLeast" || rule is "auto" && settings.LinePitch != null && format.SnapToGrid != false))
            return line.Baseline - line.Above - line.RaisedAbove;
        return 0;
    }

    /// <summary>
    /// The space above a paragraph, in points (catalog: paragraph.spacing): Between, all of the space between it and the
    /// paragraph above (see <see cref="Gap"/>), which it has where it goes on below that one, also in balanced columns;
    /// Excess, what its space before has more than the space after above; Here, the space above it where it begins (see
    /// <see cref="SpaceAbove"/>); Dropped, whether a break at the column's top dropped its space before.
    /// </summary>
    readonly record struct Spacing(double Between, double Excess, double Here, bool Dropped);

    /// <summary>
    /// The space above the paragraph being placed, with <paramref name="before"/> its own space before: within a
    /// column all of the space between it and the paragraph above, at a column's top by how the column began (see
    /// <see cref="Top"/>; <paramref name="brokeBefore"/>: whether its own page break before began the page).
    /// </summary>
    Spacing SpaceAbove(double before, bool brokeBefore)
    {
        var between = Gap(before);
        var excess = Math.Max(0, between - pendingAfter);
        if (!columnEmpty)
            return new(between, excess, between, false);
        return top switch
        {
            Top.Document => new(between, excess, before, false),
            Top.Section => new(between, excess, excess, false),
            // A continuous section begins below the space after the last paragraph of text above (balanced columns
            // hold it in their height, before Word 2013 sharing it out where its paragraph holds the break, see
            // Balance); its first paragraph adds what its space before has more than the space after of the
            // paragraph that holds the section break, the empty one holding it alone or that one of text, from the
            // longest column whatever column that paragraph ends in (measured with docx/local/hbt-*: one-line
            // paragraphs of 3, 0 and 12 pt after in two balanced columns or one column, an empty paragraph of no space
            // after holding the break, then one of 12, 12 and 3 pt before beginning a section of one, two or three
            // columns, 15, 12 and 15 pt apart, in modes 12 and 15, 16 pt for 8 and 8; hbt-ba, -bb: 0 and 3 pt after,
            // the empty paragraph 12 and 6 pt after, 6 and 4 pt before, 0 and 3 pt apart; hbt-bt: the break in the
            // paragraph of 3 pt after, 12 pt before, 12 pt apart; colsp-e: 12, 12 and 6, 12 apart; hbu-*: the last
            // paragraph above in the shorter of two columns, 12 and 30 pt before in full below the longer, in modes 14
            // and 15; docx/generated/page-setup: a heading of 8 pt before at the top of three columns, the break in
            // the paragraph of 8 pt after above; openxml-sdk/complex0: Heading3 15 pt below the heading balanced above
            // it; LibreOffice's extras-ooxmlexport/tdf90697_complexBreaksHeaders: an empty line of 3.1 pt before below
            // columns ended by column breaks).
            Top.Continuous => new(between, excess, context.Profile.AddsSpacing ? before : Math.Max(0, before - sectionBreakAfter), false),
            // After a break that begins the paragraph, what its space before has more than the space after the
            // paragraph before it (measured with docx/external/libreoffice/extras-ooxmlexport/
            // tdf153964_topMarginAfterBreak15: 60 pt before after an empty paragraph with 8 pt after leave 52 pt;
            // docx/local/breakmark2-*: all of it after paragraphs without space after).
            Top.Leading => new(between, excess, excess, false),
            // Before Word 2013 a page break before keeps what the space before has more than the space after the
            // paragraph before it (measured with docx/local/sptm-11, -12, -14: 18 pt after none; sbk-*: 14 pt, also
            // beforeAutospacing, after 0, 6 and 20 pt keep 14, 8 and 0 in modes 11, 12 and 14; -15 none;
            // python-docx/sty-known-styles; LibreOffice's extras-ooxmlexport/fdo81492).
            // In OpenDocument texts it does unless they say otherwise (measured with LibreOffice).
            Top.Break when brokeBefore && (context.Profile.PageBreakKeepsSpaceBefore || context.Profile.OpenDocument && !context.Profile.BreaksDrop) => new(between, excess, excess, false),
            // Otherwise a break drops it at the top of a page; a column that begins below other text of its page keeps what the space
            // before has more than the space after the paragraph before it (measured in modes 14 and 15, with the spaces added up and
            // with the wider one counting: 10 pt before after 8 pt after leave 10 and 2 pt at the top of the second column, whether the
            // text runs into it, a column break leads there or the columns are balanced).
            _ => BelowPageTop ? new(between, excess, excess, false) : new(between, excess, 0, true),
        };
    }

    /// <summary>Whether the section's columns begin below other text of the page.</summary>
    bool BelowPageTop => columnTop > page!.BodyTop + 0.01 && !context.Profile.OpenDocument;

    /// <summary>The space between the previous paragraph and one with the given space before (see <see cref="DocumentContext.Between"/>).</summary>
    double Gap(double before) => context.Between(pendingAfter, before, pendingOwnAfter);

    /// <summary>The space between two paragraphs that follow each other (see <see cref="DocumentContext.Between"/>).</summary>
    double Between(ParagraphBlock first, ParagraphBlock second) =>
        context.Between(SpaceAfter(first, second), SpaceBefore(second, first, false), OwnAfter(first));

    /// <summary>The space before the paragraph being placed, after the previous one.</summary>
    double SpaceBefore(ParagraphBlock paragraph) => SpaceBefore(paragraph, stylePrevious, paragraphNumber == 0, afterTable: previous == null && stylePrevious != null);

    /// <summary>The last paragraph of a table: its last cell's, in a nested table the nested table's.</summary>
    static ParagraphBlock? LastParagraph(TableModel table) =>
        table.Rows.LastOrDefault()?.Cells.LastOrDefault()?.Blocks.LastOrDefault() switch
        {
            ParagraphBlock paragraph => paragraph,
            TableBlock nested => LastParagraph(nested.Table),
            _ => null,
        };

    /// <summary>
    /// Whether a paragraph leaves out the space above it, which contextual spacing drops after a paragraph of the same style. In
    /// OpenDocument texts the one before it has to leave out its own below as well, and a table is no neighbour (measured with LibreOffice).
    /// </summary>
    bool Joins(ParagraphBlock paragraph, ParagraphBlock prior, bool afterTable = false) => paragraph.Format.ContextualSpacing == true && SameStyle(prior, paragraph)
        && (!context.Profile.OpenDocument || !afterTable && prior.Format.ContextualSpacing == true);

    /// <summary>A paragraph's space before where nothing stands before it.</summary>
    double OwnBefore(ParagraphBlock paragraph) => paragraph.Format.Before ?? 0;

    /// <summary>The space before a paragraph; contextual spacing drops it after a paragraph of the same style.</summary>
    /// <param name="prior">The paragraph before it, if one.</param>
    /// <param name="first">Whether it begins the document.</param>
    /// <param name="afterTable">Whether a table stands before it, <paramref name="prior"/> its last paragraph.</param>
    double SpaceBefore(ParagraphBlock paragraph, ParagraphBlock? prior, bool first, bool afterTable = false)
    {
        if (prior != null && Joins(paragraph, prior, afterTable))
            return 0;
        // HTML auto spacing (w:beforeAutospacing) is 14 pt, none before the document's first paragraph (measured with
        // docx/local/html-divs, altchunk and c2-html, 14 pt after a table too); where the document says
        // w:doNotUseHTMLParagraphAutoSpacing, the paragraph's own space before (measured with docx/local/c2-html). An
        // item after an item of its list has none, not after a table that ends with one (Word's PDF of
        // docx/external/libreoffice/extras-ooxmlexport/tdf132807: the item after a table 14 pt below it).
        if (paragraph.Format.BeforeAuto == true && !context.Profile.AddsSpacing)
            return first || !afterTable && prior != null && TableLayout.ListPair(prior, paragraph) ? 0 : 14;
        return paragraph.Format.Before ?? 0;
    }

    /// <summary>The bordered HTML divisions around a paragraph, the outermost first, with their frames at their indents.</summary>
    List<(HtmlDiv Div, Frame Frame)> Divisions(string? id)
    {
        var result = new List<(HtmlDiv, Frame)>();
        var (left, right) = (0.0, 0.0);
        foreach (var div in context.Divs.Chain(id))
        {
            (left, right) = (left + div.Left, right + div.Right);
            if (div.Bordered)
                result.Add((div, Frame.Division(div, left, right)));
        }
        return result;
    }

    /// <summary>The space after a paragraph; contextual spacing drops it before a paragraph of the same style.</summary>
    double SpaceAfter(ParagraphBlock paragraph, ParagraphBlock? next) =>
        paragraph.Format.ContextualSpacing == true && next != null && SameStyle(paragraph, next) ? 0
        : paragraph.Format.AfterAuto == true && !context.Profile.AddsSpacing && next != null && TableLayout.ListPair(paragraph, next) ? 0
        : OwnAfter(paragraph);

    /// <summary>
    /// The space after a paragraph before the block that follows it: a table's first paragraph counts for contextual
    /// spacing (measured with docx/local/c5-cells), not as an item of the same list, the last item before a table
    /// keeping its auto space after (docx/local/acl-list, acl-other: 14 pt above the table whatever its cells hold).
    /// </summary>
    double SpaceAfter(ParagraphBlock paragraph, Block? next) => next is TableBlock t
        ? paragraph.Format.ContextualSpacing == true && !context.Profile.OpenDocument && TableLayout.FirstParagraph(t.Table) is { } cellFirst && SameStyle(paragraph, cellFirst)
            ? 0 : OwnAfter(paragraph)
        : SpaceAfter(paragraph, next as ParagraphBlock);

    /// <summary>A paragraph's space after, contextual spacing aside: HTML auto spacing (w:afterAutospacing) 14 pt.</summary>
    double OwnAfter(ParagraphBlock paragraph) =>
        paragraph.Format.AfterAuto == true && !context.Profile.AddsSpacing ? 14 : paragraph.Format.After ?? 0;

    bool SameStyle(ParagraphBlock a, ParagraphBlock b) =>
        context.Styles.ParagraphStyleOf(a.Format.Style) == context.Styles.ParagraphStyleOf(b.Format.Style);

    /// <summary>
    /// Vertical alignment of the page's text (w:vAlign): centered or at the bottom, the text counted from the top
    /// margin (with the space before its first paragraph) to the space after its last paragraph (measured with
    /// page-setup, page 4; docx/local/va-1 to va-5 in modes 12 to 15); justified (both), the room left spread evenly
    /// between the paragraphs (va-6: three paragraphs at the top, in the middle and at the bottom;
    /// docx/external/libreoffice/extras-ooxmlexport/tdf36117_verticalAdjustment). Centered or at the bottom, the page's
    /// floating objects count down to their bottoms and move with the text, none moving up (measured with docx/local/
    /// vao-11, vao-14, vao-15: a page frame centred on the page, a text box at the page's top wrapped square, rectangles
    /// in front of the text 400 and 600 pt down the page or wrapped square below their paragraph move with the three
    /// lines, the room below the lowest of them shared out; a page-sized rectangle behind the text leaves none; tdf36117).
    /// </summary>
    static void AlignVertically(PageBox page)
    {
        var align = page.Section.VerticalAlign;
        if (align is not ("center" or "bottom" or "both") || page.Lines.Count == 0)
            return;
        var top = page.BodyTop;
        var bottom = page.BodyBottom;
        // An empty paragraph that only ends the section counts nothing (measured with docx/local/vb-1 to vb-3: one
        // after a centered line moves it 5.8 pt down, at the bottom 11.6 pt; an empty paragraph of the text counts).
        if (!page.Lines.Any(l => !l.SectionMark))
            return;
        var text = page.Lines.Where(l => !l.SectionMark).ToList();
        var marked = text.Count < page.Lines.Count && page.Lines[^1].SectionMark;
        var used = text.Max(l => l.Top + l.Line.Height) + (marked ? 0 : page.TrailingSpace) - top;
        if (align != "both")
        {
            foreach (var drawing in page.Drawings)
                used = Math.Max(used, drawing.Y + drawing.Height - top);
            foreach (var area in page.FloatingTables.Where(e => !e.Story))
                used = Math.Max(used, area.Bottom - top);
        }
        var room = Math.Max(0, bottom - top - used);
        // Where each paragraph of the text begins (not those of tables or notes) and how far it moves down.
        var starts = align == "both" ? page.Lines.Where(l => l.Numbered != null && l.Line.First && !l.SectionMark).Select(l => l.Top).Distinct().Order().ToList() : [];
        if (align == "both" && starts.Count < 2)
            return;
        double Shift(double y)
        {
            if (align != "both")
                return align == "center" ? room / 2 : room;
            var k = starts.FindLastIndex(s => s <= y + 0.01);
            return Math.Max(0, k) * room / (starts.Count - 1);
        }
        for (var i = 0; i < page.Lines.Count; i++)
            page.Lines[i] = page.Lines[i] with { Top = page.Lines[i].Top + Shift(page.Lines[i].Top) };
        foreach (var fills in new[] { page.Shading, page.Borders })
        {
            for (var i = 0; i < fills.Count; i++)
                fills[i] = fills[i] with { Y = fills[i].Y + Shift(fills[i].Y) };
        }
        for (var i = 0; i < page.Strokes.Count; i++)
            page.Strokes[i] = page.Strokes[i].Offset(0, Shift(Math.Min(page.Strokes[i].Y1, page.Strokes[i].Y2)));
        if (align == "both" || room <= 0)
            return;
        var moved = Shift(0);
        for (var i = 0; i < page.Drawings.Count; i++)
        {
            var drawing = page.Drawings[i];
            page.Drawings[i] = drawing with { Y = drawing.Y + moved, Clip = drawing.Clip is { } clip ? clip with { Y = clip.Y + moved } : null };
        }
        for (var i = 0; i < page.FloatingTables.Count; i++)
        {
            var area = page.FloatingTables[i];
            if (!area.Story)
                page.FloatingTables[i] = area with { Top = area.Top + moved, Bottom = area.Bottom + moved, Polygon = area.Polygon?.Select(q => (q.X, q.Y + moved)).ToArray() };
        }
    }
}
