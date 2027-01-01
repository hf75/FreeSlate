using FreeSlate.Drawing;

namespace FreeSlate.Docx.Layout;

/// <summary>A filled rectangle on a page: a border line or shading, in points from the page's top left.</summary>
public sealed record FillRect(double X, double Y, double Width, double Height, RgbColor Color)
{
    /// <summary>What it is filled with instead of its color (see <see cref="Shading.Ground"/>).</summary>
    internal System.Xml.Linq.XElement? Ground { get; init; }

    /// <summary>How much of it at the top and at the bottom only joins it to the one above and below; less than nothing at the top where its ground reaches higher.</summary>
    internal (double Above, double Below) Joint { get; init; }

    /// <summary>How far a line reaches at most beyond the sides of the cell it stands in, in an OpenDocument text: lines of nested tables lie on the cell's edge
    /// with their middle, lines of paragraphs go on beside it (measured with LibreOffice); 0 for grounds.</summary>
    internal double Reach { get; init; }
}

/// <summary>A stroked line on a page (dotted and dashed borders, diagonal cell borders) with an SVG dash pattern.</summary>
public sealed record Stroke(double X1, double Y1, double X2, double Y2, double Width, RgbColor Color, string? Dash = null)
{
    public Stroke Offset(double dx, double dy) => this with { X1 = X1 + dx, Y1 = Y1 + dy, X2 = X2 + dx, Y2 = Y2 + dy };
}

/// <summary>A vertical border stripe through a row: its left edge, width, color and dash pattern.</summary>
public sealed record Stripe(double X, double Width, RgbColor Color, string? Dash = null);

/// <summary>
/// A floating drawing anchored in a cell (catalog: drawing.anchor) with the frames it is placed in: the top of its
/// paragraph and of its line, the cell's text area (positions relative to the column, the margin or the character), the
/// cell inside its lines (relative to the page and the page's margins across) and the cell's content (relative to the
/// page and the margins down); null frames are the page's, for drawings outside tables.
/// </summary>
/// <remarks>
/// Measured with docx/local/cell-anchor: Word places these frames in the cell whether layoutInCell is set or not.
/// </remarks>
public sealed record CellAnchor(AnchorInline Anchor, double ParagraphTop, double LineTop)
{
    public (double Left, double Width)? Text { get; init; }
    public (double Left, double Width)? Cell { get; init; }
    public (double Top, double Height)? Content { get; init; }

    /// <summary>The cell between the inner edges of its side lines, which drawings that text goes around stay within.</summary>
    public (double Left, double Right)? Inside { get; init; }

    /// <summary>Where the drawing is anchored in its line, for positions relative to the character.</summary>
    public double? CharacterX { get; init; }

    /// <summary>How far down a drawing laid out in the cell that text goes around reaches (TableLayout.Reach), else null.</summary>
    public double? Reach { get; init; }

    /// <summary>
    /// Whether the drawing is placed from the top of its row's part on the page, not from its paragraph (ParagraphTop
    /// 0, see Rows): that top stays where the cell's content moves in the row or goes on in another part.
    /// </summary>
    public bool FromRowTop { get; init; }

    /// <summary>The anchor with its cell's content <paramref name="dy"/> points further down in its row's part.</summary>
    public CellAnchor Moved(double dy) => FromRowTop ? Offset(0, dy) with { ParagraphTop = ParagraphTop } : Offset(0, dy);

    public CellAnchor Offset(double dx, double dy) => this with
    {
        ParagraphTop = ParagraphTop + dy,
        LineTop = LineTop + dy,
        Reach = Reach + dy,
        CharacterX = CharacterX + dx,
        Text = Text is { } t ? (t.Left + dx, t.Width) : null,
        Cell = Cell is { } c ? (c.Left + dx, c.Width) : null,
        Content = Content is { } v ? (v.Top + dy, v.Height) : null,
        Inside = Inside is { } i ? (i.Left + dx, i.Right + dx) : null,
    };
}

/// <summary>
/// A cut through a cell's content where its row breaks, down from the top of the content as first laid out: the top of
/// the first line that goes on, where the part after the cut begins, the room above the cut, and the nested table (its
/// block, from 1) the cut goes through, 0 where it goes between lines of the cell's own text.
/// </summary>
public readonly record struct CellCut(int Table, double Top, double At, double Room);

/// <summary>
/// The content of a cell that holds nested tables as laid out again for the cuts made through it (see RowBox.Split):
/// the parts between the cuts, each with where it begins down the content as first laid out, for the content top they
/// were built for; the cuts made before the part that holds it and where that part begins.
/// </summary>
public sealed record CellCuts(Func<IReadOnlyList<CellCut>, List<(CellPart Part, double Origin)>?> Parts, double ContentTop)
{
    public IReadOnlyList<CellCut> Made { get; init; } = [];
    public double Origin { get; init; }
}

/// <summary>The content of one cell in a row: lines, nested tables' fills and strokes, relative to the row's top.</summary>
public sealed class CellPart
{
    public List<PlacedLine> Lines { get; } = [];
    public List<FillRect> Fills { get; } = [];
    public List<Stroke> Strokes { get; } = [];
    public List<CellAnchor> Anchors { get; } = [];

    /// <summary>Where the cell's content starts below the row's top (its top line and margin, without alignment).</summary>
    public double ContentTop { get; init; }

    /// <summary>The cell's bottom margin.</summary>
    public double BottomMargin { get; init; }

    /// <summary>The diagonal lines of the cell: its left and right edge and the lines (tl2br, tr2bl).</summary>
    public (double Left, double Right, BorderLine? Down, BorderLine? Up) Diagonals { get; init; }

    /// <summary>The cell's vertical alignment (w:vAlign) and how far it lowered the content.</summary>
    public string? Align { get; init; }
    public double Lowered { get; init; }

    /// <summary>Lines of a cell merged down from a row above, which go on with this row (RowBox.Overflow).</summary>
    public bool Carried { get; init; }

    /// <summary>The rows the cell spans from this one down (w:vMerge), 1 where it ends here.</summary>
    public int Span { get; init; } = 1;

    /// <summary>Whether its cell goes on in the rows below, to which other lines of it went (RowBox.Overflow): what reaches past this row is seen there.</summary>
    public bool GoesOn { get; init; }

    /// <summary>
    /// For a cell merged down over rows whose layout their height gives (turned text, or text aligned to their middle or
    /// bottom): the rows it spans and the part laid out again for another height of them, as where a page or column
    /// break cuts the cell (see Paginator.PlaceTable); null for other cells.
    /// </summary>
    public (int Rows, Func<double, CellPart> Part)? Along { get; init; }

    /// <summary>For a cell that holds nested tables: its content laid out again for cuts through them (RowBox.Split).</summary>
    public CellCuts? Cuts { get; init; }

    /// <summary>The part as it stands, its content no longer lowered by an alignment.</summary>
    public CellPart Settled()
    {
        var settled = new CellPart { ContentTop = ContentTop, BottomMargin = BottomMargin, Diagonals = Diagonals, Carried = Carried, Span = Span, GoesOn = GoesOn };
        settled.Lines.AddRange(Lines);
        settled.Fills.AddRange(Fills);
        settled.Strokes.AddRange(Strokes);
        settled.Anchors.AddRange(Anchors);
        return settled;
    }

    /// <summary>
    /// The part with its content <paramref name="dy"/> points further down, below a thicker top line (and with other
    /// cuts to lay it out again for, where given).
    /// </summary>
    public CellPart Lower(double dy, CellCuts? cuts = null)
    {
        var moved = new CellPart
        {
            ContentTop = ContentTop + dy, BottomMargin = BottomMargin, Diagonals = Diagonals, Align = Align, Lowered = Lowered, Carried = Carried, Span = Span, GoesOn = GoesOn,
            Along = Along is { } along ? (along.Rows, height => along.Part(height).Lower(dy)) : null, Cuts = cuts ?? Cuts,
        };
        moved.Lines.AddRange(Lines.Select(l => l with { Top = l.Top + dy }));
        moved.Fills.AddRange(Fills.Select(f => f with { Y = f.Y + dy }));
        moved.Strokes.AddRange(Strokes.Select(s => s.Offset(0, dy)));
        moved.Anchors.AddRange(Anchors.Select(a => a.Moved(dy)));
        return moved;
    }

    /// <summary>
    /// The part without the boxes of the paragraphs beside a cut before the line <paramref name="rest"/> of an OpenDocument text, and what
    /// they are there: the box above the cut closed below its last line's letters, the one below it opened above its first line, where the
    /// lines from there on keep it (measured with LibreOffice: paragraphs alone and joined to one box, in the text and in cells).
    /// </summary>
    internal (CellPart Part, List<FillRect> Closed, List<FillRect> Opened) Unboxed(PlacedLine rest)
    {
        var at = Lines.FindIndex(l => ReferenceEquals(l, rest));
        var before = at > 0 ? Lines[at - 1] : null;
        var (closed, opened) = (new List<FillRect>(), new List<FillRect>());
        if (before?.Boxed == null && rest.Boxed == null)
            return (this, closed, opened);
        var fills = Fills.ToList();
        bool Take(PlacedLine line)
        {
            var (box, into) = line.Boxed!.Value;
            var found = false;
            foreach (var rect in box.Rects(line.Left, line.Top - into, line.Top - into + box.Height, box.Opens, box.Closes, box.Between))
            {
                var k = fills.FindIndex(f => f.Color == rect.Color && Math.Abs(f.X - rect.X) < 0.01 && Math.Abs(f.Y - rect.Y) < 0.01
                    && Math.Abs(f.Width - rect.Width) < 0.01 && Math.Abs(f.Height - rect.Height) < 0.01);
                if (k >= 0)
                    fills.RemoveAt(k);
                found |= k >= 0;
            }
            return found;
        }
        var lines = Lines.ToList();
        var within = before?.Boxed is { } a && rest.Boxed is { } b && ReferenceEquals(a.Box, b.Box);
        if (before?.Boxed is { } above && !(before.Line.Last && above.Box.Closes) && Take(before))
            closed = above.Box.Rects(before.Left, before.Top - above.Into, before.Top + before.Line.FitHeight + BorderLine.Room(above.Box.Frame.Bottom), above.Box.Opens, closes: true, above.Box.Between);
        if (rest.Boxed is { } below && (within ? closed.Count > 0 : Take(rest)))
        {
            var room = BorderLine.Room(below.Box.Frame.Top);
            var box = below.Box with { Height = below.Box.Height - below.Into + room, Opens = true, Between = null };
            opened = box.Rects(rest.Left, rest.Top - room, rest.Top - room + box.Height, opens: true, box.Closes, between: null);
            for (var k = at; k < lines.Count && lines[k].Boxed is { } boxed && ReferenceEquals(boxed.Box, below.Box); k++)
                lines[k] = lines[k] with { Boxed = (box, boxed.Into - below.Into + room) };
        }
        var part = new CellPart
        {
            ContentTop = ContentTop, BottomMargin = BottomMargin, Diagonals = Diagonals, Align = Align, Lowered = Lowered, Carried = Carried, Span = Span, GoesOn = GoesOn, Along = Along, Cuts = Cuts,
        };
        part.Lines.AddRange(lines);
        part.Fills.AddRange(fills);
        part.Strokes.AddRange(Strokes);
        part.Anchors.AddRange(Anchors);
        return (part, closed, opened);
    }

    /// <summary>
    /// The part cut before the line at <paramref name="restTop"/> (null: all of it stays), the lines from it on, and
    /// the fills, strokes and drawings below the cut, moved up by <paramref name="offset"/> into the part after the cut;
    /// <paramref name="carry"/> is the room above the nested cell's content that line stands in (see RowBox.Split).
    /// </summary>
    /// <param name="stay">Whether the drawings of the paragraph that goes on stay in the part before the cut (see RowBox.Pushed).</param>
    public (CellPart Head, CellPart Tail) Partition(double? restTop, double carry, double offset, bool cut, CellCuts? cuts = null, bool stay = false)
    {
        // Content cut in two goes on at the top of the continuation, whatever the cell's alignment (measured with
        // docx/local/vs-7 to vs-10: the second of two centered or bottom-aligned lines; docx/external/poi/bug65649);
        // content that stands whole in one part aligns there (vs-1 to vs-6).
        var headPart = new CellPart { ContentTop = ContentTop, BottomMargin = BottomMargin, Diagonals = Diagonals, Align = Align, Lowered = Lowered, Carried = Carried, Span = Span, GoesOn = GoesOn };
        var tailPart = new CellPart { ContentTop = ContentTop, BottomMargin = BottomMargin, Diagonals = Diagonals, Align = cut ? null : Align, Carried = Carried, Span = Span, GoesOn = GoesOn, Cuts = cuts };
        foreach (var line in Lines)
        {
            if (restTop == null || line.Top < restTop)
                headPart.Lines.Add(line);
            else
                tailPart.Lines.Add(line with { Top = line.Top - offset });
        }
        // The lines and fills of a nested row that goes on in the continuation go with it, from its top (measured
        // with docx/external/libreoffice/core-text/floattable-bad-fly-pos: nested rows of 306 and 363 pt each at the
        // top of the next part, their lines with them; core-layout/floattable-in-inlinetable).
        var cutTop = restTop - carry ?? 0;
        // A nested table's line or shading reaching past the cut goes on on the other side of it, cut there
        // (LibreOffice's core-text/floattable-anchor-height: the middle and the inner table's sides on every page they
        // go on to, not one line through them past the first page's end).
        foreach (var fill in Fills)
        {
            if (restTop != null && fill.Y < cutTop - 0.01 && fill.Y + fill.Height > cutTop + 0.01)
            {
                headPart.Fills.Add(fill with { Height = cutTop - fill.Y });
                tailPart.Fills.Add(fill with { Y = cutTop - offset, Height = fill.Y + fill.Height - cutTop });
            }
            else if (restTop == null || fill.Y < cutTop - 0.01)
                headPart.Fills.Add(fill);
            else
            {
                tailPart.Fills.Add(fill with { Y = fill.Y - offset });
                // The line at the top of the nested row the cut is at closes the rows above it too, as a table's
                // own line does where it breaks (LibreOffice's extras-layout/tdf170381-split-float-table-in-normal-table:
                // the inner line under the page's last inner row and over the next page's first).
                if (carry > 0 && fill.Y < cutTop + 0.01 && fill.Height <= carry + 0.01)
                    headPart.Fills.Add(fill);
            }
        }
        foreach (var stroke in Strokes)
        {
            var (from, to) = (Math.Min(stroke.Y1, stroke.Y2), Math.Max(stroke.Y1, stroke.Y2));
            if (restTop != null && Math.Abs(stroke.X1 - stroke.X2) < 0.01 && from < cutTop - 0.01 && to > cutTop + 0.01)
            {
                headPart.Strokes.Add(stroke with { Y1 = from, Y2 = cutTop });
                tailPart.Strokes.Add(stroke with { Y1 = cutTop - offset, Y2 = to - offset });
            }
            else if (restTop == null || from < cutTop - 0.01)
                headPart.Strokes.Add(stroke);
            else
                tailPart.Strokes.Add(stroke.Offset(0, -offset));
        }
        foreach (var anchor in Anchors)
        {
            if (restTop == null || anchor.LineTop < (stay ? restTop + 0.01 : restTop))
                headPart.Anchors.Add(anchor);
            else
                tailPart.Anchors.Add(anchor.Moved(-offset) with { Content = anchor.Content is { } v ? (ContentTop, v.Height) : null });
        }
        return (headPart, tailPart);
    }

    /// <summary>
    /// The part before and the part after a cut through a table nested in the cell, its content laid out again with
    /// the cuts made through it so far and this one (see Cuts), at the part's own content top; null where that fails.
    /// </summary>
    public (CellPart Head, CellPart Tail)? Relaid(CellCut cut)
    {
        if (Cuts is not { } cuts || cuts.Parts([.. cuts.Made, cut]) is not { Count: > 1 } parts)
            return null;
        var dy = ContentTop - cuts.ContentTop;
        return (parts[^2].Part.Lower(dy), parts[^1].Part.Lower(dy, cuts with { Made = [.. cuts.Made, cut], Origin = parts[^1].Origin }));
    }

    /// <summary>The part moved down by <paramref name="dy"/> points.</summary>
    public CellPart Shifted(double dy)
    {
        var moved = new CellPart { ContentTop = ContentTop, BottomMargin = BottomMargin, Diagonals = Diagonals, Align = Align, Lowered = Lowered + dy, Carried = Carried, Span = Span, GoesOn = GoesOn, Cuts = Cuts };
        moved.Lines.AddRange(Lines.Select(l => l with { Top = l.Top + dy }));
        moved.Fills.AddRange(Fills.Select(f => f with { Y = f.Y + dy }));
        moved.Strokes.AddRange(Strokes.Select(s => s.Offset(0, dy)));
        moved.Anchors.AddRange(Anchors.Select(a => a.Moved(dy)));
        return moved;
    }
}

/// <summary>
/// What the cells of a row of an OpenDocument text's table show where a page or column begins or ends at it (measured with LibreOffice: tables of 1
/// to 24 rows, with rows of one line to thirty lines and lines of half a point to six points in all places). Where the cells' lines are common, at
/// the top of a page a cell that says no line above itself has the one it says below itself there, too, or, under header rows that are repeated,
/// the one these say below themselves; a cell that says neither has a line of the table: at the end of its first part the one above the
/// table's first row, at the beginning of the part that holds its last row the one below this row, of the cell with the same number or the
/// last one, with its middle on the edge. Where each cell has its own lines, a cell that is alone in its row has the line above the
/// first cell of the table at the beginning of every part and the one below the last row's first cell at the end of every part, unless it says a line itself: one
/// at its other edge counts, too, but where the row is alone in the part. None of these lines takes room; a cut through a row leaves
/// some for the lines below the row and below the table.
/// </summary>
/// <param name="Heads">The lines between repeated header rows and the row.</param>
/// <param name="Above">The table's lines above the row where it begins a part.</param>
/// <param name="Below">Those below the row where it ends a part.</param>
/// <param name="CutRoom">What a cut through the row leaves for the lines below it; null for the room of the row's own.</param>
internal sealed record RowEdges((List<FillRect> Borders, List<Stroke> Strokes)? Heads, (List<FillRect> Borders, List<Stroke> Strokes) Above, (List<FillRect> Borders, List<Stroke> Strokes) Below, double? CutRoom)
{
    /// <summary>What the rest of the table's first row shows above itself where a page or column goes on in it.</summary>
    public (List<FillRect> Borders, List<Stroke> Strokes)? Rest { get; init; }

    /// <summary>Whether the cells have their own lines, so that every part of the table shows those lent to it.</summary>
    public bool Each { get; init; }

    /// <summary>Whether the row shows the table's lines above resp. below itself only where it is alone in its part.</summary>
    public (bool Above, bool Below) Lone { get; init; }
}

/// <summary>A part of a table on a page, in a column or before a cut, for the lines of the table's first and last row it shows (see RowEdges).</summary>
/// <param name="First">Whether it is the table's first one.</param>
/// <param name="Row">The row it begins with, unless that is a repeated header row.</param>
/// <param name="Top">Where that row begins.</param>
/// <param name="Rows">How many rows it holds.</param>
internal sealed record TablePart(bool First, RowBox? Row = null, double Top = 0, int Rows = 0)
{
    /// <summary>The part with one more row.</summary>
    public TablePart With(RowBox row, double top, bool repeated = false) => Rows == 0 && !repeated ? this with { Row = row, Top = top, Rows = 1 } : this with { Rows = Rows + 1 };

    /// <summary>The lines it shows of the table's first and last row where it ends with <paramref name="last"/>, and where they stand.</summary>
    /// <param name="ending">The table's last row.</param>
    /// <param name="bottom">Where the part's last row ends.</param>
    /// <param name="cut">Whether the table goes on after the part.</param>
    public IEnumerable<((List<FillRect> Borders, List<Stroke> Strokes) Lines, double Y)> Lent(RowBox last, RowBox ending, double bottom, bool cut)
    {
        if (!First && Row?.Edges is { } upper && (upper.Each ? !upper.Lone.Above || Rows == 1 : last.Place?.Row == ending.Place?.Row))
            yield return (upper.Above, Top);
        if (cut && last.Edges is { } lower && (lower.Each ? !lower.Lone.Below || Rows == 1 : First))
            yield return (lower.Below, bottom);
    }
}

/// <summary>
/// Where a laid-out row stands in its table, for an editor that changes the table by its rows, cells and lines: its row of the
/// table's model (hidden rows counted), where the grid's lines stand, from the left of the column the table is laid out in, points
/// (the middle of a line drawn on them), and what its height has beyond its at-least height (w:trHeight): its top line and its
/// cells' top and bottom margins; which lines show: upright on each line of the grid through the row, across over each grid column at
/// its top and at its bottom (none where cells meet without one, nor within a merged cell).
/// </summary>
public sealed record RowPlace(int Row, double[] Lines, double Extra, bool[] Uprights, bool[] Over, bool[] Under);

/// <summary>
/// A laid-out table row: its height and, relative to the row's top left (the table's origin), its cells' content,
/// the shading and vertical lines that run through it, the lines at its top and the lines below it where the table
/// ends or breaks after it.
/// </summary>
public sealed class RowBox
{
    public double Height { get; set; }
    public bool Header { get; init; }
    public bool CantSplit { get; init; }

    /// <summary>Where the row stands in its table (see RowPlace); null for rows of tables with cell spacing and those laid out for other uses.</summary>
    public RowPlace? Place { get; init; }

    /// <summary>Whether the row has an exact height (w:hRule="exact").</summary>
    public bool Exact { get; init; }

    /// <summary>How far below a line of the page's text grid the row was laid out to begin; null where its text stands on none (see <see cref="TextGrid"/>).</summary>
    public double? GridTop { get; init; }

    /// <summary>The row's at-least height without its top line (w:trHeight and the row's top and bottom margins), 0
    /// without one.</summary>
    public double Least { get; set; }

    /// <summary>
    /// Whether the row's at-least height goes over a cut (OpenDocument, measured with LibreOffice): such a row is cut where its lines do not fit, not
    /// where its height does not, and its rest is only as much higher than its lines as the part before the cut leaves of the height.
    /// </summary>
    public bool LeastGoesOn => Open != null;

    /// <summary>The rules of the OpenDocument text the row stands in, null in the documents of Word.</summary>
    public LayoutProfile? Open { get; init; }

    /// <summary>
    /// What a part of a cell needs from the top of a line to its end where this line is its last: the line with the space after its
    /// paragraph. In an OpenDocument text a line within a paragraph ends with its letters, and the last of one as the cell itself does,
    /// with or without what its line spacing adds and the space after it (measured with LibreOffice).
    /// </summary>
    double Room(PlacedLine l) => Open == null ? l.Line.Height + l.After
        : (l.Boxed?.Box.Closing ?? 0) + (!l.Line.Last || Open.CellsDropLineExtra ? l.Line.FitHeight + (l.Line.Last && !Open.CellsDropSpaceAfter ? l.After : 0) : l.Line.Height + l.After);

    /// <summary>
    /// Whether a paragraph whose drawing that text goes around would reach past a cut goes on with it, as from Word 2013
    /// on (see Split).
    /// </summary>
    public bool AnchorsReach { get; init; }

    /// <summary>The height of the lines at the row's top, above its content.</summary>
    public double TopWidth { get; init; }

    /// <summary>
    /// The lines at the row's top where it begins a part of its table on a page or in a column (the table's top line
    /// instead of the one it shares with the row above), and their height; null where they are the row's own.
    /// </summary>
    public List<FillRect>? PageTopBorders { get; set; }
    public List<Stroke>? PageTopStrokes { get; set; }
    public double PageTopWidth { get; set; }

    /// <summary>
    /// The row where it begins a part of its table on a page or in a column, no header rows above it: the table's top
    /// line above it, its content as much lower as that is thicker (measured with docx/local/cb-1 to cb-7: a 3 pt outer
    /// top line over the continued row of a table whose inside lines are 1 pt or none, after a cut in a row and
    /// between rows, of floating tables too, in modes 14 and 15; docx/external/libreoffice/core-unocore/
    /// floattable-split).
    /// </summary>
    public RowBox AtPageTop()
    {
        if (PageTopBorders == null || Math.Abs(TopWidth - PageTopWidth) < 0.001 && TopBorders.SequenceEqual(PageTopBorders))
            return this;
        var delta = PageTopWidth - TopWidth;
        var copy = new RowBox
        {
            Height = Height + delta, Header = Header, CantSplit = CantSplit, Exact = Exact, Least = Least, Open = Open, AnchorsReach = AnchorsReach, TopWidth = PageTopWidth, BottomBorderWidth = BottomBorderWidth,
            PageTopBorders = PageTopBorders, PageTopStrokes = PageTopStrokes, PageTopWidth = PageTopWidth, Place = Place, GridTop = GridTop,
            PageBottomBorders = PageBottomBorders, PageBottomStrokes = PageBottomStrokes, PageBottomWidth = PageBottomWidth, Edges = Edges,
        };
        copy.Shading.AddRange(Shading);
        copy.Verticals.AddRange(Verticals);
        copy.Frames.AddRange(Frames);
        copy.TopBorders.AddRange(PageTopBorders);
        copy.TopStrokes.AddRange(PageTopStrokes ?? []);
        copy.Foot.AddRange(Foot);
        copy.FootStrokes.AddRange(FootStrokes);
        copy.BottomBorders.AddRange(BottomBorders);
        copy.BottomStrokes.AddRange(BottomStrokes);
        foreach (var cell in Cells)
            copy.Cells.Add(Math.Abs(delta) < 0.001 ? cell : cell.Lower(delta));
        return copy;
    }

    /// <summary>
    /// The row with its cells' content <paramref name="dy"/> points further down, the row as much taller (where its part
    /// on a page goes below drawings of its own, see Paginator.PlaceRows); a negative one raises it back, the row no
    /// lower than its at-least height.
    /// </summary>
    public RowBox Lowered(double dy)
    {
        var copy = Copy(dy < 0 ? Math.Max(Height + dy, TopWidth + Least) : Height + dy);
        copy.Cells.AddRange(Cells.Select(c => c.Lower(dy)));
        return copy;
    }

    public List<CellPart> Cells { get; } = [];

    /// <summary>Cell shading: left edge, width and color, from the row's top through its height.</summary>
    public List<(double X, double Width, RgbColor Color)> Shading { get; } = [];
    public List<Stripe> Verticals { get; } = [];
    public List<FillRect> TopBorders { get; } = [];
    public List<Stroke> TopStrokes { get; } = [];

    /// <summary>The lines at the foot of cells that have lines of their own (see TableLayout.Laid), from the row's bottom up, within it.</summary>
    public List<FillRect> Foot { get; } = [];
    public List<Stroke> FootStrokes { get; } = [];

    /// <summary>The lines below the row where the table ends or breaks after it, drawn at the row's bottom.</summary>
    public List<FillRect> BottomBorders { get; } = [];
    public List<Stroke> BottomStrokes { get; } = [];
    public double BottomBorderWidth { get; set; }

    /// <summary>
    /// The lines below the row where a page, a column or the end of a linked text box cuts its table after it (or in it):
    /// the table's bottom line, a cell's own bottom line over it, as below the table's last row, and their height; null
    /// where they are the row's own lines below it (the last row). Measured in Word's PDFs: docx/local/cb-5, a 3 pt outer
    /// bottom line below the last row on page 1 of a table whose inside lines are 1 pt; tables in linked text boxes and
    /// in the body of 3 pt outer and 0.5 pt inside lines closed by the 3 pt line where the box or the page ends.
    /// </summary>
    public List<FillRect>? PageBottomBorders { get; set; }
    public List<Stroke>? PageBottomStrokes { get; set; }
    public double PageBottomWidth { get; set; }

    /// <summary>The lines that close the row's table where it is cut after the row (see PageBottomBorders), and their height.</summary>
    public (List<FillRect> Borders, List<Stroke> Strokes, double Width) CutBottom =>
        PageBottomBorders != null ? (PageBottomBorders, PageBottomStrokes ?? [], PageBottomWidth) : (BottomBorders, BottomStrokes, BottomBorderWidth);

    /// <summary>What else a row of an OpenDocument text shows where a page or column begins or ends at it; null for the rows of Word's documents.</summary>
    internal RowEdges? Edges { get; set; }

    /// <summary>The room a cut through the row leaves for the lines below its part before the cut.</summary>
    public double CutRoom => Edges?.CutRoom ?? BottomBorderWidth;

    /// <summary>The row where it goes on below the header rows its table repeats on a page or in a column.</summary>
    public RowBox UnderHeads()
    {
        if (Edges is not { Heads: var (borders, strokes) })
            return this;
        var copy = Copy(Height);
        copy.TopBorders.Clear();
        copy.TopStrokes.Clear();
        copy.TopBorders.AddRange(borders);
        copy.TopStrokes.AddRange(strokes);
        copy.Cells.AddRange(Cells);
        return copy;
    }

    /// <summary>Lines and fills of rows laid out with cell spacing: each cell's own frame, through the row.</summary>
    public List<FillRect> Frames { get; } = [];

    /// <summary>All lines of the row's cells.</summary>
    public IEnumerable<PlacedLine> Lines => Cells.SelectMany(c => c.Lines);

    /// <summary>
    /// How high the row is as far as the paragraph after the first one, in each cell, that ends below <paramref name="room"/> points; a table
    /// within the cell counts as one of them.
    /// </summary>
    internal double Known(double room)
    {
        double Reach(CellPart cell)
        {
            double Foot(PlacedLine line) => line.Top - cell.Lowered + Room(line) + cell.BottomMargin + line.CarryBelow;
            var k = cell.Lines.FindIndex(l => Foot(l) > room + 0.01);
            for (var paragraphs = 0; k >= 0 && k < cell.Lines.Count - 1 && paragraphs < 2; k++)
            {
                if ((cell.Lines[k].Nest == 0 ? cell.Lines[k].Line.Last : cell.Lines[k + 1].Nest != cell.Lines[k].Nest) && ++paragraphs == 2)
                    break;
            }
            if (cell.Lines.Count == 0)
                return 0;
            var last = k < 0 ? cell.Lines[^1] : cell.Lines[k];
            return last.Nest == 0 ? Foot(last) : cell.Lines.Where(l => l.Nest == last.Nest).Max(Foot);
        }
        return Cells.Count == 0 ? 0 : Cells.Max(Reach);
    }

    /// <summary>What becomes of a paragraph's first line past a cut that the paragraph's own drawings pushed there (see Pushed).</summary>
    enum Pushing { None, Stay, Hang, Along }

    /// <summary>
    /// What becomes of the first line of a cell's paragraph in an OpenDocument text that stands past the cut only because the paragraph's own
    /// drawings take the room above it: they stay in the part before the cut while the line goes on, or, where it shows nothing, hangs below it,
    /// as in the body (see Paginator.Place); one anchored to a letter goes along, and one that does not fit, unless it begins the cell and
    /// another cell of the row goes on or, where it does not flow with the text, there are words behind it (measured with LibreOffice: 88 rows
    /// with frames, alone and beside short and long cells).
    /// </summary>
    Pushing Pushed(CellPart cell, PlacedLine rest, Func<PlacedLine, bool> past, double bottom, bool level)
    {
        if (Open == null || rest is not { Nest: 0, Line: { First: true, Skip: > 0.01 } line })
            return Pushing.None;
        var own = cell.Anchors.Where(a => Math.Abs(a.LineTop - rest.Top) < 0.01 && new DrawingBox(a.Anchor.Anchor).Wraps).ToList();
        if (own.Count == 0)
            return Pushing.None;
        var fits = (own[0].Reach ?? rest.Top) <= bottom + 0.01 || !level && ReferenceEquals(rest, cell.Lines[0]) && (own[0].Reach == null ? line.Pieces.Count > 0
            : Cells.Any(c => !ReferenceEquals(c, cell) && c.Lines.Count > 0 && !past(c.Lines[0]) && c.Lines.Exists(l => past(l))));
        if (past(rest with { Top = rest.Top - line.Skip }) || !fits)
            return Pushing.Along;
        return line.Last && line.Pieces.Count == 0 ? Pushing.Hang : own.Exists(a => Paginator.AtLetter(a.Anchor)) ? Pushing.Along : Pushing.Stay;
    }

    /// <summary>
    /// The row cut at <paramref name="available"/> points (catalog: table.rows): each cell keeps the lines that end
    /// above the cut, a paragraph's last line with the paragraph's space after, the rest continue at the top of the
    /// continuation, below its top line and margin, which is at least the row's at-least height again. Null where no
    /// cell has a line above the cut or none below it, and, unless <paramref name="force"/>d (a row taller than its
    /// page), for rows Word does not split (measured with docx/local/tblsplit-*, rowsplit-*, rowsplit2-*): those that
    /// may not split, header rows, rows of exact height, rows whose at-least height does not fit above the cut and
    /// rows with a cell whose first line does not (a picture line with space after it that fits alone moves on too).
    /// </summary>
    /// <param name="dropRest">Whether a row whose lines all stand above the cut may end there, the rest of its height gone.</param>
    /// <param name="page">How high a row can be on a page: rows of nested tables that may not split are cut in an OpenDocument text where they are higher (measured with LibreOffice).</param>
    /// <param name="level">Whether the columns the row stands in end level: what does not fit into them goes along with its lines.</param>
    public (RowBox Head, RowBox Tail)? Split(double available, bool force = false, bool dropRest = false, double page = double.MaxValue, bool level = false)
    {
        if (!force && (CantSplit || Header || Exact || !LeastGoesOn && TopWidth + Least > available + 0.01)
            || Frames.Count > 0 || Cells.Any(c => c.Lines.Any(l => l.Angle != 0)))
            return null;
        var head = Copy(available);
        var tail = Copy(0);
        if (Edges?.Rest is var (restBorders, restStrokes))
            (tail.PageTopBorders, tail.PageTopStrokes, tail.PageTopWidth) = (restBorders, restStrokes, TopWidth);
        var any = false;
        var continues = false;
        var tailHeight = TopWidth;
        foreach (var cell in Cells)
        {
            // Where the lines would stand without the cell's vertical alignment, which each part applies again.
            // A row of a nested table goes on whole where its at-least height does not fit (measured with docx/external/
            // libreoffice/writerfilter-dmapper/floattable-nested: an inner row of 85 pt with a line of text moves to the
            // next page, as rows of the table itself do).
            // A line of a nested table needs room for the bottom margins of the nested cells it stands in and the lines
            // below their rows, in every mode (measured with docx/local/nft-*-c*, -m*: a line of a nested cell whose
            // 3 pt bottom line or 10 pt bottom margin would reach past the page's bottom goes on to the next page in
            // modes 11 and 15, without them it stays; LibreOffice's writerfilter-dmapper/floattable-hidemark: a line
            // of a floating table's cell with a 6.75 pt bottom margin, its bottom 1.6 pt above the page's, goes on in
            // mode 12; core-text/floattable-anchor-height: the last line of page 3 in three tables goes on).
            // A line above the cut needs room for the row's bottom margin too, the largest of its cells', in every mode
            // (measured with docx/local/bmc-*-b*, -t*, -o*: a line of the cell with a 10 pt bottom margin, of the cell
            // beside it or of a table nested in it goes on where the margin would reach past the page's bottom, in modes
            // 11 and 15; rowmar-11, -12, -14; sr-4, sr-5: rows with 5.65 pt margins, mode 15).
            var margin = cell.BottomMargin;
            bool Past(PlacedLine l, double height) => l.Top - cell.Lowered + height + margin + l.CarryBelow > available + 0.01;
            bool Taller(PlacedLine l) => page < double.MaxValue && cell.Lines.Exists(o => o.Nest == l.Nest && o.UnitHeight > page + 0.01 && Math.Abs(o.Top + o.UnitHeight - l.Top - l.UnitHeight) < 0.01);
            var rest = cell.Lines.Where(l => Past(l, Room(l)) || Past(l, l.UnitHeight) && !Taller(l)).MinBy(l => l.Top);
            // Widow control keeps two lines of a paragraph on each side of the cut, else the paragraph goes on whole,
            // from Word 2013 on (measured with docx/local/rs3-*: three lines with two above the cut, or one, go on, four
            // split two and two; before, rows split at any line). In an OpenDocument text nothing keeps lines or paragraphs
            // together where a row may split; in rows that may not, but are higher than a page, no last line of a
            // paragraph stands alone behind the cut (measured with LibreOffice).
            if (rest != null && Open != null)
            {
                var k = cell.Lines.FindIndex(l => ReferenceEquals(l, rest));
                if (CantSplit && rest.Widow && !rest.Line.First && rest.Line.Last && !cell.Lines[k - 1].Line.First)
                    rest = cell.Lines[k - 1];
            }
            else if (rest != null && rest.Widow && !rest.Line.First)
            {
                var k = cell.Lines.FindIndex(l => ReferenceEquals(l, rest));
                var first = k;
                while (first > 0 && !cell.Lines[first].Line.First)
                    first--;
                var last = k;
                while (last + 1 < cell.Lines.Count && !cell.Lines[last].Line.Last)
                    last++;
                var (above, below) = (k - first, last - k + 1);
                if (below < 2 && above >= 3)
                    k--;
                else if (above < 2 || below < 2)
                    k = first;
                rest = cell.Lines[k];
            }
            // A paragraph kept with the next one goes on with the next one's first line from Word 2013 on, where the cell
            // has lines before it (measured with docx/local/spg2-15, spg3-15: kept with a paragraph that does not fit, the
            // last line on the page goes on, framed or not; spg2-12, spg3-12 and -14 stay).
            if (rest != null && rest.Line.First && Open == null)
            {
                var k = cell.Lines.FindIndex(l => ReferenceEquals(l, rest));
                var kept = k;
                while (kept > 0 && cell.Lines[kept].Line.First && cell.Lines[kept - 1].Keep)
                {
                    kept--;
                    while (kept > 0 && !cell.Lines[kept].Line.First)
                        kept--;
                }
                if (kept > 0)
                    rest = cell.Lines[kept];
            }
            // From Word 2013 on a paragraph whose drawing that text goes around, laid out in the cell, would reach past the
            // cut goes on with it (measured with docx/local/tpq-tbl-15-*: a 92 pt picture 1 to 50 pt past the page's
            // bottom takes its paragraph to the next page, as in the body, tpq-body-15-*; before, tpq-tbl-14-*, the
            // picture stays; LibreOffice's extras-layout/tdf172156).
            if (AnchorsReach)
            {
                foreach (var anchor in cell.Anchors)
                {
                    if (anchor.Reach is not { } reach || reach - cell.Lowered + margin <= available + 0.01)
                        continue;
                    var k = cell.Lines.FindIndex(l => l.Line.First && l.Top >= anchor.ParagraphTop - 0.01);
                    if (k >= 0 && (rest == null || cell.Lines[k].Top < rest.Top))
                        rest = cell.Lines[k];
                }
            }
            var pushed = rest == null ? Pushing.None : Pushed(cell, rest, l => Past(l, Room(l)), available + cell.Lowered - margin, level);
            if (pushed == Pushing.Hang)
                rest = cell.Lines.SkipWhile(l => !ReferenceEquals(l, rest)).ElementAtOrDefault(1);
            if (!force && pushed is Pushing.None or Pushing.Along && rest != null && ReferenceEquals(rest, cell.Lines[0]))
                return null;
            var cut = rest != null && (pushed == Pushing.Stay || !ReferenceEquals(rest, cell.Lines[0]));
            // A nested row cut in two goes on below its line and its cell's margin again (measured with docx/local/sr-3,
            // sr-5: 6.15 pt lower than the line of a row of the table itself, in modes 11 and 15; docx/external/
            // libreoffice/core-text/floattable-anchor-height).
            // A paragraph that begins the continuation keeps what its space before has more than the space after the
            // paragraph above it, which ends the part before the cut (measured with docx/local/spg-14, spg-15, spgf-14,
            // spgf-15: 12 pt before after 0, 6 and 18 pt after keep 12, 6 and 0 pt, in inline and floating tables;
            // docx/external/libreoffice/core-layout/floattable-deleted-anchor).
            // A paragraph's box is one of its own in each part of an OpenDocument text's cell, its top line and its distance above the
            // first line of the rest (measured with LibreOffice).
            var offset = rest != null ? rest.Top - cell.ContentTop - rest.Carry - rest.Lead - (rest.Boxed?.Box.Opening ?? 0) - (pushed == Pushing.Along ? rest.Line.Skip : 0) : 0;
            CellPart headPart, tailPart;
            // A cut through a table nested in the cell breaks it as a table: the cell's content is laid out again for the
            // cut (see TableLayout.Content), the nested row it goes through cut as a row of the table itself; one through a
            // floating table also where the cell's own text after it is what goes on first. A cut between lines of the
            // cell's own text keeps the lines as they stand, the cell's later cuts laying the content out again with it.
            var spec = rest == null || cell.Cuts is not { } cuts ? (CellCut?)null
                : new CellCut(!cut ? 0 : rest.Nest > 0 ? rest.Nest
                        : cell.Lines.Where(l => l.Nest > 0 && l.Top >= rest.Top && cell.Lines.Any(o => o.Nest == l.Nest && o.Top < rest.Top)).Select(l => l.Nest).FirstOrDefault(),
                    cuts.Origin + rest.Top - cell.ContentTop - cell.Lowered, cuts.Origin + offset - cell.Lowered, cuts.Origin + available - cell.ContentTop - margin);
            if (spec is { Table: > 0 } through && cell.Relaid(through) is { } relaid)
                (headPart, tailPart) = relaid;
            else
            {
                var (parted, closed, opened) = cut && Open != null ? cell.Unboxed(rest!) : (cell, [], []);
                (headPart, tailPart) = parted.Partition(rest?.Top, rest?.Carry ?? 0, offset, cut,
                    cell.Cuts is { } kept && spec is { } plain ? cut ? kept with { Made = [.. kept.Made, plain with { Table = 0 }], Origin = plain.At } : kept with { Origin = plain.At } : null,
                    stay: pushed == Pushing.Stay);
                headPart.Fills.AddRange(closed);
                tailPart.Fills.AddRange(opened.Select(f => f with { Y = f.Y - offset }));
            }
            any |= headPart.Lines.Count > 0 || pushed == Pushing.Stay;
            continues |= tailPart.Lines.Count > 0;
            // The continuation holds its nested rows whole, as high as their fills reach, so that it splits again where
            // its page cannot hold them (floattable-bad-fly-pos: four pages).
            // It grows down to the drawings that went on with it that text goes around, as the row does (tpq-tbl-15-*:
            // the picture's bottom 1.9 pt above the line after the table), and to the bottom margins of the nested cells
            // whose lines went on (LibreOffice's writerfilter-dmapper/floattable-hidemark: the paragraph after the
            // table 6.75 pt lower).
            if (tailPart.Lines.Count > 0)
                tailHeight = Math.Max(tailHeight, Math.Max(tailPart.Lines.Max(l => l.Top + Room(l) + l.CarryBelow),
                    Math.Max(tailPart.Fills.Count > 0 ? tailPart.Fills.Max(f => f.Y + f.Height) : 0,
                        tailPart.Anchors.Max(a => a.Reach) ?? 0)) + cell.BottomMargin);
            head.Cells.Add(headPart);
            tail.Cells.Add(tailPart);
        }
        if (!any || !continues && !dropRest)
            return null;
        tail.Height = continues ? Math.Max(tailHeight, TopWidth + Least) : 0;
        // The part before the cut ends below its cells' content, a paragraph's last line with its space after, and
        // their bottom margin where the page has room for it, not at the page's end (spg-*, spgf-*: the line below a
        // cell's last line on the page with 0, 6 and 18 pt after is that far below it, 25 pt above the page's end;
        // docx/external/libreoffice/extras-ooxmlexport/tdf170381), below a nested table's line the bottom margins of
        // its cells (docx/local/nft-*-m*: a nested cell's 10 pt margin below its last line on the page, the row's
        // line below it).
        if (continues && head.Cells.All(c => c.Anchors.Count == 0))
        {
            var bottom = head.Cells.Max(c => Math.Max(c.Lines.Count == 0 ? 0 : c.Lines.Max(l => l.Top + Room(l) + l.CarryBelow) - c.Lowered,
                c.Fills.Count == 0 ? 0 : c.Fills.Max(f => f.Y + f.Height)) + c.BottomMargin);
            head.Height = Math.Min(available, Math.Max(bottom, TopWidth + Least));
        }
        if (continues && LeastGoesOn)
        {
            tail.Least = Math.Max(0, Least - head.Height);
            tail.Height = Math.Max(tailHeight, TopWidth + tail.Least);
        }
        Realign(head.Cells, null);
        Realign(tail.Cells, tail.Height);
        return (head, tail);
    }

    /// <summary>
    /// Cells aligned to the middle or the bottom align again in a part of a split row: within the part's height, or
    /// for the part before the cut down to the bottom of its tallest content (measured with docx/local/rowsplit-28c).
    /// </summary>
    void Realign(List<CellPart> parts, double? height)
    {
        double? Bottom(CellPart part) => part.Lines.Count == 0 ? null : part.Lines.Max(l => l.Top + Room(l)) - part.Lowered + part.BottomMargin;
        var bottoms = parts.Select(Bottom).ToList();
        if (height == null && bottoms.All(b => b == null))
            return;
        var room = height ?? bottoms.Max(b => b ?? 0);
        for (var i = 0; i < parts.Count; i++)
        {
            if (parts[i].Align is not ("center" or "bottom") || bottoms[i] is not { } bottom)
                continue;
            var free = Math.Max(0, room - bottom);
            var lowered = parts[i].Align == "center" ? free / 2 : free;
            if (Math.Abs(lowered - parts[i].Lowered) > 0.001)
                parts[i] = parts[i].Shifted(lowered - parts[i].Lowered);
        }
    }

    /// <summary>
    /// The row without the lines of cells merged down into the rows below that end below it, as laid out from the
    /// cell's top whatever its alignment, and those lines (with their fills and strokes, and the rest of a paragraph
    /// that widow control would not let split there) as parts of their own, from the next row's top: they go on with
    /// it, to the next page where the table breaks before it, there at the top of its content (measured with
    /// docx/local/vmbw0-*, vmbw1-*; docx/external/poi/bug65649: the second line of a merged price goes on beside the
    /// unit row below it, a merged heading centered on two rows stays with the first; docx/external/libreoffice/
    /// extras-layout/tdf152298: the second line of a number aligned to the bottom of four rows goes on at the top of
    /// the next page, its empty first line stays).
    /// </summary>
    public (RowBox Own, List<CellPart> Below) Overflow()
    {
        var below = new List<CellPart>();
        bool Down(CellPart cell, double top, double height) => cell.Span > 1 && top - cell.Lowered + height > Height + 0.01;
        if (!Cells.Any(c => c.Lines.Any(l => Down(c, l.Top, l.Line.Height))))
            return (this, below);
        var own = Copy(Height);
        foreach (var cell in Cells)
        {
            var lines = cell.Lines;
            var cut = lines.FindIndex(l => Down(cell, l.Top, l.Line.Height));
            if (cut < 0)
            {
                own.Cells.Add(cell);
                continue;
            }
            // Widow control: a paragraph keeps two lines on each side, else goes on whole.
            if (lines[cut].Widow && !lines[cut].Line.First)
            {
                var first = cut;
                while (first > 0 && !lines[first].Line.First)
                    first--;
                var last = cut;
                while (last + 1 < lines.Count && !lines[last].Line.Last)
                    last++;
                var (above, after) = (cut - first, last - cut + 1);
                if (after < 2 && above >= 3)
                    cut--;
                else if (above < 2 || after < 2)
                    cut = first;
            }
            var limit = lines[cut].Top;
            var stay = new CellPart { ContentTop = cell.ContentTop, BottomMargin = cell.BottomMargin, Diagonals = cell.Diagonals, Align = cell.Align, Lowered = cell.Lowered, Carried = cell.Carried, GoesOn = true };
            var go = new CellPart { ContentTop = cell.ContentTop, BottomMargin = cell.BottomMargin, Lowered = cell.Lowered, Carried = true, Span = cell.Span - 1 };
            for (var k = 0; k < lines.Count; k++)
                (k >= cut ? go : stay).Lines.Add(lines[k] with { Top = lines[k].Top - (k >= cut ? Height : 0) });
            foreach (var fill in cell.Fills)
            {
                if (fill.Y >= limit - 0.01)
                    go.Fills.Add(fill with { Y = fill.Y - Height });
                else
                    stay.Fills.Add(fill);
            }
            foreach (var stroke in cell.Strokes)
            {
                if (stroke.Y1 >= limit - 0.01)
                    go.Strokes.Add(stroke.Offset(0, -Height));
                else
                    stay.Strokes.Add(stroke);
            }
            stay.Anchors.AddRange(cell.Anchors);
            own.Cells.Add(stay);
            below.Add(go);
        }
        return (own, below);
    }

    /// <summary>The row with one of its cell parts in place of another.</summary>
    public RowBox With(CellPart old, CellPart part)
    {
        var copy = Copy(Height);
        copy.Cells.AddRange(Cells.Select(c => ReferenceEquals(c, old) ? part : c));
        return copy;
    }

    /// <summary>The row with more cell parts.</summary>
    public RowBox With(IEnumerable<CellPart> parts)
    {
        var copy = Copy(Height);
        copy.Cells.AddRange(Cells);
        copy.Cells.AddRange(parts);
        return copy;
    }

    /// <summary>
    /// The row where it begins a page or column after the rows above it went on the page before: lines merged down
    /// from them (Overflow) stand at the top of its content, as far apart as before.
    /// </summary>
    public RowBox Continued()
    {
        double? Raise(CellPart cell) => cell.Carried && cell.Lines.Count > 0 && cell.Lines.Min(l => l.Top) is var top && Math.Abs(top - cell.ContentTop) > 0.01
            ? cell.ContentTop - top : null;
        if (!Cells.Any(c => Raise(c) != null))
            return this;
        var copy = Copy(Height);
        foreach (var cell in Cells)
            copy.Cells.Add(Raise(cell) is { } dy ? cell.Shifted(dy).Settled() : cell);
        // The last row of the merge grows to hold what goes on in it (docx/local/vmbw1-*: three lines of a merged cell
        // the row below it on the page before was to share take a row of two lines' height and a third).
        // A row of exact height keeps it (docx/external/libreoffice/extras-layout/tdf128959: a merged cell going on in a
        // 17 pt row on the next page, its line cut off).
        foreach (var cell in copy.Cells)
        {
            if (!Exact && cell.Carried && cell.Span <= 1 && cell.Lines.Count > 0)
                copy.Height = Math.Max(copy.Height, cell.Lines.Max(l => l.Top + l.Line.Height + l.After) + cell.BottomMargin);
        }
        return copy;
    }

    /// <summary>
    /// The row a table's part in a linked text box begins with where the table goes on from the box before (see
    /// TableResume): the row cut as the boxes before cut it, each rest at the top of its box as a row that begins a part
    /// is (AtPageTop). Head rows do not repeat there (measured in Word's PDF of a table of a head row and 14 rows in two
    /// linked boxes: the second box begins with the sixth row, where the first box began with the head row).
    /// </summary>
    public RowBox Resumed(TableResume resume)
    {
        if (resume.Cuts.Count == 0)
            return AtPageTop();
        var row = resume.Started ? AtPageTop() : this;
        foreach (var (available, force) in resume.Cuts)
            row = (row.Split(available, force)?.Tail ?? row).AtPageTop();
        return row;
    }

    RowBox Copy(double height)
    {
        var copy = new RowBox
        {
            Height = height, Header = Header, CantSplit = CantSplit, Exact = Exact, Least = Least, Open = Open, AnchorsReach = AnchorsReach, TopWidth = TopWidth, BottomBorderWidth = BottomBorderWidth,
            PageTopBorders = PageTopBorders, PageTopStrokes = PageTopStrokes, PageTopWidth = PageTopWidth, Place = Place, GridTop = GridTop,
            PageBottomBorders = PageBottomBorders, PageBottomStrokes = PageBottomStrokes, PageBottomWidth = PageBottomWidth, Edges = Edges,
        };
        copy.Shading.AddRange(Shading);
        copy.Verticals.AddRange(Verticals);
        // The cells' own frames of a table with cell spacing (docx/external/libreoffice/extras-ooxmlexport/tdf123104:
        // shaded cells merged down, whose rows go on without them).
        copy.Frames.AddRange(Frames);
        copy.TopBorders.AddRange(TopBorders);
        copy.TopStrokes.AddRange(TopStrokes);
        copy.Foot.AddRange(Foot);
        copy.FootStrokes.AddRange(FootStrokes);
        copy.BottomBorders.AddRange(BottomBorders);
        copy.BottomStrokes.AddRange(BottomStrokes);
        return copy;
    }
}

/// <summary>A laid-out table: its left edge from the column's, its width and its rows.</summary>
public sealed class TableBox
{
    public double Left { get; init; }
    public double Width { get; init; }
    public List<RowBox> Rows { get; } = [];

    /// <summary>
    /// The frame of a table with cell spacing (its own four borders), which the paginator draws around the table's
    /// rows on every page; its top is in the first row's height, its bottom below the last row.
    /// </summary>
    public (BorderLine? Top, BorderLine? Left, BorderLine? Bottom, BorderLine? Right) Frame { get; init; }

    /// <summary>
    /// How far the table's left edge stands left of its indent: in older compatibility modes the first cell's text
    /// stands at the indent (TableLayout), and at a floating table's position (Paginator.PlaceFloatingTable).
    /// </summary>
    public double Inset { get; init; }

    /// <summary>
    /// How far the first cell's text and the last cell's stand inside the table's left and right edges: its outer
    /// lines' halves and the cells' margins (older modes place floating tables by them, Paginator.PlaceFloatingTable).
    /// </summary>
    public (double Left, double Right) TextInsets { get; init; }

    /// <summary>
    /// How much further than its edges a floating table keeps the text beside it: a row that says nothing of its outer line counts 0.75 pt there, one
    /// with a thicker line than the first row's half of that line (measured with tables of one row and two, without lines, with lines set to none and
    /// of 0.5 to 3 pt: at the right in modes 12 and 15, at the left in mode 12 only; lines set to none count nothing).
    /// </summary>
    public (double Left, double Right) Beyond { get; init; }

    /// <summary>The edges of the room a floating table keeps the text out of; a distance less than 0.6 pt is 0.6 pt (measured with distances of 0 to 20 twips).</summary>
    /// <param name="left">Where the table's left edge stands.</param>
    /// <param name="inCell">Whether the table stands in a cell, where only what is said of the left line and a small distance at the right count nothing.</param>
    public (double Left, double Right) Kept(LayoutProfile profile, double left, double distanceLeft, double distanceRight, bool inCell = false)
    {
        if (profile.OpenDocument)
            return (left - distanceLeft, left + Width + distanceRight);
        return (left - (profile.FloatingTablesByText && !inCell ? Beyond.Left : 0) - Math.Max(0.6, distanceLeft),
            left + Width + Beyond.Right + (inCell ? distanceRight : Math.Max(0.6, distanceRight)));
    }

    /// <summary>
    /// The room above the first row of a part of a table with cell spacing that goes on on another page: its frame's
    /// top line and the cell spacing (measured with docx/local/sb-*: 1.5 pt lines and 3 pt spacing 4.5 pt, no lines
    /// 2.9 pt, 0.75 pt lines and spacing 1.5 pt; docx/external/poi/bib-chernigovka.netdo.ru_download_docs_17459).
    /// </summary>
    public double ContinuationTop { get; init; }

    /// <summary>
    /// The lines below the last row's cells as a table right after this one meets them (TableLayout.Layout's joined):
    /// each cell's own bottom line or the table's inside line, from and to where in the column (none for tables with
    /// cell spacing).
    /// </summary>
    public List<(double From, double To, BorderLine? Line)> BottomEdges { get; } = [];

    /// <summary>The part of the column the table was laid out for where frames beside it leave no more, from the column's left; null for all of it.</summary>
    public (double Left, double Right)? Room { get; init; }
}

/// <summary>
/// Lays out tables the way Word 2013 and later do (catalog: engine.tableLayout, table.width, table.borders,
/// table.rows, table.cells), measured with docx/local/tbl-geom and tbl-features: the grid starts at the indent from
/// the column's left edge (older compatibility modes put the first cell's text there) and moves right by half the
/// left border, every vertical line centered on its grid line; text starts the larger of the margin and half the
/// line after it, below the whole top line and the top margin; a row is its top line and its content, at least or
/// exactly its height (at least without the line, exactly with it); a table's bottom line lies below its last row.
/// Double lines take three times their width (line, gap, line), triple five times. With cell spacing every cell has
/// its own frame, the cells twice the spacing apart and from the table's frame.
/// </summary>
public sealed class TableLayout(DocumentContext context, ParagraphLayout paragraphs)
{
    /// <summary>
    /// The left and right cell margin of tables without any table style (see <see cref="TableFormat.Styled"/>): 0.5 pt,
    /// measured with docx/local/tblnostyle-12, -14 and -15 for lines of 0 to 6 pt.
    /// </summary>
    const double DefaultMargin = 0.5;

    /// <summary>The paragraph layout the cells' text is laid out with.</summary>
    public ParagraphLayout Paragraphs => paragraphs;

    /// <summary>
    /// What the table or blocks being laid out stand in, which the layout passes down instead of keeping it, so that
    /// what it lays out again later (see CellPart.Cuts, CellPart.Along) is laid out as it was first.
    /// </summary>
    /// <param name="Settings">The settings their paragraphs are laid out under (see Layout, Blocks).</param>
    /// <param name="Nested">Whether the table is nested in a cell.</param>
    /// <param name="OfCell">Whether the blocks are a table cell's (not a text box's in it).</param>
    /// <param name="CellInside">The inside of the cell being laid out, between the inner edges of its side lines,
    /// relative to its text's left: drawings that text goes around stay within it across (see <see cref="CellExclusion"/>).</param>
    /// <param name="Boxed">Whether the blocks are a text box's.</param>
    /// <param name="Room">What of the column the table itself may take, from the column's left; null for all of it.</param>
    /// <param name="GridTop">How far below a line of the page's text grid the content of the cell begins; null where it stands on none.</param>
    /// <param name="OnGrid">Where a row of the table begins on that grid (see Layout).</param>
    /// <param name="Kept">What the tables in its cells came to, for where they are laid out again; null where nothing is.</param>
    readonly record struct Scope(TextSettings Settings, bool Nested = false, bool OfCell = false, (double Left, double Right)? CellInside = null, bool Boxed = false,
        (double Left, double Right)? Room = null, double? GridTop = null, (int Row, double Top)? OnGrid = null, KeptTables<Scope>? Kept = null);

    /// <summary>
    /// Whether the table being laid out has its first cell's text at its indent and its percentage width with its
    /// cells' margins, as before Word 2013 the tables of the text do; nested in cells they stand as from Word 2013 on
    /// (measured with docx/local/nz-11 to nz-14b: in modes 11 to 14 a nested table's left line at the outer cell's text,
    /// 100 % as wide as that text, tblInd from there; docx/external/libreoffice/core-text/floattable-anchor-height); not
    /// so the tables of text boxes (core-text/fly-minimal-wrap: a table in a text box in mode 14 has its text at the
    /// box's text).
    /// </summary>
    bool Legacy(Scope scope) => context.Profile.TablesIndentedByText && !scope.Nested;

    /// <summary>Stands for no paragraph where contextual spacing compares paragraph styles.</summary>
    public const string NoParagraph = "\0";

    /// <summary>The paragraph style a paragraph has, as contextual spacing compares them.</summary>
    string? StyleOf(ParagraphBlock paragraph) => context.Styles.ParagraphStyleOf(paragraph.Format.Style);

    /// <summary>The first paragraph of a table: its first cell's, in a nested table the nested table's.</summary>
    public static ParagraphBlock? FirstParagraph(TableModel table) =>
        table.Rows.FirstOrDefault()?.Cells.FirstOrDefault()?.Blocks.FirstOrDefault() switch
        {
            ParagraphBlock paragraph => paragraph,
            TableBlock nested => FirstParagraph(nested.Table),
            _ => null,
        };

    /// <summary>
    /// The styles of the paragraphs before and after every cell's content in the document's order, which contextual
    /// spacing compares the cell's first and last paragraphs with (measured with docx/local/c5-cells): a cell's first
    /// paragraph follows the last paragraph of the cell before it in its row, the first cell's the end of the row
    /// before (whose mark has the default paragraph style) or, in the first row, the paragraph before the table; a
    /// cell's last paragraph precedes the next cell's first, the last cell's the end of its row.
    /// </summary>
    Dictionary<CellModel, (string? Before, string? After)> Neighbors(List<RowModel> rows, string? before)
    {
        var result = new Dictionary<CellModel, (string?, string?)>(ReferenceEqualityComparer.Instance);
        var rowEnd = context.Styles.ParagraphStyleOf(null);
        string? Last(CellModel cell) => cell.Blocks.LastOrDefault() switch
        {
            ParagraphBlock p => StyleOf(p),
            TableBlock t => t.Table.Rows.Count > 0 ? rowEnd : NoParagraph,
            _ => NoParagraph,
        };
        string? First(CellModel cell) => cell.Blocks.FirstOrDefault() switch
        {
            ParagraphBlock p => StyleOf(p),
            TableBlock t => FirstParagraph(t.Table) is { } p ? StyleOf(p) : NoParagraph,
            _ => NoParagraph,
        };
        for (var r = 0; r < rows.Count; r++)
        {
            var cells = rows[r].Cells;
            for (var c = 0; c < cells.Count; c++)
                result[cells[c]] = (c > 0 ? Last(cells[c - 1]) : r > 0 ? rowEnd : before, c + 1 < cells.Count ? First(cells[c + 1]) : rowEnd);
        }
        return result;
    }

    /// <param name="settings">The settings the cells' paragraphs are laid out under (see TextSettings).</param>
    /// <param name="before">The style of the paragraph before the table (<see cref="NoParagraph"/> for none), which contextual spacing compares its first paragraph with.</param>
    /// <param name="joined">The bottom lines of a table right before this one (<see cref="TableBox.BottomEdges"/>), which it continues.</param>
    /// <param name="room">What of the column the table may take, from the column's left; null for all of it.</param>
    /// <param name="onGrid">Where a row and those after it stand on the page's text grid: how far below a line of it the row begins; the first row begins at one.</param>
    public TableBox Layout(TableModel table, double available, TextSettings settings, PageFields? fields = null, string? before = NoParagraph,
        IReadOnlyList<(double From, double To, BorderLine? Line)>? joined = null, (double Left, double Right)? room = null, (int Row, double Top)? onGrid = null) =>
        Layout(new Scope(settings, Room: room, OnGrid: onGrid, Kept: new()), table, available, fields, before, joined);

    /// <summary>
    /// Has a table keep within the room frames leave it beside them: one at the column's left or right moves there, as wide as it is where that
    /// fits, any other is cut where the frames are (measured with LibreOffice), its columns narrower alike.
    /// </summary>
    /// <param name="x">Where the columns begin and end, from the table's left.</param>
    static void Keep((double Left, double Right)? room, string? side, double[] x, ref double origin, ref double width)
    {
        if (room is not var (left, right))
            return;
        var (from, to) = (origin, origin + width);
        (from, to) = side switch
        {
            "left" or "start" => (Math.Max(from, left), Math.Min(Math.Max(from, left) + width, right)),
            "right" or "end" => (Math.Max(Math.Min(to, right) - width, left), Math.Min(to, right)),
            _ => (Math.Max(from, left), Math.Min(to, right)),
        };
        var edges = width - x[^1];
        if (to - from - edges < 1 || x[^1] < 1)
            return;
        var share = (to - from - edges) / x[^1];
        for (var k = 0; k < x.Length; k++)
            x[k] *= share;
        (origin, width) = (from, to - from);
    }

    TableBox Layout(Scope scope, TableModel table, double available, PageFields? fields = null, string? before = NoParagraph,
        IReadOnlyList<(double From, double To, BorderLine? Line)>? joined = null)
    {
        // Lines in table cells snap to the line grid only where the document says w:adjustLineHeightInTable (measured
        // with docx/local/ygc-12, -15: 11 pt Yu Gothic lines 18.4 pt apart in a cell under an 18 pt grid, two pitches
        // in the body; ygc-12-adj, -15-adj: two pitches in the cell too; docx/external/libreoffice/extras-uiwriter/
        // tdf128375).
        var settings = context.Profile.AdjustsLineHeightInTables ? scope.Settings : scope.Settings with { LinePitch = null };
        if (settings.Grid is { } rows && context.Profile.CellsOffGrid)
            settings = settings with { Grid = rows with { Loose = true } };
        var box = Laid(scope with { Settings = settings }, table, available, fields, before, joined);
        // The markup view marks every line of a table whose formatting changed; the balloon hangs from its first line.
        if (table.Change is { } change)
        {
            var lines = box.Rows.SelectMany(r => r.Cells).SelectMany(c => c.Lines).ToList();
            foreach (var line in lines)
                line.Line.Changed = true;
            if (lines.Count > 0)
                lines[0].Line.BlockChange = change;
        }
        return box;
    }

    /// <summary>A table among the blocks of a cell or a text box, laid out once for what it stands in (see KeptTables).</summary>
    TableBox Within(Scope scope, TableModel table, double width, PageFields? fields, string? before)
    {
        var own = scope with { Nested = scope.OfCell };
        return scope.Kept is { } kept ? kept.Laid(table, own, width, fields, before, () => Layout(own, table, width, fields, before)) : Layout(own, table, width, fields, before);
    }

    /// <summary>The widths a table's columns come to in a room of a width, as laying it out finds them.</summary>
    internal double[] Widths(TableModel table, double available, bool nested)
    {
        var scope = new Scope(new TextSettings(), nested);
        var rows = table.Rows.Where(r => !r.Format.Hidden).ToList();
        var columns = ColumnsOf(table, rows);
        return (rows.Count > 0 ? rows[0].Format.CellSpacing ?? table.Format.CellSpacing : table.Format.CellSpacing) is { } spacing
            ? SpacedGrid(scope, table, rows, columns, available, spacing, null) : Grid(scope, table, rows, columns, Meeting(table.Format, rows, columns, context.Profile.OpenDocument).Vertical, available, null);
    }

    static int ColumnsOf(TableModel table, List<RowModel> rows) =>
        Math.Max(1, Math.Max(table.Grid.Count, rows.Count == 0 ? 0 : rows.Max(r => r.Cells.Count == 0 ? 0 : r.Cells.Max(c => c.Column + c.Format.GridSpan) + r.Format.GridAfter)));

    TableBox Laid(Scope scope, TableModel table, double available, PageFields? fields, string? before,
        IReadOnlyList<(double From, double To, BorderLine? Line)>? joined = null)
    {
        var format = table.Format;
        // A cell's own shading replaces its row's and its table's, even where it paints nothing (docx/external/
        // libreoffice/extras-ooxmlexport/table-black_fill: cells of fill auto in a table shaded black stay white).
        RgbColor? CellShading(CellModel cell, RowModel row) => cell.Format.OwnShading ? Shading.Color(cell.Format.Shading)
            : Shading.Color(cell.Format.Shading) ?? Shading.Color(row.ShadingException) ?? Shading.Color(format.Shading);
        var rows = table.Rows.Where(r => !r.Format.Hidden).ToList();
        // In OpenDocument texts a cell's paragraphs have no neighbours outside of it (measured with LibreOffice).
        var neighbors = context.Profile.OpenDocument ? [] : Neighbors(rows, before);
        var columns = ColumnsOf(table, rows);

        var (at, origin, span, horizontal, covered, inMargin, vertical) = Meeting(format, rows, columns, context.Profile.OpenDocument);
        CellModel? Owner(CellModel? cell) => cell != null && origin.TryGetValue(cell, out var o) ? o.Cell : cell;

        // Cell spacing, even of nothing, keeps the table's frame and the cells' borders apart (measured with
        // docx/local/altchunk-tables: an HTML table with cellspacing="0" has its 1.5 pt frame and 0.75 pt cell borders).
        var spacingSet = rows.Count > 0 ? rows[0].Format.CellSpacing ?? format.CellSpacing : format.CellSpacing;
        var spacing = spacingSet ?? 0;
        // The cells of an OpenDocument text's table that have lines of their own, without a gap between them, are laid out and go over pages as
        // those with common lines do, only that their lines lie within them (measured with LibreOffice).
        var apart = context.Profile.OpenDocument && spacingSet == 0;
        if (spacingSet != null && !apart)
            return Spaced(scope, table, rows, columns, at, available, spacing, fields, neighbors, origin, span);
        if (apart)
            (horizontal, covered, inMargin, vertical) = (new BorderLine?[rows.Count + 1, columns], new BorderLine?[rows.Count + 1, columns], new bool[rows.Count + 1, columns], new BorderLine?[rows.Count, columns + 1]);
        (double Top, double Left, double Bottom, double Right) Own(CellModel cell) => !apart ? default
            : (Width(cell.CellBorders.Top), Width(cell.CellBorders.Left), Width(cell.CellBorders.Bottom), Width(cell.CellBorders.Right));

        var grid = Grid(scope, table, rows, columns, vertical, available, fields);
        var x = new double[grid.Length + 1];
        for (var k = 0; k < grid.Length; k++)
            x[k + 1] = x[k] + grid[k];

        // The grid moves right by half the table's left border; every vertical line is centered on its grid line, so
        // the left border's outer edge lies at the table's left edge (measured with docx/local/tbl-geom: a 3 pt
        // inside line of a table with 0.5 pt outside lines is centered 0.25 pt right of its grid line).
        var shift = rows.Count > 0 ? Width(vertical[0, 0]) / 2 : 0;
        var firstMargin = rows.Count > 0 && rows[0].Cells.Count > 0 ? Margins(rows[0], rows[0].Cells[0], format).Left : format.Styled ? 0 : DefaultMargin;
        var rightBorder = rows.Count > 0 ? Width(vertical[0, columns]) : 0;
        var tableWidth = x[^1] + shift + rightBorder / 2;
        var indent = format.Indent ?? 0;
        // Right-to-left tables (w:bidiVisual) start at the right: their first column is the rightmost, their indent
        // and alignment count from the right (measured with docx/local/tbl-features).
        var rtl = format.BidiVisual;
        var justification = format.Justification;
        if (rtl)
            justification = justification switch { "right" or "end" => "left", "center" => "center", _ => "right" };
        var lastTextInset = rightBorder / 2 + Math.Max(rows.Count > 0 && rows[0].Cells.Count > 0 ? Margins(rows[0], rows[0].Cells[^1], format).Right : 0, rightBorder / 2);
        // Older modes put the first cell's text at the indent; a table without any indent (none in its properties or
        // style) has its first line centered on the column's edge there (measured with docx/local/c2-tblpos in modes
        // 11 to 14). A right-to-left table does so from the right (docx/local/btv-12, btv-14: tblInd 84 pt with cell
        // margins of 5.4 and 10 pt puts the right line 78.6 and 74 pt from the right margin, without tblInd at it;
        // btv-15 84 pt and at it; docx/external/libreoffice/core-ooxml-pass/FDO76312).
        var startOffset = indent - (!Legacy(scope) ? 0 : format.Indent == null ? shift : shift + Math.Max(firstMargin, shift));
        double origin0 = justification switch
        {
            "center" => (available - tableWidth) / 2,
            // Older modes end the last cell's text at the column's right edge, the table out by its margin and half its
            // line (measured with docx/local/tal-12, tal-14: tables of 200, 451.3 and 500 pt with cell margins of 5.4
            // and 10 pt end their right lines that far past the margin, within 0.12 pt; tal-15 at it).
            "right" or "end" => available - tableWidth + (rtl ? -startOffset : Legacy(scope) ? lastTextInset : 0),
            // A right-to-left one aligned to its end, at the left, likewise ends its last cell's text at the column's
            // left edge (btv-12, btv-14: jc right with cell margins of 5.4 and 10 pt puts the left line that far left
            // of the left margin; btv-15 at it).
            _ => rtl ? indent - (Legacy(scope) ? lastTextInset : 0) : startOffset,
        };
        Keep(scope.Room, justification, x, ref origin0, ref tableWidth);
        var lastMargin = rows.Count > 0 && rows[0].Cells.Count > 0 ? Margins(rows[0], rows[0].Cells[^1], format).Right : format.Styled ? 0 : DefaultMargin;
        var box = new TableBox
        {
            Left = origin0, Width = tableWidth, Room = scope.Room, Inset = justification is "center" or "right" or "end" ? 0 : indent - origin0,
            TextInsets = (shift + Math.Max(firstMargin, shift), rightBorder / 2 + Math.Max(lastMargin, rightBorder / 2)),
            Beyond = Unsaid(rows, format, columns, shift, rightBorder / 2),
        };
        double X(double position) => origin0 + (rtl ? tableWidth - position : position);
        (double From, double Width) Range(double from, double to) => rtl ? (origin0 + tableWidth - to, to - from) : (origin0 + from, to - from);

        // A table right after another one continues it: the line between them is an inside line, the cell bottoms
        // or the inside line of the first's last row against the cell tops or the inside line of this one's first
        // row, neither table's own bottom or top line (measured with docx/local/tjn-a to tjn-i: a 3 pt cell bottom
        // or inside line of either table shows and takes its room, a 3 pt bottom or top line of either table not;
        // docx/external/libreoffice/extras-ooxmlexport/tdf104061_tableSectionColumns). A first row that begins a page
        // has the table's own top line (RowBox.AtPageTop).
        if (joined is { Count: > 0 } && rows.Count > 0)
        {
            for (var k = 0; k < columns; k++)
            {
                if (Owner(at[0, k]) is not { } below)
                    continue;
                var middle = X((x[k] + x[k + 1]) / 2 + shift);
                var above = joined.FirstOrDefault(e => e.From <= middle + 0.01 && middle <= e.To + 0.01).Line;
                var own = (below.CellBorders.Top ?? TableBorder(rows[0], format, b => b.InsideH)) is { Visible: true } top ? top : null;
                horizontal[0, k] = BorderLine.Resolve(above, own);
            }
        }

        // Cell content and row heights. A row's cells all take its largest top and bottom margins (measured with
        // docx/local/rowmar-15, -12: beside a cell 5 pt from its top and one 10 pt from its bottom a cell without
        // margins of its own puts its text 5 pt down, and the row is 15 pt higher than its content).
        var rowEdges = rows.Select(row => row.Cells.Count == 0 ? (Top: 0.0, Bottom: 0.0)
            : (Top: row.Cells.Max(c => Margins(row, c, format).Top), Bottom: row.Cells.Max(c => Margins(row, c, format).Bottom))).ToArray();
        (double Top, double Left, double Bottom, double Right) CellMargins(int r, CellModel cell, int last = -1)
        {
            var own = Margins(rows[r], cell, format);
            if (apart)
            {
                // Half of the lines at the sides is part of the margins already, as Word wants it.
                var lines = Own(cell);
                return (own.Top + lines.Top, own.Left + lines.Left / 2, own.Bottom + lines.Bottom, own.Right + lines.Right / 2);
            }
            return cell.Format.Alone ? own : (rowEdges[r].Top, own.Left, rowEdges[last < 0 ? r : last].Bottom, own.Right);
        }
        var topWidths = new double[rows.Count + 1];
        for (var r = 0; r <= rows.Count; r++)
        {
            for (var k = 0; k < columns; k++)
            {
                var width = Width(horizontal[r, k]);
                topWidths[r] = Math.Max(topWidths[r], inMargin[r, k] ? Math.Max(0, width - rowEdges[r].Top) : Math.Max(width, Width(covered[r, k])));
            }
        }
        var laid = new Dictionary<CellModel, CellContent>();
        // The content of cells that hold nested tables laid out again, as first, for cuts through those (CellPart.Cuts).
        var laidAgain = new Dictionary<CellModel, Func<IReadOnlyList<CellCut>, CellContent>>();
        var contentHeights = new double[rows.Count];
        // How far the row stands below the line of the page's text grid the table begins at.
        var gridDown = 0.0;
        var gridTops = scope is { Nested: false, Settings.Grid: not null } ? new double[rows.Count] : null;
        for (var r = 0; r < rows.Count; r++)
        {
            if (scope.OnGrid is { } from && from.Row == r)
                gridDown = from.Top;
            if (gridTops != null)
                gridTops[r] = gridDown;
            foreach (var cell in rows[r].Cells)
            {
                if (origin.ContainsKey(cell))
                    continue;
                var c0 = Math.Min(cell.Column, columns);
                var c1 = Math.Min(cell.Column + cell.Format.GridSpan, columns);
                var margins = CellMargins(r, cell);
                var leftLine = Width(vertical[r, c0]);
                var rightLine = Width(vertical[r, c1]);
                // In an OpenDocument text a thick line does not push the words away: they stand as far from its middle as the cell says (measured with LibreOffice).
                var textLeft = x[c0] + shift + (context.Profile.OpenDocument ? margins.Left : Math.Max(margins.Left, leftLine / 2));
                var textRight = x[c1] + shift - (context.Profile.OpenDocument ? margins.Right : Math.Max(margins.Right, rightLine / 2));
                var cellScope = scope with
                {
                    Room = null, OnGrid = null, CellInside = (x[c0] + shift + leftLine / 2 + Own(cell).Left - textLeft, x[c1] + shift - rightLine / 2 - Own(cell).Right - textLeft),
                    GridTop = gridTops != null && !Rotated(cell) ? gridDown + topWidths[r] + margins.Top : null,
                };
                var (cellWidth, cellEdge, cellShading, cellNeighbors) = (Math.Max(1, textRight - textLeft), textLeft - x[c0] - shift, CellShading(cell, rows[r]),
                    neighbors.GetValueOrDefault(cell, (NoParagraph, NoParagraph)));
                var content = Content(cellScope, cell, cellWidth, fields, cellNeighbors, cellEdge, cellShading);
                // Laid out again in the scope it was first laid out in, under all of its settings: the paginator cuts the
                // row under the section's (a cell's lines keep off the line grid where the table turned it off; measured
                // with docx/local/nfg-*: lines of a cell 13.8 pt apart under a grid of 18 pt on both sides of a cut
                // through its nested table, modes 11 and 15).
                if (!Rotated(cell) && cell.Blocks.Any(b => b is TableBlock))
                    laidAgain[cell] = cuts => Content(cellScope, cell, cellWidth, fields, cellNeighbors, cellEdge, cellShading, cuts) with { Left = textLeft, Width = cellWidth };
                laid[cell] = content with { Left = textLeft, Width = cellWidth };
                if (!span.ContainsKey(cell) && !(Rotated(cell) && TurnsInRow(rows[r])))
                    contentHeights[r] = Math.Max(contentHeights[r], margins.Top + content.Height + margins.Bottom);
            }
            gridDown += topWidths[r] + HeightOf(r);
        }
        // An at-least height lies between the row's top and bottom margins; an exact one holds the top line and
        // margin, the bottom margin comes below it (rowmar-15: rows of 30 pt at least with margins of 5 and 3 pt
        // are 38 pt high, rows of exactly 30 pt 33 pt).
        double HeightOf(int r) => rows[r].Format is not { Height: { } h and > 0 } f ? contentHeights[r]
            : f.HeightRule == "exact" ? Math.Max(0, h - topWidths[r]) + (apart ? 0 : rowEdges[r].Bottom) : Math.Max(contentHeights[r], rowEdges[r].Top + h + rowEdges[r].Bottom);
        var heights = new double[rows.Count];
        for (var r = 0; r < rows.Count; r++)
            heights[r] = HeightOf(r);
        // A vertically merged cell taller than its rows makes its last row higher.
        foreach (var (cell, rowsSpanned) in span)
        {
            var r0 = rows.FindIndex(row => row.Cells.Contains(cell));
            if (r0 < 0 || Rotated(cell) && TurnsInRow(rows[r0]))
                continue;
            var last = Math.Min(rows.Count - 1, r0 + rowsSpanned - 1);
            var margins = CellMargins(r0, cell, last);
            var needed = margins.Top + laid[cell].Height + margins.Bottom;
            var have = 0.0;
            for (var r = r0; r < r0 + rowsSpanned && r < rows.Count; r++)
                have += heights[r] + (r > r0 ? topWidths[r] : 0);
            if (needed > have && rows[last].Format.HeightRule != "exact")
                heights[last] += needed - have;
        }

        // Row boxes, each knowing its row of the model (hidden rows counted) and where the grid's lines stand.
        var gridLines = new double[x.Length];
        for (var k = 0; k < x.Length; k++)
            gridLines[k] = X(x[k] + shift);
        var modelRows = new int[rows.Count];
        for (int k = 0, m = 0; m < table.Rows.Count; m++)
        {
            if (!table.Rows[m].Format.Hidden)
                modelRows[k++] = m;
        }
        for (var r = 0; r < rows.Count; r++)
        {
            var row = rows[r];
            var specified = row.Format.Height is { } rh && rh > 0 ? rh : 0;
            var (uprights, over, under) = (new bool[columns + 1], new bool[columns], new bool[columns]);
            for (var k = 0; k <= columns; k++)
                uprights[k] = vertical[r, k] is { Visible: true };
            for (var k = 0; k < columns; k++)
                (over[k], under[k]) = (horizontal[r, k] is { Visible: true }, horizontal[r + 1, k] is { Visible: true });
            var rowBox = new RowBox
            {
                Header = row.Format.Header, CantSplit = row.Format.CantSplit, TopWidth = topWidths[r], Height = topWidths[r] + heights[r],
                Exact = specified > 0 && row.Format.HeightRule == "exact",
                Least = row.Format.HeightRule == "exact" || specified <= 0 ? 0 : rowEdges[r].Top + specified + rowEdges[r].Bottom,
                Open = context.Profile.OpenDocument ? context.Profile : null, AnchorsReach = context.Profile.AnchorsReachPastCut,
                Place = new RowPlace(modelRows[r], gridLines, topWidths[r] + rowEdges[r].Top + rowEdges[r].Bottom, uprights, over, under),
                GridTop = gridTops?[r],
            };
            // Shading of every cell the row passes through, also cells merged from above.
            for (var k = 0; k < columns; k++)
            {
                if (at[r, k] is not { } here || k > 0 && at[r, k - 1] == here)
                    continue;
                var owner = Owner(here)!;
                if (CellShading(owner, row) is { } fill)
                {
                    var c1 = Math.Min(columns, here.Column + here.Format.GridSpan);
                    var (from, width) = Range(x[k] + shift, x[c1] + shift);
                    rowBox.Shading.Add((from, width, fill));
                }
            }
            foreach (var cell in row.Cells)
            {
                if (origin.ContainsKey(cell))
                    continue;
                var c0 = Math.Min(cell.Column, columns);
                var c1 = Math.Min(cell.Column + cell.Format.GridSpan, columns);
                var rowsSpanned = span.GetValueOrDefault(cell, 1);
                var total = 0.0;
                for (var k = r; k < Math.Min(rows.Count, r + rowsSpanned); k++)
                    total += heights[k] + (k > r ? topWidths[k] : 0);
                var content = laid[cell];
                var margins = CellMargins(r, cell, Math.Min(rows.Count, r + rowsSpanned) - 1);
                // The cell's part laid out for a height of the rows it spans: all of them, or where a page or column
                // break cuts the cell, its part before the break (see CellPart.Along).
                var cellRow = r;
                var relayout = laidAgain.GetValueOrDefault(cell);
                var rowsTotal = total;
                CellPart Part(double total)
                {
                    var free = total - margins.Top - (Rotated(cell) ? content.Height : content.Reach ?? content.Height) - margins.Bottom;
                    var lowered = cell.Format.VerticalAlign switch
                    {
                        "center" => Math.Max(0, free) / 2,
                        "bottom" => Math.Max(0, free),
                        _ => 0,
                    };
                    return Build(content, total, lowered, Rotated(cell) ? null : cell.Format.VerticalAlign,
                        rowsSpanned > 1 && (Rotated(cell) || cell.Format.VerticalAlign is "center" or "bottom") ? (rowsSpanned, Part) : null,
                        relayout != null ? new CellCuts(Parts, topWidths[cellRow] + margins.Top) : null);
                }
                // The parts of the content between cuts through it, each with where it begins down the content as first
                // laid out: laid out again for the cuts through its nested tables, the others made in the parts as they
                // stand (see CellPart.Cuts); null where the content does not break so again.
                var knownParts = new List<(IReadOnlyList<CellCut> Cuts, List<(CellPart Part, double Origin)>? Parts)>();
                List<(CellPart Part, double Origin)>? Parts(IReadOnlyList<CellCut> cuts)
                {
                    var known = knownParts.FindIndex(k => k.Cuts.SequenceEqual(cuts));
                    if (known < 0)
                    {
                        known = knownParts.Count;
                        knownParts.Add((cuts, PartsAnew(cuts)));
                    }
                    return knownParts[known].Parts;
                }
                List<(CellPart Part, double Origin)>? PartsAnew(IReadOnlyList<CellCut> cuts)
                {
                    var through = cuts.Where(c => c.Table > 0).ToList();
                    var redone = through.Count == 0 ? content : relayout!(through);
                    if (redone.Boundaries.Count != through.Count)
                        return null;
                    var top = topWidths[cellRow] + margins.Top;
                    var ends = redone.Boundaries.Append(new CellBoundary(redone.Lines.Count, redone.Fills.Count, redone.Strokes.Count, redone.Anchors.Count, 0)).ToList();
                    var from = new CellBoundary(0, 0, 0, 0, 0);
                    CellPart Piece(CellBoundary end, bool first)
                    {
                        var o = from.Origin;
                        var piece = new CellContent(redone.Lines.Take(end.Lines).Skip(from.Lines).Select(l => l with { Top = l.Top - o }).ToList(),
                            redone.Fills.Take(end.Fills).Skip(from.Fills).Select(f => f with { Y = f.Y - o }).ToList(),
                            redone.Strokes.Take(end.Strokes).Skip(from.Strokes).Select(s => s.Offset(0, -o)).ToList(), 0, redone.Left, redone.Width)
                        {
                            Anchors = redone.Anchors.Take(end.Anchors).Skip(from.Anchors).Select(a => a.Offset(0, -o)).ToList(),
                        };
                        var reach = piece.Lines.Select(l => l.Top + l.Line.Height).Concat(piece.Fills.Select(f => f.Y + f.Height)).DefaultIfEmpty(0).Max();
                        from = end;
                        return Build(piece, Math.Max(rowsTotal, top + reach + margins.Bottom), 0, first ? cell.Format.VerticalAlign : null, null, null);
                    }
                    var parts = new List<(CellPart Part, double Origin)>();
                    var (current, origin) = (Piece(ends[0], true), 0.0);
                    var next = 1;
                    foreach (var cut in cuts)
                    {
                        if (cut.Table > 0)
                        {
                            parts.Add((current, origin));
                            origin = from.Origin;
                            current = Piece(ends[next++], false);
                        }
                        else
                        {
                            var (head, tail) = current.Partition(top + cut.Top - origin, 0, cut.At - origin, cut: true);
                            parts.Add((head, origin));
                            (current, origin) = (tail, cut.At);
                        }
                    }
                    parts.Add((current, origin));
                    return parts;
                }
                CellPart Build(CellContent laidOut, double total, double lowered, string? align, (int Rows, Func<double, CellPart> Part)? along, CellCuts? cuts)
                {
                    var (textFrom, _) = Range(laidOut.Left, laidOut.Left + laidOut.Width);
                    var top = topWidths[cellRow] + margins.Top;
                    var (cellFrom, cellWidth) = Range(x[c0] + shift, x[c1] + shift);
                    var part = new CellPart
                    {
                        ContentTop = top,
                        BottomMargin = margins.Bottom,
                        Diagonals = (cellFrom, cellFrom + cellWidth, cell.CellBorders.TopLeftToBottomRight, cell.CellBorders.TopRightToBottomLeft),
                        Align = align,
                        Lowered = Rotated(cell) ? 0 : lowered,
                        Span = Rotated(cell) ? 1 : rowsSpanned,
                        Along = along,
                        Cuts = cuts,
                    };
                    if (Rotated(cell))
                    {
                        // tbRl turns clockwise about the content's top right corner, btLr counterclockwise about its bottom
                        // left (measured with docx/local/tbl-features: lines start at the cell's top and at its bottom);
                        // tbRlV and tbLrV run down like tbRl, tbLrV's lines from the left (measured with docx/local/vertical5).
                        var down = cell.Format.TextDirection is "tbRl" or "tbRlV" or "tbLrV";
                        var fromLeft = cell.Format.TextDirection == "tbLrV";
                        var pivotX = down ? textFrom + laidOut.Width : textFrom;
                        var pivotY = down ? top : topWidths[cellRow] + total - margins.Bottom;
                        var turned = RotatedLines(scope, cell, laidOut, total - margins.Top - margins.Bottom, fields).ToList();
                        // Vertical alignment moves the lines across the cell, towards its right for btLr and its left for
                        // tbRl, by the room the cell's width leaves beside its lines and side lines (measured with
                        // docx/local/rcv-*: 20, 40 and 80 pt cells of one and two lines of Calibri 11, each line 13.78 pt
                        // across, centered and bottom aligned within 0.06 pt, in a table without a style); from Word 2013 on
                        // beside the margins set for it too, not those a table without a style keeps (see DefaultMargin;
                        // with margins of 5.4 pt in Word 365 by COM, scratchpad turn/: the text 5.4 pt left of where it stood
                        // centered without them, 10.8 at the bottom; docx/local/vmt-15-*, vmu-15-mrg 3.0 to 0.5 pt from
                        // Word, vmt-11-*, vmu-11-mrg 1.3 pt so and 2.2 with them).
                        if (!fromLeft && cell.Format.VerticalAlign is "center" or "bottom" && turned.Count > 0)
                        {
                            var set = context.Profile.TurnedAlignWithinMargins ? format.Margins.Overlay(rows[cellRow].MarginExceptions).Overlay(cell.Format.Margins) : null;
                            var room = cellWidth - Width(vertical[cellRow, c0]) - Width(vertical[cellRow, c1]) - (set?.Left ?? 0) - (set?.Right ?? 0)
                                - turned.Max(l => l.Top + l.Line.Height);
                            var across = Math.Max(0, room) / (cell.Format.VerticalAlign == "center" ? 2 : 1);
                            pivotX += down ? -across : across;
                        }
                        foreach (var line in turned)
                        {
                            var lineTop = fromLeft ? laidOut.Width - line.Top - line.Line.Height : line.Top;
                            part.Lines.Add(line with { Line = fromLeft ? line.Line.Flipped() : line.Line, Left = pivotX + line.Left, Top = pivotY + lineTop, Angle = down ? 90 : -90, PivotX = -line.Left, PivotY = -lineTop });
                        }
                    }
                    else
                    {
                        var (from, to) = (cellFrom + Width(vertical[cellRow, rtl ? c1 : c0]) / 2, cellFrom + cellWidth - Width(vertical[cellRow, rtl ? c0 : c1]) / 2);
                        foreach (var line in laidOut.Lines)
                        {
                            var left = textFrom + line.Left;
                            part.Lines.Add(line with
                            {
                                Left = left, Top = top + laidOut.Lowering(line, lowered) + line.Top,
                                Room = context.Profile.OpenDocument || line.Line.Pieces.All(p => p.Drawing == null) ? null
                                    : line.Room is { } inner ? (Math.Max(inner.Left, from - left), Math.Min(inner.Right, to - left)) : (from - left, to - left),
                            });
                        }
                    }
                    // What the cell holds is cut at its inside: between its side lines, from below the row's top line
                    // to its bottom (measured with docx/external/libreoffice/core-layout/para-border-in-cell-clip: Word
                    // clips a paragraph's borders past its lines and below a row of exact height away).
                    var around = Own(cell);
                    var (insideLeft, insideRight) = (cellFrom + Width(vertical[cellRow, rtl ? c1 : c0]) / 2 + (rtl ? around.Right : around.Left), cellFrom + cellWidth - Width(vertical[cellRow, rtl ? c0 : c1]) / 2 - (rtl ? around.Left : around.Right));
                    foreach (var fill in laidOut.Fills)
                    {
                        var (fx, fy) = (textFrom + fill.X, top + laidOut.Lowering(fill, lowered) + fill.Y);
                        var beyond = context.Profile.OpenDocument ? fill.Reach : 0;
                        var (over, under) = beyond > fill.Height * 2 ? (0, 0) : (beyond, rows[cellRow].Format.HeightRule == "exact" ? 0 : beyond);
                        var (l, t, rgt, b) = (Math.Max(fx, insideLeft - beyond), Math.Max(fy, topWidths[cellRow] - over), Math.Min(fx + fill.Width, insideRight + beyond), Math.Min(fy + fill.Height, topWidths[cellRow] + total + under));
                        if (rgt > l + 0.001 && b > t + 0.001)
                            part.Fills.Add(fill with { X = l, Y = t, Width = rgt - l, Height = b - t });
                    }
                    foreach (var stroke in laidOut.Strokes)
                        part.Strokes.Add(stroke.Offset(textFrom, top + laidOut.Lowering(stroke, lowered)));
                    if (!Rotated(cell))
                    {
                        // Drawings in the cell: across from its text area or from the inner edge of its left line, down from
                        // its content's top (measured with docx/local/cell-anchor).
                        var inner = vertical[cellRow, c0] is { Visible: true } edge ? edge.Total / 2 : around.Left;
                        foreach (var anchor in laidOut.Anchors)
                        {
                            var moved = anchor.Offset(textFrom, top + lowered);
                            // Before Word 2013 a drawing of layoutInCell 0 placed by offsets is placed as one of the text
                            // from its paragraph or line in the cell, the page and the column for the rest (measured with
                            // docx/local/cig-noin14, cig-noin12: 150 pt right of the column's left edge, the paragraph's top;
                            // docx/external/libreoffice/extras-ooxmlexport/tdf162541_notLayoutInCell_paraLeft, tdf129888dml:
                            // a page-relative line in mode 14); one aligned across stands so in the page's frames too
                            // (docx/local/lica-12, lica-14: aligned left from the column, the margin and the page at the margin
                            // and left of it, not in the cell; tdf162541) but where it is placed from its line, then in the
                            // cell (see InCell).
                            if (!InCell(anchor.Anchor.Anchor))
                            {
                                // Placed from its paragraph, it counts from the row's top, whichever paragraph of the cell it
                                // is in (measured with docx/local/lic-12, lic-14: drawings 20 pt below the first and the third
                                // paragraph of a cell under a 3 pt top line and a 10 pt margin both 20 pt below the row's top;
                                // lic-15 from their paragraphs; docx/external/libreoffice/extras-ooxmlexport/
                                // tdf135595_HFtableWrap_c12, found by agent BE). In a row going on over pages it counts from
                                // the top of the row's part on its paragraph's page (LibreOffice's core-objectpositioning/
                                // tdf154863-img-move-crash: seven pictures in a cell of four pages and more, mode 12, each its
                                // offset below the top margin of its paragraph's page).
                                if ((string?)anchor.Anchor.Anchor.Element(Docx.Drawings.Wp + "positionV")?.Attribute("relativeFrom") is null or "paragraph")
                                    moved = moved with { ParagraphTop = 0, FromRowTop = true };
                                part.Anchors.Add(moved);
                                continue;
                            }
                            part.Anchors.Add(moved with
                            {
                                Text = moved.Text ?? (textFrom, laidOut.Width),
                                Cell = moved.Cell ?? (cellFrom + inner, cellWidth - inner),
                                Content = moved.Content ?? (top, Math.Max(0, total - top - margins.Bottom)),
                                Inside = moved.Inside ?? (insideLeft, insideRight),
                            });
                        }
                    }
                    return part;
                }
                rowBox.Cells.Add(Part(total));
            }
            // Lines at the row's top, from the outer edge of the vertical line at their start to that at their end; where
            // the row begins a part of the table on a page, the table's top line (RowBox.AtPageTop).
            if (context.Profile.OpenDocument)
                Edges(rowBox, r);
            else if (!apart && (r > 0 || joined is { Count: > 0 }))
            {
                (rowBox.PageTopBorders, rowBox.PageTopStrokes) = ([], []);
                // A cell merged down from the row above has its own top line there, not that of the cell it goes on
                // (measured with docx/local/vmt-*: the 1.5 pt top line of a cell merged over three rows gone at the top of
                // page 2 where its third row goes on, a 3 pt top line of the merged cell of that row drawn there, the row's
                // content below it, in modes 11 and 15; LibreOffice's extras-layout/tdf127118).
                for (var k = 0; k < columns; k++)
                {
                    var below = at[r, k];
                    if (below == null || k > 0 && at[r, k - 1] == below)
                        continue;
                    if (Edge(null, below.CellBorders.Top, TableBorder(row, format, b => b.Top), false) is { Visible: true } line)
                    {
                        var (from, to) = Span(k, r);
                        var (left, width) = Range(from, to);
                        Horizontal(line, left, width, 0, rowBox.PageTopBorders, rowBox.PageTopStrokes);
                        rowBox.PageTopWidth = Math.Max(rowBox.PageTopWidth, Width(line));
                    }
                }
            }
            for (var k = 0; k < columns; k++)
            {
                if (horizontal[r, k] is { Visible: true } line)
                {
                    var (from, to) = Span(k, r);
                    var (left, width) = Range(from, to);
                    Horizontal(line, left, width, 0, rowBox.TopBorders, rowBox.TopStrokes);
                }
                // The line only the row below brings goes along with it over a page in an OpenDocument text.
                if ((context.Profile.OpenDocument && !apart && r + 1 < rows.Count ? at[r, k]?.CellBorders.Bottom : horizontal[r + 1, k]) is { Visible: true } below)
                {
                    var (from, to) = Span(k, r);
                    var (left, width) = Range(from, to);
                    Horizontal(below, left, width, 0, rowBox.BottomBorders, rowBox.BottomStrokes);
                    rowBox.BottomBorderWidth = Math.Max(rowBox.BottomBorderWidth, below.Total);
                }
            }
            // Where a page, a column or the end of a linked text box cuts the table after the row (or in it), the table's
            // bottom line closes the part, a cell's own bottom line over it (RowBox.PageBottomBorders).
            if (!apart && r + 1 < rows.Count && !context.Profile.OpenDocument)
            {
                (rowBox.PageBottomBorders, rowBox.PageBottomStrokes) = ([], []);
                for (var k = 0; k < columns; k++)
                {
                    if (at[r, k] is { } cell && Edge(cell.CellBorders.Bottom, null, TableBorder(row, format, b => b.Bottom), false) is { Visible: true } cut)
                    {
                        var (from, to) = Span(k, r);
                        var (left, width) = Range(from, to);
                        Horizontal(cut, left, width, 0, rowBox.PageBottomBorders, rowBox.PageBottomStrokes);
                        rowBox.PageBottomWidth = Math.Max(rowBox.PageBottomWidth, cut.Total);
                    }
                }
            }
            // Each cell's own lines, within the room it takes; those of one merged over rows go through all of them.
            for (var k = 0; apart && k < columns; k++)
            {
                if (at[r, k] is not { } here || k > 0 && at[r, k - 1] == here)
                    continue;
                var owner = Owner(here)!;
                var (from, width) = Range(x[k] + shift, x[Math.Min(columns, k + Math.Max(1, here.Format.GridSpan))] + shift);
                var (begins, ends) = (r == 0 || Owner(at[r - 1, k]) != owner, r == rows.Count - 1 || Owner(at[r + 1, k]) != owner);
                if (begins && owner.CellBorders.Top is { Visible: true } top)
                    Horizontal(top, from, width, 0, rowBox.TopBorders, rowBox.TopStrokes);
                if (ends && owner.CellBorders.Bottom is { Visible: true } bottom)
                    Horizontal(bottom, from, width, -bottom.Total, rowBox.Foot, rowBox.FootStrokes);
                foreach (var (line, edge) in new[] { (rtl ? owner.CellBorders.Right : owner.CellBorders.Left, from), (rtl ? owner.CellBorders.Left : owner.CellBorders.Right, from + width - Width(rtl ? owner.CellBorders.Left : owner.CellBorders.Right)) })
                {
                    if (line is not { Visible: true })
                        continue;
                    foreach (var (offset, thickness, color) in Painted(line))
                        rowBox.Verticals.Add(new Stripe(edge + offset, thickness, color, Dash(line)));
                }
            }
            // Vertical lines through the row, centered on their grid lines.
            for (var k = 0; k <= columns; k++)
            {
                if (vertical[r, k] is { Visible: true } line)
                {
                    var center = X(x[k] + shift);
                    foreach (var (offset, thickness, color) in Painted(line))
                        rowBox.Verticals.Add(new Stripe(center - line.Total / 2 + offset, thickness, color, Dash(line)));
                }
            }
            box.Rows.Add(rowBox);
        }
        // What a table right after this one meets below its last row.
        if (rows.Count > 0)
        {
            var last = rows.Count - 1;
            for (var k = 0; k < columns; k++)
            {
                if (Owner(at[last, k]) is not { } cell || k > 0 && Owner(at[last, k - 1]) == cell)
                    continue;
                var end = k;
                while (end + 1 < columns && Owner(at[last, end + 1]) == cell)
                    end++;
                var (from, width) = Range(x[k] + shift, x[end + 1] + shift);
                var line = !apart && (cell.CellBorders.Bottom ?? TableBorder(rows[last], format, b => b.InsideH)) is { Visible: true } bottom ? bottom : null;
                box.BottomEdges.Add((from, from + width, line));
            }
        }
        return box;

        // The lines of an OpenDocument text's row where a page or column begins or ends at it (see RowEdges).
        void Edges(RowBox rowBox, int r)
        {
            // The cells of a row with the columns they take.
            List<(CellModel Cell, int From, int To)> Across(int row)
            {
                var result = new List<(CellModel, int, int)>();
                for (var k = 0; k < columns; k++)
                {
                    if (at[row, k] is not { } cell)
                        continue;
                    if (result.Count > 0 && result[^1] is var (last, from, _) && last == cell)
                        result[^1] = (last, from, k);
                    else
                        result.Add((cell, k, k));
                }
                return result;
            }
            static BorderLine? Shown(BorderLine? line) => line is { Visible: true } ? line : null;
            (List<FillRect> Borders, List<Stroke> Strokes) heads = ([], []), above = ([], []), below = ([], []), top = ([], []), bottom = ([], []);
            void Add((List<FillRect> Borders, List<Stroke> Strokes) to, BorderLine? line, (CellModel Cell, int From, int To) cell, double y = 0)
            {
                if (Shown(line) is not { } shown)
                    return;
                var (from, width) = apart ? Range(x[cell.From] + shift, x[cell.To + 1] + shift) : Range(Span(cell.From, r).From, Span(cell.To, r).To);
                Horizontal(shown, from, width, y, to.Borders, to.Strokes);
            }
            var cells = Across(r);
            var (first, end) = (Across(0), Across(rows.Count - 1));
            if (apart)
            {
                if (cells is not [var alone] || Owner(alone.Cell) is not { } owner || first.Count == 0 || end.Count == 0)
                    return;
                var (upper, lower) = (Shown(owner.CellBorders.Top), Shown(owner.CellBorders.Bottom));
                if (upper == null)
                    Add(above, first[0].Cell.CellBorders.Top, alone);
                if (lower == null)
                    Add(below, end[0].Cell.CellBorders.Bottom, alone, -Width(end[0].Cell.CellBorders.Bottom));
                rowBox.Edges = new RowEdges(null, above, below, null) { Each = true, Lone = (lower != null, upper != null) };
                return;
            }
            var head = 0;
            while (head < rows.Count && rows[head].Format.Header)
                head++;
            for (var i = 0; i < cells.Count; i++)
            {
                var (cell, from, _) = cells[i];
                var (over, under) = (Shown(cell.CellBorders.Top), Shown(cell.CellBorders.Bottom));
                Add(top, over ?? (origin.ContainsKey(cell) ? null : under), cells[i]);
                Add(bottom, under, cells[i]);
                if (head > 0 && r >= head)
                    Add(heads, BorderLine.Joint(at[head - 1, from]?.CellBorders.Bottom, over), cells[i]);
                if (over != null || under != null || origin.ContainsKey(cell))
                    continue;
                if (first.Count > 0 && Shown(first[Math.Min(i, first.Count - 1)].Cell.CellBorders.Top) is { } upper)
                    Add(below, upper, cells[i], -upper.Total / 2);
                if (end.Count > 0 && Shown(end[Math.Min(i, end.Count - 1)].Cell.CellBorders.Bottom) is { } lower)
                    Add(above, lower, cells[i], -lower.Total / 2);
            }
            double Lowest(IEnumerable<(CellModel Cell, int, int)> row) => row.Select(c => Width(c.Cell.CellBorders.Bottom)).DefaultIfEmpty().Max();
            if (r > 0)
                (rowBox.PageTopBorders, rowBox.PageTopStrokes, rowBox.PageTopWidth) = (top.Borders, top.Strokes, rowBox.TopWidth);
            if (r + 1 < rows.Count)
                (rowBox.PageBottomBorders, rowBox.PageBottomStrokes, rowBox.PageBottomWidth) = (bottom.Borders, bottom.Strokes, Lowest(cells));
            rowBox.Edges = new RowEdges(heads, above, below, Math.Max(Lowest(cells), Lowest(end))) { Rest = r == 0 ? top : null };
        }

        // A horizontal line's extent over grid column k: over the vertical lines at its ends.
        (double From, double To) Span(int k, int r)
        {
            var from = x[k] + shift - Width(vertical[r, k]) / 2;
            var to = x[k + 1] + shift + Width(vertical[r, k + 1]) / 2;
            return (from, to);
        }
    }

    /// <summary>The widths of the columns of a table with cell spacing: of the cells within their own lines.</summary>
    double[] SpacedGrid(Scope scope, TableModel table, List<RowModel> rows, int columns, double available, double spacing, PageFields? fields)
    {
        var format = table.Format;
        var gap = 2 * spacing;
        BorderLine? Visible(BorderLine? b) => b is { Visible: true } ? b : null;
        var outer = (Left: Visible(format.Borders.Left), Right: Visible(format.Borders.Right));
        var sized = format.Width is { Type: "dxa" or "pct" } tw && tw.Value > 0;
        // A table of a width holds its gaps and half its frame within it, the cells their own borders (measured with
        // docx/local/altchunk-tables: a 300 px HTML table is 225.75 pt wide over its frame).
        var extras = gap * (columns + 1) + (Width(outer.Left) + Width(outer.Right)) / 2;
        // Autofit columns of cells without preferred widths hold the cells' own borders too, which every spaced cell
        // draws on both sides (HTML tables Word imports, docx/local/altchunk, altchunk-tables): a cell's own, else the
        // table's inside line or side; they take their room from what the columns may have, so a table its text fills
        // is as wide as the page (docx/external/poi/bib-chernigovka.netdo.ru_download_docs_17459). A cell's border set
        // to nil or none draws nothing and takes no room (docx/external/poi/bug57031: SAS tables whose cells clear
        // their borders inside a 0.75 pt frame have columns as wide as their text and margins).
        double[]? edges = null;
        if (!sized && format.Layout != "fixed" && rows.SelectMany(r => r.Cells).All(c => c.Format.Width is not { Type: "dxa" or "pct" } cw || cw.Value <= 0))
        {
            var inside = Visible(format.Borders.InsideV);
            edges = new double[columns];
            for (var k = 0; k < columns; k++)
            {
                var single = rows.SelectMany(r => r.Cells).Where(c => c.Column == k && c.Format.GridSpan <= 1).ToList();
                edges[k] = single.Count == 0 ? Width(k == 0 ? outer.Left : inside) + Width(k == columns - 1 ? outer.Right : inside)
                    : single.Max(cell => Width(cell.CellBorders.Left ?? (k == 0 ? outer.Left : inside))
                                         + Width(cell.CellBorders.Right ?? (k == columns - 1 ? outer.Right : inside)));
            }
        }
        var grid = Grid(scope, table, rows, columns, available - extras - (edges?.Sum() ?? 0), sized ? (Width(outer.Left) + Width(outer.Right)) / 2 : 0, fields,
            gaps: sized ? gap * (columns + 1) : 0, widthBase: available);
        if (edges != null)
        {
            for (var k = 0; k < grid.Length && k < edges.Length; k++)
                grid[k] += edges[k];
        }
        return grid;
    }

    /// <summary>What a side of a floating table counts for the text beside it where nothing is said of its line.</summary>
    const double UnsaidLine = 0.75;

    /// <summary>See <see cref="TableBox.Beyond"/>.</summary>
    static (double Left, double Right) Unsaid(List<RowModel> rows, TableFormat format, int columns, double left, double right)
    {
        static double Half(BorderLine? line) => line == null ? UnsaidLine : Width(line) / 2;
        var (atLeft, atRight) = (left, right);
        foreach (var row in rows)
        {
            if (row.Cells.Count == 0)
                continue;
            if (row.Cells[0].Column == 0)
                atLeft = Math.Max(atLeft, Half(row.Cells[0].CellBorders.Left ?? format.Borders.Left));
            if (row.Cells[^1].Column + Math.Max(1, row.Cells[^1].Format.GridSpan) >= columns)
                atRight = Math.Max(atRight, Half(row.Cells[^1].CellBorders.Right ?? format.Borders.Right));
        }
        return (atLeft - left, atRight - right);
    }

    /// <summary>
    /// A table with cell spacing (w:tblCellSpacing, measured with docx/local/tbl-features): the table's frame, twice
    /// the spacing, then the cells, each with its own borders, twice the spacing apart; text starts after a cell's
    /// whole border and its margin.
    /// </summary>
    TableBox Spaced(Scope scope, TableModel table, List<RowModel> rows, int columns, CellModel?[,] at, double available, double spacing, PageFields? fields,
        Dictionary<CellModel, (string? Before, string? After)> neighbors, Dictionary<CellModel, (int Row, CellModel Cell)> origin,
        Dictionary<CellModel, int> span)
    {
        var format = table.Format;
        var gap = 2 * spacing;
        BorderLine? Visible(BorderLine? b) => b is { Visible: true } ? b : null;
        var outer = (Top: Visible(format.Borders.Top), Left: Visible(format.Borders.Left), Bottom: Visible(format.Borders.Bottom), Right: Visible(format.Borders.Right));
        var sized = format.Width is { Type: "dxa" or "pct" } tw && tw.Value > 0;
        var grid = SpacedGrid(scope, table, rows, columns, available, spacing, fields);
        var x = new double[grid.Length + 1];
        for (var k = 0; k < grid.Length; k++)
            x[k + 1] = x[k] + grid[k];
        var left0 = Width(outer.Left) / 2 + gap;
        // A fixed table's grid columns hold the gaps between its cells (docx/external/libreoffice/extras-ooxmlexport/
        // tdf123104: cells 1.5 pt narrower than their grid columns, the table as wide as its grid), one of a width of
        // its own takes them from that width as autofit tables do (measured with docx/local/tsl-12, -14, -15: 300 pt
        // with spacing of 2 pt between the frame's lines' middles, cells of 143.9 pt).
        var gridHoldsGaps = format.Layout == "fixed" && !sized;
        double CellX(int k) => left0 + x[k] + (gridHoldsGaps ? 0 : k * gap);
        var tableWidth = CellX(columns) - gap + gap + Width(outer.Right) / 2;
        // Before Word 2013 the first cell's text stands at the indent, the table's frame, gap, the cell's line (half of
        // it without a gap) and its margin left of it, as at tables without spacing; without an indent the frame's line
        // is centred on the column's edge (measured with docx/local/tsl-12, tsl-14: tblInd 720 and 0 with spacing 0 and
        // 40 twips and margins of 5.4 pt put the text at them, without an indent the frame's line about the margin;
        // tsl-15 at them; docx/local/hk-*s; docx/external/libreoffice/core-layout/floattable-del-empty).
        var firstCell = rows.Count > 0 && rows[0].Cells.Count > 0 ? rows[0].Cells[0] : null;
        var legacyInset = firstCell == null ? 0
            : Width(outer.Left) + gap + Width(firstCell.CellBorders.Left ?? format.Borders.Left) / 2 + Margins(rows[0], firstCell, format).Left;
        var origin0 = format.Justification switch
        {
            "center" => (available - tableWidth) / 2,
            "right" or "end" => available - tableWidth,
            _ when Legacy(scope) => format.Indent is { } legacyIndent ? legacyIndent - legacyInset : -Width(outer.Left) / 2,
            _ => format.Indent ?? 0,
        };
        Keep(scope.Room, format.Justification, x, ref origin0, ref tableWidth);
        var frameTop = Width(outer.Top) + gap;
        var lastCell = rows.Count > 0 && rows[0].Cells.Count > 0 ? rows[0].Cells[^1] : null;
        var box = new TableBox
        {
            Left = origin0, Width = tableWidth, Room = scope.Room, Frame = outer, ContinuationTop = Width(outer.Top) + spacing,
            TextInsets = (legacyInset, lastCell == null ? 0
                : Width(outer.Right) + gap + Width(lastCell.CellBorders.Right ?? format.Borders.Right) / 2 + Margins(rows[0], lastCell, format).Right),
            Beyond = (format.Borders.Left == null ? UnsaidLine : 0, format.Borders.Right == null ? UnsaidLine : 0),
        };
        // The cells laid out row by row and the rows' heights; a cell merged down (w:vMerge) counts in the last of its
        // rows, which grows where they are lower together, and the cells it continues in draw nothing (measured with
        // docx/external/poi/bug57031: a SAS table's two-line heading merged over two header rows of one line).
        var allParts = new List<List<(CellModel Cell, CellContent Content, double Left, double Right, BorderSet Borders, (double Top, double Left, double Bottom, double Right) Margins)>>();
        var heights = new double[rows.Count];
        var cellHeights = new Dictionary<CellModel, double>();
        for (var r = 0; r < rows.Count; r++)
        {
            var row = rows[r];
            var height = 0.0;
            var parts = new List<(CellModel Cell, CellContent Content, double Left, double Right, BorderSet Borders, (double Top, double Left, double Bottom, double Right) Margins)>();
            foreach (var cell in row.Cells)
            {
                if (origin.ContainsKey(cell))
                    continue;
                var c0 = Math.Min(cell.Column, columns);
                var c1 = Math.Min(cell.Column + cell.Format.GridSpan, columns);
                var left = CellX(c0);
                var right = CellX(c1) - gap;
                // A cell's own borders, else the table's inside lines between cells and its sides at the edges.
                var borders = new BorderSet
                {
                    Top = cell.CellBorders.Top ?? (r == 0 ? format.Borders.Top : format.Borders.InsideH) ?? format.Borders.InsideH,
                    Bottom = cell.CellBorders.Bottom ?? (r == rows.Count - 1 ? format.Borders.Bottom : format.Borders.InsideH) ?? format.Borders.InsideH,
                    Left = cell.CellBorders.Left ?? (c0 == 0 ? format.Borders.Left : format.Borders.InsideV) ?? format.Borders.InsideV,
                    Right = cell.CellBorders.Right ?? (c1 == columns ? format.Borders.Right : format.Borders.InsideV) ?? format.Borders.InsideV,
                };
                var margins = Margins(row, cell, format);
                // Without a gap between them the cells' text stands half their side lines in, as in tables without spacing
                // (measured with docx/local/tsl-12, -14, -15: spacing 0 puts the text 0.24 pt further left than 2 pt do).
                var lineShare = gap > 0 ? 1 : 0.5;
                var textLeft = left + Width(borders.Left) * lineShare + margins.Left;
                var textRight = right - Width(borders.Right) * lineShare - margins.Right;
                var content = Content(scope with { Room = null, CellInside = (-margins.Left, textRight - textLeft + margins.Right) }, cell, Math.Max(1, textRight - textLeft), fields,
                    neighbors.GetValueOrDefault(cell, (NoParagraph, NoParagraph)), textLeft - left, Shading.Color(cell.Format.Shading));
                parts.Add((cell, content with { Left = textLeft, Width = Math.Max(1, textRight - textLeft) }, left, right, borders, margins));
                cellHeights[cell] = Width(borders.Top) + margins.Top + content.Height + margins.Bottom + Width(borders.Bottom);
                if (!span.ContainsKey(cell))
                    height = Math.Max(height, cellHeights[cell]);
            }
            // An at-least height lies between the row's largest top and bottom margins, as in tables without spacing
            // (tdf123104: a row of 49.5 pt at least with margins of 3.75 pt 57 pt high).
            if (row.Format.Height is { } h && h > 0)
                height = row.Format.HeightRule == "exact" ? h
                    : Math.Max(height, h + (row.Cells.Count == 0 ? 0 : row.Cells.Max(c => Margins(row, c, format).Top) + row.Cells.Max(c => Margins(row, c, format).Bottom)));
            heights[r] = height;
            allParts.Add(parts);
        }
        foreach (var (cell, rowsSpanned) in span)
        {
            var r0 = rows.FindIndex(row => row.Cells.Contains(cell));
            if (r0 < 0 || !cellHeights.TryGetValue(cell, out var needed))
                continue;
            var last = Math.Min(rows.Count - 1, r0 + rowsSpanned - 1);
            var have = 0.0;
            for (var k = r0; k <= last; k++)
                have += heights[k] + (k > r0 ? gap : 0);
            if (needed > have && rows[last].Format.HeightRule != "exact")
                heights[last] += needed - have;
        }
        for (var r = 0; r < rows.Count; r++)
        {
            var row = rows[r];
            // Rows split where they may, as other tables' rows, unless their cells' frames (borders, shading) would
            // have to (docx/external/poi/drawing: a borderless table with cell spacing 0 holding a whole column).
            var specified = row.Format.Height is { } rh && rh > 0 ? rh : 0;
            var rowBox = new RowBox
            {
                Header = row.Format.Header, CantSplit = row.Format.CantSplit,
                Exact = specified > 0 && row.Format.HeightRule == "exact", Least = row.Format.HeightRule == "exact" ? 0 : specified,
            };
            var rowHeight = heights[r];
            rowBox.Height = (r == 0 ? frameTop : 0) + rowHeight + gap;
            var top0 = r == 0 ? frameTop : 0;
            foreach (var (cell, content, left, right, borders, margins) in allParts[r])
            {
                // A cell merged down reaches over its rows and the gaps between them.
                var rowsSpanned = span.GetValueOrDefault(cell, 1);
                var height = rowHeight;
                for (var k = r + 1; k < Math.Min(rows.Count, r + rowsSpanned); k++)
                    height += gap + heights[k];
                if (Shading.Color(cell.Format.Shading) is { } fill)
                    rowBox.Frames.Add(new FillRect(origin0 + left, top0, right - left, height, fill));
                foreach (var (line, side, rect) in new[]
                {
                    (borders.Top, "top", new FillRect(origin0 + left, top0, right - left, Width(borders.Top), RgbColor.Black)),
                    (borders.Bottom, "bottom", new FillRect(origin0 + left, top0 + height - Width(borders.Bottom), right - left, Width(borders.Bottom), RgbColor.Black)),
                    (borders.Left, "left", new FillRect(origin0 + left, top0, Width(borders.Left), height, RgbColor.Black)),
                    (borders.Right, "right", new FillRect(origin0 + right - Width(borders.Right), top0, Width(borders.Right), height, RgbColor.Black)),
                })
                {
                    if (line is { Visible: true })
                        rowBox.Frames.Add(rect with { Color = line.ColorOf(side, cell: true) });
                }
                var part = new CellPart { ContentTop = top0 + Width(borders.Top) + margins.Top, BottomMargin = margins.Bottom, Span = rowsSpanned };
                // Vertical alignment in the cell, as in tables without spacing (docx/external/poi/
                // bib-chernigovka.netdo.ru_download_docs_17459: dates centered beside two lines of text).
                var free = height - Width(borders.Top) - margins.Top - (content.Reach ?? content.Height) - margins.Bottom - Width(borders.Bottom);
                var lowered = cell.Format.VerticalAlign switch
                {
                    "center" => Math.Max(0, free) / 2,
                    "bottom" => Math.Max(0, free),
                    _ => 0,
                };
                var contentTop = part.ContentTop + lowered;
                foreach (var line in content.Lines)
                    part.Lines.Add(line with { Left = origin0 + content.Left + line.Left, Top = contentTop - lowered + content.Lowering(line, lowered) + line.Top });
                foreach (var nested in content.Fills)
                    part.Fills.Add(nested with { X = origin0 + content.Left + nested.X, Y = contentTop - lowered + content.Lowering(nested, lowered) + nested.Y });
                foreach (var stroke in content.Strokes)
                    part.Strokes.Add(stroke.Offset(origin0 + content.Left, contentTop - lowered + content.Lowering(stroke, lowered)));
                foreach (var anchor in content.Anchors)
                {
                    var moved = anchor.Offset(origin0 + content.Left, contentTop);
                    if (!InCell(anchor.Anchor.Anchor) && anchor.Anchor.Anchor.Element(Docx.Drawings.Wp + "positionH")?.Element(Docx.Drawings.Wp + "align") == null)
                    {
                        part.Anchors.Add(moved);
                        continue;
                    }
                    part.Anchors.Add(moved with
                    {
                        Text = moved.Text ?? (origin0 + content.Left, content.Width),
                        Cell = moved.Cell ?? (origin0 + left + Width(borders.Left), right - left - Width(borders.Left) - Width(borders.Right)),
                        Content = moved.Content ?? (part.ContentTop, Math.Max(0, height - part.ContentTop + top0 - margins.Bottom - Width(borders.Bottom))),
                        Inside = moved.Inside ?? (origin0 + left + Width(borders.Left), origin0 + right - Width(borders.Right)),
                    });
                }
                rowBox.Cells.Add(part);
            }
            box.Rows.Add(rowBox);
        }
        // The frame's bottom below the last row.
        if (box.Rows.Count > 0)
            box.Rows[^1].BottomBorderWidth = Width(outer.Bottom);
        return box;
    }

    /// <summary>The space a border takes across: all its strokes and gaps.</summary>
    static double Width(BorderLine? line) => line is { Visible: true } ? line.Total : 0;

    /// <summary>
    /// The strokes of a line with their colors: embossed and engraved lines in their shades top to bottom and left to
    /// right on every side (see BorderLine.Shades); others all in the line's color.
    /// </summary>
    internal static IEnumerable<(double Offset, double Width, RgbColor Color)> Painted(BorderLine line)
    {
        if (line.Style is "threeDEmboss" or "threeDEngrave")
        {
            var shades = line.Shades();
            var k = 0;
            foreach (var (offset, width) in Stripes(line))
                yield return (offset, width, shades[Math.Min(k++, 2)]);
            yield break;
        }
        foreach (var (offset, width) in Stripes(line))
            yield return (offset, width, line.Color);
    }

    /// <summary>
    /// A border's strokes across its total width: one for single and thick lines, two for double (line, gap, line),
    /// three for triple; thin and thick lines with 0.75 pt for thin lines and small gaps (measured with
    /// docx/local/tbl-features).
    /// </summary>
    internal static IEnumerable<(double Offset, double Width)> Stripes(BorderLine line)
    {
        var w = line.Width;
        // Lines thinner than Word's thinnest are drawn a quarter of a point wide, or they would not be seen.
        static (double, double) Seen(double from, double width) => width < 0.12 ? (from + width / 2 - 0.125, 0.25) : (from, width);
        if (line.Strokes is { } said)
        {
            yield return Seen(0, said.First);
            yield return Seen(said.First + said.Gap, said.Second);
            yield break;
        }
        if (w is > 0 and < 0.12 && line.Style is not ("double" or "triple"))
        {
            yield return Seen(0, w);
            yield break;
        }
        switch (line.Style)
        {
            // Embossed and engraved lines: a thin line, the line at the width and a thin line (BorderLine.Thin).
            case "threeDEmboss" or "threeDEngrave":
                yield return (0, line.Thin);
                yield return (line.Thin, w);
                yield return (line.Thin + w, line.Thin);
                break;
            case "double":
                yield return (0, w);
                yield return (2 * w, w);
                break;
            case "triple":
                yield return (0, w);
                yield return (2 * w, w);
                yield return (4 * w, w);
                break;
            // Top to bottom and left to right on every side, as Word draws them (measured with docx/local/
            // tblcompound-24, -12, as page borders): thin lines and small gaps 0.75 pt, medium ones half the width,
            // large gaps the width with 1.5 pt lines beside them.
            case "thinThickSmallGap":
                yield return (0, w);
                yield return (w + 0.75, 0.75);
                break;
            case "thickThinSmallGap":
                yield return (0, 0.75);
                yield return (1.5, w);
                break;
            case "thinThickMediumGap":
                yield return (0, w);
                yield return (1.5 * w, w / 2);
                break;
            case "thickThinMediumGap":
                yield return (0, w / 2);
                yield return (w, w);
                break;
            case "thinThickLargeGap":
                yield return (0, 1.5);
                yield return (1.5 + w, 0.75);
                break;
            case "thickThinLargeGap":
                yield return (0, 0.75);
                yield return (0.75 + w, 1.5);
                break;
            case "thinThickThinSmallGap":
                yield return (0, 0.75);
                yield return (1.5, w);
                yield return (w + 2.25, 0.75);
                break;
            case "thinThickThinMediumGap":
                yield return (0, w / 2);
                yield return (w, w);
                yield return (2.5 * w, w / 2);
                break;
            case "thinThickThinLargeGap":
                yield return (0, 0.75);
                yield return (0.75 + w, 1.5);
                yield return (2.25 + 2 * w, 0.75);
                break;
            default:
                yield return (0, w);
                break;
        }
    }

    /// <summary>The SVG dash pattern of dotted and dashed borders, or null for solid ones.</summary>
    static string? Dash(BorderLine line)
    {
        var w = Math.Max(0.25, line.Width);
        return line.Style switch
        {
            "dotted" => $"{Units.Css(w)} {Units.Css(w)}",
            "dashed" or "dashSmallGap" => $"{Units.Css(3 * w)} {Units.Css(line.Style == "dashed" ? 3 * w : w)}",
            "dotDash" or "dashDotStroked" => $"{Units.Css(3 * w)} {Units.Css(w)} {Units.Css(w)} {Units.Css(w)}",
            "dotDotDash" => $"{Units.Css(3 * w)} {Units.Css(w)} {Units.Css(w)} {Units.Css(w)} {Units.Css(w)} {Units.Css(w)}",
            _ => null,
        };
    }

    /// <summary>A horizontal border as rectangles (solid lines) or strokes (dotted and dashed lines).</summary>
    static void Horizontal(BorderLine line, double left, double width, double y, List<FillRect> rects, List<Stroke> strokes)
    {
        foreach (var (offset, thickness, color) in Painted(line))
        {
            if (Dash(line) is { } dash)
                strokes.Add(new Stroke(left, y + offset + thickness / 2, left + width, y + offset + thickness / 2, thickness, color, dash));
            else
                rects.Add(new FillRect(left, y + offset, width, thickness, color) { Reach = 1.5 * thickness });
        }
    }

    /// <summary>
    /// How a table's cells stand on its grid: which cell has each place, where a vertical merge begins and how many rows it spans, and the
    /// lines where cells meet, with those that lie in the margin of the row below and those cells merged vertically cover.
    /// </summary>
    /// <param name="open">Whether the table is one of an OpenDocument text (see BorderLine.Joint).</param>
    internal static (CellModel?[,] At, Dictionary<CellModel, (int Row, CellModel Cell)> Origin, Dictionary<CellModel, int> Span, BorderLine?[,] Horizontal, BorderLine?[,] Covered, bool[,] InMargin, BorderLine?[,] Vertical)
        Meeting(TableFormat format, List<RowModel> rows, int columns, bool open)
    {
        // Every cell's place in the grid and the rows a vertical merge spans.
        var at = new CellModel?[rows.Count, columns];
        for (var r = 0; r < rows.Count; r++)
        {
            foreach (var cell in rows[r].Cells)
            {
                for (var k = cell.Column; k < Math.Min(columns, cell.Column + cell.Format.GridSpan); k++)
                    at[r, k] = cell;
            }
        }
        var origin = new Dictionary<CellModel, (int Row, CellModel Cell)>();
        var span = new Dictionary<CellModel, int>();
        for (var r = 1; r < rows.Count; r++)
        {
            foreach (var cell in rows[r].Cells)
            {
                if (cell.MergedAbove && cell.Column < columns && at[r - 1, cell.Column] is { } above)
                {
                    (int Row, CellModel Cell) start = origin.TryGetValue(above, out var o) ? o : (r - 1, above);
                    origin[cell] = start;
                    span[start.Cell] = r - start.Row + 1;
                }
            }
        }
        CellModel? Owner(CellModel? cell) => cell != null && origin.TryGetValue(cell, out var o) ? o.Cell : cell;

        // Borders: for each row boundary (0 … rows) and grid column the horizontal line, for each row and grid line
        // the vertical one; a cell's own border wins over the table's, two cells' borders are resolved by weight.
        var horizontal = new BorderLine?[rows.Count + 1, columns];
        // The lines cells merged vertically would have between their rows: not drawn, but the row below stands as far down
        // as if they were (measured with a 2.25 pt bottom or top border of a merge's inner cells and an inside line of the
        // table that thick: the row below 1.75 pt lower than below lines of 0.5 pt, in modes 14 and 15).
        var covered = new BorderLine?[rows.Count + 1, columns];
        // Where the line at a row's top lies in the row's top margin, taking room only as far as it is wider: where
        // only the cell above brings it with its bottom border, the row's own cells and the table bringing none
        // (measured with docx/local/cellhlines, cellhlines2: rows of cells with bottom borders alone are their content
        // and margins high, with top borders or the table's inside lines a line higher; a 3 pt line above margins of
        // 2.75 pt takes 0.25 pt, a 0.5 pt one above none 0.5 pt; docx/external/libreoffice/core-layout/rtl-table).
        var inMargin = new bool[rows.Count + 1, columns];
        var vertical = new BorderLine?[rows.Count, columns + 1];
        for (var r = 0; r <= rows.Count; r++)
        {
            for (var k = 0; k < columns; k++)
            {
                var above = r > 0 ? Owner(at[r - 1, k]) : null;
                var below = r < rows.Count ? Owner(at[r, k]) : null;
                // Inside a vertical merge there is no line, nor where no cell is (rows that skip grid columns).
                if (above == below)
                {
                    if (above != null && !open)
                        covered[r, k] = Edge(at[r - 1, k]?.CellBorders.Bottom, at[r, k]?.CellBorders.Top, TableBorder(rows[r], format, b => b.InsideH), true,
                            TableBorder(rows[r - 1], format, b => b.InsideH));
                    continue;
                }
                // The table's top and bottom lines at its first row's top and its last row's bottom only; between rows the
                // inside line, also where a cell has none above or below it (w:gridBefore, w:gridAfter; measured with
                // docx/local/gaf-1: 0.5 pt inside lines below and above the cells a row leaves out, 3 pt outer lines;
                // docx/external/libreoffice/extras-ooxmlexport/tdf134609_gridAfter).
                var tableLine = r == 0 ? TableBorder(rows[0], format, b => b.Top)
                    : r == rows.Count ? TableBorder(rows[r - 1], format, b => b.Bottom)
                    : TableBorder(rows[below != null ? r : r - 1], format, b => b.InsideH);
                // Between rows each cell brings its own row's inside line, the row's exceptions over the table's
                // (measured with docx/local/rowex: a row whose w:tblPrEx makes the inside lines red and double has
                // them above and below it; docx/external/powertools/RP/RP033-Table-Prop-Ex-Change).
                var aboveLine = above != null && below != null ? TableBorder(rows[r - 1], format, b => b.InsideH) : tableLine;
                // A merge's bottom line is its last row's cell's (docx/external/libreoffice/extras-ooxmlexport/
                // tdf132898_missingBorder: a bottom border set on the last cell of a vertical merge alone).
                var last = r > 0 ? at[r - 1, k] ?? above : above;
                horizontal[r, k] = Edge(last?.CellBorders.Bottom, below?.CellBorders.Top, tableLine, above != null && below != null, aboveLine, open);
                inMargin[r, k] = above != null && below != null && below.CellBorders.Top == null && tableLine is not { Visible: true };
            }
        }
        for (var r = 0; r < rows.Count; r++)
        {
            for (var k = 0; k <= columns; k++)
            {
                var left = k > 0 ? at[r, k - 1] : null;
                var right = k < columns ? at[r, k] : null;
                if (left == right)
                    continue;
                var tableLine = k == 0 || left == null ? TableBorder(rows[r], format, b => b.Left)
                    : k == columns || right == null ? TableBorder(rows[r], format, b => b.Right)
                    : TableBorder(rows[r], format, b => b.InsideV);
                // Each row of a vertical merge takes its side lines from its own cell (tdf132898_extraBorder: a 5 pt right
                // border set on the merge's continuing cells drawn beside them).
                vertical[r, k] = Edge(left?.CellBorders.Right, right?.CellBorders.Left, tableLine, left != null && right != null, open: open);
            }
        }
        return (at, origin, span, horizontal, covered, inMargin, vertical);
    }

    /// <summary>
    /// The line where two cells meet (measured with docx/local/nilborder-* and rowborder-k, -l): each side brings its
    /// cell's own border, else the table's, and nothing where it is nil or none, so the other side's line still shows
    /// (a row of nil sides below a bottom line keeps it, and its room); two lines are resolved by weight, style and
    /// color (MS-OI29500 17.4.66), a table's thick inside line over a cell's own thin one too. At the table's edge,
    /// where one cell meets none, its own border wins over the table's.
    /// </summary>
    static BorderLine? Edge(BorderLine? a, BorderLine? b, BorderLine? table, bool inside, BorderLine? tableOfA = null, bool open = false)
    {
        if (!inside)
            return a != null || b != null ? BorderLine.Resolve(a, b) : table;
        static BorderLine? Side(BorderLine? own, BorderLine? table) => (own ?? table) is { Visible: true } line ? line : null;
        var (first, second) = (Side(a, tableOfA ?? table), Side(b, table));
        return open ? BorderLine.Joint(first, second) : BorderLine.Resolve(first, second);
    }

    /// <summary>A table border of a row: the row's exceptions over the table's.</summary>
    static BorderLine? TableBorder(RowModel row, TableFormat format, Func<BorderSet, BorderLine?> side) =>
        (row.BorderExceptions != null ? side(row.BorderExceptions) : null) ?? side(format.Borders);

    /// <summary>A cell's margins: its own over the row's exceptions over the table's.</summary>
    internal static (double Top, double Left, double Bottom, double Right) Margins(RowModel row, CellModel cell, TableFormat format)
    {
        var m = format.Margins.Overlay(row.MarginExceptions).Overlay(cell.Format.Margins);
        var side = format.Styled ? 0 : DefaultMargin;
        return (m.Top ?? 0, m.Left ?? side, m.Bottom ?? 0, m.Right ?? side);
    }

    /// <summary>Column widths: the saved grid for fixed tables, Word's autofit for the others.</summary>
    /// <param name="vertical">The vertical lines where cells meet.</param>
    double[] Grid(Scope scope, TableModel table, List<RowModel> rows, int columns, BorderLine?[,] vertical, double available, PageFields? fields)
    {
        var format = table.Format;
        var allowance = rows.Count > 0 ? (Width(vertical[0, 0]) + Width(vertical[0, columns])) / 2 : 0;
        // Older modes let a table as wide as its column end its last cell's text at the column's right edge, the
        // cell's margin and the line's middle beyond it, as its first cell's text begins at the indent (measured with
        // docx/local/tw-12-*, tw-14-*: margins of 0.5 and 8.5 pt reach 0.5 and 8.5 pt past the right margin, in mode 15
        // none; docx/external/libreoffice/core-ooxml-pass/fdo78904_fileHang: 432 pt between the margins, 440.7 pt).
        var reach = 0.0;
        if (Legacy(scope) && format.Justification is not ("center" or "right" or "end") && rows.Count > 0 && rows[0].Cells.Count > 0)
        {
            var firstLeft = Margins(rows[0], rows[0].Cells[0], format).Left;
            reach = allowance + Margins(rows[0], rows[0].Cells[^1], format).Right
                + (format.Indent == null ? 0 : Math.Max(firstLeft, Width(vertical[0, 0]) / 2));
        }
        // A centered or right-aligned one of automatic width by both its outer cell margins, its first cell's text at
        // the left margin and its last cell's at the right one (measured with docx/local/tac-14: cells of 2 × 6000
        // twips centered or right aligned span the column and both margins of 5.4 or 10 pt, tac-15 the column;
        // docx/external/libreoffice/extras-ooxmlexport/tdf79329); one of 100 % stays the column's width
        // (extras-ooxmlexport/sdt-company-multipara).
        else if (Legacy(scope) && !format.BidiVisual && format.Justification is "center" or "right" or "end" && format.Width is not { Type: "dxa" or "pct", Value: > 0 }
            && rows.Count > 0 && rows[0].Cells.Count > 0)
            reach = allowance + Margins(rows[0], rows[0].Cells[0], format).Left + Margins(rows[0], rows[0].Cells[^1], format).Right;
        // A percentage width is of the column's width, whatever the indent (measured with docx/local/tpi-1 to tpi-6:
        // 100 % indented -15.9 or 36 pt is 450.8 pt wide, in modes 14 and 15; docx/external/poi/bug65649).
        return Grid(scope, table, rows, columns, available - (format.Justification is "center" or "right" or "end" ? 0 : format.Indent ?? 0), allowance, fields,
            widthBase: available, lines: vertical, reach: reach);
    }

    /// <param name="allowance">What the outer vertical lines take of the available width.</param>
    /// <param name="gaps">What cell spacing takes of a table's own width (twice the spacing beside every cell).</param>
    /// <param name="widthBase">What a percentage width is of, where not the available width.</param>
    /// <param name="lines">The vertical lines of the rows (row, grid line), whose halves count where they are wider
    /// than the cells' margins beside them; none for tables with cell spacing.</param>
    double[] Grid(Scope scope, TableModel table, List<RowModel> rows, int columns, double available, double allowance, PageFields? fields,
        double gaps = 0, double? widthBase = null, BorderLine?[,]? lines = null, double reach = 0)
    {
        var grid = new double[columns];
        for (var k = 0; k < columns; k++)
            grid[k] = k < table.Grid.Count ? table.Grid[k] : 0;
        // An autofit table whose grid lists fewer columns than its rows use lays each row out by its cells' widths from
        // the left, a grid line where the first row ending a cell there puts it, the last where the widest row ends,
        // the other rows' last cells stretched to it (Word's PDF of docx/external/libreoffice/extras-ooxmlexport/
        // tdf59274: a grid of 4 columns for spans of 11, rows of 7348, 3016 and 9048 twips all 9048 wide, their inner
        // lines where their cells end); one without a grid lays its columns out by their content (LibreOffice's
        // writerfilter-dmapper/floattable-then-table).
        if (table.Format.Layout != "fixed" && columns > 0 && rows.Count > 0 && table.Grid.Count is > 0 and var listed && listed < columns
            && Edges(table, columns, available) is { } edges)
            return Scaled(edges);
        if (table.Format.Layout != "fixed" && columns > 0 && rows.Count > 0)
            return Autofit(scope, table, rows, columns, available + reach, allowance, fields, Target(scope, table, rows, widthBase ?? available, allowance, gaps, lines), lines);
        if (grid.All(w => w > 0))
        {
            // Grid columns that no row reaches take nothing of a width of the table's own (measured with docx/local/
            // tug-1 to tug-4: rows of one cell in a grid of three fill 9072 twips, rows of two share them, a row of
            // all three keeps the grid; docx/external/libreoffice/extras-mailmerge/grabbagtest).
            var reached = rows.Count == 0 ? columns
                : rows.Max(r => (r.Cells.Count == 0 ? r.Format.GridBefore : r.Cells.Max(c => c.Column + c.Format.GridSpan)) + r.Format.GridAfter);
            if (reached > 0 && reached < columns && Target(scope, table, rows, widthBase ?? available, allowance, gaps, lines) != null)
            {
                for (var k = reached; k < columns; k++)
                    grid[k] = 0;
            }
            return Scaled(grid);
        }
        // A grid that lists fewer columns than the rows use is not the table's: Word builds it from the cells' widths,
        // those of one column first, then what the spanning cells leave to theirs (Word's PDF of docx/external/
        // libreoffice/extras-ooxmlimport/n780645: grid columns of 2029 and 7469 twips for a row of two cells, the second
        // spanning four, and a row of five cells of 2029, 3589, 1530, 989 and 1361, which make the grid).
        if (table.Grid.Count < columns)
        {
            var built = new double[columns];
            foreach (var single in new[] { true, false })
            {
                foreach (var cell in table.Rows.SelectMany(r => r.Cells))
                {
                    if (single != cell.Format.GridSpan <= 1 || cell.Format.Width?.Resolve(available) is not { } w || w <= 0 || cell.Column >= columns)
                        continue;
                    var end = Math.Min(columns, cell.Column + cell.Format.GridSpan);
                    var open = Enumerable.Range(cell.Column, end - cell.Column).Where(k => built[k] <= 0).ToList();
                    var rest = w - Enumerable.Range(cell.Column, end - cell.Column).Sum(k => built[k]);
                    if (open.Count > 0 && rest > 0)
                        open.ForEach(k => built[k] = rest / open.Count);
                }
            }
            if (built.All(w => w > 0))
                return Scaled(built);
        }
        // From the first row's cell widths.
        foreach (var row in table.Rows)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.Format.Width?.Resolve(available) is { } w && w > 0 && cell.Column < columns && grid[cell.Column] <= 0)
                {
                    for (var k = cell.Column; k < Math.Min(columns, cell.Column + cell.Format.GridSpan); k++)
                        grid[k] = w / cell.Format.GridSpan;
                }
            }
        }
        var missing = grid.Count(w => w <= 0);
        if (missing > 0)
        {
            var share = Math.Max(10, (available - grid.Where(w => w > 0).Sum()) / missing);
            for (var k = 0; k < columns; k++)
                if (grid[k] <= 0) grid[k] = share;
        }
        return Scaled(grid);

        // A fixed table with a width of its own stretches or shrinks its grid to it in proportion, whatever its cells
        // say (measured with docx/local/tblwidth-15 and -14: percentages and points, wider and narrower than the grid);
        // a nested one wider than its cell's text shrinks to it with its outer lines' halves (measured with
        // docx/local/np-5: a grid of 400 pt in a cell of 200 pt with margins of 5.4 pt from the text's left to its right
        // edge; docx/external/libreoffice/writerfilter-dmapper/floattable-nested-3tables, found by agent BE).
        double[] Scaled(double[] widths)
        {
            var sum = widths.Sum();
            if (Target(scope, table, rows, widthBase ?? available, allowance, gaps, lines) is { } target && sum > 0)
                return widths.Select(w => w * target / sum).ToArray();
            if (scope.Nested && sum > 0 && sum + allowance > available + 0.01 && available - allowance > 0)
                return widths.Select(w => w * (available - allowance) / sum).ToArray();
            return widths;
        }
    }

    /// <summary>
    /// A table's column widths as far as the document says them, without setting any text: the saved grid, which is what Word last came to, else
    /// the cells' own widths, else equal shares; as wide as the table asks for where its columns are fixed.
    /// </summary>
    internal static double[] Columns(TableModel table, List<RowModel> rows, int columns, double available)
    {
        var grid = Enumerable.Range(0, columns).Select(k => k < table.Grid.Count ? Math.Max(0, table.Grid[k]) : 0).ToArray();
        if (table.Grid.Count < columns && Edges(table, columns, available) is { } edges)
            grid = edges;
        foreach (var cell in rows.SelectMany(r => r.Cells))
        {
            if (cell.Format.GridSpan == 1 && cell.Column < columns && grid[cell.Column] <= 0 && cell.Format.Width?.Resolve(available) is > 0 and var own)
                grid[cell.Column] = own;
        }
        if (grid.Count(w => w <= 0) is > 0 and var missing)
        {
            var share = Math.Max(10, (available - grid.Sum()) / missing);
            grid = [.. grid.Select(w => w > 0 ? w : share)];
        }
        var asked = table.Format.Width is { Type: "dxa" or "pct" } width ? width.Resolve(available) : null;
        return table.Format.Layout == "fixed" && asked is > 0 ? [.. grid.Select(w => w * asked.Value / grid.Sum())] : grid;
    }

    /// <summary>
    /// Grid columns from the rows' cell widths laid end to end from the left (see Grid): each line where the first row
    /// ending a cell there puts it, the last where the widest row ends, lines no row ends a cell at shared out between
    /// their neighbours; null where a row has a cell without a width or columns before its cells.
    /// </summary>
    static double[]? Edges(TableModel table, int columns, double available)
    {
        var bounds = new double?[columns + 1];
        bounds[0] = 0;
        var end = 0.0;
        foreach (var row in table.Rows)
        {
            if (row.Format.GridBefore > 0)
                return null;
            var x = 0.0;
            foreach (var cell in row.Cells)
            {
                if (cell.Format.Width?.Resolve(available) is not { } w || w <= 0 || cell.Column + cell.Format.GridSpan > columns)
                    return null;
                x += w;
                var at = cell.Column + cell.Format.GridSpan;
                if (at < columns)
                    bounds[at] ??= x;
            }
            end = Math.Max(end, x);
        }
        bounds[columns] = end;
        var widths = new double[columns];
        var previous = 0.0;
        for (var k = 1; k <= columns; k++)
        {
            if (bounds[k] is not { } line)
            {
                var next = k + 1;
                while (bounds[next] == null)
                    next++;
                line = previous + (bounds[next]!.Value - previous) / (next - k + 1);
            }
            line = Math.Max(line, previous);
            bounds[k] = line;
            widths[k - 1] = line - previous;
            previous = line;
        }
        return widths;
    }

    /// <summary>
    /// The width a table asks for (w:tblW in points or percent of the available width) for its grid, or null. A width
    /// in points lies between the outer lines' middles, also with cell spacing (whose gaps it holds); a percentage
    /// between their outer edges, before Word 2013 (compatibility mode below 15) between the middles, of the available
    /// width and the first cell's and the last cell's margins together (measured with docx/local/tblwidth-15, -14,
    /// tblwidth2-15, -14 and compat14-tables).
    /// </summary>
    double? Target(Scope scope, TableModel table, List<RowModel> rows, double available, double allowance, double gaps, BorderLine?[,]? lines = null)
    {
        var format = table.Format;
        if (format.Width is not { Type: "dxa" or "pct" } w || w.Resolve(available) is not { } tw || tw <= 0)
            return null;
        var target = tw - gaps;
        if (w.Type != "pct")
            return target;
        // From Word 2013 on the percentage is of the available width less the outer lines' share, which then come on top
        // (measured with docx/local/tpw-15: 40 % and 50 % of 451.3 pt with outer lines of 0.5, 3 and 6 pt are 180.87,
        // 182.31, 184.11, 225.87, 227.07 and 228.63 pt between their outer edges; LibreOffice's core-unocore/
        // floattable-split, core-frmedt/floating-table-caption: 40 % with 3 pt lines).
        if (!Legacy(scope))
            return (w.Resolve(available - allowance) ?? tw) - gaps;
        // Before Word 2013 the percentage is of the available width and those margins together (measured with
        // docx/local/tblwidth-14: 50 % of 451.3 pt with margins of 5.4 pt is 231.0 pt wide, not 236.4; pandoc/
        // golden/raw-blocks: 40 %), or half the outer line where that is wider (docx/local/tpw-14: 40 % and 50 % with
        // margins of 0.5 pt and outer lines of 0.5, 3 and 6 pt are 180.99, 181.71, 182.91, 226.23, 227.19 and 228.63 pt
        // between the lines' middles; docx/external/libreoffice/extras-ooxmlexport/tdf168988_grabbagDatePicker).
        if (rows.Count > 0 && rows[0].Cells.Count > 0)
        {
            var (first, last) = (rows[0].Cells[0], rows[0].Cells[^1]);
            var (leftLine, rightLine) = lines is { Length: > 0 } ? (Width(lines[0, 0]) / 2, Width(lines[0, lines.GetLength(1) - 1]) / 2) : (0, 0);
            var margins = Math.Max(Margins(rows[0], first, format).Left, leftLine) + Math.Max(Margins(rows[0], last, format).Right, rightLine);
            target = (w.Resolve(available + margins) ?? tw + margins) - gaps;
        }
        return target;
    }

    /// <summary>
    /// Word's autofit column widths (catalog: table.width; measured with docx/local/tbl-autofit and with 70 more tables in Courier New in
    /// modes 14 and 15, within 0.2 pt). What the columns ask for (see <see cref="Asked"/>) makes the width of a table without one of its
    /// own, as wide as its columns' maxima and shares want it, and no wider than the room. Every column has its minimum first. Of the
    /// rest the columns of a share get it, or where that is more than the others' minima leave, as much in the same proportion, those
    /// that need more than that their minimum, for which the others give up equal parts; then those of a fixed width theirs, or where
    /// they are too many as much of what they have over their minima; the others take what is left in proportion to what they have over
    /// their minima, or to their maxima where it is more than those. Where not even the minima fit, the contents shrink in proportion,
    /// the margins stay (docx/local/tblpic3, table G: pictures 200, 200 and 100 pt wide in cells preferring 150 pt take 180, 180 and
    /// 91 pt). A table narrower than its contents' minima grows to them, up to the width available (docx/local/tblover-14, -15: pictures
    /// of 200 and 250 pt make a table preferring 400 pt 450 pt wide, of 300 and 250 pt 468 pt, the width between the margins); one that
    /// prefers more than is available keeps its contents' minima, however wide it becomes (700 pt of pictures in a table preferring 500
    /// pt; docx/external/poi/bug59058).
    /// </summary>
    double[] Autofit(Scope scope, TableModel table, List<RowModel> rows, int columns, double available, double allowance, PageFields? fields, double? target,
        BorderLine?[,]? lines = null)
    {
        if (Preferring(scope, table, rows, columns, available, allowance, fields, target, lines) is { } preferring)
            return preferring;
        var room = available - allowance;
        var asked = Asking(scope, table, rows, columns, fields, lines);
        var least = asked.Min.Sum();
        var width = target is not { } wanted ? Math.Min(asked.Widest, room)
            : least <= wanted + 0.01 ? wanted
            : wanted > room + 0.01 ? least : Math.Min(least, room);
        // Columns with nothing in them, not even margins, take the table's width by its grid, else in equal shares (measured with
        // docx/local/twb-*: one empty cell of a table preferring 800 pt in the body, 400 pt in text boxes 200 pt wide, as wide as that and
        // centered; libreoffice/extras-ooxmlexport/n780563).
        if (target != null && asked.Max.Sum() <= 0 && !asked.Shared.Contains(true))
        {
            var grid = Enumerable.Range(0, columns).Select(k => k < table.Grid.Count ? Math.Max(0, table.Grid[k]) : 0).ToArray();
            return grid.Select(w => grid.Sum() > 0 ? width * w / grid.Sum() : width / columns).ToArray();
        }
        return asked.In(width);
    }

    /// <summary>
    /// What the columns of an autofit table ask for: the minimum their contents need, the maximum they would take, or the width in points
    /// their cells prefer (a fixed one), each with the margins, and the share of the table they prefer in percent, which goes before a
    /// width in points. Shares beyond the whole are cut, from the left.
    /// </summary>
    sealed class Asked(int columns)
    {
        public readonly double[] Min = new double[columns], Max = new double[columns], Margins = new double[columns], Share = new double[columns];
        public readonly bool[] Fixed = new bool[columns], Shared = new bool[columns];

        /// <summary>Which columns cells stand on: one that rows only leave out at their beginning or end has no width.</summary>
        public readonly bool[] Held = new bool[columns];

        /// <summary>How wide the table would be that gives every column what it asks for: also so wide that the shares are theirs.</summary>
        public double Widest
        {
            get
            {
                double widest = Max.Sum(), others = 0, shares = Share.Sum();
                for (var k = 0; k < columns; k++)
                {
                    if (!Shared[k])
                        others += Max[k];
                    else if (Max[k] > 0)
                        widest = Math.Max(widest, Share[k] > 0 ? Max[k] / Share[k] : double.PositiveInfinity);
                }
                return others <= 0 ? widest : Math.Max(widest, shares < 1 - 1e-6 ? others / (1 - shares) : double.PositiveInfinity);
            }
        }

        /// <summary>The columns of a table of a width (see Autofit).</summary>
        public double[] In(double width)
        {
            var least = Min.Sum();
            var widths = (double[])Min.Clone();
            if (least >= width - 0.01)
            {
                var content = Enumerable.Range(0, columns).Sum(k => Math.Max(0, Min[k] - Margins[k]));
                var room = Math.Max(0, width - Margins.Sum());
                for (var k = 0; least > width + 0.01 && k < columns; k++)
                    widths[k] = Margins[k] + (content > 0 ? Math.Max(0, Min[k] - Margins[k]) * room / content : 0);
                return widths;
            }
            var shared = Enumerable.Range(0, columns).Where(k => Shared[k]).ToList();
            var others = Enumerable.Range(0, columns).Where(k => !Shared[k] && Held[k]).ToList();
            if (shared.Count > 0)
            {
                var (room, sum) = (width - others.Sum(k => Min[k]), shared.Sum(k => Share[k]));
                var part = others.Count > 0 ? Math.Min(width, sum > 0 ? room / sum : 0) : sum > 0 ? width / sum : 0;
                foreach (var k in shared)
                    widths[k] = Math.Max(Min[k], Share[k] * part);
                var excess = shared.Sum(k => widths[k]) - (others.Count > 0 ? Math.Min(room, sum * width) : width);
                // Those that need more than their share take it from the others, in equal parts.
                while (excess > 0.001 && shared.Where(k => widths[k] > Min[k] + 1e-6).ToList() is { Count: > 0 } giving)
                {
                    var each = Math.Min(excess / giving.Count, giving.Min(k => widths[k] - Min[k]));
                    foreach (var k in giving)
                        widths[k] -= each;
                    excess -= each * giving.Count;
                }
                width -= shared.Sum(k => widths[k]);
            }
            var set = others.Where(k => Fixed[k]).ToList();
            var free = others.Where(k => !Fixed[k]).ToList();
            var left = width - free.Sum(k => Min[k]);
            if (set.Sum(k => Max[k]) is var wish && (wish > left || free.Count == 0))
                Fill(set, left);
            else
            {
                foreach (var k in set)
                    widths[k] = Max[k];
                Fill(free, width - wish);
            }
            return widths;

            // Columns over their minima as they have room there, up to their maxima, and beyond them in proportion to those.
            void Fill(List<int> which, double room)
            {
                var (min, max) = (which.Sum(k => Min[k]), which.Sum(k => Max[k]));
                foreach (var k in which)
                    widths[k] = room > max ? max > 0 ? Max[k] * room / max : room / which.Count : Min[k] + (max > min ? (room - min) * (Max[k] - Min[k]) / (max - min) : 0);
            }
        }
    }

    /// <summary>
    /// Word's autofit columns where every cell prefers a width in points (catalog: table.width; measured with docx/
    /// local/csp-1 to csp-10, gw-1 to gw-16, kg-1 to kg-8 and overpref-O1 to -O4; Word lays such a table out anew
    /// whatever its grid says: six grids for docx/external/libreoffice/extras-ooxmlexport/tdf123705 in docx/local/
    /// t705-* give the same lines). The rows' cells laid end to end put every grid line where the farthest of them
    /// needs it (rows that contradict each other take the widest, gw-11 to gw-13), lines no row ends a cell at shared
    /// out between their neighbours. A column's floor (its contents' minimum with the cells' margins) comes from its
    /// own cells, then from the cells over several columns, the narrower first: what their columns lack fills the room
    /// below their preferred widths where those hold it (docx/external/libreoffice/core-ooxml-pass/tdf96749: cells over
    /// 2 to 32 of 33 columns, all within their widths, leave the columns as the cells prefer them), else it spreads in
    /// proportion to the preferred widths (csp-1: a picture over two columns of 100 pt widens them by 20.5 and 19.8 pt,
    /// csp-6 over 100 and 150 pt by 17.8 and 22.5 pt). Where the preferred widths, each raised to its floor, are more
    /// than the table has, the columns that need more than they prefer keep their floors and the others give way in
    /// proportion to how much they prefer over their floors (docx/external/powertools/HW002-Table07 within 0.1 pt;
    /// csp-2: a picture over two columns of a 300 pt table keeps its 240 pt, the third column takes the rest; tblpic,
    /// table B); where not even the floors fit, the table grows to them up to the width available, beyond that the
    /// contents shrink and the margins stay (tblpic3, table G). Known deviation: inside a cell over several columns
    /// that gives way, the line between them stands up to 4 pt off (csp-8 to csp-10: Word gives the first column
    /// more); tdf123705's 41 lines within 0.9 pt.
    /// </summary>
    double[]? Preferring(Scope scope, TableModel table, List<RowModel> rows, int columns, double available, double allowance, PageFields? fields,
        double? target, BorderLine?[,]? lines)
    {
        if (columns == 0 || rows.Any(r => r.Format.GridBefore > 0 || r.Cells.Any(c => c.Format.Width is not { Type: "dxa", Value: > 0 })))
            return null;
        var line = new double?[columns + 1];
        line[0] = 0;
        var last = 0.0;
        for (var k = 1; k <= columns; k++)
        {
            foreach (var cell in rows.SelectMany(r => r.Cells))
            {
                if (Math.Min(columns, cell.Column + cell.Format.GridSpan) == k && line[cell.Column] is { } from)
                    line[k] = Math.Max(line[k] ?? last, from + (cell.Format.Width?.Value ?? 0));
            }
            last = line[k] ?? last;
        }
        if (line[columns] == null)
            return null;
        var preferred = new double[columns];
        for (int k = 1, defined = 0; k <= columns; k++)
        {
            if (line[k] == null)
                continue;
            for (var j = defined + 1; j < k; j++)
                line[j] = line[defined] + (line[k] - line[defined]) * (j - defined) / (k - defined);
            defined = k;
        }
        for (var k = 0; k < columns; k++)
            preferred[k] = line[k + 1]!.Value - line[k]!.Value;
        var floors = new double[columns];
        var margins = new double[columns];
        var needs = Needs(scope, table, rows, columns, fields, lines);
        foreach (var need in needs.Where(n => n.To - n.From <= 1))
        {
            floors[need.From] = Math.Max(floors[need.From], need.Min);
            margins[need.From] = Math.Max(margins[need.From], need.Margins);
        }
        foreach (var need in needs.Where(n => n.To - n.From > 1).OrderBy(n => n.To - n.From))
            Spread(floors, need.From, need.To, need.Min);
        var widths = new double[columns];
        for (var k = 0; k < columns; k++)
            widths[k] = Math.Max(preferred[k], floors[k]);
        var width = target ?? available - allowance;
        var floor = floors.Sum();
        if (target is { } wanted && floor > wanted + 0.01)
            width = wanted > available - allowance + 0.01 ? floor : Math.Min(floor, available - allowance);
        var sum = widths.Sum();
        if (sum <= width + 0.01)
        {
            // Stretched in proportion to a table's width that asks for more.
            if (target != null && sum > 0)
            {
                for (var k = 0; k < columns; k++)
                    widths[k] *= width / sum;
            }
            return widths;
        }
        if (floor > width + 0.01)
        {
            // Not even the floors fit: the margins stay, the contents shrink in proportion.
            var content = Enumerable.Range(0, columns).Sum(k => Math.Max(0, floors[k] - margins[k]));
            var room = Math.Max(0, width - margins.Sum());
            for (var k = 0; k < columns; k++)
                widths[k] = margins[k] + (content > 0 ? Math.Max(0, floors[k] - margins[k]) * room / content : 0);
            return widths;
        }
        var giving = Enumerable.Range(0, columns).Where(k => floors[k] < preferred[k] - 0.01).ToList();
        var missing = widths.Sum() - width;
        var slack = giving.Sum(k => preferred[k] - floors[k]);
        foreach (var k in giving)
            widths[k] = preferred[k] - (slack > 0 ? missing * (preferred[k] - floors[k]) / slack : 0);
        return widths;

        // A cell whose contents fit its columns' preferred widths fills the room below them in proportion to it; one
        // that needs more spreads what they lack in proportion to the preferred widths.
        void Spread(double[] needed, int from, int to, double want)
        {
            double have = 0, basis = 0, room = 0;
            for (var k = from; k < to; k++)
            {
                have += needed[k];
                basis += preferred[k];
                room += Math.Max(0, preferred[k] - needed[k]);
            }
            if (want <= have)
                return;
            for (var k = from; k < to; k++)
            {
                needed[k] += (want - have) * (want <= basis && room > 0 ? Math.Max(0, preferred[k] - needed[k]) / room
                    : basis > 0 ? preferred[k] / basis : 1.0 / (to - from));
            }
        }
    }

    /// <summary>A width in points rounded up to whole twips.</summary>
    static double Twips(double points) => Math.Ceiling(points * 20 - 1e-6) / 20;

    /// <summary>Where a first pass placed a floating table of a cell (its left and top in the cell's text), and the
    /// room it keeps free.</summary>
    public sealed record PinnedFloat(double X, double Top, Paginator.Exclusion Area);

    /// <summary>What a cell asks of autofit columns: its grid columns, its contents' narrowest and widest with its
    /// margins, those margins, and its preferred width in points or as a share of the table.</summary>
    readonly record struct CellNeed(int From, int To, double Min, double Max, double Margins, double? Preferred, double? Share);

    /// <summary>What the cells of rows ask of autofit columns, those merged into the cell above them left out.</summary>
    List<CellNeed> Needs(Scope scope, TableModel table, List<RowModel> rows, int columns, PageFields? fields, BorderLine?[,]? lines)
    {
        var needs = new List<CellNeed>();
        for (var r = 0; r < rows.Count; r++)
        {
            var row = rows[r];
            // Widths before and after a row (w:wBefore, w:wAfter) do not widen autofit columns (measured with
            // docx/local/tbl-features).
            foreach (var cell in row.Cells)
            {
                var c0 = Math.Min(cell.Column, columns - 1);
                var c1 = Math.Min(columns, cell.Column + cell.Format.GridSpan);
                if (cell.MergedAbove)
                    continue;
                // Margins narrower than half the line beside them give way to it, as in the cell's layout (measured
                // with docx/local/cellborder: margins 0 or 1 pt beside 3 pt lines leave 1.5 pt, 5.4 pt stay).
                var m = Margins(row, cell, table.Format);
                if (lines != null && r < lines.GetLength(0))
                    m = (m.Top, Math.Max(m.Left, Width(lines[r, c0]) / 2), m.Bottom, Math.Max(m.Right, Width(lines[r, c1]) / 2));
                var (cmin, cmax) = Rotated(cell) ? RotatedWidths(scope, cell, fields) : Directed(scope, cell, s => CellWidths(s, cell.Blocks, fields));
                // A cell that may not wrap (w:noWrap) needs its whole width, unless it prefers a width in points
                // (measured with docx/local/nowrap: such a cell wraps as if it could, one preferring a percentage not).
                if (cell.Format.NoWrap && cell.Format.Width is not { Type: "dxa", Value: > 0 })
                    cmin = cmax;
                // Word measures content at most 22 inches wide, its longest line (measured with docx/local/tbl-features:
                // a column beside one with a very long paragraph gets 52.8 pt, 51.2 pt without the limit), rounded up
                // to whole twips (docx/external/pandoc/golden/tables_separated_with_rawblock: Aptos 12's "a", 127.5
                // twips, makes a column of 344 twips with its margins, the next cell's text at 1761 twips, dot 734).
                cmax = Twips(Math.Min(cmax, 1584));
                cmin = Twips(cmin);
                var preferred = cell.Format.Width is { Type: "dxa", Value: > 0 } points ? points.Value : (double?)null;
                var share = cell.Format.Width is { Type: "pct", Value: > 0 } percent ? percent.Resolve(1) : null;
                needs.Add(new CellNeed(c0, c1, cmin + m.Left + m.Right, cmax + m.Left + m.Right, m.Left + m.Right, preferred, share));
            }
        }
        return needs;
    }

    /// <summary>
    /// What the columns of an autofit table ask for. A cell over several columns gives them what they lack, the narrower ones first, of
    /// those as wide the ones further left (docx/external/libreoffice/extras-ooxmlexport/wDateValueFormat, page 9): of a share what the shares among them leave to the columns without one, in proportion to their maxima; of its maximum to the columns
    /// nothing has given a width yet, in proportion to the grid's widths, else to all of them in proportion to their maxima; of its
    /// minimum as they have room up to their maxima. A cell preferring a width in points leaves fixed columns theirs where others are among
    /// them, and widens the last one where all are fixed; it fixes none (measured with docx/local/hmerge-g: a 200 pt cell over two 100 pt
    /// columns leaves them as they are; docx/local/so-1 to so-10 and gw-1 to gw-10: a 300 pt cell over a 15 pt column and two of 250 pt
    /// together makes them 17.2 and 282.8 pt, wherever it stands; over columns preferring 100 and 50 pt 100 and 200 pt; a cell over all
    /// columns of a table of percentages leaves them theirs; docx/external/libreoffice/extras-ooxmlexport/wDateValueFormat).
    /// </summary>
    Asked Asking(Scope scope, TableModel table, List<RowModel> rows, int columns, PageFields? fields, BorderLine?[,]? lines = null)
    {
        var asked = new Asked(columns);
        var needs = Needs(scope, table, rows, columns, fields, lines);
        foreach (var k in needs.SelectMany(n => Enumerable.Range(n.From, Math.Max(0, n.To - n.From))))
            asked.Held[k] = true;
        foreach (var need in needs.Where(n => n.To - n.From <= 1))
        {
            var k = need.From;
            asked.Min[k] = Math.Max(asked.Min[k], need.Min);
            asked.Max[k] = Math.Max(asked.Max[k], need.Max);
            asked.Margins[k] = Math.Max(asked.Margins[k], need.Margins);
            asked.Share[k] = Math.Max(asked.Share[k], need.Share ?? 0);
            asked.Shared[k] |= need.Share != null;
        }
        foreach (var own in needs.Where(n => n.To - n.From <= 1 && n.Preferred != null && !asked.Shared[n.From]).GroupBy(n => n.From))
        {
            asked.Fixed[own.Key] = true;
            asked.Max[own.Key] = Math.Max(own.Max(n => n.Preferred!.Value), asked.Min[own.Key]);
        }
        foreach (var need in needs.Where(n => n.To - n.From > 1).OrderBy(n => n.To - n.From).ThenBy(n => n.From))
        {
            var under = Enumerable.Range(need.From, need.To - need.From).ToList();
            if (need.Share is { } share && share - under.Sum(k => asked.Share[k]) is > 1e-6 and var open && under.Where(k => !asked.Shared[k]).ToList() is { Count: > 0 } without)
            {
                var widest = without.Sum(k => asked.Max[k]);
                foreach (var k in without)
                {
                    asked.Share[k] = open * (widest > 0 ? asked.Max[k] / widest : 1.0 / without.Count);
                    asked.Shared[k] = true;
                    asked.Fixed[k] = false;
                }
            }
            var takers = under.Where(k => asked.Max[k] <= 0).ToList();
            if (takers.Count == 0)
                takers = need.Preferred == null ? under : under.Where(k => !asked.Fixed[k] && !asked.Shared[k]).ToList();
            if (takers.Count == 0)
                takers.Add(need.To - 1);
            Widen(asked.Max, takers, (need.Preferred ?? need.Max) - under.Except(takers).Sum(k => asked.Max[k]));
            Widen(asked.Max, under, need.Min);
            var missing = need.Min - under.Sum(k => asked.Min[k]);
            var over = under.Sum(k => asked.Max[k] - asked.Min[k]);
            foreach (var k in under)
                asked.Min[k] += missing > 0 && over > 0 ? missing / over * (asked.Max[k] - asked.Min[k]) : 0;
        }
        var whole = 1.0;
        for (var k = 0; k < columns; k++)
            whole -= asked.Share[k] = Math.Min(asked.Share[k], whole);
        return asked;

        // Columns together as wide as wanted, in proportion to their widths, to the grid's where they have none.
        void Widen(double[] widths, List<int> which, double want)
        {
            var have = which.Sum(k => widths[k]);
            if (want <= have)
                return;
            double Listed(int k) => k < table.Grid.Count ? Math.Max(0, table.Grid[k]) : 0;
            var listed = which.Sum(Listed);
            foreach (var k in which)
                widths[k] += (want - have) * (have > 0 ? widths[k] / have : listed > 0 ? Listed(k) / listed : 1.0 / which.Count);
        }
    }

    /// <summary>The narrowest and widest a cell's content can be: of its paragraphs and nested tables.</summary>
    (double Min, double Max) CellWidths(Scope scope, List<Block> blocks, PageFields? fields)
    {
        double min = 0, max = 0;
        foreach (var block in Paginator.Standing(blocks))
        {
            switch (block)
            {
                case ParagraphBlock paragraph:
                {
                    // Tracked deleted text counts, shown or not (measured in Word's PDF of LibreOffice's extras-ooxmlexport/
                    // testTrackChangesDeletedTableCell: the columns where its deleted "ABCD" puts them in the markup view).
                    var (pmin, pmax) = paragraphs.Widths(paragraph, scope.Settings, fields, pictures: true, empty: false, cell: true);
                    min = Math.Max(min, pmin);
                    max = Math.Max(max, pmax);
                    // Floating drawings that text goes around count with their width and effect extents, not their
                    // distances (measured with docx/local/agr-anchor, -anchor14: shapes of 72 and 43.2 pt wrapped square
                    // alone in two cells share a table in proportion to them and the margins; docx/external/libreoffice/
                    // core-exportdata-ooxml-pass/textframe-in-shape).
                    foreach (var anchor in paragraph.Content.OfType<AnchorInline>())
                    {
                        var box = new DrawingBox(anchor.Anchor);
                        if (!box.Wraps || (string?)anchor.Anchor.Attribute("layoutInCell") is "0" or "false")
                            continue;
                        var wide = box.Extent.Width + box.Effect.Left + box.Effect.Right;
                        min = Math.Max(min, wide);
                        max = Math.Max(max, wide);
                    }
                    break;
                }
                case TableBlock nested:
                {
                    // A nested table needs its content and the width it prefers itself, not what its cells prefer or
                    // its grid fixes: wider ones it gives up in a cell narrower (measured with docx/local/np-1 to np-7: a
                    // nested cell of 400 pt, of three of 150 pt or of a fixed table in an outer cell preferring 200 pt
                    // leaves the outer columns theirs, a nested table preferring 400 pt widens it; docx/external/
                    // libreoffice/core-layout/floattable-nested-rowspan, tika/testWORD).
                    var rows = nested.Table.Rows.Where(r => !r.Format.Hidden).ToList();
                    var columns = Math.Max(nested.Table.Grid.Count, rows.Count == 0 ? 0 : rows.Max(r => r.Cells.Count == 0 ? 0 : r.Cells.Max(c => c.Column + c.Format.GridSpan)));
                    if (columns > 0)
                    {
                        var asked = Asking(scope, nested.Table, rows, columns, fields);
                        var own = nested.Table.Format.Width is { Type: "dxa", Value: > 0 } preferred ? preferred.Value : 0;
                        // Its outer lines take their halves beside the columns, as where it is laid out (docx/external/
                        // libreoffice/filter-ascii/tdf162180: nested columns of 24.23, 43.23 and 54.58 pt between 0.5 pt
                        // lines keep "Approved" and "Central" whole).
                        var lineRoom = (Width(nested.Table.Format.Borders.Left) + Width(nested.Table.Format.Borders.Right)) / 2;
                        min = Math.Max(min, Math.Max(asked.Min.Sum() + lineRoom, own));
                        max = Math.Max(max, nested.Table.Format.Layout == "fixed" && nested.Table.Grid.Count > 0 ? nested.Table.Grid.Sum() : asked.Widest);
                    }
                    break;
                }
            }
        }
        return (min, max);
    }

    /// <summary>
    /// The shading and the borders of a last paragraph, among its blocks' fills, where they end and how high its bottom line is.
    /// </summary>
    internal sealed record LastBox(List<FillRect> Rects, double Bottom, double Line);

    /// <summary>
    /// The box (borders and shading) of a paragraph in a cell of an OpenDocument text as it was drawn there: the width of its column, its
    /// height, whether it has its own top and bottom line, and where the line between it and the paragraph above stands, from its top.
    /// </summary>
    internal sealed record Boxing(Paginator.Frame Frame, double Width, double Height, bool Opens, bool Closes, double? Between)
    {
        /// <summary>What the box takes above its first line.</summary>
        public double Opening => Frame.TopShadow + BorderLine.Room(Frame.Top);

        /// <summary>What the box takes below its last line.</summary>
        public double Closing => BorderLine.Room(Frame.Bottom) + Frame.BottomShadow;

        /// <summary>What the box draws in a column that begins at <paramref name="left"/>.</summary>
        public List<FillRect> Rects(double left, double top, double bottom, bool opens, bool closes, double? between)
        {
            var rects = new List<FillRect>();
            Frame.Draw(rects, rects, left, Width, top, bottom, opens, closes, top + between);
            return rects;
        }
    }

    /// <summary>The box of the last paragraph of the blocks laid out last (<see cref="Blocks"/>), or null.</summary>
    internal LastBox? Last { get; private set; }

    /// <summary>
    /// Blocks laid out in a width as in a table cell or a text box: lines, fills and strokes relative to their top
    /// left, and their height; <paramref name="unaligned"/> leaves the lines where they begin, for measuring them.
    /// </summary>
    /// <param name="settings">The settings the blocks' paragraphs are laid out under (see TextSettings).</param>
    /// <param name="direction">Vertical lines and upright East Asian characters, as a text box of such text has them.</param>
    /// <param name="boxed">Whether they are the text of a box: in OpenDocument texts the space after its last paragraph does not count.</param>
    public (List<PlacedLine> Lines, List<FillRect> Fills, List<Stroke> Strokes, double Height) Blocks(List<Block> blocks, double width, TextSettings settings,
        PageFields? fields, bool unaligned = false, (bool Vertical, bool Turn)? direction = null, bool boxed = false)
    {
        settings = settings with { Unaligned = settings.Unaligned | unaligned };
        if (direction is { } turned)
            settings = settings with { Vertical = turned.Vertical, TurnEastAsian = turned.Turn };
        var content = Content(new Scope(settings, Boxed: boxed, Kept: new()), blocks, width, fields);
        Last = content.LastBox;
        return (content.Lines, content.Fills, content.Strokes, content.Height);
    }

    /// <summary>
    /// Blocks laid out as <see cref="Blocks"/> lays them out, their table at block <paramref name="table"/> cut where it
    /// reaches past <paramref name="room"/> points down, as a page cuts a table in the body (the rows that fit, a row cut
    /// at a line of each cell, the part closed by the table's bottom line): the lines, fills and strokes above the cut and
    /// where the table goes on (TableBlock.Resume); null where the table reaches no further.
    /// </summary>
    public (List<PlacedLine> Lines, List<FillRect> Fills, List<Stroke> Strokes, TableResume Resume)? Cut(List<Block> blocks, int table, double room, double width,
        TextSettings settings, PageFields? fields)
    {
        var content = Content(new Scope(settings, Kept: new()), blocks, width, fields, cuts: [new CellCut(table + 1, 0, 0, room)]);
        if (content.Boundaries.Count == 0 || content.Boundaries[0] is not { Resume: { } resume } boundary)
            return null;
        return ([.. content.Lines.Take(boundary.Lines)], [.. content.Fills.Take(boundary.Fills)], [.. content.Strokes.Take(boundary.Strokes)], resume);
    }

    /// <summary>A cell's content laid out: lines, fills and strokes relative to its text's top left, its height, its place.</summary>
    sealed record CellContent(List<PlacedLine> Lines, List<FillRect> Fills, List<Stroke> Strokes, double Height, double Left = 0, double Width = 0, double Thickness = 0)
    {
        /// <summary>The floating drawings of the content, relative to its top left.</summary>
        public List<CellAnchor> Anchors { get; init; } = [];

        /// <summary>How far down the content and all its floating drawings reach, which vertical alignment moves together.</summary>
        public double? Reach { get; init; }

        /// <summary>
        /// The lines, fills and strokes of the content's floating tables, which the cell's vertical alignment leaves at
        /// their place (measured with docx/local/nfv-*: centered and bottom aligned text lowered by the room below the
        /// lowest of text and floating table, the floating tables themselves at the cell's top or their offset below it).
        /// </summary>
        public IReadOnlySet<object>? Floated { get; init; }

        /// <summary>How far the cell's vertical alignment moves one of the content's lines, fills or strokes.</summary>
        public double Lowering(object item, double lowered) => Floated?.Contains(item) == true ? 0 : lowered;

        /// <summary>The shading of the content's last paragraph, where it is the last block and shaded (one of the fills).</summary>
        public LastBox? LastBox { get; init; }

        /// <summary>Where the parts after the cuts through the content's nested tables begin (see Content's cuts).</summary>
        public List<CellBoundary> Boundaries { get; init; } = [];
    }

    /// <summary>
    /// Where the part after a cut through a cell's nested table begins: its first line, fill, stroke and drawing in the
    /// content's lists and how far down the content it begins; and where the table goes on, for a linked text box (see
    /// TableResume).
    /// </summary>
    readonly record struct CellBoundary(int Lines, int Fills, int Strokes, int Anchors, double Origin, TableResume? Resume = null);

    /// <summary>
    /// How far down a floating drawing in a cell reaches from the content's top, placed from its paragraph, its line or
    /// the cell's top (margins and the page stand for the cell there; see CellAnchor), its box with its effect extent and
    /// distance below (docx/external/powertools/WC/WC049-Text-Box-in-Cell: a row ending 0.9 and 3.6 pt below its text
    /// box), and whether text goes around it.
    /// </summary>
    (double Bottom, bool Wraps)? Reach(Scope scope, AnchorInline anchor, double paragraphTop, double lineTop, PageFields? fields)
    {
        var element = anchor.Anchor;
        var box = new DrawingBox(element);
        if (box.LeavesCell || CellTop(element, paragraphTop, lineTop) is not { } top)
            return null;
        var (wide, height) = CellDrawingSize(scope, anchor, fields);
        var wraps = box.Wraps;
        if (wraps && !context.Profile.RowsHoldDrawingMargins)
            return (top + height, true);
        return (top + height + (wraps ? DrawingBox.Outward(Paginator.Room(element, wide, height)).Bottom + DrawingBox.Outward(box.Distance).Bottom
            : DrawingBox.Outward(box.Effect).Bottom), wraps);
    }

    /// <summary>
    /// Where a floating drawing in a cell stands down from the content's top: an offset from its paragraph, its line or
    /// the cell's top; aligned or placed by a percentage from the page or the margins one that text goes around stands
    /// at the content's top, and one placed above it moves down to it (see Paginator.Anchored; measured with
    /// docx/local/cdr-pager, ccl-up), but not where it may leave its cell; null where it is placed otherwise.
    /// </summary>
    static double? CellTop(System.Xml.Linq.XElement element, double paragraphTop, double lineTop)
    {
        var vertical = element.Element(Docx.Drawings.Wp + "positionV");
        var from = (string?)vertical?.Attribute("relativeFrom");
        var box = new DrawingBox(element);
        var wraps = box.Wraps;
        var least = DrawingBox.Outward(Paginator.Room(element, 0, 0)).Top;
        if (vertical?.Element(Docx.Drawings.Wp + "posOffset") is { } offset)
        {
            if (Number(offset.Value) is not { } dy)
                return null;
            var top = from switch { "paragraph" => paragraphTop, "line" => lineTop, _ => 0 } + dy;
            return wraps && !box.LeavesCell ? Math.Max(top, least) : top;
        }
        if (from is not ("paragraph" or "line" or "character") && vertical != null && wraps)
            return least;
        return null;
    }

    static double? Number(string? value) =>
        double.TryParse(value?.Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var v) ? v / 12700 : null;

    /// <summary>
    /// The section's text area and paper, of which drawings sized relative to the page or its margins take their share
    /// (set by the paginator for the section the tables stand in).
    /// </summary>
    public (double TextWidth, double TextHeight, double PageWidth, double PageHeight) PageArea { get; set; } = (451.3, 697.9, 595.3, 841.9);

    /// <summary>
    /// A floating drawing's size in a cell as Word draws it: a share of the page or its margins less the effect extents
    /// across (see Paginator.Anchored), a text box that resizes to its text as high as it and its insets (measured with
    /// docx/local/cdr-pct, cdr-auto: 40 % of a 451.3 pt margin with 1.8 pt of effect extent right 178.7 pt wide, one
    /// line of text 19.4 pt high instead of the saved 110.6 pt; docx/external/powertools/WC/WC048-Text-Box-in-Cell).
    /// </summary>
    (double Width, double Height) CellDrawingSize(Scope scope, AnchorInline anchor, PageFields? fields)
    {
        var element = anchor.Anchor;
        var box = new DrawingBox(element);
        var (w, h) = box.Extent;
        var data = element.Element(Ns.A + "graphic")?.Element(Ns.A + "graphicData");
        var effect = DrawingBox.Outward(box.Effect);
        double? Relative(string name, string percent, bool horizontal)
        {
            if (element.Element(Docx.Drawings.Wp14 + name) is not { } relative
                || !double.TryParse(relative.Element(Docx.Drawings.Wp14 + percent)?.Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var share)
                || share <= 0)
                return null;
            var frame = ((string?)relative.Attribute("relativeFrom"), horizontal) switch
            {
                ("page", true) => PageArea.PageWidth,
                ("page", false) => PageArea.PageHeight,
                (_, true) => PageArea.TextWidth,
                (_, false) => PageArea.TextHeight,
            };
            return Math.Max(0, frame * share / 100000 - (horizontal ? effect.Left + effect.Right : effect.Top + effect.Bottom));
        }
        if (data?.Element(Docx.Drawings.Pic + "pic") == null && data?.Elements().FirstOrDefault()?.Name.LocalName is not ("wgp" or "wpc"))
            (w, h) = (Relative("sizeRelH", "pctWidth", true) ?? w, Relative("sizeRelV", "pctHeight", false) ?? h);
        var shape = data?.Element(Docx.Drawings.Wps + "wsp");
        if (shape?.Element(Docx.Drawings.Wps + "bodyPr") is { } body && TextBoxLayout.Grows(body) && anchor.Text is { Count: > 0 } text
            && (string?)body.Attribute("vert") is null or "horz")
        {
            var (l, t, r, b) = TextBoxLayout.Insets(body, shape, w, h, context.Theme);
            var (_, _, _, height) = Blocks(text, Math.Max(1, w - l - r), scope.Settings, fields, boxed: true);
            h = Math.Max(TextBoxLayout.Least(body), height + t + b);
        }
        return (w, h);
    }

    /// <summary>
    /// Whether a floating drawing in a cell is laid out in it: from Word 2013 on always, before where layoutInCell says
    /// so (measured with docx/local/cig-noin, cig-noin14, cig-noin12: a shape wrapped square of layoutInCell 0 grows
    /// its row in mode 15; in modes 14 and 12 it stands in the column, the table below it), or where its line places it
    /// (measured in mode 14 with a picture 5 pt below its line, 290 pt across from the page: at the cell's edge and 290
    /// pt, its row growing with it, as with layoutInCell 1; LibreOffice's tdf162551: aligned left of the page at the
    /// cell's text, centered on its line).
    /// </summary>
    bool InCell(System.Xml.Linq.XElement anchor) =>
        !context.Profile.HonorsLayoutInCell || (string?)anchor.Attribute("layoutInCell") is not ("0" or "false") || FromLine(anchor);

    /// <summary>Whether a floating drawing is placed down from its line.</summary>
    static bool FromLine(System.Xml.Linq.XElement anchor) =>
        (string?)anchor.Element(Docx.Drawings.Wp + "positionV")?.Attribute("relativeFrom") == "line";

    /// <summary>
    /// The area a floating drawing in a cell keeps text from, relative to the content's top left: its box with its
    /// effect extents and distances, placed down as in <see cref="Reach"/> and across by an offset from the text's left
    /// (the page's from the cell's edge), aligned in the text with its effect extents (measured with docx/local/cdr-pct:
    /// a box centered in the column 9.25 pt in from the text's left with 1.8 pt of effect extent right), or at the cell's
    /// edge where it is aligned or placed by a percentage from the page or the margins (cdr-pagec, cdr-pager); null for
    /// drawings text does not go around or placed otherwise.
    /// </summary>
    /// <param name="lineTop">The top of the line that holds the anchor, where it is known: null leaves out a drawing placed from it.</param>
    Paginator.Exclusion? CellExclusion(Scope scope, AnchorInline anchor, double paragraphTop, double? lineTop, double width, double edge, PageFields? fields)
    {
        var element = anchor.Anchor;
        var box = new DrawingBox(element);
        if (!box.Wraps)
            return null;
        var distance = DrawingBox.Outward(box.Distance);
        var vertical = element.Element(Docx.Drawings.Wp + "positionV");
        var horizontal = element.Element(Docx.Drawings.Wp + "positionH");
        if ((string?)vertical?.Attribute("relativeFrom") is "character" || FromLine(element) && lineTop == null || CellTop(element, paragraphTop, lineTop ?? paragraphTop) is not { } top)
            return null;
        var (w, h) = CellDrawingSize(scope, anchor, fields);
        var from = (string?)horizontal?.Attribute("relativeFrom");
        var room = DrawingBox.Outward(Paginator.Room(element, w, h));
        var (before, after) = (room.Left, room.Right);
        double x;
        if (Number(horizontal?.Element(Docx.Drawings.Wp + "posOffset")?.Value) is { } dx && from != "character")
            x = (from == "page" ? -edge : 0) + dx;
        else if (from is "page" or "leftMargin" or "rightMargin" or "insideMargin" or "outsideMargin" && horizontal != null)
            x = -edge + before;
        else if (horizontal?.Element(Docx.Drawings.Wp + "align")?.Value is { } align && from is "column" or "margin")
            x = align switch { "right" => width - w - after, "center" => before + (width - before - w - after) / 2, _ => before };
        else
            return null;
        if (box.LeavesCell)
        {
            // Where the cell stands on the page is not known here.
            if (from is not (null or "column" or "character") || (string?)vertical?.Attribute("relativeFrom") != "paragraph")
                return null;
        }
        else if (scope.CellInside is { } inside)
            x = Math.Max(inside.Left + before, Math.Min(x, inside.Right - w - after));
        // Along a wrap polygon as in the body.
        if (!context.Profile.OpenDocument && Paginator.PolygonArea(context.Profile, element, box, x, top, w, h) is { } along)
            return along;
        return new Paginator.Exclusion(x - room.Left - distance.Left, top - room.Top - distance.Top,
            x + w + room.Right + distance.Right, top + h + room.Bottom + distance.Bottom, box.TopAndBottom, box.Side) { Source = element, ReachesText = context.Profile.DrawingsReachText };
    }

    /// <summary>A cell's blocks laid out in its text width: lines with tops from the content's top, and the height.</summary>
    /// <remarks>
    /// Rotated text (w:textDirection tbRl, btLr) is laid out unwrapped along the cell; its height is its longest
    /// line, its lines are turned when the row is built.
    /// </remarks>
    /// <param name="edge">How far the cell's text begins right of its left edge.</param>
    /// <param name="cuts">Cuts through the cell's nested tables to lay it out for (see CellPart.Cuts).</param>
    CellContent Content(Scope scope, CellModel cell, double width, PageFields? fields, (string? Before, string? After) neighbors, double edge = 0,
        RgbColor? shading = null, IReadOnlyList<CellCut>? cuts = null)
    {
        // The cell's shading is behind its text, else what is behind the table (catalog: run.basic, automatic color).
        var settings = scope.Settings with { Background = shading ?? scope.Settings.Background };
        return CellBlocks(scope with { OfCell = true, Settings = settings }, cell, width, fields, neighbors, edge, cuts);
    }

    CellContent CellBlocks(Scope scope, CellModel cell, double width, PageFields? fields, (string? Before, string? After) neighbors, double edge,
        IReadOnlyList<CellCut>? cuts)
    {
        // An empty cell whose end mark is hidden (w:hideMark) takes no height for it, its last paragraph; its other
        // empty paragraphs keep their lines (docx/external/libreoffice/extras-ooxmlexport/tdf123104: four empty 9 pt
        // paragraphs three lines high, five centered as four).
        if (cell.Format.HideMark && cell.Blocks.All(b => b is ParagraphBlock { Content.Count: 0 }))
        {
            if (cell.Blocks.Count <= 1)
                return new CellContent([], [], [], 0);
            var kept = cell.Blocks.Take(cell.Blocks.Count - 1).ToList();
            return Directed(scope, cell, s => Content(s, kept, width, fields, neighbors.Before, neighbors.After, edge, floats: true, cuts: cuts));
        }
        if (!Rotated(cell))
        {
            var content = Directed(scope with { Settings = scope.Settings with { InCell = true } }, cell,
                s => Content(s, cell.Blocks, width, fields, neighbors.Before, neighbors.After, edge, floats: true, cuts: cuts));
            // A hidden end mark after a line break takes no line of its own either (docx/external/libreoffice/
            // extras-ooxmlexport/fdo76316: cells ending in w:br, their 13.8 pt mark lines gone).
            if (cell.Format.HideMark && cell.Blocks.LastOrDefault() is ParagraphBlock { Content: [.., BreakInline { Type: "textWrapping" or null }] }
                && content.Lines.Count > 1 && content.Lines[^1].Line.Pieces.All(p => p.Text.Length == 0 && p.Drawing == null))
            {
                var kept = content.Lines[^2];
                content = content with { Lines = content.Lines.Take(content.Lines.Count - 1).ToList(), Height = kept.Top + kept.Line.Height };
            }
            return content;
        }
        // Measured unaligned: a centered line's length is its text's, not its place in the unwrapped width (measured
        // with docx/external/powertools/HC008-Test-03: "notes" centered in a btLr cell of a row 72 pt high keeps the
        // row 72 pt high, not 810).
        var unwrapped = Directed(scope with { Settings = scope.Settings with { Unaligned = true } }, cell, s => Content(s, cell.Blocks, Unwrapped, fields));
        var length = unwrapped.Lines.Count == 0 ? 0 : unwrapped.Lines.Max(l => LineLength(l.Line));
        return unwrapped with { Height = length, Thickness = unwrapped.Height };
    }

    /// <summary>
    /// A rotated cell's lines broken and aligned along the length its row gives them: its height from the row's other
    /// cells or its own height, which the rotated text does not change, its words broken where they are longer (measured
    /// with docx/local/rcw-*: "this is rotated by 270 degrees" in btLr and tbRl cells of rows at least or exactly
    /// 56.7 pt high in four lines, in rows of 20 pt at least or of one line beside a plain cell in pieces like "rota"
    /// and "ted"; docx/external/libreoffice/extras-ooxmlexport/cell-btlr, tblr-height).
    /// </summary>
    List<PlacedLine> RotatedLines(Scope scope, CellModel cell, CellContent content, double length, PageFields? fields) =>
        Directed(scope, cell, s => Content(s, cell.Blocks, Math.Max(1, length), fields)).Lines;

    /// <summary>
    /// Whether the rotated cells of a row take its height as given, by its own height or its other cells, not the
    /// length of their text (which they take where nothing else gives the row a height).
    /// </summary>
    static bool TurnsInRow(RowModel row) => row.Format.Height is > 0 || row.Cells.Any(c => !Rotated(c));

    /// <summary>
    /// Laid out with the cell's text direction (measured with docx/local/vertical2 and vertical5): its lines vertical
    /// where it turns them (tbRl, btLr, tbRlV, tbLrV), its East Asian characters turned against them in tbRlV, tbLrV
    /// (upright) and lrTbV (lying); a cell without a direction of its own keeps the one it stands in.
    /// </summary>
    static T Directed<T>(Scope scope, CellModel cell, Func<Scope, T> laid)
    {
        var direction = cell.Format.TextDirection;
        if (direction is null or "lrTb")
            return laid(scope);
        return laid(scope with { Settings = scope.Settings with { Vertical = Rotated(cell), TurnEastAsian = direction is "tbRlV" or "tbLrV" or "lrTbV" } });
    }

    /// <summary>
    /// Whether two paragraphs that follow each other are items of the same list, between which HTML auto spacing leaves no
    /// space (docx/external/poi/delins as Word prints it: list items 13.8 pt apart in 12 pt Times New Roman, 14 pt
    /// before the first and after the last): the same abstract definition, whatever instance numbers them (measured
    /// with docx/local/acl2-two, acl2-direct, acl2-bullet: 14 pt between items of two definitions;
    /// docx/external/libreoffice/extras-ooxmlexport/tdf133052: none between items of instances 2 and 1 of one).
    /// </summary>
    public static bool ListPair(ParagraphBlock first, ParagraphBlock second) =>
        first.Label != null && second.Label != null
        && (first.Label.List ?? first.Format.NumberingId) == (second.Label.List ?? second.Format.NumberingId);

    /// <summary>The width rotated text is laid out in: wide enough not to wrap.</summary>
    const double Unwrapped = 1584;

    static bool Rotated(CellModel cell) => cell.Format.TextDirection is "tbRl" or "btLr" or "tbRlV" or "tbLrV";

    /// <summary>The length of a line's content, from its left edge to the end of its last piece without trailing spaces.</summary>
    static double LineLength(Line line)
    {
        var end = 0.0;
        foreach (var piece in line.Pieces)
            end = Math.Max(end, piece.X + piece.Width - (piece.IsTab ? 0 : piece.Text.Length - piece.Text.TrimEnd(' ').Length > 0 ? piece.Advances.Skip(piece.Text.TrimEnd(' ').Length).Sum() : 0));
        return end;
    }

    /// <summary>A rotated cell's width: the thickness of its lines.</summary>
    (double Min, double Max) RotatedWidths(Scope scope, CellModel cell, PageFields? fields)
    {
        var content = Directed(scope, cell, s => Content(s, cell.Blocks, Unwrapped, fields));
        return (content.Height, content.Height);
    }

    /// <param name="previous">The style of the paragraph before the blocks (<see cref="NoParagraph"/> for none).</param>
    /// <param name="next">The style of the paragraph after them.</param>
    /// <param name="pinned">The floating tables of the blocks (by block) where a first pass placed them, which what
    /// stands before them goes around too.</param>
    /// <param name="held">The drawings that reach above their paragraph over lines before it, with the paragraph's top they were placed from
    /// and what they keep free of text.</param>
    /// <remarks>
    /// Contextual spacing works in cells as in the body, but not before Word 2013 where the document says
    /// w:allowSpaceOfSameStyleInTable (catalog: settings.compatibility, measured with docx/local/c5-cells).
    /// </remarks>
    CellContent Content(Scope scope, List<Block> blocks, double width, PageFields? fields, string? previous = NoParagraph, string? next = NoParagraph, double edge = 0,
        bool floats = false, IReadOnlyList<CellCut>? cuts = null, IReadOnlyDictionary<int, PinnedFloat>? pinned = null,
        IReadOnlyDictionary<AnchorInline, (double Top, Paginator.Exclusion Area)>? held = null)
    {
        blocks = Paginator.Standing(blocks);
        var lines = new List<PlacedLine>();
        var fills = new List<FillRect>();
        var strokes = new List<Stroke>();
        var anchors = new List<CellAnchor>();
        var y = 0.0;
        var after = 0.0;
        var ownAfter = 0.0;
        // The space after the last paragraph in the text's flow: frames stand out of it (RowBox.Split).
        var flowAfter = 0.0;
        var first = true;
        // Floating tables in the cell, which the text after them goes around, and how far down they reach.
        var around = new List<Paginator.Exclusion>();
        // The floating tables of the cell, with their distances.
        var cellTables = new List<Paginator.Exclusion>();
        var floated = new HashSet<object>(ReferenceEqualityComparer.Instance);
        var floatBottom = 0.0;
        var extent = 0.0;
        // A floating table in a cell takes the text before it around it too, where it reaches that (measured with
        // docx/local/nfp-1 to nfp-4: a table at tblpY 30 pt from the cell's top or -30 pt from the paragraph after
        // it has the lines of a paragraph before it beside it, and a nested table before it beside it whole; docx/
        // external/libreoffice/core-layout/floattable-nested-rowspan): placed where a first pass puts them, the
        // floating tables stand there from the cell's top in a second, as Word keeps them where it placed them first.
        if (pinned != null)
        {
            around.AddRange(pinned.Values.Select(f => f.Area));
            cellTables.AddRange(pinned.Values.Select(f => f.Area));
        }
        if (held != null)
            around.AddRange(held.Values.Select(h => h.Area));
        // Where the lines of each paragraph end and its space after, which counts against drawings before Word 2013.
        var ends = new List<(double Bottom, double After)>();
        bool Over(PlacedLine line, Paginator.Exclusion area) => !floated.Contains(line) && line.Top < area.Bottom - 0.01 && line.Top + line.Line.Height > area.Top + 0.01;
        var placedFloats = new Dictionary<int, PinnedFloat>();
        var reachesBack = false;
        Paginator.Frame? previousFrame = null;
        LastBox? lastBox = null;
        // With cuts through the nested tables: where each part after one begins, the next cut to make, where the part
        // being laid out begins and whether the text goes on at the top of a part after a floating table's cut.
        var boundaries = new List<CellBoundary>();
        var cutAt = 0;
        var partTop = 0.0;
        var resumed = false;
        for (var b = 0; b < blocks.Count; b++)
        {
            var block = blocks[b];
            switch (block)
            {
                // A cell's empty last paragraph after a nested table takes no room, whatever its spacing and mark
                // (measured with docx/local/nestedend-12, -14 and -15); a text box's does (docx/local/tbxtbl-a, -b: a
                // table and an empty paragraph make a box as high as a table and a line, its space after included;
                // docx/external/powertools/WC/WC050-Table-in-Text-Box). In OpenDocument texts one with a bookmark does too (measured with LibreOffice).
                case ParagraphBlock last when scope.OfCell && b == blocks.Count - 1 && b > 0 && blocks[b - 1] is TableBlock && !last.Shows
                    && (!context.Profile.KeepsCellEnds && !(context.Profile.OpenDocument && last.Content.Any(i => i is BookmarkInline)) || last.Format is { LineRule: "exact", Line: <= 20 }):
                    break;
                case ParagraphBlock paragraph:
                {
                    var style = StyleOf(paragraph);
                    var spaced = paragraph.Format.ContextualSpacing != true || !context.Profile.ContextualSpacingInCells;
                    // HTML auto spacing is 14 pt between a cell's blocks, none at its top and bottom (measured with
                    // docx/local/autospace-cells-15 and -14).
                    var autoSpacing = !context.Profile.AddsSpacing;
                    var before = !spaced && previous == style || paragraph.ResumeAt != null ? 0
                        : paragraph.Format.BeforeAuto == true && autoSpacing ? (first || b > 0 && blocks[b - 1] is ParagraphBlock prior && ListPair(prior, paragraph) ? 0 : 14)
                        : paragraph.Format.Before ?? 0;
                    var following = b + 1 < blocks.Count
                        ? blocks[b + 1] switch
                        {
                            ParagraphBlock p => StyleOf(p),
                            TableBlock t when !context.Profile.OpenDocument => FirstParagraph(t.Table) is { } p ? StyleOf(p) : NoParagraph,
                            _ => NoParagraph,
                        }
                        : next;
                    // Drawings count from the paragraph's top above its own space before, as in the body. One that goes
                    // on at the top of a part keeps what its space before has more than the space after above (RowBox.Split).
                    var paragraphTop = y + (first || resumed ? 0 : after);
                    // At the top of the rest of a cut row a paragraph has its whole space before in an OpenDocument text, whether it begins or
                    // goes on there, none where the text says that no cell begins with one (measured with LibreOffice).
                    var above = !context.Profile.OpenDocument ? Math.Max(0, before - flowAfter) : context.Profile.CellsBeginBare ? 0 : paragraph.Format.Before ?? 0;
                    var room = first ? before : resumed ? above : context.Between(after, before, ownAfter);
                    if (!first && !resumed && lines.Count > 0 && b > 0 && context.Profile.OpenDocument && (context.Profile.FormerLineSpacing || paragraph.Format.Leading is > 0))
                        room = context.Led(room, blocks[b - 1] is ParagraphBlock ? lines[^1].Line.Overhang : 0, paragraphs.Layout(paragraph, width, scope.Settings, fields).FirstOrDefault()?.LeadAbove ?? 0);
                    var (afterAbove, ownAbove) = (first || resumed ? 0 : after, y + room - paragraphTop);
                    double TopOf(AnchorInline anchor) => held?.TryGetValue(anchor, out var stood) == true ? stood.Top
                        : Paginator.FromParagraph(context.Profile, anchor, paragraphTop, afterAbove, ownAbove);
                    y += room;
                    resumed = false;
                    // Paragraph borders and shading as in the body: their top and bottom lines with their space take room
                    // (measured with docx/external/libreoffice/extras-layout/fdo48718-1: bordered paragraphs in a cell 3 pt
                    // taller each, their lines drawn).
                    var frame = Paginator.Frame.Read(paragraph.Format, context.Profile.OpenDocument);
                    var continues = frame != null && frame.Follows(previousFrame);
                    var nextContinues = frame != null && b + 1 < blocks.Count && blocks[b + 1] is ParagraphBlock followingParagraph
                        && Paginator.Frame.Read(followingParagraph.Format, context.Profile.OpenDocument)?.Follows(frame) == true;
                    double? betweenAt = null;
                    var boxTop = continues || frame is { OpenAbove: true } ? paragraphTop : y + (frame?.TopShadow ?? 0);
                    if (frame != null && !continues)
                        y += frame.TopShadow + (BorderLine.Room(frame.Top));
                    else if (frame?.Between is { Visible: true } between)
                    {
                        betweenAt = y + between.Space;
                        y += 2 * between.Space + between.Total;
                    }
                    // On the page's text grid its first line begins at the next line of it.
                    if (scope is { GridTop: { } gridTop, Settings.Grid: { } grid } && paragraph.ResumeAt is null or 0 && paragraph.Format.SnapToGrid != false)
                        y += grid.Next(gridTop + y);
                    var lineTops = new Dictionary<AnchorInline, (double Top, double X)>(ReferenceEqualityComparer.Instance);
                    var firstLine = lines.Count;
                    var linesTop = y;
                    // The paragraph's own floating drawings that text goes around push its lines and those after it, as
                    // in the body (measured with docx/local/cig-tb: a shape wrapped top and bottom takes the cell's text
                    // below it, the row growing with it; docx/external/powertools/WC/WC048-Text-Box-in-Cell: text beside
                    // a text box wrapped square).
                    var fromLine = new List<AnchorInline>();
                    if (floats)
                    {
                        foreach (var own in paragraph.Content.OfType<AnchorInline>())
                        {
                            if (!InCell(own.Anchor) || scope.Settings.PastObjects && new DrawingBox(own.Anchor).LeavesCell || held?.ContainsKey(own) == true)
                                continue;
                            if (CellExclusion(scope, own, TopOf(own), null, width, edge, fields) is { } area)
                            {
                                // One that reaches above its paragraph over lines before it stays where it is, as in the body, those
                                // lines go round it or below it, and its own paragraph further down.
                                if (!context.Profile.OpenDocument && cuts is null or { Count: 0 } && (held?.Count ?? 0) < 12 && (lines.Any(l => Over(l, area))
                                    || ends.Any(e => area.Top >= e.Bottom - 0.01 && area.Top < e.Bottom + e.After - 0.01 && area.Bottom > e.Bottom)))
                                {
                                    var standing = new Dictionary<AnchorInline, (double, Paginator.Exclusion)>(ReferenceEqualityComparer.Instance);
                                    foreach (var (other, known) in held ?? standing)
                                        standing[other] = known;
                                    standing[own] = (TopOf(own), area);
                                    return Content(scope, blocks, width, fields, previous, next, edge, floats, cuts, pinned, standing);
                                }
                                around.Add(area);
                            }
                            else if (FromLine(own.Anchor))
                                fromLine.Add(own);
                        }
                    }
                    // The paragraph's own space before counts with its first line and stays above it where that goes below an object, as in the body.
                    var aboveLine = context.Profile.OpenDocument || paragraph.ResumeAt is > 0 ? 0 : Math.Max(0, linesTop - paragraphTop);
                    var beside = around.Any(f => f.Bottom > linesTop - aboveLine);
                    // In an OpenDocument text a first line that goes below them has the same distance there as in the body (see LayAround).
                    var pushed = !context.Profile.OpenDocument ? aboveLine
                        : beside && paragraph.ResumeAt is null or 0 && paragraphs.Layout(paragraph, width, scope.Settings, fields).FirstOrDefault() is { } plain
                        ? Math.Max(plain.LeadAbove, plain.Overhang) + (context.Profile.PushedKeepsSpace ? paragraph.Format.Before ?? 0 : 0) : 0;
                    // At the cell's end a list item keeps its auto space after, other paragraphs none (measured with
                    // docx/local/acl-list, acl-mixed, acl-14: numbered items 14 pt above the cell's bottom line, plain
                    // paragraphs on it; docx/external/libreoffice/extras-ooxmlexport/tdf132802). At the end of a text box
                    // it counts as any space does: text in the middle stands 7 pt higher for it, at the bottom 14 pt
                    // (measured with boxes of 50 pt, one paragraph and two, in modes 14 and 15), and at a note's end.
                    var spaceAfter = paragraph.Format.AfterAuto == true && autoSpacing
                        ? (b == blocks.Count - 1 ? (paragraph.Label != null || !scope.OfCell ? 14 : 0)
                            : blocks[b + 1] is ParagraphBlock nextParagraph && ListPair(paragraph, nextParagraph) ? 0 : 14)
                        : paragraph.Format.After ?? 0;
                    var met = around;
                    List<Line> Lines() => beside
                        ? paragraphs.Layout(paragraph, width, scope.Settings with { PushedSpace = pushed, SpaceAbove = aboveLine }, fields,
                            room: slot => Paginator.Room(met, linesTop, slot, 0, width), from: paragraph.ResumeAt ?? 0)
                        : paragraphs.Layout(paragraph, width, scope.Settings, fields, from: paragraph.ResumeAt ?? 0);
                    // Before Word 2013 the space after counts for the last line against the drawings that begin within it, as in the body (see
                    // Paginator; measured: a line whose 10 pt after reach a picture wrapped top and bottom goes below it).
                    List<Line> Laid()
                    {
                        met = around;
                        var laid = Lines();
                        var bottom = linesTop + laid.Sum(l => l.Skip + l.Height);
                        bool Within(Paginator.Exclusion e) => (e.Source != null || e.TopAndBottom) && e.Top >= bottom - 0.01 && e.Top < bottom + spaceAfter - 0.01;
                        if (!context.Profile.SpaceAfterMeetsFloats || spaceAfter < 0.01 || !spaced && following == style || !beside || !around.Any(Within))
                            return laid;
                        met = [.. around.Select(e => Within(e) ? e with { Top = bottom - 0.1 } : e)];
                        return Lines();
                    }
                    var laid = Laid();
                    // Those placed from their line push it and the lines after it as well, from where it stands without them (measured: a
                    // picture 5 pt below its line, wrapped square or through, pushes the cell's text as one 5 pt below the paragraph).
                    if (fromLine.Count > 0)
                    {
                        var (known, top) = (around.Count, linesTop);
                        foreach (var line in laid)
                        {
                            top += line.Skip;
                            foreach (var own in fromLine.Where(a => line.Anchors?.Contains(a) == true))
                            {
                                if (CellExclusion(scope, own, TopOf(own), top, width, edge, fields) is { } area)
                                    around.Add(area);
                            }
                            top += line.Height;
                        }
                        if (around.Count > known)
                        {
                            beside = around.Any(f => f.Bottom > linesTop - aboveLine);
                            laid = Laid();
                        }
                    }
                    foreach (var line in laid)
                    {
                        y += line.Skip;
                        foreach (var anchor in line.Anchors ?? [])
                            lineTops[anchor] = (y, line.AnchorX?.GetValueOrDefault(anchor) ?? 0);
                        // Widow control holds where rows split from Word 2013 on (docx/local/rs3-*14, rs3-*12).
                        lines.Add(new PlacedLine(line, 0, y)
                        {
                            Widow = (paragraph.Format.WidowControl ?? true) && (context.Profile.SplitRowsKeepLines || !scope.OfCell),
                            Lead = context.Profile.OpenDocument || !first && lines.Count == firstLine ? above : 0,
                        });
                        y += line.Height;
                    }
                    ownAfter = spaceAfter;
                    after = !spaced && following == style ? 0 : ownAfter;
                    if (context.Profile.SpaceAfterMeetsFloats)
                        ends.Add((y, after));
                    if (frame != null)
                    {
                        if (!nextContinues)
                            y += BorderLine.Room(frame.Bottom);
                        // What the spacing of the last line adds below its letters lies below the box in an OpenDocument text (measured with LibreOffice).
                        var (drawnFrom, boxBottom) = (fills.Count, y + (nextContinues || frame.OpenBelow ? after : 0) - (context.Profile.OpenDocument && !nextContinues && lines.Count > firstLine ? lines[^1].Line.Overhang : 0));
                        frame.Draw(fills, fills, 0, width, boxTop, boxBottom, top: !continues, bottom: !nextContinues, between: betweenAt,
                            joint: (continues && lines.Count > firstLine ? lines[firstLine].Top - boxTop - BorderLine.Room(frame.Top) : 0, nextContinues ? after : 0));
                        if (context.Profile.OpenDocument)
                        {
                            var boxing = new Boxing(frame, width, boxBottom - boxTop, !continues, !nextContinues, betweenAt - boxTop);
                            for (var l = firstLine; l < lines.Count; l++)
                                lines[l] = lines[l] with { Boxed = (boxing, lines[l].Top - boxTop) };
                        }
                        if (b == blocks.Count - 1)
                            lastBox = new LastBox(fills.GetRange(drawnFrom, fills.Count - drawnFrom), boxBottom, Width(frame.Bottom));
                        if (!nextContinues)
                            y += frame.BottomShadow;
                    }
                    previousFrame = frame;
                    foreach (var anchor in paragraph.Content.OfType<AnchorInline>())
                    {
                        var (lineTop, x) = lineTops.GetValueOrDefault(anchor, (paragraphTop, 0));
                        var reaches = floats && InCell(anchor.Anchor) ? Reach(scope, anchor, TopOf(anchor), lineTop, fields) : null;
                        anchors.Add(new CellAnchor(anchor, TopOf(anchor), lineTop) { CharacterX = x, Reach = reaches is { Wraps: true } wrapped ? wrapped.Bottom : null });
                        // A cell's row grows down to its drawings that text goes around, whether or not they are laid
                        // out in the cell, not to those in front of or behind the text; vertical alignment moves the
                        // content with all of them (measured with docx/local/cig-*: a 40 pt shape wrapped square or top
                        // and bottom from its paragraph, its line or the margin, layoutInCell 0 too, in modes 15 and 14;
                        // not wrapped the row keeps its line; a bottom-aligned cell's content ends with an unwrapped
                        // shape's bottom; docx/external/libreoffice/extras-ooxmlexport/tdf37153_considerWrapOnObjPos).
                        if (floats && InCell(anchor.Anchor) && Reach(scope, anchor, TopOf(anchor), lineTop, fields) is { } reach)
                        {
                            extent = Math.Max(extent, reach.Bottom);
                            if (reach.Wraps)
                                floatBottom = Math.Max(floatBottom, reach.Bottom);
                        }
                    }
                    // A frame in a cell stands out of the text's flow: the paragraph after it begins a split row's
                    // continuation with what its space before has more than the space after the paragraph above the
                    // frame (measured with docx/local/spg3-12, -14, -15: 12 pt before after a framed paragraph with no
                    // space after below one with 12 pt after keep nothing; core-ooxml-pass/fdo78904_fileHang).
                    if (paragraph.Format.Frame == null)
                        flowAfter = after;
                    if (lines.Count > firstLine)
                        lines[^1] = lines[^1] with { After = context.Profile.OpenDocument ? ownAfter : after, Keep = paragraph.Format.KeepNext == true && context.Profile.SplitRowsKeepLines };
                    // LibreOffice leaves the room above a paragraph out only where the one before it leaves out its own below (measured).
                    previous = context.Profile.OpenDocument && spaced ? NoParagraph : style;
                    first = false;
                    break;
                }
                // A floating table in a cell stands at its position in the cell's text area, at the top of the paragraph
                // after it or of the cell's content, and the text after it goes around it (measured with
                // docx/local/nf-1 to nf-7: tblpX and tblpY from the text's left and the next paragraph's top, the margin
                // as the text, the page from the cell's left edge, tblpXSpec right at the text's right; docx/external/
                // libreoffice/core-layout/floattable-del-empty). One without a vertical position (tblpY 0, no tblpYSpec
                // or inline) not anchored to the text stands in the text as other tables there, the text below it, and
                // with a position the cell's top counts without vertAnchor (measured with docx/local/nh-*, ni-* in modes
                // 14 and 15: without vertAnchor or with margin, after the cell's first paragraph or at its top; with
                // vertAnchor text the text goes beside it, nf-7, ni-1).
                case TableBlock floating when floats && floating.Table.Format.Floating is { } position
                    && !((position.Twips("tblpY") ?? 0) == 0 && position.Attr("tblpYSpec") is null or "inline" && position.Attr("vertAnchor") != "text"):
                {
                    // Laid out as a table nested in the cell, as the tables of the text there are (docx/external/
                    // libreoffice/writerfilter-dmapper/floattable-hidemark: a floating table in a cell in mode 12 keeps
                    // its cell's own margins, no shift or widening of the text's tables before Word 2013).
                    var box = Within(scope, floating.Table, width, fields, previous);
                    double Twips(string name) => position.Twips(name) ?? 0;
                    var x = position.Attr("tblpXSpec") switch
                    {
                        "left" or "inside" => 0,
                        "right" or "outside" => width - box.Width,
                        "center" => (width - box.Width) / 2,
                        _ => Twips("tblpX") - (position.Attr("horzAnchor") == "page" ? edge : 0) - (context.Profile.FloatingTablesByText ? box.Inset : 0),
                    };
                    // It stays inside its cell's lines as drawings do, one wider than the cell at its left line (measured with
                    // docx/local/fic-14, fic-15: tblpX -426 at the left line, a table of 190 pt at 426 twips ending at the right
                    // one, of 250 pt at the left; docx/external/libreoffice/core-objectpositioning/floattable-overlap-cell).
                    if (scope.CellInside is { } inside)
                        x = Math.Max(inside.Left, Math.Min(x, inside.Right - box.Width));
                    var top = Math.Max(0, ((position.Attr("vertAnchor") ?? "margin") is "page" or "margin" ? 0 : y + (first ? 0 : after)) + Twips("tblpY"));
                    // One that may not overlap others (w:tblOverlap never) goes below a floating table of the cell before it
                    // that it would overlap, where it stands across (found by agent BE in Word's PDF of docx/external/
                    // libreoffice/writerfilter-dmapper/floattable-nested-cellstart: the second of two tables at tblpY 0
                    // below the first, at the same x, in mode 12).
                    if (floating.Table.Format.NoOverlap)
                    {
                        var height = box.Rows.Sum(r => r.Height) + (box.Rows.Count > 0 ? box.Rows[^1].BottomBorderWidth : 0);
                        for (var tries = 0; tries < 8; tries++)
                        {
                            var (l, t, r, bottom) = (x - Twips("leftFromText"), top - Twips("topFromText"), x + box.Width + Twips("rightFromText"), top + height + Twips("bottomFromText"));
                            if (cellTables.FirstOrDefault(e => e.Left < r - 0.01 && e.Right > l + 0.01 && e.Top < bottom - 0.01 && e.Bottom > t + 0.01) is not { } other)
                                break;
                            top = other.Bottom + Twips("topFromText");
                        }
                    }
                    var pin = pinned?.GetValueOrDefault(b);
                    if (pin != null)
                        (x, top) = (pin.X, pin.Top);
                    var placedAt = top;
                    var (linesFrom, fillsFrom, strokesFrom, cutsFrom) = (lines.Count, fills.Count, strokes.Count, boundaries.Count);
                    (top, var tableTop) = Rows(box, x - box.Left, top, b);
                    Frame(box, x - box.Left, tableTop, top, fills);
                    floated.UnionWith(lines.Skip(linesFrom));
                    floated.UnionWith(fills.Skip(fillsFrom));
                    floated.UnionWith(strokes.Skip(strokesFrom));
                    if (pin == null)
                    {
                        var sides = box.Kept(context.Profile, x, Twips("leftFromText"), Twips("rightFromText"), inCell: true);
                        var area = new Paginator.Exclusion(sides.Left, tableTop - Twips("topFromText"), sides.Right, top + Twips("bottomFromText"), false, "bothSides");
                        around.Add(area);
                        cellTables.Add(area);
                        placedFloats[b] = new PinnedFloat(x, placedAt, area);
                        reachesBack |= lines.Take(linesFrom).Any(l => Over(l, area));
                    }
                    floatBottom = Math.Max(floatBottom, top);
                    // Where a cut goes through it the text after it begins beside its last part, at that part's top, the
                    // parts before without it (measured with docx/local/nft-*-f, -lf, -ft: a table of three rows over two
                    // pages, the paragraph after it, one line or five beside the table, at the top of page 2 in modes 11
                    // and 15; LibreOffice's core-text/floattable-anchor-height: at the top of page 4 of three).
                    if (boundaries.Count > cutsFrom)
                        (y, after, resumed) = (tableTop, 0, true);
                    break;
                }
                case TableBlock nested:
                {
                    previousFrame = null;
                    y += first ? 0 : context.Led(after, b > 0 && blocks[b - 1] is ParagraphBlock && lines.Count > 0 ? lines[^1].Line.Overhang : 0, 0);
                    var box = Within(scope, nested.Table, width, fields, previous);
                    // Beside the floating tables of the cell it reaches where it fits there whole, else its rows that
                    // reach them below them (docx/local/nfp-1: a table of 300 pt beside one of 100 pt at the cell's
                    // left; floattable-nested-rowspan: one of 330 pt in a cell of 331 pt has its second row below two).
                    var (shift, avoid) = (0.0, false);
                    if (pinned != null && box.Rows.Count > 0)
                    {
                        var height = box.Rows.Sum(r => r.Height) + box.Rows[^1].BottomBorderWidth;
                        var reached = around.Where(e => e.Top < y + height - 0.01 && e.Bottom > y + 0.01
                            && e.Left < box.Left + box.Width - 0.01 && e.Right > box.Left + 0.01).OrderBy(e => e.Left).ToList();
                        if (reached.Count > 0)
                        {
                            var x = box.Left;
                            foreach (var e in reached)
                            {
                                if (e.Left - x >= box.Width - 0.01)
                                    break;
                                x = Math.Max(x, e.Right);
                            }
                            if (x + box.Width <= Math.Max(width, box.Left + box.Width) + 0.01)
                                shift = x - box.Left;
                            else
                                avoid = true;
                        }
                    }
                    (y, var tableTop) = Rows(box, shift, y, b, avoid, nested.Resume);
                    Frame(box, shift, tableTop, y, fills);
                    after = 0;
                    ownAfter = 0;
                    previous = context.Profile.OpenDocument ? NoParagraph : box.Rows.Count > 0 ? context.Styles.ParagraphStyleOf(null) : previous;
                    first = false;
                    break;
                }
            }
        }
        if (pinned == null && reachesBack && (cuts == null || cuts.Count == 0))
            return Content(scope, blocks, width, fields, previous, next, edge, floats, cuts, placedFloats, held);
        if (scope.OfCell && blocks.Count > 0 && blocks[^1] is ParagraphBlock)
        {
            if (context.Profile.CellsDropSpaceAfter)
                after = 0;
            if (context.Profile.CellsDropLineExtra && lines.Count > 0)
                y -= lines[^1].Line.Overhang;
            // What a share of the line height adds below a cell's last line goes by the size of the paragraph's letters alone, whatever font
            // they are of (measured with LibreOffice in ten fonts: 184, 207, 230, 252, 275 and 321 twentieths of a point at 8, 9, 10, 11, 12 and 14).
            else if (context.Profile.OpenDocument && lines.Count > 0 && lines[^1].Line.Overhang > 0
                && blocks[^1] is ParagraphBlock { Format: { LineRule: null or "auto", Line: > 240 and var share, Leading: null or 0 } } closing)
            {
                var size = paragraphs.Styles.Mark(closing.MarkFormat).Size;
                y += Math.Floor(Math.Floor(size * 22.998 + (size > 10.01 ? 0 : 0.5)) * (share / 240 - 1) + 1e-6) / 20 - lines[^1].Line.Overhang;
            }
        }
        if (scope is { Boxed: true, OfCell: false } && context.Profile.OpenDocument && blocks.Count > 0 && blocks[^1] is ParagraphBlock)
        {
            after = 0;
            if (lines.Count > 0)
                y -= lines[^1].Line.Overhang;
        }
        return new CellContent(lines, fills, strokes, Math.Max(y + after, floatBottom))
        {
            Anchors = anchors, Reach = Math.Max(Math.Max(y + after, floatBottom), extent), Floated = floated.Count > 0 ? floated : null,
            LastBox = lastBox, Boundaries = boundaries,
        };

        // The rows of a nested table (block b) from top down, left at left, and the line below the last: where the cuts
        // go through the table, cut as the rows of a table in the text are, the part before ending with the line below
        // its last row, the part after beginning with the table's top line, a row cut in two going on at least as high
        // as its at-least height (measured with docx/local/nft-*: the line below and above the cut, the third row of at
        // least 169.6 pt going on 169.6 pt high with three lines, in modes 11 and 15; LibreOffice's core-text/
        // floattable-anchor-height). Returns how far down the table reaches and where its last part begins. Rows that
        // avoid the floating tables of the cell go on below one they reach, as a part beginning with the table's top
        // line, the part before ending with the line below its last row.
        (double Bottom, double Top) Rows(TableBox box, double left, double top, int b, bool avoid = false, TableResume? resume = null)
        {
            var tableTop = top;
            RowBox? placed = null;
            // A table that goes on from a linked text box before begins with the row it goes on with, cut as the boxes before
            // cut it (RowBox.Resumed).
            var from = 0;
            RowBox? resumed = null;
            var part = new TablePart(resume == null);
            // In an OpenDocument text the header rows of a nested table are repeated, too (measured with LibreOffice), but not where the row below them
            // found no room there before.
            var headers = context.Profile.OpenDocument ? box.Rows.TakeWhile(h => h.Header).ToList() : [];
            if (resume != null && resume.Row < box.Rows.Count)
            {
                from = resume.Row;
                resumed = box.Rows[from].Resumed(resume);
            }
            for (var r = from; r < box.Rows.Count; r++)
            {
                var row = r == from && resumed != null ? resumed : box.Rows[r];
                // The cuts the boxes before made through the row, for a cut through it here (see TableResume).
                var (started, made) = r == from && resume != null ? (resume.Started || resume.Cuts.Count == 0, resume.Cuts) : (false, (IReadOnlyList<(double, bool)>)[]);
                while (avoid && around.FirstOrDefault(e => e.Top < top + row.Height - 0.01 && e.Bottom > top + 0.01
                    && e.Left < left + box.Left + box.Width - 0.01 && e.Right > left + box.Left + 0.01) is { } reached)
                {
                    if (placed != null)
                    {
                        Close(placed, left, top);
                        top += placed.BottomBorderWidth;
                        placed = null;
                    }
                    top = Math.Max(top, reached.Bottom);
                    row = row.AtPageTop();
                    tableTop = top;
                }
                while (cuts != null && cutAt < cuts.Count && cuts[cutAt].Table == b + 1 && top + row.Height + row.BottomBorderWidth > cuts[cutAt].Room + 0.01)
                {
                    var room = cuts[cutAt++].Room;
                    var (available, force) = (room - top - row.CutRoom, top <= partTop + 0.01);
                    // Where the table goes on after the cut: the row cut in two, or moved whole as it stood.
                    var goesOn = made.Count == 0 ? new TableResume(r, true, []) : new TableResume(r, started, made);
                    if (row.Split(available, force: force) is { } parts)
                    {
                        goesOn = new TableResume(r, started, [.. made, (available, force)]);
                        var drawn = lines.Count;
                        Draw(parts.Head, parts.Head.Height, left, top, lines, fills, fills, strokes, anchors);
                        Unit(drawn, parts.Head, top, b);
                        part = part.With(parts.Head, top);
                        top += parts.Head.Height;
                        placed = parts.Head;
                        row = parts.Tail.AtPageTop();
                    }
                    else
                        row = row.AtPageTop();
                    if (placed != null)
                    {
                        Close(placed, left, top, cut: true);
                        Lend(part.Lent(placed, box.Rows[^1], top, cut: true), left);
                        top += placed.CutBottom.Width;
                        part = new TablePart(false);
                    }
                    boundaries.Add(new CellBoundary(lines.Count, fills.Count, strokes.Count, anchors.Count, top, goesOn));
                    tableTop = partTop = top;
                    var bare = placed is { Header: true };
                    placed = null;
                    if (headers.Count > 0 && !row.Header && !part.First && !bare)
                    {
                        foreach (var header in headers)
                        {
                            var above = lines.Count;
                            Draw(header, header.Height, left, top, lines, fills, fills, strokes, anchors);
                            Unit(above, header, top, b);
                            part = part.With(header, top, repeated: true);
                            top += header.Height;
                            placed = header;
                        }
                        partTop = top;
                        row = row.UnderHeads();
                    }
                    (started, made) = (goesOn.Started || goesOn.Cuts.Count == 0, goesOn.Cuts);
                }
                var at = lines.Count;
                Draw(row, row.Height, left, top, lines, fills, fills, strokes, anchors);
                Unit(at, row, top, b);
                part = part.With(row, top);
                top += row.Height;
                placed = row;
            }
            if (placed != null)
            {
                Lend(part.Lent(placed, box.Rows[^1], top, cut: false), left);
                Close(placed, left, top);
                top += placed.BottomBorderWidth;
            }
            return (top, tableTop);
        }

        // The lines below a part's last row: where a cut ends the part, those that close the table there (RowBox.CutBottom).
        void Close(RowBox row, double left, double top, bool cut = false)
        {
            var (borders, lineStrokes, _) = cut ? row.CutBottom : (row.BottomBorders, row.BottomStrokes, row.BottomBorderWidth);
            fills.AddRange(borders.Select(f => f with { X = left + f.X, Y = top + f.Y }));
            strokes.AddRange(lineStrokes.Select(s => s.Offset(left, top)));
        }

        void Lend(IEnumerable<((List<FillRect> Borders, List<Stroke> Strokes) Lines, double Y)> lent, double left)
        {
            foreach (var ((borders, lineStrokes), lentAt) in lent)
            {
                fills.AddRange(borders.Select(f => f with { X = left + f.X, Y = lentAt + f.Y }));
                strokes.AddRange(lineStrokes.Select(s => s.Offset(left, lentAt)));
            }
        }

        // The lines of a nested table's row go with what of the row has to stand together.
        void Unit(int from, RowBox row, double rowTop, int b)
        {
            var bottom = rowTop + (row.CantSplit ? row.Height : row.TopWidth + row.Least);
            for (var k = from; k < lines.Count; k++)
                lines[k] = lines[k] with { UnitHeight = Math.Max(lines[k].UnitHeight, bottom - lines[k].Top), Nest = b + 1 };
        }
    }

    /// <summary>
    /// Draws a row (or the part of it on a page) <paramref name="height"/> points high at (left, top): shading, the
    /// lines at its top and through it, the diagonals and its cells' content.
    /// </summary>
    public static void Draw(RowBox row, double height, double left, double top, List<PlacedLine> lines, List<FillRect> shading, List<FillRect> borders, List<Stroke> strokes,
        List<CellAnchor>? anchors = null)
    {
        foreach (var (x, width, color) in row.Shading)
            shading.Add(new FillRect(left + x, top, width, height, color));
        foreach (var fill in row.Frames)
            borders.Add(fill with { X = left + fill.X, Y = top + fill.Y });
        foreach (var fill in row.TopBorders)
            borders.Add(fill with { X = left + fill.X, Y = top + fill.Y });
        strokes.AddRange(row.TopStrokes.Select(s => s.Offset(left, top)));
        borders.AddRange(row.Foot.Select(f => f with { X = left + f.X, Y = top + height + f.Y }));
        strokes.AddRange(row.FootStrokes.Select(s => s.Offset(left, top + height)));
        foreach (var stripe in row.Verticals)
        {
            if (stripe.Dash != null)
                strokes.Add(new Stroke(left + stripe.X + stripe.Width / 2, top, left + stripe.X + stripe.Width / 2, top + height, stripe.Width, stripe.Color, stripe.Dash));
            else
                borders.Add(new FillRect(left + stripe.X, top, stripe.Width, height, stripe.Color) { Reach = 1.5 * stripe.Width });
        }
        foreach (var cell in row.Cells)
        {
            var (from, to, down, up) = cell.Diagonals;
            if (down is { Visible: true })
                strokes.Add(new Stroke(left + from, top + row.TopWidth, left + to, top + height, down.Width, down.Color, Dash(down)));
            if (up is { Visible: true })
                strokes.Add(new Stroke(left + to, top + row.TopWidth, left + from, top + height, up.Width, up.Color, Dash(up)));
            // What a nested row's line carries counts what the cell's alignment lowered it by too, so that a cut at a
            // centered cell's line takes the row's top line along (LibreOffice's extras-layout/
            // tdf170381-split-float-table-in-normal-table: an empty centered row of a nested table that goes on on the
            // next page goes there whole, its top line too).
            foreach (var line in cell.Lines)
            {
                // LibreOffice cuts at the cell's lower distance already.
                var end = row.Open != null ? row.Height - cell.BottomMargin : row.Height;
                var room = row.Exact && cell is { Span: <= 1, GoesOn: false } && line.Angle == 0 && line.Top + line.Line.Height > end + 0.01 ? end - line.Top : double.MaxValue;
                lines.Add(line with
                {
                    Left = left + line.Left, Top = top + line.Top, Carry = cell.ContentTop + cell.Lowered + line.Carry,
                    CarryBelow = cell.BottomMargin + row.BottomBorderWidth + line.CarryBelow, Shown = room < (line.Shown ?? double.MaxValue) ? room : line.Shown,
                });
            }
            foreach (var fill in cell.Fills)
                borders.Add(fill with { X = left + fill.X, Y = top + fill.Y });
            strokes.AddRange(cell.Strokes.Select(s => s.Offset(left, top)));
            anchors?.AddRange(cell.Anchors.Select(a => a.Offset(left, top)));
        }
    }

    /// <summary>The frame of a table with cell spacing from <paramref name="top"/> to <paramref name="bottom"/>.</summary>
    public static void Frame(TableBox box, double left, double top, double bottom, List<FillRect> borders)
    {
        var (t, l, b, r) = box.Frame;
        var x = left + box.Left;
        if (t is { Visible: true })
            borders.Add(new FillRect(x, top, box.Width, t.Total, t.ColorOf("top", cell: false)));
        if (b is { Visible: true })
            borders.Add(new FillRect(x, bottom - b.Total, box.Width, b.Total, b.ColorOf("bottom", cell: false)));
        if (l is { Visible: true })
            borders.Add(new FillRect(x, top, l.Total, bottom - top, l.ColorOf("left", cell: false)));
        if (r is { Visible: true })
            borders.Add(new FillRect(x + box.Width - r.Total, top, r.Total, bottom - top, r.ColorOf("right", cell: false)));
    }
}
