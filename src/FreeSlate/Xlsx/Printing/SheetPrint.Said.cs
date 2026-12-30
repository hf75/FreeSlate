using System.Xml.Linq;
using FreeSlate.Text;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Printing;

/// <summary>What is otherwise where a sheet prints in the sizes its file says (see <see cref="SaidSizes"/>).</summary>
sealed partial class SheetPrint
{
    /// <summary>Those sizes; null for a sheet that prints as Excel prints it.</summary>
    readonly SaidSizes? said;

    readonly SaidLines? saidRows, saidColumns;

    /// <summary>Whether the sheet prints in the sizes its file says.</summary>
    public bool AsSaid => said != null;

    (SaidSizes?, SaidLines?, SaidLines?) Said(SaidSizes? sizes) =>
        sizes == null ? default : (sizes, new(SaidRow), new(column => Pixels(column) is > 0 and var pixels ? said!.WidthOf(Sheet, column, pixels) : 0));

    int OfPoints(double points) => (int)Math.Round(points * Paper.Dpi / 72 * Scale / 100, MidpointRounding.AwayFromZero);

    /// <summary>The room around the text of the cell that is drawn, and whether an indent is part of it.</summary>
    (SaidRoom Room, bool Known) around = (SaidRoom.Usual, false);

    /// <summary>Has the room around texts be that of a cell.</summary>
    /// <returns>How far the text stands to the right of where it did with the same room at both sides.</returns>
    public double Enter(int row, int column)
    {
        around = said!.RoomAt(Sheet, row, column);
        return OfPoints((around.Room.Left - around.Room.Right) / 2);
    }

    public int RoomAbove => OfPoints(around.Room.Top);

    public int RoomBelow => OfPoints(around.Room.Bottom);

    /// <summary>
    /// The cells an object lies over as far as it is seen: LibreOffice takes the corners of one that is turned, which lie beside the cells of its frame, and one that lies on the edge of two cells for
    /// one in the second (measured).
    /// </summary>
    RangeRef Under(SheetDrawings.Anchor anchor)
    {
        if (!AsSaid)
            return reached.TryGetValue(anchor, out var cells) ? cells : reached[anchor] = Reached(anchor);
        var beyond = anchor.Beyond;
        if (anchor.At == null && anchor.Turn % 180 == 0 && beyond == default)
            return new(anchor.Row, anchor.Column, anchor.ToRow, anchor.ToColumn);
        // EMU in a hundredth of a millimeter.
        const double Unit = 360;
        static double Into(SaidLines lines, int line, long offset, double screen) => lines.Edge(line) + SheetDrawings.Offset(offset, lines.Place(line).Size, screen);
        var (left, top) = anchor.At is var (x, y) ? (x / Unit, y / Unit)
            : (Into(saidColumns!, anchor.Column, anchor.ColumnOffset, ScreenWidth(anchor.Column)), Into(saidRows!, anchor.Row, anchor.RowOffset, ScreenHeight(anchor.Row)));
        var (right, bottom) = anchor.At != null || anchor.Sized ? (left + anchor.Width / Unit, top + anchor.Height / Unit)
            : (Into(saidColumns!, anchor.ToColumn, anchor.ToColumnOffset, ScreenWidth(anchor.ToColumn)), Into(saidRows!, anchor.ToRow, anchor.ToRowOffset, ScreenHeight(anchor.ToRow)));
        (left, top, right, bottom) = anchor.Covers(left, top, right, bottom);
        (left, top, right, bottom) = (left - beyond.Left, top - beyond.Top, right + beyond.Right, bottom + beyond.Bottom);
        return new(saidRows!.Holding(top, anchor.Row, Grid.Rows - 1), saidColumns!.Holding(left, anchor.Column, Grid.Columns - 1),
            saidRows.Holding(bottom, anchor.ToRow, Grid.Rows - 1), saidColumns.Holding(right, anchor.ToColumn, Grid.Columns - 1));
    }

    readonly Dictionary<SheetDrawings.Anchor, RangeRef> reached = new(ReferenceEqualityComparer.Instance);

    /// <summary>
    /// The cells an object counts for on Excel's paper: those it is seen over there, up to a dot beyond it. One that keeps its size lies over other rows and columns than on the screen, whose sizes are not
    /// the paper's (measured with 200 objects at one cell and at none, what is seen of one see <see cref="SheetDrawings.Seen"/>).
    /// </summary>
    RangeRef Reached(SheetDrawings.Anchor anchor)
    {
        var said = new RangeRef(anchor.Row, anchor.Column, anchor.ToRow, anchor.ToColumn);
        if (anchor.Kept != null || Drawings is not { } drawings)
            return said;
        const double Emu = 914400.0 / Paper.Dpi;
        double Into(int cell, long offset, bool down) => down ? SheetDrawings.Offset(offset, Row100(cell), ScreenHeight(cell)) : SheetDrawings.Offset(offset, Column100(cell), ScreenWidth(cell));
        static double Between(int first, int last, Func<int, int> size)
        {
            var sum = 0.0;
            for (var i = first; i < last; i++)
                sum += size(i);
            return sum;
        }
        var (row, column) = anchor.At != null ? (0, 0) : (anchor.Row, anchor.Column);
        var (left, top) = anchor.At is var (x, y) ? (x / Emu, y / Emu) : (Into(column, anchor.ColumnOffset, false), Into(row, anchor.RowOffset, true));
        var (width, height) = anchor.Sized ? (anchor.Width / Emu, anchor.Height / Emu)
            : (Between(column, anchor.ToColumn, Column100) + Into(anchor.ToColumn, anchor.ToColumnOffset, false) - left, Between(row, anchor.ToRow, Row100) + Into(anchor.ToRow, anchor.ToRowOffset, true) - top);
        const double Point = Paper.Dpi / 72.0;
        var seen = drawings.Seen(anchor, Math.Max(0, width) / Point, Math.Max(0, height) / Point);
        var (before, after) = FromRight ? (width / Point - seen.Right, width / Point - seen.Left) : (seen.Left, seen.Right);
        var over = new RangeRef(Holding(row, top + seen.Top * Point, Grid.Rows, Row100), Holding(column, left + before * Point, Grid.Columns, Column100),
            Holding(row, top + seen.Bottom * Point + 1, Grid.Rows, Row100), Holding(column, left + after * Point + 1, Grid.Columns, Column100));
        return anchor.Sized || anchor.Turn % 180 != 0 ? over : over.Union(said);

        // The line that holds a place so many dots behind where the first begins, or before it.
        static int Holding(int first, double at, int count, Func<int, int> size)
        {
            var line = first;
            for (; line < count - 1 && size(line) is var dots && at >= dots; line++)
                at -= dots;
            while (at < 0 && line > 0)
                at += size(--line);
            return line;
        }
    }

    List<SheetDrawings.Anchor>? saidNotes;

    /// <summary>
    /// The notes that show as LibreOffice draws them, each box with the line to its cell over it. That line's tip lies a tenth of a millimeter within the right corner above of the cell, or of the
    /// range it begins; a box does not leave the sheet; a note of a hidden row does not show, one of a hidden column does (all measured with its version 26.8).
    /// </summary>
    public List<SheetDrawings.Anchor> SaidNotes
    {
        get
        {
            if (saidNotes != null)
                return saidNotes;
            saidNotes = [];
            if (!AsSaid)
                return saidNotes;
            const double Point = 72 / 2540.0, Within = 0.1 / 25.4 * 72;
            foreach (var box in ShownBoxes)
            {
                if (box.Said is not { } note || saidRows!.Twips(box.Cell.Row) == 0)
                    continue;
                var range = Sheet.MergedAt(box.Cell.Row, box.Cell.Column) ?? new RangeRef(box.Cell);
                var (x, y) = (saidColumns!.Edge(range.LastColumn + 1) * Point, saidRows.Edge(range.Row) * Point);
                var (left, top) = note.Beside(x, y);
                var height = note.Height;
                if (Boxes!.Drawn!.Needed(note.Box, note.Width, note.Height) is { } needed)
                {
                    height = Math.Max(height, needed);
                    // A text at the bottom of its box or in its middle grows upwards, or both ways, but for the paddings (measured with 54 boxes).
                    var body = note.Box.Descendants().First(e => e.Name.LocalName == "bodyPr");
                    var beyond = note.Height > 0 ? needed - ((body.Long("tIns") ?? 45720) + (body.Long("bIns") ?? 45720)) / 12700.0 - note.Height : 0;
                    top -= Math.Max(0, beyond) * (body.Str("anchor") switch { "b" => 1, "ctr" => 0.5, _ => 0 });
                }
                SheetDrawings.Anchor At(XElement shape, double left, double top, double width, double height) => new(box.Cell.Column, 0, box.Cell.Row, 0, box.Cell.Column, 0, box.Cell.Row, 0, true, Emu(width), Emu(height), shape)
                    { At = (Emu(left), Emu(top)) };
                // Something from point to point.
                void Along(IReadOnlyCollection<(double X, double Y)> points, XElement? line, XElement? fill)
                {
                    var (l, t) = (points.Min(p => p.X), points.Min(p => p.Y));
                    saidNotes.Add(At(SheetDrawings.Way([.. points.Select(p => (Emu(p.X - l), Emu(p.Y - t)))], line, fill), l, t, points.Max(p => p.X) - l, points.Max(p => p.Y) - t));
                }
                if (note.Shade is { } shade)
                    Along([.. shade.Beside(note.Width, height).Select(p => (p.X + left, p.Y + top))], null, shade.Fill);
                saidNotes.Add(At(note.Box, left, top, note.Width, height));
                if (note.Line != null)
                    Along(note.Leaves.Line(left, top, note.Width, height, (x - Within, y + Within)), note.Line, null);
            }
            return saidNotes;

            static long Emu(double points) => (long)Math.Round(points * 12700);
        }
    }

    /// <summary>How far a circle around a cell reaches beyond it at its sides and above and below, in hundredths of a millimeter (measured with LibreOffice 26.8).</summary>
    public const double CircleWide = 250, CircleHigh = 70;

    /// <summary>
    /// The room the arrows and circles of auditing take: they count for the pages as other objects do (measured with LibreOffice, whose circle around a cell in a page's last
    /// column needs the next page, too).
    /// </summary>
    IEnumerable<SheetDrawings.Anchor> Marked
    {
        get
        {
            if (!AsSaid || Sheet.Marks is not { } marks)
                yield break;
            const double Unit = 360;
            static SheetDrawings.Anchor Box(CellRef cell, double left, double top, double right, double bottom) => new(cell.Column, 0, cell.Row, 0, cell.Column, 0, cell.Row, 0, true,
                (long)((right - left) * Unit), (long)((bottom - top) * Unit), new XElement("mark")) { At = ((long)(left * Unit), (long)(top * Unit)) };
            (double X, double Y) Knot(CellRef cell) => ((saidColumns!.Edge(cell.Column) * 3 + saidColumns.Edge(cell.Column + 1)) / 4, (saidRows!.Edge(cell.Row) + saidRows.Edge(cell.Row + 1)) / 2);
            foreach (var arrow in marks.Arrows)
            {
                var to = Knot(arrow.To);
                var from = arrow.Direction switch
                {
                    TraceDirection.Cells => Knot(arrow.From.First),
                    TraceDirection.FromOtherSheets => (X: to.X < 1000 ? to.X + 1212 : to.X - 1212, Y: to.Y < 1000 ? to.Y + 1212 : to.Y - 1212),
                    _ => to,
                };
                yield return Box(arrow.To, Math.Min(from.X, to.X), Math.Min(from.Y, to.Y), Math.Max(from.X, to.X), Math.Max(from.Y, to.Y));
            }
            foreach (var range in marks.Circles)
                yield return Box(range.First, saidColumns!.Edge(range.Column) - CircleWide, saidRows!.Edge(range.Row) - CircleHigh, saidColumns.Edge(range.LastColumn + 1) + CircleWide,
                    saidRows.Edge(range.LastRow + 1) + CircleHigh);
        }
    }

    /// <summary>How much of a page these columns, or these rows, are taken to fill where its cells are centred.</summary>
    public double Extent(int[] lines, bool rows) =>
        (rows ? saidRows : saidColumns) is { } said ? lines.Sum(line => said.Exact(line, Scale)) : rows ? lines.Sum(RowHeight) : lines.Sum(ColumnWidth);

    // ---------------------------------------------------------------- rows

    /// <summary>LibreOffice finds the heights of so many rows anew when it opens a file, and takes those of the others as they are said.</summary>
    internal const int FoundAnew = 201;

    double SaidRow(int row)
    {
        var line = Sheet.Cells.Row(row);
        if (IsHidden(line))
            return 0;
        if (Fixed(line, row) is { } own)
            return own;
        if (said!.RowOf(Sheet, row) is { Last: >= FoundAnew } run)
            return run.Points;
        if (row >= FoundAnew)
            return Needed(line, row) / 20;
        found ??= Found();
        return found[row];
    }

    /// <summary>The height a row has whatever it holds; null for one that follows what it holds.</summary>
    double? Fixed(Row? line, int row) =>
        line != null && !double.IsNaN(line.Height) ? (line.Flags & RowFlags.CustomHeight) != 0 ? said!.HeightOf(Sheet, row, line.Height) : null
        : Fits.SetsRows && (line == null || !Fits.Follows(line)) ? said!.HeightOf(Sheet, row, Fits.UnlistedPoints) : null;

    double[]? found;

    /// <summary>
    /// The heights of the first rows that follow what they hold. Neighbours that need the same keep what the file says of them
    /// where that is right to the pixel for all of them, and else all have what they need (measured).
    /// </summary>
    double[] Found()
    {
        var heights = new double[FoundAnew];
        var (first, needed, right) = (0, double.NaN, true);
        void Close(int end)
        {
            for (var r = first; r < end && !double.IsNaN(needed); r++)
                heights[r] = right && said!.RowOf(Sheet, r).Points is > 0 and var kept ? kept : needed / 20;
        }
        for (var r = 0; r < FoundAnew; r++)
        {
            var line = Sheet.Cells.Row(r);
            var run = said!.RowOf(Sheet, r);
            var need = IsHidden(line) || run.Last >= FoundAnew || Fixed(line, r) != null ? double.NaN : Needed(line, r);
            if (!need.Equals(needed))
            {
                Close(r);
                (first, needed, right) = (r, need, true);
            }
            right &= run.Points == 0 || Math.Floor(run.Points * 20 / LinePixel) == Math.Floor(need / LinePixel);
        }
        Close(FoundAnew);
        return heights;
    }

    /// <summary>What the cells of a format need in twentieths of a point for a line, and whether what they hold can make them higher.</summary>
    readonly Dictionary<int, (double Line, bool Shapes, SaidRoom Room, bool Known)> needs = [];

    (double Line, bool Shapes, SaidRoom Room, bool Known) Need(int style)
    {
        if (!needs.TryGetValue(style, out var need))
        {
            var format = Sheet.Workbook.Styles.CellFormat(style);
            var known = said!.Rooms.TryGetValue(style, out var room);
            needs[style] = need = Need(format, known ? room : SaidRoom.Usual, known);
        }
        return need;
    }

    static (double Line, bool Shapes, SaidRoom Room, bool Known) Need(CellFormat format, SaidRoom room, bool known) =>
        (Math.Floor(format.Font.Size * 20 * 1.18 + 1e-6) + Math.Round(room.Top * 20) + Math.Round(room.Bottom * 20) - 23, format.Alignment.TextRotation != 0 || Breaks(format.Alignment), room, known);

    /// <summary>
    /// What the cells need in twentieths of a point that hold nothing of their own in a row whose cells the file names up to a
    /// column: those named look like the row or their columns do, those not named like the sheet's cells (measured).
    /// </summary>
    double Plain(Row? line, int named, int columns)
    {
        var twips = named < columns ? Need(0).Line : 0;
        named = Math.Min(named, columns);
        void Look(int first, int last, int style)
        {
            last = Math.Min(last, named - 1);
            if (first <= last && Need(style).Line is var need && need > twips && (line == null || Fitting.Listed(line, first, last) <= last - first))
                twips = need;
        }
        if (line != null && (line.Flags & RowFlags.CustomFormat) != 0)
            Look(0, named - 1, line.Style);
        else
        {
            var next = 0;
            foreach (var run in columnLooks ??= ColumnList.Read(Sheet).Runs.Where(run => run.Look.Style != 0).Select(run => (run.First, run.Last, run.Look.Style)).ToList())
            {
                Look(next, run.First - 1, 0);
                Look(run.First, run.Last, run.Style);
                next = run.Last + 1;
            }
            Look(next, named - 1, 0);
        }
        return twips;
    }

    List<(int First, int Last, int Style)>? columnLooks;

    (double Least, List<(int First, int Last, double Need)> Columns)? unlisted;

    /// <summary>What the cells need that rows do not list: those without a format of their columns' own, and column by column those that need more.</summary>
    (double Least, List<(int First, int Last, double Need)> Columns) Unlisted
    {
        get
        {
            if (unlisted is { } known)
                return known;
            var formatted = ColumnList.Read(Sheet).Runs.Where(run => run.Look.Style != 0).ToList();
            var least = Math.Max(256, formatted.Sum(run => run.Last - run.First + 1) >= Grid.Columns ? 0 : Need(0).Line);
            unlisted = known = (least, [.. formatted.Select(run => (run.First, run.Last, Need: Need(run.Look.Style).Line)).Where(run => run.Need > least)]);
            return known;
        }
    }

    /// <summary>A pixel of the screen the lines of a text are counted in, in twentieths of a point.</summary>
    const double LinePixel = 14.925;

    /// <summary>
    /// The twentieths of a point a row needs that follows what it holds, as the programs fit it that write files of OpenDocument
    /// (measured with LibreOffice 26.8: twelve fonts in sixteen sizes, and one by one what counts): 256 at least; for each cell,
    /// also an empty one, 1.18 times the size of its font and the room above and below it but 23; for a text of several lines or
    /// fonts what its letters take line by line in whole pixels of the screen, and that room in these; for a turned text the box
    /// around it. Cells merged with cells below them do not count, those merged with cells beside them have the room of all.
    /// </summary>
    double Needed(Row? line, int row)
    {
        var (twips, columns) = Unlisted;
        // Of a file as it was opened is known what each row names, and how many of the columns count.
        var count = Grid.Columns;
        if (said!.RowOf(Sheet, row) is { First: >= 0 } run)
            twips = Math.Max(256, Plain(line, run.Named, count = said.Rows[Sheet].Columns));
        else if (line != null && (line.Flags & RowFlags.CustomFormat) != 0)
            twips = Math.Max(256, Need(line.Style).Line);
        else
        {
            foreach (var (first, last, more) in columns)
            {
                if (more > twips && (line == null || Fitting.Listed(line, first, last) <= last - first))
                    twips = more;
            }
        }
        for (var k = 0; line != null && k < line.Count; k++)
        {
            ref readonly var cell = ref line.Cells[k];
            if (cell.Column >= count)
                break;
            var need = Need(cell.Style);
            // Of a cell a condition holds for the line of its own font counts as well as what it shows then; an empty one keeps to its own (measured).
            var least = 0.0;
            var laid = cell.Kind != ValueKind.Empty && said.LookAt(Sheet, row, cell.Column) != null;
            if (laid)
            {
                least = cell.TextItem is Strings.RichText || Sheet.Workbook.Styles.CellFormat(cell.Style).Alignment.TextRotation is 90 or 180 ? 0 : need.Line;
                need = Need(Style(row, cell.Column), said.RoomAt(Sheet, row, cell.Column).Room, need.Known);
            }
            var shaped = cell.Kind != ValueKind.Empty && (laid || need.Shapes || cell.TextItem is Strings.RichText || cell.Kind == ValueKind.Text && cell.Value.Text.AsSpan().ContainsAny('\n', '\r'));
            if (!shaped && Math.Max(least, need.Line) <= twips || Sheet.MergedAt(row, cell.Column) is { } range && range.LastRow > range.Row)
                continue;
            twips = Math.Max(Math.Max(twips, least), shaped && Shaped(row, cell, need.Room, need.Known, laid) is { } pixels
                ? Math.Max(pixels * LinePixel, laid || cell.TextItem is Strings.RichText || Style(row, cell.Column).Alignment.TextRotation is 90 or 180 ? 0 : need.Line) : need.Line);
        }
        return Math.Floor(twips);
    }

    static bool Breaks(CellAlignment alignment) => alignment.Horizontal != HorizontalAlignment.Fill
        && (alignment.WrapText || alignment.Horizontal is HorizontalAlignment.Justify or HorizontalAlignment.Distributed || alignment.Vertical is VerticalAlignment.Justify or VerticalAlignment.Distributed);

    /// <summary>The printer pixels a text has across some columns, less the room around it and its indent, all of them whole twentieths of a point (measured to one of these).</summary>
    public double Across(int from, int to) =>
        (Enumerable.Range(from, to - from + 1).Sum(c => (double)saidColumns!.Twips(c)) - Math.Round(around.Room.Left * 20) - Math.Round(around.Room.Right * 20)) * Paper.Dpi / 1440 * Scale / 100;

    /// <summary>The twentieths of a point a column has for a pixel of the screen where lines are counted for the height of a row: some three percent more than there should be.</summary>
    const double ColumnPixel = 15.4403;

    Dictionary<long, bool>? filtering;

    /// <summary>
    /// The pixels of the screen the lines of a text have for that: the columns, hidden ones too, the paddings and an indent at the left each cut to
    /// whole ones, and one less. The button of a filter takes 20 of them (measured with texts of 25 to 804 pixels). Across are those of
    /// all of it, cut to whole ones at once and without the button.
    /// </summary>
    (double Room, double Across) OnScreen(int row, int from, int to, in SaidRoom around, HorizontalAlignment horizontal)
    {
        static double Whole(double points) => Math.Floor(Math.Round(points * 20) / ColumnPixel + 1e-6);
        var (left, right) = (horizontal == HorizontalAlignment.Left ? around.Indent : 0, horizontal == HorizontalAlignment.Right ? around.Indent : 0);
        var (room, across) = (-1 - Whole(around.Left - left) - Whole(left) - Whole(around.Right - right), -around.Left - around.Right);
        for (var c = from; c <= to; c++)
        {
            var width = said!.WidthOf(Sheet, c, Sheet.OwnPixels(c));
            (room, across) = (room + Whole(width), across + width);
        }
        return (HasButton(row, from) ? room - 20 : room, Whole(across));
    }

    bool HasButton(int row, int column) => (filtering ??= Sorting.Filtering.Buttons(Sheet)).ContainsKey(Grid.Key(row, column));

    /// <summary>The pixels of the screen a text takes that is turned, or of several lines or fonts; null for one line of one font.</summary>
    /// <param name="any">Whether that of one line of one font is wanted too.</param>
    double? Shaped(int row, in Cell cell, in SaidRoom around, bool known, bool any = false)
    {
        var free = Math.Floor(around.Top * 20 / LinePixel) + Math.Floor(around.Bottom * 20 / LinePixel);
        var format = Style(row, cell.Column);
        var alignment = format.Alignment;
        var text = Sheet.Text(row, cell.Column, 100);
        if (text.Length == 0)
            return null;
        var runs = cell.Kind == ValueKind.Text && Sheet.RichText(row, cell.Column) is { } rich && rich.Text == text ? rich.Runs(format.Font, Sheet.Workbook.Styles.DefaultFont) : null;
        var spans = (runs is { Count: > 0 } ? runs.Select(r => (r.Text, r.Font)) : [(text, format.Font)]).Select(r => (r.Text, r.Font, Data: Sheet.Workbook.Styles.Face(r.Font).Data)).ToList();
        static double Whole(double pixels) => Math.Round(pixels, MidpointRounding.AwayFromZero);
        // Lowered letters, 58 percent as large, stand a third of the size deeper; raised ones never reach above the others (measured in 60 of 64 rows of four fonts).
        var reach = spans.ConvertAll(s => (SaidSizes.Letters(s.Data), Whole(s.Font.Size * 4 / 3)) is var ((ascent, descent), pixels)
            ? (Above: Whole(ascent * pixels), Below: Math.Max(Whole(descent * pixels), s.Font.VerticalAlign == Styles.FontVerticalAlign.Subscript ? Whole(0.33 * pixels) + Whole(descent * Whole(0.58 * pixels)) : 0)) : default);
        var one = reach.Max(r => r.Above) + reach.Max(r => r.Below);
        if (alignment.TextRotation == 255)
            return text.EnumerateRunes().Count(rune => rune.Value is not ('\n' or '\r')) * one + free;
        var alone = cell.Kind == ValueKind.Text && !Breaks(alignment) && BreaksLines(Sheet.Workbook, alignment, text);
        var wraps = cell.Kind == ValueKind.Text && (alone || Breaks(alignment));
        var turned = alignment.TextRotation is > 90 and <= 180 ? alignment.TextRotation - 90 : alignment.TextRotation;
        if (!wraps && turned == 0)
            return any || runs is { Count: > 0 } ? one + free : null;
        var pixels = spans.ConvertAll(s => new SaidWidths(s.Data, Whole(s.Font.Size * 4 / 3)));
        var (sin, cos) = Math.SinCos(turned * Math.PI / 180);
        // An upright text of one line is taken for one also where it wraps.
        var (room, plain, most) = (double.MaxValue, (!wraps || turned == 90 && !text.AsSpan().ContainsAny('\n', '\r')) && runs is not { Count: > 0 }, double.MaxValue);
        if (wraps && turned != 90 && !alone)
        {
            var last = Sheet.MergedAt(row, cell.Column)?.LastColumn ?? cell.Column;
            (room, var across) = OnScreen(row, cell.Column, last, around, alignment.Horizontal);
            room -= known ? 0 : Math.Floor(alignment.Indent * 200 / ColumnPixel);
            // A slanted text and one beside a button, if of one font, are taken for one line without a look at it where what this needs, by letters of whole pixels, is
            // no more than nine tenths of the room: how wide it is, turned as it is, or how long a line of the cell is at that angle where it goes with an edge.
            if ((turned != 0 || HasButton(row, cell.Column)) && runs is not { Count: > 0 } && !text.AsSpan().ContainsAny('\n', '\r')
                && text.EnumerateRunes().Sum(rune => Whole(pixels[0].Exact(rune.Value))) is var wide
                && Math.Floor(turned == 0 ? wide : around.Edge == SaidEdge.Inside ? wide * cos + one * sin : one / sin) <= 0.9 * across)
                (room, plain) = (double.MaxValue, true);
            // No slanted text that wraps makes its row higher than six times its letters.
            if (turned != 0)
                most = 6 * Whole(format.Font.Size * 4 / 3);
        }
        var lines = TextLines.Break(spans.Zip(pixels, (s, widths) => new TextSpan(s.Text, widths, 0)).ToList(), Math.Max(1, room), SaidSizes.Stops * 4 / 3);
        var height = lines.Select((_, k) => TextLines.Runs(lines, k).ToList()).Sum(used => used.Max(r => reach[r].Above) + used.Max(r => reach[r].Below));
        if (turned == 0)
            return height + free;
        // Each letter of a text of one line and one font counts in whole pixels, those of others as wide as they are, without the blanks at the end.
        double Width(TextLine line)
        {
            var wide = 0.0;
            for (var k = line.Pieces.Count - 1; k >= 0; k--)
            {
                var piece = line.Pieces[k];
                var letters = spans[piece.Run].Text.AsSpan(piece.Start, piece.Length);
                foreach (var rune in (plain || wide > 0 ? letters : letters.TrimEnd(' ')).EnumerateRunes())
                    wide += plain ? Whole(pixels[piece.Run].Exact(rune.Value)) : pixels[piece.Run].Exact(rune.Value);
            }
            return wide;
        }
        var tall = lines.Max(Width) * sin + height * cos;
        return Math.Min(most, plain ? Math.Floor(tall) : Whole(tall)) + free;
    }

    // ---------------------------------------------------------------- headers and footers

    /// <summary>
    /// The room for the sheet's headers or footers as the file says it. Where the margins were set since, what these leave, a quarter
    /// of a centimeter of it free towards the cells.
    /// </summary>
    public SaidBand Band(bool footer)
    {
        if (Kept(footer) is { } band)
            return band;
        var room = Math.Max(0, footer ? Settings.Bottom - Settings.Footer : Settings.Top - Settings.Header) * 72;
        return new SaidBand(room, Math.Min(room, 0.25 / 2.54 * 72), 0, 0, false);
    }

    /// <summary>The room the file says, while the margins are its own.</summary>
    SaidBand? Kept(bool footer) => said!.Pages.GetValueOrDefault(Sheet) is { } page && (footer ? (page.Footer, page.Bottom) : (page.Header, page.Top)) is var (edge, inner)
        && Math.Abs(edge - (footer ? Settings.Footer : Settings.Header)) < 1e-4 && Math.Abs(inner - (footer ? Settings.Bottom : Settings.Top)) < 1e-4 ? footer ? page.Below : page.Above : null;

    /// <summary>
    /// The last column a text reaches in LibreOffice, which measures it for this on a screen of 96 dpi, with letters of whole pixels, and
    /// adds the paddings and the indent of its cell, each cut to whole pixels. The columns count in twentieths of a point, of which a
    /// pixel is 15 less half a percent (measured with texts of 25 to 1,234 pixels, to a fiftieth of a millimeter).
    /// </summary>
    /// <param name="width">The printer pixels of the text.</param>
    /// <param name="centred">Whether it stands in the middle of its cell, half of what is too wide for that at either side.</param>
    int Flows(double width, double size, in SaidRoom room, int column, bool centred)
    {
        static double Whole(double points) => Math.Floor(Math.Round(points * 20) / 15 + 1e-6);
        var letters = size * 96 / 72;
        var pixels = Math.Round(width * 96 / Paper.Dpi * Math.Round(letters) / letters) + Whole(room.Left - room.Indent) + Whole(room.Indent) + Whole(room.Right);
        var missing = (long)(pixels * 15 / 1.0051) - saidColumns!.Twips(column);
        if (centred)
            missing /= 2;
        for (; missing > 0 && column + 1 < Grid.Columns; missing -= saidColumns.Twips(column))
            column++;
        return column;
    }

    readonly double[] needed = [-1, -1];

    /// <summary>The points of the headers or footers at 100 percent: what the file says, or what the highest of them needs.</summary>
    public double BandHeight(bool footer)
    {
        var band = Band(footer);
        if (band.Fixed)
            return band.Height;
        ref var texts = ref needed[footer ? 1 : 0];
        if (texts < 0)
            texts = HeaderFooter.Needed(this, footer, Kept(footer) != null);
        return texts > 0 ? Math.Max(band.Height, texts + band.Gap) : band.Height;
    }

    /// <summary>
    /// The twentieths of a point there are for the rows or columns of a page: LibreOffice compares these with the sizes rows and
    /// columns have at 100 percent, the page without its margins scaled up instead (108 of 108 probes).
    /// </summary>
    int SaidRoomFor(bool rows, int scale)
    {
        var (width, height) = Settings.PaperMillimetres ?? Paper.Size(PaperNumber);
        if (Settings.Landscape)
            (width, height) = (height, width);
        // The first and the last twip of the room are taken to the scale, each cut off (measured with 26.8, twip by twip at seven scales).
        var before = Twips(rows ? Settings.Header : Settings.Left);
        var last = Twips((rows ? height : width) / 25.4) - Twips(rows ? Settings.Footer : Settings.Right) - 1;
        var room = last * 100 / scale - before * 100 / scale + 1;
        if (rows)
            room -= Twips(BandHeight(footer: false) / 72) + Twips(BandHeight(footer: true) / 72);
        return Settings.Headings ? room - (rows ? 256 : 567) : room;

        static int Twips(double inches) => (int)Math.Round(inches * 1440, MidpointRounding.AwayFromZero);
    }

    /// <summary>The headers and footers are printed at the sheet's scale and leave the cells as much more room (measured).</summary>
    int Edge(bool footer, int scale) =>
        Paper.InchPixels(footer ? Settings.Footer : Settings.Header) + (int)Math.Round(BandHeight(footer) * Paper.Dpi / 72 * scale / 100, MidpointRounding.AwayFromZero);
}
