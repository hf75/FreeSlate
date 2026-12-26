namespace FreeSlate.Pdf;

/// <summary>What stands in one place of a row: a text with the lines that go on below it, or what a cell of a frame holds.</summary>
sealed class FoundCell
{
    public required double Left { get; set; }
    public required double Right { get; set; }
    public required string Text { get; set; }

    /// <summary>The frame the cell belongs to, and the column of it the text stands in.</summary>
    public TableFrame? Frame { get; init; }
    public int Column { get; init; }

    /// <summary>Whether it goes over several columns of the frame.</summary>
    public bool IsMerged { get; init; }

    /// <summary>Whether its column on the page goes by where it stands, not by the frame.</summary>
    public bool IsFree { get; init; }

    /// <summary>Whether points lead to it, as to the number of a page.</summary>
    public bool IsLed { get; init; }

    /// <summary>Whether it is a cell of a frame that holds nothing.</summary>
    public bool IsEmpty => Text.Length == 0;
    public double Middle => (Left + Right) / 2;

    /// <summary>A cell that holds nothing: where its text would begin.</summary>
    public static FoundCell Empty(TableFrame frame, FrameCell cell)
        => new() { Left = cell.Left + 5, Right = cell.Left + 8, Text = "", Frame = frame, Column = cell.Column, IsMerged = cell.LastColumn > cell.Column };
}

/// <summary>A row of a page, or of a table on it.</summary>
sealed class FoundRow
{
    /// <summary>The line the letters of its first text stand on, and those of its last.</summary>
    public required double Baseline { get; set; }
    public required double Last { get; set; }
    public required double Size { get; set; }

    /// <summary>How far the lines its texts begin on are apart.</summary>
    public double Spread { get; set; }
    public List<FoundCell> Cells { get; init; } = [];
    public TableFrame? Frame { get; set; }
}

/// <summary>Texts in rows and columns: a page's, or those of a table on it.</summary>
/// <param name="Top">The first line of its text, <paramref name="Bottom"/> its last.</param>
sealed record FoundTable(string?[][] Rows, double Top, double Bottom);

/// <summary>Puts the texts of a page in rows and columns, and finds the tables among them.</summary>
/// <remarks>
/// The rules are measured from what Excel's Pdf.Tables finds in files made for it (the questions m/sources-pdf.txt). They go by
/// where texts and lines are alone; what a file says of its own structure plays no part in them.
/// </remarks>
sealed class TableFinder
{
    /// <summary>Texts that have as much of their height in common are one row, by the size of the smaller.</summary>
    const double SameRow = 0.2;

    /// <summary>How far the edges or middles of texts below each other may differ in a table without lines, in points.</summary>
    const double Aligned = 2.6;

    /// <summary>How far the rows of a table without lines may be apart, by the size of their letters.</summary>
    const double RowDistance = 5.2;

    /// <summary>How far apart lines may be that make one text: in a row without borders, and in a box.</summary>
    const double GoesOn = 1.23, GoesOnInBox = 1.402;

    /// <summary>Texts nearer than that to each other in a cell of a frame are one, unless they make a column.</summary>
    const double CellGap = 3;

    /// <summary>What two texts have in common of the width of the page is none if it is no more than that.</summary>
    const double Least = 0.5;

    readonly List<FoundRow> rows = [];
    readonly List<TableFrame> frames;
    readonly HashSet<TableFrame> nested = [];
    readonly bool keepsBorders;

    /// <summary>All that is on the page, and how high the page is.</summary>
    public FoundTable Page { get; }
    public double Height { get; }

    /// <summary>How many rows of the page stand below its last table, and above its first.</summary>
    public int RowsBelow { get; private set; }
    public int RowsAbove { get; private set; }
    public List<FoundTable> Tables { get; } = [];

    /// <param name="spaces">Whether a gap as wide as a space is one also where no sign says so.</param>
    /// <param name="keepsBorders">Whether a cell between lines stays one column, however far apart its texts are.</param>
    public TableFinder(PdfPageResult page, bool spaces, bool keepsBorders)
    {
        this.keepsBorders = keepsBorders;
        Height = page.Scene.Height;
        var rules = PageRules.Read(page.Scene);
        var pieces = TextPiece.Read(page.Glyphs, spaces, [.. rules.Down, .. rules.Sides]);
        frames = TableFrame.Find(rules);
        // A picture in a cell is what the cell holds.
        var pictures = rules.Pictures.FindAll(p => !frames.Exists(f => f.IsGrid && f.Cells.Exists(c => c.Holds((p.Left + p.Right) / 2, (p.Top + p.Bottom) / 2))));
        pieces.AddRange(rules.Pictures.Except(pictures).Select(p => new TextPiece(TextPiece.Picture, p.Left, p.Right, p.Bottom, 10) { Top = p.Top, Bottom = p.Bottom }));
        foreach (var frame in frames)
        {
            if (!nested.Contains(frame))
                rows.AddRange(FrameRows(frame, pieces));
        }
        // So does a box that is filled, without a line round it.
        foreach (var box in rules.Boxes.OrderByDescending(b => (b.Right - b.Left) * (b.Bottom - b.Top)))
        {
            var held = pieces.FindAll(p => p.Left >= box.Left - 1 && p.Right <= box.Right + 1 && p.Middle >= box.Top && p.Middle <= box.Bottom);
            if (Lines(held).Count < 2)
                continue;
            pieces.RemoveAll(held.Contains);
            var frame = TableFrame.Box(box.Left, box.Top, box.Right, box.Bottom);
            rows.AddRange(BoxRows(frame, frame.Cells, [held], GoesOn));
        }
        AddFree(pieces);
        rows.Sort((a, b) => a.Baseline.CompareTo(b.Baseline));
        AddPictures(pictures);
        JoinLines();
        Page = Table(rows, isPage: true);
        FindTables();
        if (Tables.Count > 0)
            (RowsAbove, RowsBelow) = (rows.Count(r => r.Baseline < Tables[0].Top - 0.01), rows.Count(r => r.Baseline > Tables[^1].Bottom + 0.01));
    }

    // ----- Rows

    /// <summary>The rows of a frame, whose texts leave the page's others.</summary>
    List<FoundRow> FrameRows(TableFrame frame, List<TextPiece> pieces)
    {
        nested.Add(frame);
        // A frame in a cell of a table gives it rows of its own. One in a single box stands on the page as if there were none.
        var inner = frames.FindAll(f => f != frame && !nested.Contains(f) && frame.Cells.Exists(f.IsIn));
        inner.RemoveAll(f => inner.Exists(o => o != f && o.Cells.Exists(f.IsIn)));
        if (frame.Cells.Count == 1 && inner.Count > 0)
            return [];
        // What goes round others is no cell.
        var cells = frame.Cells.FindAll(c => c.Parts == (c.LastRow - c.Row + 1) * (c.LastColumn - c.Column + 1));
        var within = inner.ConvertAll(f => (Frame: f, Cell: cells.Find(f.IsIn), Rows: FrameRows(f, pieces)));
        var texts = cells.ConvertAll(c => pieces.FindAll(p => c.Holds((p.Left + p.Right) / 2, p.Middle)));
        if (frame.Cells.Count == 1 && texts.TrueForAll(t => t.Count == 0))
            return [];
        var everything = texts.SelectMany(t => t).ToList();
        pieces.RemoveAll(everything.Contains);
        // A text over several rows stands in the first of those that hold the most.
        var counts = Enumerable.Range(0, frame.Rows.Length - 1).Select(r => cells.Index().Count(c => c.Item.Row == r && c.Item.LastRow == r && texts[c.Index].Count > 0)).ToArray();
        if (within.Count > 0)
            return NestedRows();
        if (frame.Columns.Length == 2)
            return BoxRows(frame, cells, texts, GoesOnInBox);
        var bands = cells.Index().GroupBy(c => Enumerable.Range(c.Item.Row, c.Item.LastRow - c.Item.Row + 1).MaxBy(i => counts[i])).OrderBy(g => g.Key).ToList();
        var isAlone = bands.Count(g => g.Any(c => texts[c.Index].Count > 0)) == 1;
        var made = new List<FoundRow>();
        foreach (var row in bands)
            made.AddRange(LineRows([.. row.OrderBy(c => c.Item.Column).Select(c => (c.Item, texts[c.Index]))], (frame.Rows[row.Key] + frame.Rows[row.Key + 1]) / 2 + 3));
        return made;

        // The lines within a row of the frame: a text that goes on is one, but numbers below each other are a row each, and
        // so are lines as many in each cell where the frame has no other row.
        List<FoundRow> LineRows(List<(FrameCell Cell, List<TextPiece> Texts)> cells, double middle)
        {
            var all = cells.SelectMany(c => c.Texts).ToList();
            var lines = Lines(all);
            var numbers = cells.Where(c => c.Cell.Row == c.Cell.LastRow).SelectMany(c => Numbers(c.Texts)).MaxBy(n => n.Count);
            var isFar = Enumerable.Range(1, Math.Max(0, lines.Count - 1)).Any(i => lines[i][0].Baseline - lines[i - 1][0].Baseline > GoesOnInBox * lines[i][0].Size);
            var full = lines.ConvertAll(l => cells.TrueForAll(c => c.Texts.Count == 0 || l.Exists(c.Texts.Contains)));
            var parts = new List<List<TextPiece>>();
            foreach (var line in lines)
            {
                var isNear = parts.Count > 0 && line[0].Baseline - parts[^1].Max(t => t.Baseline) <= GoesOnInBox * line[0].Size;
                if (parts.Count == 0 || (numbers != null ? !isNear || line.Exists(numbers.Contains) : isAlone && (isFar || !full[0] || !full.Contains(false))))
                    parts.Add([]);
                parts[^1].AddRange(line);
            }
            if (parts.Count == 0)
                parts.Add([]);
            var rows = new List<FoundRow>();
            foreach (var part in parts)
            {
                var row = new FoundRow { Baseline = double.MaxValue, Last = 0, Size = 0, Frame = frame };
                foreach (var (cell, own) in cells)
                {
                    var within = own.FindAll(part.Contains);
                    if (within.Count == 0 && (own.Count > 0 || rows.Count > 0))
                        continue;
                    row.Cells.AddRange(Split(frame, cell, within, everything, keepsBorders, isFree: numbers != null));
                    if (within.Count > 0 && cell.Row == cell.LastRow)
                        Note(row, within);
                }
                if (row.Baseline == double.MaxValue)
                    row.Baseline = row.Last = middle;
                if (row.Cells.Count > 0)
                    rows.Add(row);
            }
            return rows;
        }

        static void Note(FoundRow row, List<TextPiece> texts)
            => (row.Baseline, row.Last, row.Size) = (Math.Min(row.Baseline, texts.Min(t => t.Baseline)), Math.Max(row.Last, texts.Max(t => t.Baseline)), Math.Max(row.Size, texts.Max(t => t.Size)));

        // The first of all in the cells of a row stand beside each other, then the second, and so on.
        List<FoundRow> NestedRows()
        {
            var rows = new List<FoundRow>();
            for (var r = 0; r < counts.Length; r++)
            {
                var beside = new List<FoundRow>();
                foreach (var (at, cell) in cells.Index().Where(c => c.Item.Row == r))
                {
                    var parts = new List<FoundRow>();
                    var rest = texts[at];
                    foreach (var (child, _, childRows) in within.Where(w => w.Cell == cell).OrderBy(w => w.Frame.Top))
                    {
                        AddTexts(rest.FindAll(t => t.Middle < child.Top));
                        rest = rest.FindAll(t => t.Middle >= child.Top);
                        parts.AddRange(childRows);
                    }
                    AddTexts(rest);
                    for (var i = 0; i < parts.Count; i++)
                    {
                        if (i == beside.Count)
                            beside.Add(new FoundRow { Baseline = double.MaxValue, Last = 0, Size = 0, Frame = frame });
                        beside[i].Cells.AddRange(parts[i].Cells);
                        (beside[i].Baseline, beside[i].Last, beside[i].Size) = (Math.Min(beside[i].Baseline, parts[i].Baseline), Math.Max(beside[i].Last, parts[i].Last), Math.Max(beside[i].Size, parts[i].Size));
                    }

                    void AddTexts(List<TextPiece> held)
                    {
                        foreach (var texts in counts.Length == 1 ? Lines(held) : held.Count > 0 ? [held] : [])
                        {
                            var row = new FoundRow { Baseline = double.MaxValue, Last = 0, Size = 0, Frame = frame };
                            row.Cells.AddRange(Split(frame, cell, texts, texts, keepsBorders));
                            Note(row, texts);
                            parts.Add(row);
                        }
                    }
                }
                rows.AddRange(beside);
            }
            return rows;
        }
    }

    /// <summary>What a cell of a frame holds: its lines, in columns where texts stand far apart or below each other.</summary>
    static IEnumerable<FoundCell> Split(TableFrame frame, FrameCell cell, List<TextPiece> texts, List<TextPiece> all, bool keepsBorders, bool isFree = false)
    {
        if (texts.Count == 0)
        {
            yield return FoundCell.Empty(frame, cell);
            yield break;
        }
        var parts = new List<(double Left, double Right, List<string> Lines)>();
        foreach (var line in Lines(texts))
        {
            var joined = new List<(double Left, double Right, string Text)>();
            foreach (var piece in line.OrderBy(t => t.Left))
            {
                if (joined.Count > 0 && (keepsBorders || joined.Count == 1 && IsListMark(joined[0].Text) || piece.Left - joined[^1].Right < CellGap * piece.Size && !IsColumn(piece)))
                    joined[^1] = (joined[^1].Left, piece.Right, joined[^1].Text + " " + piece.Text);
                else
                    joined.Add((piece.Left, piece.Right, piece.Text));
            }
            var free = Enumerable.Range(0, parts.Count).ToList();
            foreach (var (left, right, text) in joined)
            {
                var at = free.FindIndex(p => left < parts[p].Right && right > parts[p].Left);
                if (at < 0 && joined.Count == 1 && parts.Count > 0)
                    at = free.MinBy(p => Math.Abs(parts[p].Left - left));
                if (at < 0)
                    parts.Add((left, right, [text]));
                else
                {
                    var p = free[at];
                    free.RemoveAt(at);
                    parts[p].Lines.Add(text);
                    parts[p] = (Math.Min(parts[p].Left, left), Math.Max(parts[p].Right, right), parts[p].Lines);
                }
            }
        }
        // Whether a text begins where that of another line does, behind a gap as this.
        bool IsColumn(TextPiece piece) => all.Exists(o => o.Baseline != piece.Baseline && Math.Abs(o.Left - piece.Left) < 1 && all.Exists(b => b.Baseline == o.Baseline && b.Right < o.Left && b.Left >= cell.Left));

        foreach (var (left, right, lines) in parts)
        {
            var column = cell.Column;
            while (column < cell.LastColumn && frame.Columns[column + 1] < (left + right) / 2)
                column++;
            yield return new FoundCell { Left = left, Right = right, Text = lines.Aggregate(Continue), Frame = frame, Column = column, IsMerged = cell.LastColumn > cell.Column, IsFree = isFree };
        }
    }

    /// <summary>The columns of nothing but numbers, or signs, among the texts of a cell.</summary>
    static IEnumerable<List<TextPiece>> Numbers(List<TextPiece> texts)
    {
        var strips = new List<List<TextPiece>>();
        foreach (var text in texts.OrderBy(t => t.Left))
        {
            if (strips.Count > 0 && text.Left < strips[^1].Max(t => t.Right))
                strips[^1].Add(text);
            else
                strips.Add([text]);
        }
        return strips.Where(s => s.Count > 1 && Lines(s).Count == s.Count && s.TrueForAll(t => IsNumber(t.Text) || t.Text.Length == 1 && !char.IsLetterOrDigit(t.Text[0]) && !IsListMark(t.Text)));
    }

    /// <summary>A number, an amount, a date or a time, but not the number of a chapter or of an entry of a list.</summary>
    static bool IsNumber(string text)
    {
        var figures = text.Trim('$', '€', '£', '¥', ' ', '\u00a0');
        return figures.Any(char.IsAsciiDigit) && !figures.Any(char.IsLetter) && figures[^1] is not ('.' or '-') && (figures[^1] is not ')' || figures.Contains('('));
    }

    /// <summary>A point, a dash or a number with a point or a bracket, as they stand before the entries of a list.</summary>
    static bool IsListMark(string text) => text is "•" or "-" || text.Length > 1 && text[^1] is '.' or ')' && text[..^1].All(char.IsAsciiDigit);

    /// <summary>The lines within a frame that has one row or one column only: they are rows, where they do not go on.</summary>
    static List<FoundRow> BoxRows(TableFrame frame, List<FrameCell> cells, List<List<TextPiece>> texts, double goesOn)
    {
        var rows = new List<FoundRow>();
        for (var r = 0; r < frame.Rows.Length - 1; r++)
        {
            var beside = cells.Index().Where(c => c.Item.Row == r).ToList();
            var made = new List<FoundRow>();
            foreach (var line in Lines([.. beside.SelectMany(c => texts[c.Index])]))
            {
                var row = new FoundRow { Baseline = line.Min(t => t.Baseline), Last = line.Max(t => t.Baseline), Size = line.Max(t => t.Size), Frame = frame };
                foreach (var (at, cell) in beside)
                {
                    foreach (var piece in line.Where(texts[at].Contains).OrderBy(t => t.Left))
                    {
                        if (row.Cells.Count > 0 && row.Cells[^1].Column == cell.Column && piece.Left - row.Cells[^1].Right < CellGap * piece.Size && frame.Cells.Count == 1)
                            (row.Cells[^1].Right, row.Cells[^1].Text) = (piece.Right, row.Cells[^1].Text + " " + piece.Text);
                        else
                            row.Cells.Add(new FoundCell { Left = piece.Left, Right = piece.Right, Text = piece.Text, Frame = frame, Column = cell.Column });
                    }
                }
                made.Add(row);
            }
            // Lines that leave much of a single box free are no text that goes on.
            var isText = made.TrueForAll(m => m.Cells.Count == 1) && (frame.Cells.Count > 1 || frame.Bottom - frame.Top - (made[^1].Last - made[0].Baseline) <= 3 * made[0].Size);
            for (var i = 1; i < made.Count; i++)
            {
                if (made[i].Baseline - made[i - 1].Last <= goesOn * made[i].Size && (isText || made[i].Cells.Count < made[i - 1].Cells.Count) && Join(made[i - 1], made[i]))
                    made.RemoveAt(i--);
            }
            rows.AddRange(made);
        }
        return rows;
    }

    /// <summary>What stands outside of the frames, line by line. What is beside a row of a frame belongs to it.</summary>
    void AddFree(List<TextPiece> pieces)
    {
        var framed = rows.ToList();
        foreach (var line in Lines(pieces))
        {
            var baseline = line.Min(p => p.Baseline);
            var row = framed.Find(r => Math.Abs(r.Baseline - baseline) <= 0.65 * line[0].Size && !r.Cells.Exists(c => line.Exists(p => p.Left < c.Right && p.Right > c.Left)));
            if (row == null)
                rows.Add(row = new FoundRow { Baseline = baseline, Last = baseline, Size = line.Max(p => p.Size), Spread = line.Max(p => p.Baseline) - baseline });
            foreach (var piece in line)
                Put(row, piece.Left, piece.Right, piece.Text, piece.IsLed);
        }
    }

    /// <summary>A picture stands in the first row at its height that has more than one text, else in one of its own.</summary>
    void AddPictures(List<(double Left, double Top, double Right, double Bottom)> pictures)
    {
        foreach (var (left, top, right, bottom) in pictures)
        {
            var row = rows.Find(r => r.Baseline - 0.3 * r.Size > top && r.Baseline - 0.3 * r.Size < bottom && r.Cells.Count > 1);
            if (row == null)
                rows.Insert(rows.Count(r => r.Baseline < top + 5), row = new FoundRow { Baseline = top + 5, Last = top + 5, Size = 10 });
            Put(row, left, right, TextPiece.Picture);
        }
    }

    /// <summary>What stands over another text of the same row goes on in it.</summary>
    static void Put(FoundRow row, double left, double right, string text, bool isLed = false)
    {
        if (row.Cells.Find(c => c.Left < right - 0.5 && c.Right > left + 0.5) is { } over)
            (over.Left, over.Right, over.Text) = (Math.Min(over.Left, left), Math.Max(over.Right, right), $"{over.Text} {text}");
        else
            row.Cells.Add(new FoundCell { Left = left, Right = right, Text = text, IsLed = isLed });
    }

    static List<List<TextPiece>> Lines(List<TextPiece> pieces)
    {
        var lines = new List<List<TextPiece>>();
        foreach (var piece in pieces.OrderBy(p => p.Baseline))
        {
            if (lines.Count > 0 && Math.Min(piece.Bottom, lines[^1][0].Bottom) - Math.Max(piece.Top, lines[^1][0].Top) >= SameRow * Math.Min(piece.Size, lines[^1][0].Size))
                lines[^1].Add(piece);
            else
                lines.Add([piece]);
        }
        return lines;
    }

    /// <summary>Without borders, a line that has only some of the texts goes on in the row above it.</summary>
    void JoinLines()
    {
        foreach (var row in rows)
            row.Cells.Sort((a, b) => a.Left.CompareTo(b.Left));
        for (var r = 1; r < rows.Count; r++)
        {
            var (above, row) = (rows[r - 1], rows[r]);
            if (above.Frame == null && row.Frame == null && row.Baseline - above.Last <= GoesOn * row.Size && row.Cells.Count < above.Cells.Count && Join(above, row))
                rows.RemoveAt(r--);
        }
    }

    static bool Join(FoundRow above, FoundRow row)
    {
        var hosts = row.Cells.ConvertAll(c => above.Cells.FindAll(a => Overlap(a, c) > 0.5));
        if (hosts.Exists(h => h.Count != 1) || hosts.Select(h => h[0]).Distinct().Count() < hosts.Count)
            return false;
        for (var c = 0; c < hosts.Count; c++)
        {
            var (host, cell) = (hosts[c][0], row.Cells[c]);
            (host.Text, host.Left, host.Right) = (Continue(host.Text, cell.Text), Math.Min(host.Left, cell.Left), Math.Max(host.Right, cell.Right));
        }
        above.Last = row.Last;
        return true;
    }

    /// <summary>The next line of a text begins behind a hyphen, or on a line of its own.</summary>
    static string Continue(string text, string line) => text.EndsWith('-') ? text + line : $"{text}\n{line}";

    static double Overlap(FoundCell a, FoundCell b) => Math.Min(a.Right, b.Right) - Math.Max(a.Left, b.Left);

    // ----- Columns

    /// <summary>The rows with their cells in the columns they make.</summary>
    static FoundTable Table(List<FoundRow> rows, bool isPage = false)
    {
        var columns = Columns(rows, isPage);
        var table = rows.ConvertAll(_ => new string?[columns.Count]).ToArray();
        for (var c = 0; c < columns.Count; c++)
        {
            foreach (var (row, cell) in columns[c])
                table[row][c] = cell.Text;
        }
        return new FoundTable(table, rows.Count > 0 ? rows[0].Baseline : 0, rows.Count > 0 ? rows[^1].Last : 0);
    }

    /// <summary>Which cells stand below each other.</summary>
    static List<List<(int Row, FoundCell Cell)>> Columns(List<FoundRow> rows, bool isPage)
    {
        // The lines of a frame say what stands below each other in it.
        var strips = new List<Strip>();
        var framed = new Dictionary<(TableFrame, int), Strip>();
        var merged = new List<(int Row, FoundCell Cell)>();
        for (var r = 0; r < rows.Count; r++)
        {
            foreach (var cell in rows[r].Cells)
            {
                if (cell is { IsMerged: true, IsEmpty: false })
                {
                    merged.Add((r, cell));
                    continue;
                }
                Strip? strip = null;
                if (cell.Frame is { IsGrid: true } frame && !(isPage && cell.IsFree) && !(framed.TryGetValue((frame, cell.Column), out strip) && !strip.Rows.Contains(r)))
                    framed.TryAdd((frame, cell.Column), strip = Add());
                (strip ?? Add()).Add(r, cell);
            }
        }
        // What stands over two that are beside each other makes no column.
        var narrow = new List<Strip>();
        var wide = new List<Strip>();
        // A text that goes over several of a frame's columns stands in the one it lies over, or where it is alone.
        foreach (var (row, cell) in merged)
        {
            var strip = strips.Exists(s => s.Cells[0].Cell.Frame == cell.Frame && Math.Min(s.Right, cell.Right) - Math.Max(s.Left, cell.Left) > Least) || !framed.TryGetValue((cell.Frame!, cell.Column), out var own) || own.Rows.Contains(row) ? Add() : own;
            strip.Add(row, cell);
        }
        // Nor does a cell that holds nothing say how wide a column is.
        wide.AddRange(strips.FindAll(s => s.Cells.TrueForAll(c => c.Cell.IsEmpty)));
        foreach (var strip in strips.Except(wide).ToList())
        {
            var (from, to) = (double.MinValue, double.MaxValue);
            foreach (var other in strips)
            {
                if (other != strip && strip.IsOver(other) && !other.Cells.TrueForAll(c => c.Cell.IsEmpty))
                    (from, to) = (Math.Max(from, other.Left), Math.Min(to, other.Right));
            }
            (to - from > -Strip.Touch ? narrow : wide).Add(strip);
        }
        var columns = new List<List<Strip>>();
        // What touches no other stands in the column of a frame it lies in.
        var loose = narrow.FindAll(s => FramedAt(s) != null && !strips.Exists(o => o != s && s.IsOver(o)));
        foreach (var strip in narrow.Except(loose))
        {
            if (columns.Find(k => k.Exists(strip.IsOver) && !IsTaken(k, strip)) is { } column)
                column.Add(strip);
            else
                columns.Add([strip]);
        }
        foreach (var strip in loose)
        {
            if (columns.Find(k => k.Contains(FramedAt(strip)!) && !IsTaken(k, strip)) is { } column)
                column.Add(strip);
            else
                columns.Add([strip]);
        }
        columns.Sort((a, b) => a.Min(s => s.Left).CompareTo(b.Min(s => s.Left)));
        // It stands in the column whose own cells it touches most often, the first of those.
        var cores = columns.ConvertAll(k => k.ToList());
        foreach (var strip in wide.OrderBy(s => s.Cells.TrueForAll(c => c.Cell.IsEmpty)).ThenBy(s => s.Left))
        {
            var touched = cores.ConvertAll(k => k.Where(strip.IsOver).Sum(o => o.Cells.Count));
            var best = touched.Count > 0 ? touched.IndexOf(touched.Max()) : 0;
            if (touched.Count == 0 || touched[best] == 0)
                Insert(columns.Count(k => k.Min(s => s.Left) < strip.Left), strip);
            else if (!IsTaken(columns[best], strip))
                columns[best].Add(strip);
            else
                Insert(best + 1, strip);
        }
        return columns.ConvertAll(k => k.SelectMany(s => s.Cells).ToList());

        Strip? FramedAt(Strip strip) => strip.Cells.Exists(c => c.Cell.Frame != null) ? null
            : framed.Where(f => f.Key.Item1.Columns[f.Key.Item2] <= strip.Left && f.Key.Item1.Columns[f.Key.Item2 + 1] > strip.Left).Select(f => f.Value).FirstOrDefault();

        void Insert(int at, Strip strip)
        {
            columns.Insert(at, [strip]);
            cores.Insert(at, [strip]);
        }

        Strip Add()
        {
            strips.Add(new Strip());
            return strips[^1];
        }

        static bool IsTaken(List<Strip> column, Strip strip) => column.Exists(o => o.Rows.Overlaps(strip.Rows));
    }

    /// <summary>A cell, or those of a frame's column.</summary>
    sealed class Strip
    {
        /// <summary>Texts as near as that to each other's end still stand below each other.</summary>
        public const double Touch = 0.15;

        bool isMerged = true;
        public List<(int Row, FoundCell Cell)> Cells { get; } = [];
        public HashSet<int> Rows { get; } = [];
        public double Left { get; private set; } = double.MaxValue;
        public double Right { get; private set; } = double.MinValue;

        /// <summary>What goes over several columns of a frame says nothing of the width of one.</summary>
        public void Add(int row, FoundCell cell)
        {
            Cells.Add((row, cell));
            Rows.Add(row);
            if (isMerged && !cell.IsMerged)
                (isMerged, Left, Right) = (false, cell.Left, cell.Right);
            else if (isMerged || !cell.IsMerged)
                (Left, Right) = (Math.Min(Left, cell.Left), Math.Max(Right, cell.Right));
        }

        /// <summary>Whether both have some of the page's width in common.</summary>
        public bool IsOver(Strip other)
            => Math.Min(Right, other.Right) - Math.Max(Left, other.Left) > (Cells[0].Cell.Frame != null && other.Cells[0].Cell.Frame != null ? 0.6 : -Touch);
    }

    // ----- Tables

    void FindTables()
    {
        var done = new HashSet<TableFrame>();
        for (var from = 0; from < rows.Count;)
        {
            if (rows[from].Frame is { Cells.Count: > 1 } frame)
            {
                if (done.Add(frame) && Trimmed(Table(rows.FindAll(r => r.Frame == frame))) is { } framed)
                    Tables.Add(framed with { Bottom = Math.Max(framed.Bottom, frame.Bottom) });
                from++;
                continue;
            }
            var to = End(from);
            // The first row that has nothing in line with the others is above the table, not in it.
            while (to - from > 1 && !Enumerable.Range(from + 1, to - from - 1).Any(r => Pairs(rows[from], rows[r]).Count(p => IsInLine(p.A, p.B)) > 1))
                from++;
            if (to - from > 1)
                Tables.Add(Table(rows[from..to]));
            from = Math.Max(to, from + 1);
        }
    }

    /// <summary>Where the table without lines ends that begins at a row, or there if none does: as long as the texts of the rows
    /// stand below each other, with one edge or their middles in one line.</summary>
    int End(int from)
    {
        if (!IsRow(rows[from]) || rows[from].Cells.Count < 2)
            return from;
        var last = from;
        for (var r = from + 1; r < rows.Count && rows[r].Baseline - rows[r - 1].Last <= RowDistance * Math.Max(rows[r].Size, rows[r - 1].Size); r++)
        {
            if (!IsRow(rows[r]) || !Fits(from, r))
                break;
            // It is one with a row before it when two of their texts are in line. What is between them then is in the table, too.
            if (rows[r].Cells.Count > 1 && Enumerable.Range(from, r - from).Any(b => Pairs(rows[b], rows[r]).Count(p => IsInLine(p.A, p.B)) > 1))
                last = r;
            else if (rows[r].Cells.Count == 1 && !IsAtSide(from, r))
                break;
        }
        return last == from ? from : last + 1;
    }

    static bool IsRow(FoundRow row) => row.Frame is not { Cells.Count: > 1 } && row.Spread <= 0.3 * row.Size;

    static bool IsInLine(FoundCell a, FoundCell b) => a.IsLed && b.IsLed || Math.Abs(a.Left - b.Left) <= Aligned || Math.Abs(a.Right - b.Right) <= Aligned || Math.Abs(a.Middle - b.Middle) <= Aligned;

    static IEnumerable<(FoundCell A, FoundCell B)> Pairs(FoundRow a, FoundRow b) => from x in a.Cells from y in b.Cells where Overlap(x, y) > Least select (x, y);

    /// <summary>Whether each text of a row is in line with the nearest above it, and none above or below two.</summary>
    bool Fits(int from, int row)
    {
        for (var b = row - 1; b >= from; b--)
        {
            var pairs = Pairs(rows[b], rows[row]).ToList();
            if (pairs.GroupBy(p => p.A).Any(g => g.Count() > 1) || pairs.GroupBy(p => p.B).Any(g => g.Count() > 1))
                return false;
            foreach (var (above, cell) in pairs)
            {
                var isNearest = !Enumerable.Range(b + 1, row - b - 1).Any(i => Pairs(rows[i], rows[row]).Any(p => p.B == cell));
                if (isNearest && !IsInLine(above, cell))
                    return false;
            }
        }
        return true;
    }

    /// <summary>Whether the only text of a row stands in the table's first or last column.</summary>
    bool IsAtSide(int from, int row)
    {
        var cell = rows[row].Cells[0];
        var others = rows[from..row].SelectMany(r => r.Cells).ToList();
        return !others.Exists(o => o.Right < cell.Left - Least) || !others.Exists(o => o.Left > cell.Right + Least);
    }

    /// <summary>A table within lines, without the rows and columns at its sides that hold nothing.</summary>
    static FoundTable? Trimmed(FoundTable table)
    {
        var all = table.Rows;
        var rows = Enumerable.Range(0, all.Length).Where(r => all[r].Any(c => !string.IsNullOrEmpty(c))).ToList();
        if (rows.Count == 0)
            return null;
        var columns = Enumerable.Range(0, all[0].Length).Where(c => all.Any(r => !string.IsNullOrEmpty(r[c]))).ToList();
        return table with { Rows = [.. all[rows[0]..(rows[^1] + 1)].Select(r => r[columns[0]..(columns[^1] + 1)])] };
    }
}
