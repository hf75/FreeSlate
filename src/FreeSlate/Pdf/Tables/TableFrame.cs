namespace FreeSlate.Pdf;

/// <summary>A cell between the lines of a frame, over one or more of its rows and columns.</summary>
sealed class FrameCell(int row, int column)
{
    public int Row { get; private set; } = row;
    public int Column { get; private set; } = column;
    public int LastRow { get; private set; } = row;
    public int LastColumn { get; private set; } = column;

    /// <summary>How many places of the frame's rows and columns it takes.</summary>
    public int Parts { get; set; }
    public double Left { get; set; }
    public double Top { get; set; }
    public double Right { get; set; }
    public double Bottom { get; set; }

    public void Add(int row, int column)
        => (Row, Column, LastRow, LastColumn) = (Math.Min(Row, row), Math.Min(Column, column), Math.Max(LastRow, row), Math.Max(LastColumn, column));

    public bool Holds(double x, double y) => x >= Left && x <= Right && y >= Top && y <= Bottom;
}

/// <summary>Lines that touch and make cells: the borders of a table.</summary>
sealed class TableFrame
{
    /// <summary>How far lines may stay apart, or go beyond each other, and still touch.</summary>
    const double Touch = 2.5;

    public required double[] Columns { get; init; }
    public required double[] Rows { get; init; }
    public required List<FrameCell> Cells { get; init; }

    /// <summary>Whether it has rows and columns: a frame with one row or one column of cells is a box around texts.</summary>
    public bool IsGrid => Rows.Length > 2 && Columns.Length > 2;
    public double Left => Columns[0];
    public double Right => Columns[^1];
    public double Top => Rows[0];
    public double Bottom => Rows[^1];

    /// <summary>A frame round one cell.</summary>
    public static TableFrame Box(double left, double top, double right, double bottom)
        => new() { Columns = [left, right], Rows = [top, bottom], Cells = [new FrameCell(0, 0) { Parts = 1, Left = left, Top = top, Right = right, Bottom = bottom }] };

    public static List<TableFrame> Find(PageRules rules)
    {
        var (across, down) = (rules.Across, rules.Down);
        // Which lines are one frame: those that touch, however many are between them.
        var parts = Enumerable.Range(0, across.Count + down.Count).ToArray();
        int Part(int i)
        {
            while (parts[i] != i)
                i = parts[i] = parts[parts[i]];
            return i;
        }
        for (var i = 0; i < across.Count; i++)
        {
            for (var j = 0; j < down.Count; j++)
            {
                if (down[j].At >= across[i].From - Touch && down[j].At <= across[i].To + Touch && across[i].At >= down[j].From - Touch && across[i].At <= down[j].To + Touch)
                    parts[Part(i)] = Part(across.Count + j);
            }
        }
        var frames = new List<TableFrame>();
        foreach (var part in Enumerable.Range(0, parts.Length).GroupBy(Part))
        {
            var rows = part.Where(i => i < across.Count).Select(i => across[i]).ToList();
            var columns = part.Where(i => i >= across.Count).Select(i => down[i - across.Count]).ToList();
            if (Frame(rows, columns) is { } frame)
                frames.Add(frame);
        }
        // A single box in a cell of another frame belongs to what that holds.
        frames.RemoveAll(f => f.Cells.Count == 1 && frames.Exists(o => o != f && o.Cells.Exists(c => f.IsIn(c))));
        frames.Sort((a, b) => a.Top != b.Top ? a.Top.CompareTo(b.Top) : a.Left.CompareTo(b.Left));
        return frames;
    }

    public bool IsIn(FrameCell cell) => Left >= cell.Left - 2 && Right <= cell.Right + 2 && Top >= cell.Top - 2 && Bottom <= cell.Bottom + 2;

    static TableFrame? Frame(List<PageRule> across, List<PageRule> down)
    {
        if (across.Count < 2 || down.Count < 1)
            return null;
        // A frame open at a side ends where its lines do.
        var xs = Places([.. down.Select(d => d.At), across.Min(a => a.From), across.Max(a => a.To)]);
        var ys = Places([.. across.Select(a => a.At), down.Min(d => d.From), down.Max(d => d.To)]);
        if (xs.Length < 2 || ys.Length < 2)
            return null;
        // A line that ends no cell is none of the frame's rows.
        ys = [.. ys.Where((y, i) => i == 0 || i == ys.Length - 1 || Enumerable.Range(0, xs.Length - 1).Any(c => IsDrawn(across, y, xs[c], xs[c + 1])))];
        var cells = new FrameCell?[ys.Length - 1, xs.Length - 1];
        for (var r = 0; r < ys.Length - 1; r++)
        {
            for (var c = 0; c < xs.Length - 1; c++)
            {
                var (left, above) = (c == 0 || IsDrawn(down, xs[c], ys[r], ys[r + 1]) ? null : cells[r, c - 1], r == 0 || IsDrawn(across, ys[r], xs[c], xs[c + 1]) ? null : cells[r - 1, c]);
                var cell = left ?? above ?? new FrameCell(r, c);
                if (left != null && above != null && left != above)
                {
                    // Two parts meet that were apart until here.
                    above.Add(left.Row, left.Column);
                    above.Add(left.LastRow, left.LastColumn);
                    foreach (var (i, j) in from i in Enumerable.Range(0, ys.Length - 1) from j in Enumerable.Range(0, xs.Length - 1) where cells[i, j] == left select (i, j))
                        cells[i, j] = above;
                    cell = above;
                }
                cell.Add(r, c);
                cells[r, c] = cell;
            }
        }
        var all = cells.Cast<FrameCell>().Distinct().ToList();
        foreach (var cell in cells)
            cell!.Parts++;
        foreach (var cell in all)
            (cell.Left, cell.Top, cell.Right, cell.Bottom) = (xs[cell.Column], ys[cell.Row], xs[cell.LastColumn + 1], ys[cell.LastRow + 1]);
        return new TableFrame { Columns = xs, Rows = ys, Cells = all };
    }

    /// <summary>Whether a line stands there along most of the way.</summary>
    static bool IsDrawn(List<PageRule> rules, double at, double from, double to)
        => rules.Where(r => Math.Abs(r.At - at) <= Touch).Sum(r => Math.Max(0, Math.Min(r.To, to) - Math.Max(r.From, from))) > 0.5 * (to - from);

    /// <summary>The places of lines, those that are as good as one as one.</summary>
    static double[] Places(List<double> all)
    {
        all.Sort();
        var places = new List<double>();
        foreach (var place in all)
        {
            if (places.Count == 0 || place - places[^1] > Touch)
                places.Add(place);
        }
        return [.. places];
    }
}
