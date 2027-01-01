namespace FreeSlate.Pdf;

// Tables that go on on the next page (ISO/IEC 29500-1, 17.4).
sealed partial class FlowDocument
{
    // How many rows the parts of a table on two pages both begin with, or nothing if these are two tables.
    static int? Heads(FlowTable above,FlowTable below)
    {
        if (above.Columns.Length != below.Columns.Length || above.Ruled != below.Ruled || above.LastSheet == below.Sheet) return null;
        for (int i = 0; i < above.Columns.Length; i++)
            if (Math.Abs(above.Columns[i]-below.Columns[i]) > 2) return null;
        int heads = 0;
        while (heads < Math.Min(3,Math.Min(above.Heights.Count,below.Heights.Count)-1) && Row(above,heads) is var own && own.AsSpan().Trim('\t').Length != 0 && own == Row(below,heads) && Math.Abs(above.Heights[heads]-below.Heights[heads]) < 2) heads++;
        return above.Heads != 0 && heads != above.Heads ? 0 : heads;

        static string Row(FlowTable table,int row) => string.Join('\t',table.Cells.Where(c => c.Row == row && c.LastRow == row).Select(c => string.Join('\n',Within(c.Items).Select(p => p.Text).Concat(Shown(c.Items)))));

        // Pictures and drawings are the same if they look alike and say the same.
        static IEnumerable<string> Shown(List<FlowItem> items) =>
            items.SelectMany(i => i.Figures.Prepend(i as FlowFigure)).Where(f => f is { Empty:false }).Select(f => string.Join('\n',f!.Marks.Select(Motif).Concat(f.Texts.Select(t => t.Text))));
    }

    // Excel prints a wider line around the cells of each page. A table that goes on has none where a page ends.
    static void Open(FlowTable above,FlowTable below)
    {
        int last = above.Heights.Count-1;
        if (last < 1 || below.Heights.Count < 2) return;
        var (end,begin) = (above.Cells.FindAll(c => c.LastRow == last),below.Cells.FindAll(c => c.Row == 0));
        if (!end.TrueForAll(c => c.Row > 0 && Wider(c.Bottom,c.Top)) || !begin.TrueForAll(c => c.LastRow < below.Heights.Count-1 && Wider(c.Top,c.Bottom))) return;
        foreach (var cell in end) cell.Bottom = cell.Top;
        foreach (var cell in begin) cell.Top = cell.Bottom;
        (above.Lines[^1],below.Lines[0]) = (above.Lines[last],below.Lines[1]);

        static bool Wider(FlowEdge? edge,FlowEdge? other) => edge != null && other != null && edge.Width > other.Width+.3;
    }

    // Joins them, if they are one table. The room is what is left at the end of the first page.
    bool Continue(FlowTable above,FlowTable below,double room)
    {
        if (Heads(above,below) is not { } heads) return false;
        if (heads != 0) above.Heads = heads;
        if (room < 1.5*below.Heights[heads]) Open(above,below);
        int last = above.Heights.Count-1, first = above.Heights.Count-heads;
        above.Lines.RemoveAt(above.Lines.Count-1);
        if (Cut(above,below,heads))
        {
            first--;
            // 17.4.80. The least height of a row holds for each of its parts. Other rows, or both parts, are as high then although their text does not need it.
            double least = above.Cuts.TryGetValue(last,out double known) ? known : High(above,last), other = High(below,heads);
            var (one,two) = (above,below);
            bool Usual(double high) => high != 0 && (Math.Abs(least-other) < .6 || Enumerable.Range(0,one.Heights.Count).Count(r => Math.Abs(High(one,r)-high) < .6)+Enumerable.Range(0,two.Heights.Count).Count(r => Math.Abs(High(two,r)-high) < .6) > 2);
            above.Cuts[last] = Usual(least) && (other == 0 || least <= other+.6) ? least : Usual(other) ? other : 0;
            above.Heights[last] += below.Heights[heads];
            above.Heights.AddRange(below.Heights.Skip(heads+1));
            above.Lines.AddRange(below.Lines.Skip(heads+1));
        }
        else
        {
            if (Least(below,heads) < room-2 && below.Heights[heads] > room+1) above.Kept.Add(first+heads);
            above.Heights.AddRange(below.Heights.Skip(heads));
            above.Lines.AddRange(below.Lines.Skip(heads));
        }
        foreach (var cell in below.Cells)
        {
            if (cell.Row < heads)
            {
                above.Again.AddRange(cell.Items);
                continue;
            }
            cell.Sheet ??= below.Sheet;
            var before = cell.Row == heads ? Above(above,last,cell) : null;
            (cell.Row,cell.LastRow) = (cell.Row+first,cell.LastRow+first);
            if (before != null && cell.Row == last)
            {
                if (cell.Items.Count != 0)
                {
                    int there = before.Items.Count;
                    if (before.Items.Count != 0 && before.Items[^1] is FlowPassage passage && cell.Items[0] is FlowPassage next && Continues(passage,next,Inner(above,before)))
                    {
                        passage.Continue(next);
                        cell.Items.RemoveAt(0);
                    }
                    // What does not go on without a break stands behind empty lines.
                    if (cell.Items.Count != 0 && cell.Items[0] is FlowPassage opens && before.Items.Count == there && !(there != 0 && before.Items[^1].LastSheet == cell.Items[0].Sheet))
                    {
                        double step = Lower(opens)-Upper(opens), rest = before.Room.Bottom-(there == 0 ? before.Room.Top : Lower(before.Items[^1])), gap = Upper(opens)-cell.Room.Top;
                        if (opens.First.Rows > 1) step = opens.First.Source.Lines[0].Level-opens.First.Source.Lines[1].Level;
                        int blanks = Math.Max(0,(int)((rest+1.5)/step))+(gap > .7*step ? (int)Math.Round(gap/step) : 0);
                        if (step > 1 && blanks != 0 && (gap > .7*step || opens.First.Rows is 1 or > 3)) opens.Blanks = (Math.Min(blanks,99),step);
                    }
                    before.Items.AddRange(cell.Items);
                    before.Room = new(before.Room.Left,before.Room.Top,before.Room.Right,cell.Room.Bottom);
                }
                (before.LastRow,before.Bottom) = (cell.LastRow,cell.Bottom);
            }
            // 17.4.84. Cells that are one above each other show their text on the first page only.
            else if (before != null && cell.Items.Count == 0 && cell.LastRow > cell.Row && before.Items.Count != 0) (before.LastRow,before.Bottom) = (cell.LastRow,cell.Bottom);
            else above.Cells.Add(cell);
        }
        above.Again.AddRange(below.Again);
        (above.LastSheet,above.LastColumn,above.End) = (below.LastSheet,below.LastColumn,below.End ?? below.Box.T);
        return true;
    }

    // How high a row is if its text does not need that, or 0.
    double High(FlowTable table,int row)
    {
        double high = table.Heights[row]-(table.Lines[row]+table.Lines[Math.Min(row+1,table.Lines.Count-1)])/2, filled = 0;
        foreach (var cell in table.Cells)
            if (cell.Row == row && cell.LastRow == row && cell.Items.Count != 0) filled = Math.Max(filled,Lower(cell.Items[^1])-cell.Room.Top);
        return high > filled+2 ? high : 0;
    }

    static FlowCell? Above(FlowTable table,int last,FlowCell cell) => table.Cells.Find(c => c.LastRow == last && c.Column == cell.Column && c.LastColumn == cell.LastColumn);

    static (double Left,double Right) Inner(FlowTable table,FlowCell cell) => (cell.Room.Left+table.PadLeft,cell.Room.Right-table.PadRight);

    // Whether a row goes on on the next page: a sentence does, or cells are empty there that never are elsewhere, while the others were full.
    bool Cut(FlowTable above,FlowTable below,int first)
    {
        int last = above.Heights.Count-1;
        bool sure = false, left = false, said = false, bare = false;
        foreach (var cell in below.Cells)
        {
            if (cell.Row != first) continue;
            if (Above(above,last,cell) is not { } before) return false;
            if (cell.Items.Count == 0)
            {
                left |= before.Items.Count != 0 && cell.LastRow == first && above.Heights.Count+below.Heights.Count-first > 4 && above.Cells.Concat(below.Cells).All(c => c == cell || c.Column != cell.Column || c.Items.Count != 0);
                continue;
            }
            said = true;
            if (before.Items.Count == 0)
            {
                bare = true;
                continue;
            }
            if (before.Items[^1] is FlowPassage passage && cell.Items[0] is FlowPassage next && Continues(passage,next,Inner(above,before)))
            {
                sure |= char.IsLower(next.Text[0]) && !Ended(passage.Last) && passage.Pieces.Sum(p => p.Text.Rows) > 1;
                continue;
            }
            bare |= before.Room.Bottom-Lower(before.Items[^1]) > 1.6*(before.Items[^1] is FlowPassage { Look.Size: var size } ? size : 10);
        }
        return said && (sure || left && !bare);
    }

    // How much room a row needs at least at the end of a page. Up to three lines of a paragraph stay together (17.3.1.44).
    double Least(FlowTable table,int row)
    {
        double least = 0;
        foreach (var cell in table.Cells)
        {
            if (cell.Row != row || cell.Items.Count == 0) continue;
            var item = cell.Items[0];
            double high = item is FlowPassage { First: { Flat:true, Rows:>3 } text } ? 2*(text.Source.Lines[0].Level-text.Source.Lines[1].Level) : Lower(item)-Upper(item);
            least = Math.Max(least,high+Math.Clamp(Upper(item)-cell.Room.Top,0,6));
        }
        return Math.Min(least,table.Heights[row]);
    }
}
