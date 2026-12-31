namespace FreeSlate.Pdf;

/// <summary>A strip of a page from its left to its right edge, with everything between two heights, in one or more columns.</summary>
sealed class FlowBand(FlowSheet sheet,IReadOnlyList<(double Left,double Right)> columns)
{
    internal readonly FlowSheet Sheet = sheet;
    internal readonly IReadOnlyList<(double Left,double Right)> Columns = columns;
    internal readonly List<FlowItem>[] Items = [.. columns.Select(_ => new List<FlowItem>())];
    /// <summary>Whether lines are drawn between its columns.</summary>
    internal bool Parted;
}

sealed partial class FlowDocument
{
    /// <summary>Something that has a place of its own on a page.</summary>
    internal readonly record struct Thing((double X,double Y,double R,double T) Box,FlowText? Text,FlowItem? Item)
    {
        // The box of a text goes from the top of its capitals to a little below its last line, so that lines that are close do not touch.
        internal static Thing Of(FlowText text) => new(text.Flat ? (text.Box.X,text.First-.72*text.Source.Lines[0].Size,text.Box.R,text.Last+.1*text.Source.Lines[^1].Size) : text.Box,text,null);
        internal static Thing Of(FlowItem item) => new(item.Box,null,item);
        internal int Rows => Text is { Flat:true } text ? text.Rows : 0;
        internal double Size => Text?.Source.Lines[0].Size ?? 10;
        internal double Middle => (Box.X+Box.R)/2;
    }

    /// <summary>The order in which a page is read: first a column, then the one beside it, where its text runs in columns.</summary>
    /// <param name="take">Takes the things that stand in one column in place of the bands.</param>
    List<FlowBand> Arrange(FlowSheet sheet,List<Thing> things,FlowRoom room,Action<List<Thing>,FlowRoom>? take = null)
    {
        var result = new List<FlowBand>();
        List<Thing> beside = [], alone = [];
        things.Sort(static (a,b) => a.Box.Y != b.Box.Y ? a.Box.Y.CompareTo(b.Box.Y) : a.Box.X.CompareTo(b.Box.X));
        if (Gutter(things) is double gutter)
        {
            // What goes across the gutter parts what is above from what is below.
            foreach (var thing in things)
                if (thing.Box.X < gutter-1 && thing.Box.R > gutter+1)
                {
                    Close();
                    alone.Add(thing);
                }
                else beside.Add(thing);
            Close();
        }
        else alone = things;
        Alone();
        return result;

        void Close()
        {
            if (Columns(beside) is { } columns)
            {
                Alone();
                if (2*beside.Count(t => t.Text?.Backwards == true) > beside.Count) columns.Reverse();
                var band = new FlowBand(sheet,columns);
                for (int i = 0; i < columns.Count; i++)
                    band.Items[i].AddRange(Arrange(sheet,beside.FindAll(t => t.Middle >= columns[i].Left && t.Middle <= columns[i].Right),room with { Left = columns[i].Left, Right = columns[i].Right },take).SelectMany(b => b.Items).SelectMany(c => c));
                result.Add(band);
            }
            else alone.AddRange(beside);
            beside.Clear();
        }

        void Alone()
        {
            if (alone.Count == 0) return;
            if (take != null)
            {
                take(alone,room);
                alone = [];
                return;
            }
            var band = new FlowBand(sheet,[(room.Left,room.Right)]);
            band.Items[0].AddRange(Stack(sheet,alone,room));
            result.Add(band);
            alone = [];
        }
    }

    // Where most of the texts that stand beside each other end and begin.
    static double? Gutter(List<Thing> things)
    {
        var claims = new List<(double Low,double High,double Weight)>();
        foreach (var left in things)
        {
            if (left.Rows < 2) continue;
            Thing? next = null;
            foreach (var right in things)
                if (right.Rows > 1 && right.Box.X > left.Box.R+4 && Math.Min(right.Box.T,left.Box.T)-Math.Max(right.Box.Y,left.Box.Y) > left.Size && (next is not { } known || right.Box.X < known.Box.X)) next = right;
            if (next is { } found) claims.Add((left.Box.R,found.Box.X,Math.Min(found.Box.T,left.Box.T)-Math.Max(found.Box.Y,left.Box.Y)));
        }
        if (claims.Count == 0) return null;
        var turns = claims.SelectMany(c => new[] { (At:c.Low,By:c.Weight),(At:c.High,By:-c.Weight) }).OrderBy(t => t.At).ThenBy(t => t.By).ToArray();
        double sum = 0, best = 0, at = 0;
        for (int i = 0; i+1 < turns.Length; i++)
        {
            sum += turns[i].By;
            if (sum > best+1e-6 && turns[i+1].At > turns[i].At) (best,at) = (sum,(turns[i].At+turns[i+1].At)/2);
        }
        return best > 30 ? at : null;
    }

    // The places that some things fill from the left to the right.
    static List<(double Left,double Right)> Spans(IEnumerable<Thing> things,double gap)
    {
        var result = new List<(double Left,double Right)>();
        foreach (var (x,_,r,_) in things.Select(t => t.Box).OrderBy(b => b.X))
            if (result.Count != 0 && x < result[^1].Right+gap) result[^1] = result[^1] with { Right = Math.Max(result[^1].Right,r) };
            else result.Add((x,r));
        return result;
    }

    // Whether text runs in columns: it has several lines there, which are nearly full, and it does not begin on the same heights again and again as in a table.
    static List<(double Left,double Right)>? Columns(List<Thing> things)
    {
        var spans = Spans(things,5);
        if (spans.Count < 2) return null;
        var runs = new List<Thing[]>();
        foreach (var span in spans)
        {
            var own = things.Where(t => t.Middle >= span.Left && t.Middle <= span.Right).ToArray();
            var lines = own.Where(t => t.Rows > 1).SelectMany(t => t.Text!.Source.Lines.SkipLast(1)).ToArray();
            if (lines.Length < 3 || lines.Average(l => l.To-l.From) < .6*(span.Right-span.Left)) return null;
            runs.Add(own);
        }
        for (int i = 0; i+1 < runs.Count; i++)
        {
            double[] a = Begins(runs[i]), b = Begins(runs[i+1]);
            int least = Math.Min(a.Length,b.Length), level = a.Count(y => b.Any(o => Math.Abs(o-y) < 1));
            if (least > 2 && level-1 >= .75*(least-1)) return null;
            // Two texts that begin on the same height and are as good as nothing else are cells.
            if (least < 3 && level == least && runs[i].Max(t => t.Box.T)-runs[i].Min(t => t.Box.Y) < 60) return null;
        }
        return spans;

        static double[] Begins(Thing[] things) => [.. things.Select(t => t.Text is { Flat:true } text ? text.First : t.Box.Y)];
    }

    // What stands beside each other, from the top to the bottom.
    static List<List<Thing>> Rows(List<Thing> things)
    {
        var rows = new List<List<Thing>>();
        double bottom = double.MinValue;
        foreach (var thing in things.OrderBy(t => t.Box.Y))
        {
            if (rows.Count != 0 && thing.Box.Y < bottom-Math.Min(2.5,.3*(thing.Box.T-thing.Box.Y))) rows[^1].Add(thing);
            else rows.Add([thing]);
            bottom = Math.Max(bottom,thing.Box.T);
        }
        foreach (var row in rows) row.Sort(static (a,b) => a.Box.X.CompareTo(b.Box.X));
        return rows;
    }

    /// <summary>What stands in a column or in a cell, one thing below the other.</summary>
    List<FlowItem> Stack(FlowSheet sheet,List<Thing> things,FlowRoom room)
    {
        var result = new List<FlowItem>();
        var rows = Rows(things);
        for (int i = 0; i < rows.Count;)
        {
            var row = rows[i];
            if (row.Count == 1) result.Add(Item(row[0]));
            else if (row.Exists(t => t.Item is FlowFigure) && row.Exists(t => t.Item is not FlowFigure) && Table(sheet,rows,i).End < i+3) result.AddRange(Around(sheet,row,room));
            else if (Hanging(row) is { } hanging) result.Add(hanging);
            else if (Table(sheet,rows,i) is var (end,spans) && end > i)
            {
                result.Add(Grid(sheet,rows.GetRange(i,end-i).FindAll(r => !Lines(r)),spans,room));
                i = end;
                continue;
            }
            else if (Tabbed(row,room) is { } tabbed) result.Add(tabbed);
            // Words beside each other that do not stand on one line.
            else if (spans.Count > 1 && !Lines(row)) result.Add(Grid(sheet,[row],spans,room));
            else result.AddRange(row.OrderBy(t => t.Text?.First ?? t.Box.Y).ThenBy(t => t.Box.X).Select(Item));
            i++;
        }
        return result;
    }

    static bool Lines(List<Thing> row) => row.TrueForAll(t => t.Item is FlowLine);

    static FlowItem Item(Thing thing) => thing.Item ?? new FlowPassage(thing.Text!);

    static bool Level(FlowText a,FlowText b) => a.Flat && b.Flat && Math.Abs(a.First-b.First) < .15*Math.Max(a.Source.Lines[0].Size,b.Source.Lines[0].Size);

    // A text with a mark or a word beside its first line.
    static FlowPassage? Hanging(List<Thing> row)
    {
        if (row is not [{ Text: { Rows:1 } label },{ Text: { Rows:>1 } text }] || !Level(label,text) || label.Text.Length > 6 || label.Leader != null) return null;
        var result = new FlowPassage(label);
        result.Pieces.Add(new(text,0,text.Text.Length,true));
        (result.Look,result.Alignment,result.Box) = (text.Look,text.Source.Alignment,ContentTrace.Union(label.Box,text.Box));
        return result;
    }

    // Texts on one line with room between them.
    static FlowPassage? Tabbed(List<Thing> row,FlowRoom room)
    {
        if (!row.TrueForAll(t => t.Text is { Flat:true, Rows:1 } text && Level(row[0].Text!,text))) return null;
        var result = new FlowPassage(row[0].Text!);
        for (int i = 1; i < row.Count; i++)
        {
            var text = row[i].Text!;
            if (text.Box.X < row[i-1].Box.R || text.Backwards != row[0].Text!.Backwards) return null;
            result.Pieces.Add(new(text,0,text.Text.Length,true));
            bool right = i+1 == row.Count && Math.Abs(text.Box.R-room.Right) < 2 && text.Box.R-text.Box.X < .5*(room.Right-room.Left);
            result.Stops.Add(right && text.Leader == null && text.Stops.Count == 0 ? new(text.Box.R,PdfTextAlignment.Right,null) : new(text.Box.X,PdfTextAlignment.Left,null));
            result.Stops.AddRange(text.Stops.Select(s => new FlowStop(s,PdfTextAlignment.Left,null)));
            if (text.Leader is { } leader) result.Stops.Add(new(text.Backwards ? text.Source.Lines[^1].From : text.Source.Lines[^1].To,PdfTextAlignment.Right,leader));
            result.Box = ContentTrace.Union(result.Box,text.Box);
        }
        result.Alignment = PdfTextAlignment.Left;
        result.Look = row.MaxBy(t => t.Text!.Text.Length).Text!.Look;
        return result;
    }

    // Rows whose cells stand below each other are a table, even if no line is drawn between them.
    (int End,List<(double Left,double Right)> Spans) Table(FlowSheet sheet,List<List<Thing>> rows,int from)
    {
        var spans = Spans(rows[from],4);
        if (spans.Count < 2 || Lines(rows[from])) return (from,spans);
        int end = from+1, full = 1;
        bool tall = rows[from].Exists(t => t.Rows != 1);
        double bottom = rows[from].Max(t => t.Box.T);
        var found = spans;
        for (int i = from+1; i < rows.Count; i++)
        {
            var row = rows[i];
            if (row.Min(t => t.Box.Y)-bottom > 2.5*row.Max(t => t.Size)) break;
            // A line can go across a table.
            if (Lines(row)) continue;
            var own = Spans(row,4);
            if (Fitted(spans,own) is not { } joined) break;
            // One text below the first column goes on with the table only if more rows follow. In another column it is a cell.
            bool single = own.Count == 1;
            if (single && own[0].Right > spans[0].Right+4 && own[0].Left < spans[1].Left-4) break;
            spans = joined;
            bottom = Math.Max(bottom,row.Max(t => t.Box.T));
            if (single && own[0].Left < spans[1].Left-4) continue;
            if (!single) full++;
            tall |= row.Exists(t => t.Rows != 1);
            (end,found) = (i+1,spans);
        }
        bool table = Divided(sheet,found,rows[from].Min(t => t.Box.Y),rows[end-1].Max(t => t.Box.T)) || (full > 2 ? Aligned(rows.GetRange(from,end-from),found) : tall);
        return (table ? end : from,found);
    }

    // Programs draw the lines and the colors of each cell by themselves. Where they meet a column ends.
    readonly Dictionary<FlowSheet,List<(double X,double Top,double Bottom)>> seams = [];

    bool Divided(FlowSheet sheet,List<(double Left,double Right)> spans,double top,double bottom)
    {
        if (!seams.TryGetValue(sheet,out var known))
        {
            known = seams[sheet] = [];
            foreach (var level in sheet.Rules.Where(r => r.Across && !r.Used).GroupBy(r => Math.Round(2*r.At)))
            {
                var pieces = level.OrderBy(r => r.From).ToArray();
                for (int i = 1; i < pieces.Length; i++)
                    if (Math.Abs(pieces[i].From-pieces[i-1].To) < 1.2) known.Add((pieces[i].From,pieces[i].At,pieces[i].At));
            }
            foreach (var level in sheet.Surfaces.Where(s => !s.Used).SelectMany(s => s.Marks).GroupBy(m => (Math.Round(m.Box.Y),Math.Round(m.Box.T))))
            {
                var pieces = level.OrderBy(m => m.Box.X).ToArray();
                for (int i = 1; i < pieces.Length; i++)
                    if (Math.Abs(pieces[i].Box.X-pieces[i-1].Box.R) < 1.2) known.Add((pieces[i].Box.X,pieces[i].Box.Y,pieces[i].Box.T));
            }
        }
        for (int i = 1; i < spans.Count; i++)
            if (!known.Exists(s => s.X > spans[i-1].Right-1.5 && s.X < spans[i].Left+1.5 && s.Bottom > top-10 && s.Top < bottom+10)) return false;
        return true;
    }

    // The columns of some rows together with those of another one, if none of them become one by it.
    static List<(double Left,double Right)>? Fitted(List<(double Left,double Right)> spans,List<(double Left,double Right)> row)
    {
        var result = new List<(double Left,double Right)>();
        foreach (var (span,own) in spans.Select(s => (s,false)).Concat(row.Select(s => (s,true))).OrderBy(s => s.s.Left))
        {
            if (result.Count == 0 || span.Left >= result[^1].Right+4)
            {
                result.Add(span);
                continue;
            }
            var both = (Left:Math.Min(result[^1].Left,span.Left),Right:Math.Max(result[^1].Right,span.Right));
            if (spans.Count(s => s.Left >= both.Left-.01 && s.Right <= both.Right+.01) > 1 || row.Count(s => s.Left >= both.Left-.01 && s.Right <= both.Right+.01) > 1) return null;
            result[^1] = both;
        }
        return result;
    }

    // Whether the cells of a column begin, end or have their middle at the same place.
    static bool Aligned(List<List<Thing>> rows,List<(double Left,double Right)> spans)
    {
        for (int i = 1; i < spans.Count; i++)
        {
            var cells = rows.Select(r => r.FindAll(t => t.Middle >= spans[i].Left && t.Middle <= spans[i].Right)).Where(c => c.Count != 0).Select(c => (Left:c.Min(t => t.Box.X),Right:c.Max(t => t.Box.R))).ToArray();
            if (cells.Length > 2 && (Same([.. cells.Select(c => c.Left)]) || Same([.. cells.Select(c => c.Right)]) || Same([.. cells.Select(c => (c.Left+c.Right)/2)]))) return true;
        }
        return false;

        static bool Same(double[] places) => places.Max(p => places.Count(o => Math.Abs(o-p) < 1.5)) >= .7*places.Length;
    }
}
