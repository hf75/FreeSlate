namespace FreeSlate.Pdf;

/// <summary>A table among what stands on a sheet.</summary>
sealed class CellTable
{
    /// <summary>Its rows in one part of the sheet, or in several if it goes on over pages.</summary>
    internal readonly List<(CellStrip Strip,int First,int Last)> Parts = [];
    internal readonly HashSet<CellPiece> Pieces = [];
    /// <summary>Between which places it stands, counted from the left edge of the sheet.</summary>
    internal double Left = double.MaxValue, Right = double.MinValue;
    /// <summary>What the document itself calls a table.</summary>
    internal Dict? Element;
    /// <summary>Whether its cells have lines around them.</summary>
    internal bool Framed;

    internal int First => Parts[0].First;
    internal int Last => Parts[^1].Last;

    internal void Add(CellPiece piece)
    {
        Pieces.Add(piece);
        double by = piece.Shift;
        var (left,right) = piece.Room is { } room ? (room.Left-by,room.Right-by) : (piece.Left,piece.Right);
        (Left,Right) = (Math.Min(Left,left),Math.Max(Right,right));
    }

    internal void Add(CellTable other)
    {
        Pieces.UnionWith(other.Pieces);
        (Left,Right,Framed) = (Math.Min(Left,other.Left),Math.Max(Right,other.Right),Framed || other.Framed);
    }
}

sealed partial class FlowDocument
{
    /// <summary>Each table as a sheet of its own. Everything else is left out.</summary>
    List<CellSheet> Tables(List<List<CellPage>> groups)
    {
        var result = new List<CellSheet>();
        // A document that says which of its texts are in tables has no others.
        bool told = groups.Exists(g => g.Exists(p => !Printed(p.Sheet) && p.Strips.Exists(s => s.Pieces.Exists(o => TableOf(o) != null))));
        foreach (var group in groups)
        {
            var whole = Stacked(group);
            var tables = new List<CellTable>();
            List<CellPiece>[] before = [];
            foreach (var level in whole.Strips.GroupBy(s => s.Beside ?? s))
            {
                token.ThrowIfCancellationRequested();
                CellStrip[] strips = [.. level];
                var rows = Lined([.. level]);
                var own = Tables(strips,rows,told && level.Key.Pieces.Exists(p => p.First.Sheet.Reading.ElementOf(p.First.Source.Lines[0]) != null));
                // A table at the end of a page goes on if the next one begins with rows of the same kind.
                if (tables.Count != 0 && own.Count != 0 && tables[^1] is var upper && own[0] is var lower && (upper.Element != null ? upper.Element == lower.Element :
                    group.Exists(p => p.Follows && p.Strips[..Math.Min(1,p.Strips.Count)].Contains(level.Key)) && Array.FindLastIndex(before,r => r.Count != 0) <= upper.Last && Array.FindIndex(rows,r => r.Count != 0) >= lower.First &&
                    (Fits(rows[lower.First],before[upper.Last],.5) || upper.Framed && lower.Framed && Math.Abs(upper.Left-lower.Left)+Math.Abs(upper.Right-lower.Right) < 4)))
                {
                    upper.Add(lower);
                    upper.Parts.AddRange(lower.Parts);
                    own.RemoveAt(0);
                }
                tables.AddRange(own);
                before = rows;
            }
            result.AddRange(tables.ConvertAll(t => Cut(whole,t,tables)));
        }
        // A workbook has one sheet at least.
        if (result.Count == 0) result.Add(new() { Alone = true, Columns = [0,48] });
        for (int i = 0; i < result.Count; i++) result[i].Name = $"Table {i+1}";
        return result;
    }

    // The tables in parts of a sheet that have the same rows.
    /// <param name="told">Whether the document says which they are.</param>
    List<CellTable> Tables(CellStrip[] strips,List<CellPiece>[] rows,bool told)
    {
        double[] edges = strips[0].Edges;
        var result = new List<CellTable>();
        // 14.8.4.8.3. Many documents tell what their tables are.
        foreach (var group in strips.Where(s => !Printed(s.Sheet)).SelectMany(s => s.Pieces).GroupBy(TableOf))
        {
            if (group.Key == null) continue;
            var table = new CellTable { Element = group.Key, Parts = { (strips[0],group.Min(p => p.Row),group.Max(p => p.LastRow)) } };
            foreach (var piece in group) table.Add(piece);
            // Some use a table only to put something at its place.
            if (Enumerable.Range(table.First,table.Last-table.First+1).Any(r => rows[r].Count(table.Pieces.Contains) > 1) || group.Select(p => p.Row).Distinct().Count() > 3) result.Add(table);
        }
        if (told || result.Count != 0) return [.. result.OrderBy(t => t.First).ThenBy(t => t.Left)];
        // Lines around cells.
        var frames = new List<CellTable>();
        foreach (var strip in strips)
            foreach (var frame in strip.Frames)
                if (frame.IsGrid && frames.Count < 1000)
                {
                    var (first,last) = Between(edges,frame.Top,frame.Bottom);
                    frames.Add(new() { Framed = true, Left = frame.Left-strip.Shift, Right = frame.Right-strip.Shift, Parts = { (strips[0],first,last) } });
                }
        // Those that touch each other are one table.
        for (int i = 0; i < frames.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            for (int k = frames.Count-1; k > i; k--)
            {
                var (a,b) = (frames[i],frames[k]);
                double across = Math.Min(a.Right,b.Right)-Math.Max(a.Left,b.Left), least = Math.Min(a.Right-a.Left,b.Right-b.Left);
                int down = Math.Min(a.Last,b.Last)-Math.Max(a.First,b.First)+1, fewest = Math.Min(a.Last-a.First,b.Last-b.First)+1;
                if (!(across > .5*least && down >= 0 || across > -3 && down > .7*fewest)) continue;
                a.Parts[0] = (strips[0],Math.Min(a.First,b.First),Math.Max(a.Last,b.Last));
                a.Add(b);
                frames.RemoveAt(k);
                k = frames.Count;
            }
        }
        var free = strips.SelectMany(s => s.Pieces).ToHashSet();
        foreach (var frame in frames)
            foreach (var piece in rows[frame.First..(frame.Last+1)].SelectMany(r => r))
                if ((piece.Left+piece.Right)/2 is var middle && middle > frame.Left && middle < frame.Right && free.Remove(piece)) frame.Pieces.Add(piece);
        frames.RemoveAll(f => f.Pieces.Count < 2);
        // What stands beside the lines in most of the rows is a column without them.
        foreach (var frame in frames)
            foreach (bool left in new[] { true,false })
            {
                CellPiece[] beside = [.. rows[frame.First..(frame.Last+1)].SelectMany(r => r).Distinct().Where(p => free.Contains(p) && (left ? p.Right < frame.Left+2 : p.Left > frame.Right-2) &&
                    !frames.Exists(f => f != frame && f.First <= p.LastRow && f.Last >= p.Row && (left ? f.Left > p.Left && f.Right < frame.Left+2 : f.Right < p.Right && f.Left > frame.Right-2)))];
                if (beside.Length*2 <= frame.Last-frame.First && !beside.Any(p => (left ? frame.Left-p.Right : p.Left-frame.Right) < 2*p.Size)) continue;
                foreach (var piece in beside)
                {
                    free.Remove(piece);
                    frame.Add(piece);
                }
            }
        // Rows with several texts one below the other. A row between them can be empty or have a single text, as titles have.
        var (run,gap) = (new List<int>(),0);
        for (int i = 0; i < rows.Length; i++)
        {
            var own = rows[i].FindAll(free.Contains);
            bool several = own.Count == rows[i].Count && Several(own);
            if (!several)
            {
                if (run.Count != 0 && (++gap > 1 || own.Count != rows[i].Count)) Close();
                continue;
            }
            if (run.Count != 0 && !(gap == 0 ? run.TakeLast(6).Any(r => Fits(own,rows[r],.5)) : Same(own,[.. run.TakeLast(6).SelectMany(r => rows[r])]) || own.Count > 2 && run.TakeLast(3).All(r => Fits(own,rows[r],.8)))) Close();
            gap = 0;
            run.Add(i);
        }
        Close();
        result.AddRange(frames);
        return [.. result.OrderBy(t => t.First).ThenBy(t => t.Left)];

        void Close()
        {
            if (run.Count != 0)
            {
                var table = new CellTable { Parts = { (strips[0],run[0],run[^1]) } };
                foreach (int row in Enumerable.Range(run[0],run[^1]-run[0]+1))
                    foreach (var piece in rows[row]) table.Add(piece);
                // Titles often have no lines, and neither do sums.
                if (frames.Find(f => f.First == table.Last+1 && Fits(rows[table.Last],rows[f.First],.5)) is { } below)
                {
                    below.Add(table);
                    below.Parts[0] = (strips[0],table.First,below.Last);
                }
                else if (frames.Find(f => f.Last == table.First-1 && Fits(rows[table.First],rows[f.Last],.5)) is { } above)
                {
                    above.Add(table);
                    above.Parts[0] = (strips[0],above.First,table.Last);
                }
                else if (run.Count > 2 || run.Count == 2 && run.TrueForAll(r => rows[r].Count > 2)) result.Add(table);
            }
            (run,gap) = ([],0);
        }

        // Whether a row has several texts that are more than the number of a list or that of a page.
        static bool Several(List<CellPiece> row)
        {
            if (row.Count < 2 || row.Exists(p => p.Last.Leader != null)) return false;
            return row.Count > 2 || !(row[0].Said.Trim() is var sign && (sign.Length == 1 && !char.IsLetterOrDigit(sign[0]) || sign.Length < 7 && sign[^1] is '.' or ')' && !sign.Contains(' ')) && row[1].Left-row[0].Right < 4*row[0].Size);
        }

        // Whether they stand at the same places.
        static bool Same(List<CellPiece> row,CellPiece[] others) =>
            row.Count(p => Array.Exists(others,o => Math.Abs(o.Left-p.Left) < .6 || Math.Abs(o.Right-p.Right) < .6 || Math.Abs(o.Left+o.Right-p.Left-p.Right) < 1.2)) >= .6*row.Count;
    }

    // Whether what stands in two rows is in the same columns: what both of them leave free divides both.
    static bool Fits(List<CellPiece> a,List<CellPiece> b,double share)
    {
        int columns = 0;
        double end = double.MinValue;
        foreach (var piece in a.Concat(b).OrderBy(p => p.Left))
        {
            if (piece.Left > end-.5) columns++;
            end = Math.Max(end,piece.Right);
        }
        return columns > 1 && columns >= share*Math.Min(a.Count,b.Count);
    }

    // A table without what stands around it, and without other tables in its cells.
    CellSheet Cut(CellSheet whole,CellTable table,List<CellTable> all)
    {
        var sheet = new CellSheet { Alone = true, Scale = whole.Scale, Fresh = whole.Fresh, Backwards = whole.Backwards };
        foreach (var (key,first,last) in table.Parts)
        {
            CellStrip? begin = null;
            foreach (var strip in whole.Strips)
            {
                if ((strip.Beside ?? strip) != key) continue;
                double top = strip.Edges[first], end = strip.Edges[last+1], left = table.Left+strip.Shift-2, right = table.Right+strip.Shift+2;
                var page = whole.Pages.Find(p => p.Strips.Contains(strip))!;
                var part = new CellStrip(strip.Sheet,new(Math.Max(left,strip.Room.Left),top,Math.Min(right,strip.Room.Right),end)) { Shift = strip.Shift, Edges = strip.Edges[first..(last+2)], Top = sheet.Strips.Count == 0 ? null : top, Beside = begin };
                foreach (var piece in strip.Pieces.Where(table.Pieces.Contains))
                {
                    (piece.Row,piece.LastRow) = (Math.Max(piece.Row-first,0),Math.Min(piece.LastRow,last)-first);
                    part.Pieces.Add(piece);
                }
                part.More = last+2 == strip.Edges.Length ? strip.More : 0;
                FlowRoom[] inner = [.. all.Where(t => t != table && t.Left > table.Left-1 && t.Right < table.Right+1 && t.Right-t.Left < table.Right-table.Left-2).SelectMany(t => t.Parts.Where(p => p.Strip == key && p.First >= first && p.Last <= last)
                    .Select(p => new FlowRoom(t.Left+strip.Shift-7,strip.Edges[p.First]-1,t.Right+strip.Shift+7,strip.Edges[p.Last+1]+1)))];
                part.Rules.AddRange(strip.Rules.Where(r => (r.Across ? r.At > top-1.5 && r.At < end+1.5 && r.To > left && r.From < right : r.At > left && r.At < right && Math.Min(r.To,end)-Math.Max(r.From,top) > 2) && !Array.Exists(inner,i => Within(i,r.Box))));
                part.Surfaces.AddRange(strip.Surfaces.Where(s => Math.Min(s.Box.T,end)-Math.Max(s.Box.Y,top) > 2 && Math.Min(s.Box.R,right)-Math.Max(s.Box.X,left) > 2 && !Array.Exists(inner,i => Within(i,s.Box))));
                part.Figures.AddRange(strip.Figures.Where(f => (f.Box.X+f.Box.R)/2 is var x && (f.Box.Y+f.Box.T)/2 is var y && x > left && x < right && y > top && y < end));
                part.Bars.AddRange(strip.Bars);
                if (part.Pieces.Count+part.Rules.Count+part.Surfaces.Count+part.Figures.Count == 0) continue;
                begin ??= part;
                sheet.Strips.Add(part);
                sheet.Pages.Add(new(strip.Sheet,[part]) { Home = page.Home, Down = page.Down, Over = page.Over, At = page.At, Left = double.MaxValue });
            }
        }
        // Its own rows are only those that it needs itself.
        foreach (var level in sheet.Strips.GroupBy(s => s.Beside ?? s)) LayRows([.. level],330*sheet.Scale,sheet.Fresh.High);
        sheet.Walls.AddRange(whole.Walls.Where(w => w > table.Left+1 && w < table.Right-1));
        sheet.Titles.AddRange(whole.Titles.Where(table.Pieces.Contains));
        if (sheet.Titles.Count == 0 && whole.Pages.Find(p => p.Again?[0].Exists(table.Pieces.Contains) == true)?.Again is { } again) sheet.Titles.AddRange(again.SelectMany(r => r).Where(table.Pieces.Contains));
        sheet.Sides.AddRange(whole.Sides.Where(table.Pieces.Contains));
        LayColumns(sheet);
        Fill(sheet);
        Mirror(sheet);
        return sheet;

        static bool Within(FlowRoom room,(double X,double Y,double R,double T) box) => box.X > room.Left && box.R < room.Right && box.Y > room.Top && box.T < room.Bottom;
    }
}
