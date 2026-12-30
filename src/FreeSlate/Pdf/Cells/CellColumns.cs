namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    // The edges of the columns. What stands beside something else is in another column than that.
    void LayColumns(CellSheet sheet)
    {
        List<EdgeClaim> claims = [];
        List<EdgeCut> cuts = [];
        // Many columns of a sheet are empty, while a table in a text has none of those.
        bool printed = sheet.Pages.Exists(p => Printed(p.Sheet));
        CellPiece? first = null, last = null;
        double least = double.MaxValue, most = double.MinValue, edge = double.MaxValue;
        foreach (var strip in sheet.Strips)
        {
            double by = strip.Shift;
            foreach (var rule in strip.Rules)
                if (!rule.Across) claims.Add(new(rule.At-by-.8,rule.At-by+.8,rule.At-by,.05));
                else foreach (double end in new[] { rule.From-by,rule.To-by }) claims.Add(new(end-4,end+4,end,.01));
            foreach (var surface in strip.Surfaces)
                foreach (double at in new[] { surface.Box.X-by,surface.Box.R-by }) claims.Add(new(at-1.2,at+1.2,at,.03));
            foreach (var (begin,end) in strip.Pieces.Where(p => p.Cut != null).Select(p => (p.Cut!.Value.Left-by,p.Cut.Value.Right-by)).Distinct())
            {
                edge = Math.Min(edge,begin);
                claims.Add(new(begin-1.4,begin+.8,begin,.05));
                claims.Add(new(end-.8,end+1.4,end,.05));
            }
            foreach (var piece in strip.Pieces)
            {
                double x = piece.Left, r = piece.Right;
                if (x < least) (least,first) = (x,piece);
                if (r > most) (most,last) = (r,piece);
                cuts.Add(piece.Room is { } room ? new(room.Left-by+1,room.Right-by-1,.4) : new(x+Math.Min(.4,.1*(r-x)),r-Math.Min(.4,.1*(r-x)),piece.Rows > 1 ? .3 : piece.Alignment == PdfTextAlignment.Left ? .05 : .4));
            }
        }
        foreach (var level in sheet.Strips.GroupBy(s => s.Beside ?? s))
        {
            var known = new HashSet<(CellPiece,CellPiece)>();
            // Where the row above begins, and whether that is a step of an indent.
            var (upper,step) = (double.MaxValue,false);
            foreach (var row in Lined([.. level]))
            {
                for (int i = 1; i < row.Count; i++)
                    // Where the next page begins is known.
                    if (row[i].Shift == row[i-1].Shift && known.Add((row[i-1],row[i])) && row[i].Left > row[i-1].Right-.3*row[i].Size) claims.AddRange(Claim(row[i-1],row[i]));
                // An edge that a row does not need gives it one more cell.
                if (row.Count > 1) cuts.Add(new(row[0].Right,row[^1].Left,printed ? .05 : .25));
                if (!printed || row.Count == 0) continue;
                // A few steps of an indent are usual in a sheet as well, and more of them if they lead there one by one. What is farther to the right begins in another column.
                (upper,step) = (row[0].Left,row[0].Left-upper is > 1 and var way && way < 1.6*row[0].Size || Math.Abs(row[0].Left-upper) < 1 && step);
                if (row[0] is { Room:null, Turns:0, Alignment:PdfTextAlignment.Left } begin && !step && begin.Left > Math.Min(least,edge)+4*begin.Size && known.Add((begin,begin))) claims.Add(new(-1000,begin.Left,begin.Left-Pad(begin),.02));
                if (row[^1] is { Room:null, Turns:0, Alignment:PdfTextAlignment.Right } end && known.Add((end,end))) claims.Add(new(end.Right,100_000,end.Right+Pad(end),.02));
            }
        }
        foreach (double wall in sheet.Walls) claims.Add(new(wall-.8,wall+.8,wall,.05));
        // Pages beside the first one can begin farther to the left than it does, then its first column is empty.
        if (sheet.Walls.Count != 0 && sheet.Pages.Find(p => p.Over == 0 && !p.Empty) is { } start && !sheet.Middle && start.Left < Math.Min(least-(first == null ? 0 : Pad(first)),start.Box.X)-3)
            claims.Add(new(start.Left-.8,start.Left+.8,start.Left,.05));
        if (first != null && last != null)
        {
            // Pictures can stand to the left of all texts.
            double begins = sheet.Strips.SelectMany(s => s.Figures.Select(f => f.Box.X-s.Shift)).DefaultIfEmpty(double.MaxValue).Min();
            if (begins < least-Pad(first)-4)
            {
                claims.Add(new(-1000,begins+.1,begins,.02));
                claims.Add(new(begins+1,least,least-Pad(first),.02));
            }
            else claims.Add(new(-1000,least,least-Pad(first),.02));
            claims.Add(new(most,100_000,most+Pad(last),.02));
        }
        sheet.Columns = EdgeFinder.Find(claims,cuts,1,token);
        if (sheet.Columns.Length < 2) sheet.Columns = [sheet.Columns.FirstOrDefault(),sheet.Columns.FirstOrDefault()+48];
        if (printed) sheet.Columns = Evened(sheet.Columns,sheet.Fresh.Wide,(from,to) => sheet.Strips.SelectMany(s => s.Pieces).All(p => p.Room == null && p.Lane == null ? p.Right < from || p.Left > to || p.Left > from && p.Right < to :
            p.Room is { } room ? room.Right-p.Shift < from+2 || room.Left-p.Shift > to-2 : p.Lane!.Value.Right-p.Shift < from+2 || p.Lane.Value.Left-p.Shift > to-2));

        IEnumerable<EdgeClaim> Claim(CellPiece a,CellPiece b)
        {
            double from = a.Right, to = Math.Max(from+.1,b.Left), middle = (from+to)/2;
            bool ends = a is { Room:null, Turns:0, Alignment:PdfTextAlignment.Right }, begins = b is { Room:null, Turns:0 } && (b.Fills || b.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify);
            if (ends && begins && printed && to-from > 4*a.Size) return [new(from,middle,from+Pad(a),.02),new(middle,to,to-Pad(b),.02)];
            // A sign can only stand at the edge of its cell, while the amounts in the one before it can keep away from there.
            return [begins ? new(from,to,Math.Max(middle,to-Pad(b)),b.Fills ? .1 : .02) : ends ? new(from,to,Math.Min(middle,from+Pad(a)),.02) : new(from,to,middle,.003)];
        }
    }

    // Sheets have columns and rows of the same size as long as nobody changes them. What is as wide as several of them and holds nothing that needs it are several.
    /// <param name="known">The size that they have in a new sheet with this font.</param>
    /// <param name="free">Whether nothing reaches over the edges of a place.</param>
    static double[] Evened(double[] edges,double known,Func<double,double,bool> free)
    {
        if (edges.Zip(edges.Skip(1),(a,b) => b-a).Any(s => Math.Abs(s-known) < .5)) edges = Divided(edges,known,free);
        double[] sizes = [.. edges.Zip(edges.Skip(1),(a,b) => b-a)];
        var often = sizes.Where(s => s > 6).GroupBy(s => Math.Round(s*2)).Select(g => (Count:g.Count()+sizes.Count(s => s > 6 && Math.Abs(Math.Round(s*2)-g.Key) == 1),Size:g.Average())).OrderByDescending(g => g.Count).FirstOrDefault();
        // The place of an edge is only known to a pixel or two of a printer.
        return often.Count > 2 && Math.Abs(often.Size-known) > .5 ? Divided(edges,sizes.Where(s => Math.Abs(s-often.Size) < .7).Average(),free) : edges;
    }

    static double[] Divided(double[] edges,double usual,Func<double,double,bool> free)
    {
        var result = new List<double> { edges[0] };
        for (int i = 1; i < edges.Length; i++)
        {
            double size = edges[i]-edges[i-1];
            int count = (int)Math.Round(size/usual);
            if (count is > 1 and < 200 && Math.Abs(size-count*usual) < .5+.1*count)
            {
                double[] inner = [.. Enumerable.Range(0,count+1).Select(k => edges[i-1]+k*size/count)];
                if (Enumerable.Range(0,count).All(k => free(inner[k],inner[k+1]))) result.AddRange(inner[1..^1]);
            }
            result.Add(edges[i]);
        }
        return [.. result];
    }

    readonly Dictionary<(string Font,double Size),(double Wide,double High)> fresh = [];

    // How wide the columns and how high the rows of a sheet are that nobody has changed.
    (double Wide,double High) Fresh(CellSheet sheet)
    {
        if (sheet.Pages.SelectMany(p => p.Strips).SelectMany(s => s.Pieces).GroupBy(p => (p.First.Look.Font,WorkbookWriter.Rounded(p.First.Look.Size,sheet.Scale))).MaxBy(g => g.Sum(p => p.Said.Length))?.Key is not { } font) return (0,0);
        if (!fresh.TryGetValue(font,out var size))
        {
            var book = Workbook.Create("1");
            book.ChangeNamedStyle("Normal",new Xlsx.Styles.FormatChange { FontName = font.Font, FontSize = font.Item2 });
            var metrics = new Xlsx.Printing.PrintMetrics(book);
            // Those of Calc are as wide for each font.
            fresh[font] = size = (Document.Creator == "Calc" ? 64.01 : metrics.Column(book.Sheets[0].ColumnPixels(0))*Xlsx.Printing.Paper.Point,metrics.PrinterRow*Xlsx.Printing.Paper.Point);
        }
        return (size.Wide*sheet.Scale,size.High*sheet.Scale);
    }

    // How far a text is from the edge of its cell.
    static double Pad(CellPiece piece) => .2*piece.Size;

    // What stands in each row, from the left to the right.
    static List<CellPiece>[] Lined(List<CellStrip> strips)
    {
        var rows = new List<CellPiece>[strips[0].Edges.Length-1];
        for (int i = 0; i < rows.Length; i++) rows[i] = [];
        foreach (var piece in strips.SelectMany(s => s.Pieces))
            for (int row = piece.Row; row <= piece.LastRow; row++) rows[row].Add(piece);
        foreach (var row in rows) row.Sort(static (a,b) => a.Left.CompareTo(b.Left));
        return rows;
    }

    // Gives everything its cells, and the cells their colors and lines.
    void Fill(CellSheet sheet)
    {
        double? before = null;
        FlowSheet? page = null;
        double[] columns = sheet.Columns;
        foreach (var level in sheet.Strips.GroupBy(s => s.Beside ?? s))
        {
            var first = level.Key;
            // What the page leaves empty between two parts, or a little room if they stood beside each other.
            if (before is double end && first.Top == null && (first.Sheet != page || Math.Abs(first.Edges[0]-end) > 2)) sheet.Heights.Add(first.Sheet == page && first.Edges[0]-end is > 2 and var gap ? Math.Min(330*sheet.Scale,gap) : 6);
            if (page != null && first.Sheet != page && !sheet.Alone) sheet.Breaks.Add(sheet.Heights.Count);
            (before,page) = (first.Edges[^1],first.Sheet);
            var rows = Lined([.. level]);
            foreach (var strip in level)
            {
                strip.First = sheet.Heights.Count;
                strip.Begins = strip.First != 0 && sheet.Breaks.Contains(strip.First);
                if (sheet.Pages.Find(p => p.Strips.Contains(strip)) is { Over:>0 } own) strip.Start = Nearest(columns,own.At);
                foreach (var piece in strip.Pieces) Stand(strip,piece,columns,rows);
                // What fills its cell stands like the others in its row.
                foreach (var beside in strip.Pieces.GroupBy(p => p.Row))
                    if (beside.Any(p => p.Stands < 0))
                    {
                        int stands = beside.Where(p => p.Stands >= 0).GroupBy(p => p.Stands).MaxBy(g => g.Count())?.Key ?? (Printed(strip.Sheet) || beside.All(p => p.Rows == 1) ? 2 : 0);
                        foreach (var piece in beside)
                            if (piece.Stands < 0) piece.Stands = stands;
                    }
            }
            foreach (var strip in level)
            {
                foreach (var piece in strip.Pieces) (piece.Row,piece.LastRow) = (piece.Row+strip.First,piece.LastRow+strip.First);
                Paint(sheet,strip);
            }
            for (int i = 1; i < first.Edges.Length; i++) sheet.Heights.Add(first.Edges[i]-first.Edges[i-1]);
            if (first.More > 0 && first.Pieces.Count != 0 && first.Pieces.Max(p => p.LastRow) is var row) sheet.Heights[row] = Math.Max(sheet.Heights[row],Math.Min(330*sheet.Scale,sheet.Heights[row]+first.More));
        }
        Settle(sheet);
    }

    // In which columns something stands, and how it is aligned there.
    static void Stand(CellStrip strip,CellPiece piece,double[] columns,List<CellPiece>[] rows)
    {
        double by = strip.Shift, x = piece.Left, r = piece.Right, small = Math.Min(1,.2*(r-x)), pad = Pad(piece);
        // How far it could go to both sides.
        int least = 0, most = columns.Length-2;
        for (int row = piece.Row; row <= piece.LastRow; row++)
        {
            int at = rows[row].IndexOf(piece);
            if (at > 0 && rows[row][at-1] is var before) least = Math.Max(least,Place(columns,Math.Min(before.Room?.Right-before.Shift ?? double.MaxValue,before.Right)-small)+1);
            if (at+1 < rows[row].Count && rows[row][at+1] is var behind) most = Math.Min(most,Place(columns,Math.Max(behind.Room?.Left-behind.Shift ?? double.MinValue,behind.Left)+small)-1);
        }
        var (first,last) = (Place(columns,x+small),Place(columns,r-small));
        if (piece.Room is { } room) (first,last) = Between(columns,room.Left-by,room.Right-by);
        else
        {
            if (piece.Lane is var (from,to))
            {
                var (one,other) = Between(columns,from-by,to-by);
                (least,most) = (Math.Max(least,one),Math.Min(most,other));
            }
            (least,most) = (Math.Min(least,first),Math.Max(most,last));
            if (piece.Alignment == PdfTextAlignment.Center && piece.Rows == 1)
            {
                // The cells whose middle is that of the text.
                double middle = (x+r)/2, best = double.MaxValue;
                var (a,b) = (first,last);
                for (int i = first; i >= least; i--)
                    for (int k = last; k <= most; k++)
                        if (Math.Abs((columns[i]+columns[k+1])/2-middle)+.02*(columns[k+1]-columns[i]) is var way && way < best) (best,a,b) = (way,i,k);
                if (Math.Abs((columns[a]+columns[b+1])/2-middle) < Math.Max(3,.04*(columns[b+1]-columns[a]))) (first,last) = (a,b);
                else piece.Alignment = PdfTextAlignment.Left;
            }
            bool number = piece.Alignment == PdfTextAlignment.Right;
            if (piece.Single && piece.Alignment != PdfTextAlignment.Center && !number) last = first;
        }
        (piece.Column,piece.LastColumn) = (first,last);
        double left = x-columns[first]-pad, right = columns[last+1]-r-pad;
        // Nothing else begins or ends where it does, but it stands at the right edge.
        if (piece.Lone && piece.Single && piece.Alignment == PdfTextAlignment.Left && Math.Abs(right) < .35*piece.Size && left > 2*piece.Size) piece.Alignment = PdfTextAlignment.Right;
        if (piece.Alignment == PdfTextAlignment.Center && Math.Abs(left-right) > Math.Max(6,.08*(columns[last+1]-columns[first]))) piece.Alignment = left < right ? PdfTextAlignment.Left : PdfTextAlignment.Right;
        piece.Inset = Math.Max(0,piece.Alignment switch { PdfTextAlignment.Right => right, PdfTextAlignment.Center => 0, _ => left });
        // Where it stands in its rows.
        var (top,bottom) = High(piece);
        double above = top-strip.Edges[piece.Row], below = strip.Edges[piece.LastRow+1]-bottom, spare = above+below;
        piece.Stands = spare < .5*piece.Size ? -1 : Math.Abs(above-below) < .25*spare+1 ? 1 : above < below ? 0 : 2;
    }

    // The colors and the lines of the cells.
    static void Paint(CellSheet sheet,CellStrip strip)
    {
        double by = strip.Shift;
        double[] columns = sheet.Columns, edges = strip.Edges;
        foreach (var surface in strip.Surfaces.OrderBy(s => s.Order))
        {
            var (x,y,r,t) = surface.Box;
            (x,r) = (x-by,r-by);
            var used = new List<(int Row,int Column)>();
            for (int row = Place(edges,y); row < edges.Length-1 && edges[row] < t; row++)
            {
                if (Math.Min(edges[row+1],t)-Math.Max(edges[row],y) < .5*(edges[row+1]-edges[row])) continue;
                for (int column = Place(columns,x); column < columns.Length-1 && columns[column] < r; column++)
                {
                    if (Math.Min(columns[column+1],r)-Math.Max(columns[column],x) < .5*(columns[column+1]-columns[column])) continue;
                    used.Add((row+strip.First,column));
                }
            }
            surface.Used |= used.Count != 0;
            var ground = surface.Ground ?? new CellGround(surface.Color);
            // Colors that go over into each other fill one cell, or several that are one.
            if (ground.Stops != null && used.Count > 1 && !strip.Pieces.Exists(p => used.TrueForAll(u => u.Row >= p.Row && u.Row <= p.LastRow && u.Column >= p.Column && u.Column <= p.LastColumn))) ground = new(ground.Color);
            foreach (var place in used)
                if (ground is { Color:0xffffff, Pattern:Xlsx.Styles.FillPattern.None, Stops:null }) sheet.Grounds.Remove(place);
                else sheet.Grounds[place] = ground;
        }
        foreach (var rule in strip.Rules)
        {
            var edge = new FlowEdge(rule.Width,rule.Color,rule.Stroke);
            rule.Used = rule.Mark.Used = true;
            if (strip.Top is double top && (rule.Across ? rule.At : rule.To) < top-2) continue;
            if (rule.Across)
            {
                int row = Nearest(edges,rule.At);
                double from = rule.From-by, to = rule.To-by;
                for (int column = Place(columns,from); column < columns.Length-1 && columns[column] < to; column++)
                    if (Math.Min(columns[column+1],to)-Math.Max(columns[column],from) >= .5*(columns[column+1]-columns[column])) Add(row == 0 && strip.Begins ? sheet.Tops : sheet.Above,(row+strip.First,column),edge);
            }
            else
            {
                int column = Nearest(columns,rule.At-by);
                for (int row = Place(edges,rule.From); row < edges.Length-1 && edges[row] < rule.To; row++)
                    if (Math.Min(edges[row+1],rule.To)-Math.Max(edges[row],rule.From) >= .5*(edges[row+1]-edges[row])) Add(column == strip.Start ? sheet.Starts : sheet.Before,(row+strip.First,column),edge);
            }
        }

        // Of two lines the stronger one is seen.
        static void Add(Dictionary<(int,int),FlowEdge> lines,(int,int) place,FlowEdge edge)
        {
            if (!lines.TryGetValue(place,out var there) || there.Width <= edge.Width) lines[place] = edge;
        }
    }

    // Each cell holds one thing only.
    void Settle(CellSheet sheet)
    {
        var taken = new Dictionary<(int Row,int Column),CellPiece>();
        foreach (var piece in sheet.Strips.SelectMany(s => s.Pieces).OrderBy(p => p.Row).ThenBy(p => p.Column).ThenBy(p => p.Box.X))
        {
            if (taken.TryGetValue((piece.Row,piece.Column),out var there))
            {
                foreach (var text in piece.Texts) there.Texts.Add(Next(there.Texts[^1],text with { Beside = Math.Abs(text.Text.First-there.Last.Last) < .3*piece.Size }));
                there.Box = ContentTrace.Union(there.Box,piece.Box);
                continue;
            }
            // It does not go over what others have.
            for (int row = piece.Row; row <= piece.LastRow; row++)
                for (int column = piece.Column; column <= piece.LastColumn; column++)
                    if (taken.ContainsKey((row,column)))
                        if (row == piece.Row) piece.LastColumn = column-1;
                        else piece.LastRow = row-1;
            for (int row = piece.Row; row <= piece.LastRow; row++)
                for (int column = piece.Column; column <= piece.LastColumn; column++) taken[(row,column)] = piece;
            piece.Merged = piece.LastRow > piece.Row || piece.LastColumn > piece.Column;
            sheet.Pieces.Add(piece);
        }
    }
}
