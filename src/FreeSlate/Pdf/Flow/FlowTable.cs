namespace FreeSlate.Pdf;

/// <summary>The room in which paragraphs are set: that between the edges of a page, of a column or of a cell.</summary>
readonly record struct FlowRoom(double Left,double Top,double Right,double Bottom)
{
    internal bool Holds((double X,double Y,double R,double T) box) => (box.X+box.R)/2 is var x && (box.Y+box.T)/2 is var y && x >= Left && x <= Right && y >= Top && y <= Bottom;
}

/// <summary>The line on a side of a cell.</summary>
sealed record FlowEdge(double Width,uint Color,FlowStroke Stroke);

/// <summary>A cell of a table, which can go over several rows and columns.</summary>
sealed class FlowCell(int row,int column,int lastRow,int lastColumn)
{
    internal int Row = row, LastRow = lastRow;
    internal readonly int Column = column, LastColumn = lastColumn;
    internal FlowRoom Room;
    /// <summary>The page it is on, if that is not the first one of its table.</summary>
    internal FlowSheet? Sheet;
    internal readonly List<FlowDocument.Thing> Things = [];
    internal List<FlowItem> Items = [];
    internal uint? Ground;
    internal FlowEdge? Left, Top, Right, Bottom;
    /// <summary>Where the text stands in a cell that is higher: 0 at its top, 1 in its middle, 2 at its bottom.</summary>
    internal int Stands;
    /// <summary>Quarter turns of its text, clockwise.</summary>
    internal int Turns;
}

/// <summary>A table on one or more pages.</summary>
sealed class FlowTable(FlowSheet sheet,double[] columns,double[] rows) : FlowItem
{
    internal override FlowSheet Sheet => sheet;
    /// <summary>The edges of its columns on the page.</summary>
    internal readonly double[] Columns = columns;
    /// <summary>The heights of its rows, also of those on other pages.</summary>
    internal readonly List<double> Heights = [.. rows.Zip(rows.Skip(1),(a,b) => b-a)];
    /// <summary>The widths of the lines above its rows and of the one below the last. The edges of a row are the middles of its lines, but its height does not
    /// count them.</summary>
    internal readonly List<double> Lines = [];
    internal readonly List<FlowCell> Cells = [];
    /// <summary>How many of the first rows stand on each page again.</summary>
    internal int Heads;
    /// <summary>What stands in these rows on the other pages.</summary>
    internal readonly List<FlowItem> Again = [];
    /// <summary>Where it ends on its last page.</summary>
    internal double? End;
    /// <summary>How far the texts are from the sides of their cells.</summary>
    internal double PadLeft, PadRight;
    /// <summary>Whether lines are drawn between its cells.</summary>
    internal bool Ruled;
    /// <summary>When the last of the colors of its cells was painted, or -1.</summary>
    internal int Order = -1;
    /// <summary>The rows that are as high as what stands in them, so that a page can end within them.</summary>
    internal readonly HashSet<int> Free = [];
    /// <summary>The rows in which a page ends, and how high their parts are at least, or 0.</summary>
    internal readonly Dictionary<int,double> Cuts = [];
    /// <summary>The rows that went to the next page as a whole although there was room for a part of them.</summary>
    internal readonly HashSet<int> Kept = [];
}

sealed partial class FlowDocument
{
    /// <summary>The tables of a page whose cells are divided by lines. What stands in them and their lines are taken from the page.</summary>
    static List<FlowTable> RuledTables(FlowSheet sheet,List<Thing> things)
    {
        var result = new List<FlowTable>();
        // The inner ones first, so that they stand in a cell of the outer ones.
        foreach (var frame in Frames(sheet,_ => true).OrderBy(f => (f.Right-f.Left)*(f.Bottom-f.Top)))
        {
            if (frame.Cells.Count < 2) continue;
            var room = new FlowRoom(frame.Left,frame.Top,frame.Right,frame.Bottom);
            var own = things.FindAll(t => room.Holds(t.Box));
            var table = new FlowTable(sheet,frame.Columns,frame.Rows) { Ruled = true, Box = (frame.Left,frame.Top,frame.Right,frame.Bottom), LastSheet = sheet };
            foreach (var cell in frame.Cells.OrderBy(c => c.Row).ThenBy(c => c.Column))
                table.Cells.Add(new(cell.Row,cell.Column,cell.LastRow,cell.LastColumn) { Room = new(cell.Left,cell.Top,cell.Right,cell.Bottom) });
            if (table.Cells.Sum(c => (c.LastRow-c.Row+1)*(c.LastColumn-c.Column+1)) != (frame.Rows.Length-1)*(frame.Columns.Length-1)) continue;
            var homes = own.ConvertAll(t => table.Cells.Find(c => c.Room.Holds(t.Box)));
            int filled = homes.Where(h => h != null).Distinct().Count();
            // The lines of a chart have nothing between them, or drawings.
            if (filled < 2 && !(filled == 1 && table.Cells.Count <= 4) && (own.Count != 0 || table.Cells.Count < 4 || Sketched(sheet,room) || Charted(sheet,table))) continue;
            if (filled < .12*table.Cells.Count && Sketched(sheet,room) || Crossed(sheet,table)) continue;
            for (int i = 0; i < own.Count; i++)
                if (homes[i] is { } home)
                {
                    home.Things.Add(own[i]);
                    things.Remove(own[i]);
                }
            Edges(sheet,table);
            Grounds(sheet,table);
            result.Add(table);
            things.Add(Thing.Of(table));
        }
        return result;
    }

    // The frames that some of the lines of a page make.
    static List<TableFrame> Frames(FlowSheet sheet,Func<FlowMark,bool> own)
    {
        List<PageRule> across = [], down = [];
        foreach (var rule in sheet.Rules)
            if (!rule.Mark.Used && own(rule.Mark)) (rule.Across ? across : down).Add(new(rule.At,rule.From,rule.To));
        if (across.Count < 2 || down.Count == 0) return [];
        var rules = new PageRules();
        rules.Across.AddRange(PageRules.Joined(across));
        rules.Down.AddRange(PageRules.Joined(down));
        return TableFrame.Find(rules);
    }

    static bool Sketched(FlowSheet sheet,FlowRoom room) => sheet.Shapes.Any(s => !s.Used && room.Holds(s.Box));

    // Whether colored bars stand between the lines, which do not fill cells.
    static bool Charted(FlowSheet sheet,FlowTable table) => sheet.Surfaces.Exists(s => !s.Used && s.Color != 0xffffff && s.Box is var (x,y,r,t) && x > table.Box.X-2 && r < table.Box.R+2 && y > table.Box.Y-2 && t < table.Box.T+2 &&
        (!table.Columns.Any(c => Math.Abs(c-x) < 2.5) || !table.Columns.Any(c => Math.Abs(c-r) < 2.5)));

    // Whether bars go across the lines between its rows: then these are the lines of a chart, and the texts between them its numbers. Word colors the text in a cell once more,
    // and the pieces of such cells below each other are one surface.
    static bool Crossed(FlowSheet sheet,FlowTable table) => sheet.Surfaces.Exists(s => !s.Used && s.Marks.Count == 1 && s.Color != 0xffffff && s.Box is var (x,y,r,t) && r-x > 3 && x > table.Box.X-2 && r < table.Box.R+2 && y > table.Box.Y-2 && t < table.Box.T+2 &&
        (!table.Columns.Any(c => Math.Abs(c-x) < 2.5) || !table.Columns.Any(c => Math.Abs(c-r) < 2.5)) && table.Cells.Exists(c => c.Room.Bottom > y+2.5 && c.Room.Bottom < t-2.5 && c.Room.Left < (x+r)/2 && c.Room.Right > (x+r)/2));

    /// <summary>A table without lines, of rows with the same columns.</summary>
    FlowTable Grid(FlowSheet sheet,List<List<Thing>> rows,List<(double Left,double Right)> spans,FlowRoom room)
    {
        double pad = 5.4;
        for (int i = 1; i < spans.Count; i++) pad = Math.Min(pad,(spans[i].Left-spans[i-1].Right)/2);
        // Lines and colors tell where the cells end, even if they are not around all of them.
        List<(double At,double Weight)> upright = [], level = [];
        double top = rows[0].Min(t => t.Box.Y), bottom = rows[^1].Max(t => t.Box.T), left = spans[0].Left, right = spans[^1].Right;
        foreach (var rule in sheet.Rules)
        {
            if (rule.Used) continue;
            if (rule.Across && rule.At > top-14 && rule.At < bottom+14 && Math.Min(rule.To,right)-Math.Max(rule.From,left) is > 4 and var across)
            {
                level.Add((rule.At,across));
                upright.AddRange([(rule.From,2),(rule.To,2)]);
            }
            // A line that goes much farther up or down is none of the table.
            else if (!rule.Across && rule.At > left-30 && rule.From > top-40 && rule.To < bottom+40 && Math.Min(rule.To,bottom)-Math.Max(rule.From,top) is > 4 and var down) upright.Add((rule.At,down));
        }
        foreach (var surface in sheet.Surfaces)
        {
            var (x,y,r,t) = surface.Box;
            double down = Math.Min(t,bottom)-Math.Max(y,top), across = Math.Min(r,right)-Math.Max(x,left);
            if (surface.Used || down <= 2 || across <= 4 || t-y > 1.6*(bottom-top)+20) continue;
            upright.AddRange([(x,down),(r,down)]);
            level.AddRange([(y,across),(t,across)]);
        }
        double Edge(List<(double At,double Weight)> places,double from,double to,double otherwise)
        {
            var near = places.FindAll(p => p.At > from && p.At < to);
            return near.Count == 0 ? otherwise : near.MaxBy(p => near.Sum(o => Math.Abs(o.At-p.At) < 1 ? o.Weight : 0)).At;
        }
        // Numbers that end at the same place need no more room behind them.
        var last = rows.SelectMany(r => r).Where(t => t.Middle >= spans[^1].Left).ToArray();
        bool even = last.Length > 1 && last.All(t => right-t.Box.R < 1.5) && last.Max(t => t.Box.X)-last.Min(t => t.Box.X) > 1.5;
        double[] columns = [Edge(upright,left-30,left+1.5,left-pad),.. Enumerable.Range(1,spans.Count-1).Select(i => Edge(upright,spans[i-1].Right-1.5,spans[i].Left+1.5,spans[i].Left-pad)),
            Edge(upright,right-1.5,Math.Max(right+20,room.Right+1),even ? right+pad : Math.Max(right+pad,Math.Min(room.Right,right+72)))];
        double[] heights = [Edge(level,top-14,top+1,rows[0].Min(Top)),.. Enumerable.Range(1,rows.Count-1).Select(i => Edge(level,rows[i-1].Max(t => t.Box.T)-1,rows[i].Min(t => t.Box.Y)+1,rows[i].Min(Top))),
            Edge(level,bottom-1,bottom+14,rows[^1].Max(Bottom))];
        for (int i = 1; i < columns.Length; i++) columns[i] = Math.Max(columns[i],columns[i-1]+1);
        for (int i = 1; i < heights.Length; i++) heights[i] = Math.Max(heights[i],heights[i-1]+.5);
        var table = new FlowTable(sheet,columns,heights) { Box = (columns[0],heights[0],columns[^1],heights[^1]), LastSheet = sheet, PadLeft = pad, PadRight = pad, Ruled = upright.Count != 0 };
        for (int r = 0; r < rows.Count; r++)
            for (int c = 0; c < spans.Count; c++)
            {
                var cell = new FlowCell(r,c,r,c) { Room = new(columns[c],heights[r],columns[c+1],heights[r+1]) };
                cell.Things.AddRange(rows[r].Where(t => t.Middle >= spans[c].Left && t.Middle <= spans[c].Right));
                table.Cells.Add(cell);
            }
        Edges(sheet,table);
        Grounds(sheet,table);
        Settle(table);
        return table;
    }

    double Top(Thing thing) => thing.Text is { Flat:true } text ? text.First-Height(text,first:true).Above : thing.Box.Y;
    double Bottom(Thing thing) => thing.Text is { Flat:true } text ? text.Last+Height(text,first:false).Below : thing.Box.T;

    // What is drawn along the sides of the cells.
    static void Edges(FlowSheet sheet,FlowTable table)
    {
        const double near = 2.5;
        var room = new FlowRoom(table.Box.X-near,table.Box.Y-near,table.Box.R+near,table.Box.T+near);
        var rules = sheet.Rules.Where(r => !r.Used && r.Box is var b && b.R > room.Left && b.X < room.Right && b.T > room.Top && b.Y < room.Bottom).ToArray();
        if (rules.Length == 0) return;
        var (across,down) = (rules.Where(r => r.Across).ToLookup(r => (int)Math.Round(r.At)),rules.Where(r => !r.Across).ToLookup(r => (int)Math.Round(r.At)));
        foreach (var cell in table.Cells)
        {
            var c = cell.Room;
            (cell.Top,cell.Bottom) = (Side(across,c.Top,c.Left,c.Right),Side(across,c.Bottom,c.Left,c.Right));
            (cell.Left,cell.Right) = (Side(down,c.Left,c.Top,c.Bottom),Side(down,c.Right,c.Top,c.Bottom));
        }

        FlowEdge? Side(ILookup<int,FlowRule> lines,double at,double from,double to)
        {
            double covered = 0, most = 0;
            FlowRule? main = null;
            var found = new List<FlowRule>();
            for (int i = (int)Math.Floor(at-near); i <= Math.Ceiling(at+near); i++)
                foreach (var line in lines[i])
                {
                    double common = Math.Min(line.To,to)-Math.Max(line.From,from);
                    if (common <= .5 || Math.Abs(line.At-at) > near) continue;
                    found.Add(line);
                    covered += common;
                    // Of several lines on the same place the widest one is seen.
                    if (main != null && (common < most-1 || common < most+1 && line.Width <= main.Width)) continue;
                    (main,most) = (line,common);
                }
            if (covered <= .5*(to-from)) return null;
            foreach (var line in found) line.Used = line.Mark.Used = true;
            return new(main!.Width,main.Color,main.Stroke);
        }
    }

    // The colors of the cells.
    static void Grounds(FlowSheet sheet,FlowTable table)
    {
        var colored = new Dictionary<FlowCell,(double X,double Y,double R,double T)>();
        foreach (var surface in sheet.Surfaces.Where(s => !s.Used).OrderBy(s => s.Order).ToArray())
        {
            var (x,y,r,t) = surface.Box;
            if (r <= table.Box.X || x >= table.Box.R || t <= table.Box.Y || y >= table.Box.T) continue;
            foreach (var cell in table.Cells)
            {
                var c = cell.Room;
                double wide = Math.Min(r,c.Right)-Math.Max(x,c.Left), high = Math.Min(t,c.Bottom)-Math.Max(y,c.Top);
                if (wide < .5*(c.Right-c.Left) || high < .5*(c.Bottom-c.Top) || wide < c.Right-c.Left-8 && wide < .85*(c.Right-c.Left)) continue;
                cell.Ground = surface.Color;
                table.Order = surface.Order;
                colored[cell] = surface.Box;
                surface.Used = true;
            }
        }
        Strips(sheet,table);
        if (colored.Count < 2) return;
        // So is the paper that shows between two of them.
        var places = table.Cells.ToLookup(c => (c.Row,c.Column));
        foreach (var (cell,own) in colored)
        {
            if (cell.Right == null && places[(cell.Row,cell.LastColumn+1)].FirstOrDefault() is { Left:null } next && colored.TryGetValue(next,out var beside)) cell.Right = next.Left = Gap(own.R,beside.X,(Math.Max(own.Y,beside.Y)+Math.Min(own.T,beside.T))/2,true);
            if (cell.Bottom == null && places[(cell.LastRow+1,cell.Column)].FirstOrDefault() is { Top:null } under && colored.TryGetValue(under,out var below)) cell.Bottom = under.Top = Gap(own.T,below.Y,(Math.Max(own.X,below.X)+Math.Min(own.R,below.R))/2,false);
        }

        FlowEdge? Gap(double from,double to,double beside,bool upright)
        {
            if (to-from is <= .4 or > 6) return null;
            var (x,y) = upright ? ((from+to)/2,beside) : (beside,(from+to)/2);
            return new(to-from,sheet.Surfaces.Where(s => s.Box.X <= x && s.Box.R >= x && s.Box.Y <= y && s.Box.T >= y).MaxBy(s => s.Order)?.Color ?? 0xffffff,FlowStroke.Solid);
        }
    }

    // Narrow strips of another color between colored cells are lines as well, mostly white ones, which nobody would see elsewhere.
    static void Strips(FlowSheet sheet,FlowTable table)
    {
        if (!table.Cells.Exists(c => c.Ground != null)) return;
        const double near = 2.5;
        var strips = sheet.Surfaces.Where(s => s.Box is var (x,y,r,t) && Math.Min(r-x,t-y) is > .2 and <= 6 and var thick && Math.Max(r-x,t-y) > 3*thick &&
            r > table.Box.X-near && x < table.Box.R+near && t > table.Box.Y-near && y < table.Box.T+near).ToArray();
        if (strips.Length == 0) return;
        var (across,down) = (strips.Where(Lies).ToLookup(s => (int)Math.Round((s.Box.Y+s.Box.T)/2)),strips.Where(s => !Lies(s)).ToLookup(s => (int)Math.Round((s.Box.X+s.Box.R)/2)));
        foreach (var cell in table.Cells)
        {
            if (cell.Ground is not uint ground) continue;
            var c = cell.Room;
            (cell.Top,cell.Bottom) = (Side(cell.Top,across,c.Top,c.Left,c.Right),Side(cell.Bottom,across,c.Bottom,c.Left,c.Right));
            (cell.Left,cell.Right) = (Side(cell.Left,down,c.Left,c.Top,c.Bottom),Side(cell.Right,down,c.Right,c.Top,c.Bottom));

            FlowEdge? Side(FlowEdge? known,ILookup<int,FlowSurface> lines,double at,double from,double to)
            {
                // A line in the color of the cell is a part of its ground.
                if (known != null && known.Color != ground) return known;
                double covered = 0, most = 0;
                FlowSurface? main = null;
                for (int i = (int)Math.Floor(at-near); i <= Math.Ceiling(at+near); i++)
                    foreach (var strip in lines[i])
                    {
                        if (strip.Color == ground) continue;
                        var (start,end) = Lies(strip) ? (strip.Box.X,strip.Box.R) : (strip.Box.Y,strip.Box.T);
                        double common = Math.Min(end,to)-Math.Max(start,from);
                        if (common <= .5) continue;
                        covered += common;
                        if (common > most) (most,main) = (common,strip);
                    }
                if (covered <= .5*(to-from)) return known;
                main!.Used = true;
                return new(Math.Min(main.Box.R-main.Box.X,main.Box.T-main.Box.Y),main.Color,FlowStroke.Solid);
            }
        }

        static bool Lies(FlowSurface strip) => strip.Box.R-strip.Box.X >= strip.Box.T-strip.Box.Y;
    }

    // What stands in a cell, one below the other.
    void Fill(FlowSheet sheet,FlowCell cell,List<FlowMark> marks)
    {
        var (figures,room) = (new List<FlowFigure>(),cell.Room);
        var own = marks.FindAll(m => !m.Used && m.Box is var b && b.X > room.Left-3 && b.R < room.Right+3 && b.Y > room.Top-3 && b.T < room.Bottom+3);
        // Colors behind its text that are those of the cell.
        if (cell.Ground is uint ground)
            foreach (var mark in own)
                if (mark.Mark is ContentTrace.PathMark { Stroke:false, Fill:true, FillAlpha:1, Fills: { Pattern:null } paint } path && FlowSheet.Plain(paint.Color) == ground && !own.Exists(o => o.Mark.Look!.Order < path.Look!.Order && PathFigure.Meet(o.Box,mark.Box))) mark.Used = true;
        own.RemoveAll(m => m.Used);
        if (own.Count != 0) figures = Drawn(sheet,own,cell.Things,room);
        if (cell.Things.Count == 0 && figures.Count == 0) return;
        if (cell.Things.Count != 0 && cell.Things.TrueForAll(t => t.Text is { Flat:false }) && cell.Things[0].Text!.Source.Lines[0] is var line && Math.Abs(line.Y) > .99) cell.Turns = line.Y > 0 ? 1 : 3;
        cell.Items = Stack(sheet,cell.Things,room);
        Take(cell.Items);
        figures.AddRange(Left(sheet,own));
        if (figures.Count != 0 && cell.Items.Count == 0) cell.Items.Add(new FlowFigure(sheet) { LastSheet = sheet, Box = (room.Left,room.Top,room.Left+1,room.Top+1) });
        foreach (var figure in figures)
        {
            figure.Celled = true;
            Anchor(cell.Items,figure);
        }
    }

    // Lines that have become the sides of cells are none any more, the others have found their place.
    static void Take(List<FlowItem> items)
    {
        items.RemoveAll(i => i is FlowLine { Rule.Used:true });
        foreach (var line in items.OfType<FlowLine>()) line.Rule.Mark.Used = true;
    }

    // How far the texts are from the sides of their cells, and what stands in them.
    void Settle(FlowTable table)
    {
        for (int i = 0; i <= table.Heights.Count; i++)
            table.Lines.Add(table.Cells.Max(c => Math.Max(c.Row == i ? c.Top?.Width ?? 0 : 0,c.LastRow+1 == i ? c.Bottom?.Width ?? 0 : 0)));
        var (x,y,r,t) = table.Box;
        var marks = Marks(table.Sheet).Where(m => m.Box is var b && b.X > x-3 && b.R < r+3 && b.Y > y-3 && b.T < t+3).ToList();
        foreach (var cell in table.Cells) Fill(table.Sheet,cell,marks);
        Compare(table);
        if (!table.Ruled) return;
        List<double> lefts = [], rights = [];
        double left = double.MaxValue, right = double.MaxValue;
        foreach (var cell in table.Cells)
            foreach (var passage in cell.Items.OfType<FlowPassage>())
            {
                if (!passage.First.Flat) continue;
                double before = passage.Box.X-cell.Room.Left, behind = cell.Room.Right-passage.Box.R;
                (left,right) = (Math.Min(left,before),Math.Min(right,behind));
                if (passage.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify) lefts.Add(before);
                if (passage.Alignment is PdfTextAlignment.Right or PdfTextAlignment.Justify) rights.Add(behind);
            }
        table.PadLeft = Near(Usual(lefts) ?? Math.Min(Usual(rights) ?? 5.4,left),5.4);
        table.PadRight = Near(Usual(rights) ?? Math.Min(table.PadLeft,right),table.PadLeft);

        // The smallest distance that several of them have.
        static double? Usual(List<double> values)
        {
            if (values.Count == 0) return null;
            values.Sort();
            double least = values.Find(v => values.Count(o => Math.Abs(o-v) < .8) >= Math.Min(3,Math.Max(1,.1*values.Count)));
            var near = values.FindAll(v => v >= least && v < least+.8);
            return near[near.Count/2];
        }

        // Both are the same as a rule, and most often those that Word gives a table.
        static double Near(double value,double usual) => Math.Abs(value-usual) < .5 ? usual : Math.Max(0,value);
    }

    // Whether the single lines of a column begin at the same place, end there or have their middle there. One alone does not tell that.
    static void Compare(FlowTable table)
    {
        foreach (var column in table.Cells.GroupBy(c => (c.Column,c.LastColumn)))
        {
            var lines = new List<(FlowPassage Passage,double Left,double Right)>();
            foreach (var cell in column)
                foreach (var passage in cell.Items.OfType<FlowPassage>())
                    if (passage is { Frame:null, Pieces.Count:1, Stops.Count:0 } && passage.First is { Flat:true, Rows:1, Label:null } text) lines.Add((passage,text.Box.X-cell.Room.Left,cell.Room.Right-text.Box.R));
            if (lines.Count == 0) continue;
            var (begins,left) = Most([.. lines.Select(l => l.Left)]);
            var (ends,right) = Most([.. lines.Select(l => l.Right)]);
            var (centers,middle) = Most([.. lines.Select(l => (l.Left-l.Right)/2)]);
            int best = Math.Max(begins,Math.Max(ends,centers));
            // Lines of the same length are all of it at once.
            bool center = Math.Abs(middle) < 1.2 && left > 1.5, near = right < 12 && right < left-3;
            var common = centers == best && (center || !table.Ruled && centers > 2 && centers > 1.3*Math.Max(begins,ends)) ? PdfTextAlignment.Center : ends == best && (begins < best || table.Ruled && near) ? PdfTextAlignment.Right : PdfTextAlignment.Left;
            foreach (var (passage,before,behind) in lines)
            {
                bool usual = common switch { PdfTextAlignment.Center => Math.Abs((before-behind)/2-middle) < 1, PdfTextAlignment.Right => Math.Abs(behind-right) < 1, _ => Math.Abs(before-left) < 1 };
                passage.Alignment = usual ? common : table.Ruled && Math.Abs(before-behind) < 2 && before > 3 ? PdfTextAlignment.Center : Math.Abs(behind-right) < .8 && Math.Abs(before-left) > 2 && right < 12 ? PdfTextAlignment.Right : PdfTextAlignment.Left;
                passage.Settled = true;
            }
        }

        // The value that most of them have.
        static (int Count,double Value) Most(double[] values)
        {
            Array.Sort(values);
            var (count,value) = (0,0.0);
            for (int i = 0, last = 0; i < values.Length; i++)
            {
                while (last < values.Length && values[last] < values[i]+1) last++;
                if (last-i > count) (count,value) = (last-i,(values[i]+values[last-1])/2);
            }
            return (count,value);
        }
    }
}
