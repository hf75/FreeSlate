namespace FreeSlate.Pdf;

sealed partial class FlowDocument
{
    // Where everything begins and ends, and how far it is from the edges of its room.
    void Measure()
    {
        foreach (var section in Sections)
        {
            foreach (var margin in new[] { section.First, section.Even, section.Usual }.OfType<Margins>())
                foreach (var item in margin.Above.Items.Concat(margin.Below.Items)) Measure(item,(section.Left,section.Right));
            foreach (var item in section.Items) Measure(item,section.Columns[item.Column]);
        }
        MeasureNotes();
    }

    // The space between the paragraphs and the ends of the pages.
    void Space()
    {
        FlowSheet? sheet = null;
        FlowItem? tail = null;
        double lowest = 0;
        EndNotes();
        foreach (var passage in Passages.Concat(Marginal).Concat(Noted)) (passage.Before,passage.After) = (passage.Style.Before,passage.Style.After);
        SpaceNotes();
        foreach (var section in Sections)
        {
            foreach (var margin in new[] { section.First, section.Even, section.Usual }.OfType<Margins>())
            {
                Space(margin.Above.Items,section.Header);
                if (margin.Below.Items.Count == 0) continue;
                Space(margin.Below.Items,margin.Below.Items.Min(Upper));
                margin.Below.Items[^1].After += margin.Below.Distance-section.Footer;
            }
            // Where its columns begin on the first page, and how far they go down.
            double begin = section.Continues ? lowest : section.Top, y = begin;
            FlowItem? before = null;
            // What is left above all of its columns belongs to what stands above them.
            if (section is { Continues:true, Columns.Count:>1 } && tail is FlowPassage or FlowLine && section.Items.Where(t => t.Sheet == section.Items[0].Sheet).GroupBy(t => t.Column).ToArray() is { Length:>1 } columns && columns.Min(g => g.Min(t => t.Top))-begin is > .8 and var free)
            {
                tail.After += free;
                y = begin += free;
            }
            foreach (var item in section.Items)
            {
                bool other = sheet != item.Sheet, beside = !other && before != null && before.LastColumn != item.Column;
                if ((other || beside) && before is FlowPassage { Style.KeepsNext:true } last) last.Parts = true;
                if (other && before != null)
                {
                    if (item != section.Items[0] && lowest+Needed(item) < Floor(section,sheet!) && before.LastColumn+1 == section.Columns.Count) item.Breaks = FlowBreak.Page;
                    (begin,lowest) = (section.Top,section.Top);
                }
                if (beside && y+Needed(item) < Floor(section,item.Sheet)) item.Breaks = FlowBreak.Column;
                if (other || beside) y = begin;
                // At the top of a section only that counts which the space of its first paragraph has more than the one at the end of the section before it.
                if (other && before != null && item is FlowPassage first && item == section.Items[0])
                {
                    double gap = Math.Max(0,item.Top-y), after = (before as FlowPassage)?.After ?? 0;
                    if (Math.Abs(Math.Max(0,first.Before-after)-gap) > .8) first.Before = gap < .8 ? 0 : gap+after;
                    first.Origin = y;
                    y = item.Bottom+Math.Max(0,y-item.Top);
                }
                // Where the text of a page or a column ends by itself nobody can see how far it would be from what follows.
                else y = Set(before,item,y,other && before != null || beside);
                Space(item);
                (sheet,before) = (item.LastSheet,item);
                tail = item;
                if (item.LastSheet != item.Sheet || item.LastColumn != item.Column) begin = section.Top;
                lowest = Math.Max(lowest,y);
            }
        }
        // The line above the notes at the end stands in the middle of a line of its own.
        if (EndLine is double at && tail is FlowPassage end && end.LastSheet == Endnotes[0].Sheet) end.After = Math.Max(0,at-Natural(Normal.Look)/2-end.Bottom);
    }

    void Space(List<FlowItem> items,double y)
    {
        FlowItem? before = null;
        foreach (var item in items)
        {
            // In a cell that goes on on the next page nobody can see it there.
            bool other = before != null && before.LastSheet != item.Sheet;
            y = Set(before,item,other ? item.Top : y,other);
            if (item is FlowPassage { Blanks.Count: not 0 } behind)
            {
                behind.Before = 0;
                if (before is FlowPassage above) above.After = 0;
            }
            Space(item);
            before = item;
        }
    }

    // What stands in it.
    void Space(FlowItem item)
    {
        foreach (var figure in item.Figures) Space(figure);
        if ((item as FlowTable ?? (item as FlowFigure)?.Body) is { } table)
        {
            foreach (var cell in table.Cells)
                if (cell.Items.Count != 0) Space(cell.Items,cell.Stands != 0 ? cell.Items[0].Top : cell.Room.Top+table.Lines[cell.Row]/2);
            if (item is not FlowFigure { Marks.Count:0 })
                foreach (var row in table.Cells.Where(c => c.Row == c.LastRow).GroupBy(c => c.Row)) Fill(table,row);
        }
    }

    // What is left in a row below its text belongs to the last paragraph. A high one is not to have a height of its own then: a page could not end within it. In a
    // table whose rows stay whole they are to do so.
    static void Fill(FlowTable table,IGrouping<int,FlowCell> row)
    {
        FlowPassage? longest = null;
        double least = 24;
        bool cut = table.Cuts.ContainsKey(row.Key);
        foreach (var cell in row)
        {
            if (cell.Stands != 0 || cell.Items.Count == 0 || cell.Items[^1] is not FlowPassage last) continue;
            double rest = cell.Room.Bottom-table.Lines[row.Key+1]/2-last.Bottom;
            last.After = Math.Min(last.After,Math.Max(0,rest));
            if (rest < least && (cut ? last.LastSheet != cell.Items[0].Sheet : cell.Items.Sum(i => i.Bottom-i.Top) > .5*table.Heights[row.Key])) (least,longest) = (rest,last);
        }
        if (!cut && (table.Kept.Count != 0 || longest == null || least < -4 || table.Heights[row.Key] < 4.4*longest.Look.Size)) return;
        if (longest != null && least > -4 && !(cut && table.Cuts[row.Key] > 0)) longest.After = Math.Max(0,least);
        table.Free.Add(row.Key);
    }

    // How much room it needs at least at the end of a page.
    static double Needed(FlowItem item) => item switch
    {
        FlowPassage passage => Math.Min(2,passage.First.Rows)*(double.IsNaN(passage.Step) ? 1.2*passage.Look.Size : passage.Step)+Noting(passage),
        FlowTable table => table.Heights[0],
        _ => item.Box.T-item.Box.Y,
    };

    /// <summary>The space between an item and the one before it. What their styles ask for stays, unless it is wrong. Returns where the item ends then.</summary>
    /// <param name="y">Where the one before it ends, or where the room begins.</param>
    /// <param name="opens">Whether it is the first one on a page or in a column.</param>
    double Set(FlowItem? before,FlowItem item,double y,bool opens)
    {
        var (passage,above) = (item as FlowPassage,opens ? null : before as FlowPassage);
        // A line that stands alone can be lower than those of its style.
        if (above is { Frame:null } && above.Last.Rows == 1 && above.Pieces.Count(p => !p.Tab) == 1 && item.Top-y < -.6)
        {
            double natural = Natural(above), less = Math.Min(y-item.Top,above.Exact is double exact ? exact-natural : ((above.Factor ?? 1)-1)*natural);
            if (less > 0)
            {
                if (above.Exact != null) above.Exact -= less;
                else above.Factor -= less/natural;
                (above.Bottom,y) = (above.Bottom-less,y-less);
            }
        }
        item.Origin = y;
        // It does not matter where a paragraph stands that shows nothing.
        double gap = item is FlowFigure { Empty:true } ? 0 : Math.Max(0,item.Top-y);
        bool parted = item.LastSheet != item.Sheet || item.LastColumn != item.Column;
        if (opens)
        {
            // Word drops the space above the first paragraph of a page, unless a sign of its own breaks it. Up to Word 2010 that is so for every break. Then that is left of
            // it which is more than the space below the paragraph before it.
            double after = (before as FlowPassage)?.After ?? 0;
            // Text that only goes on there leaves no room for several lines.
            if (gap > 24 && before != null && before.LastSheet != item.Sheet) item.Breaks = FlowBreak.Page;
            if (item is FlowTable) item.Before = gap;
            else if (item.Breaks == FlowBreak.Column || item.Breaks == FlowBreak.Page && Older)
            {
                if (Math.Abs(Math.Max(0,item.Before-after)-gap) > .8) item.Before = gap < .8 ? 0 : gap+after;
            }
            else if (item.Breaks == FlowBreak.Page && gap > 2) (item.Opens,item.Before) = (true,gap+after);
            else if (passage == null) item.Before = gap;
            return parted ? item.Bottom : item.Bottom+Math.Max(0,y-item.Top);
        }
        // Of two spaces that meet the larger one counts.
        double there = Math.Max(above?.After ?? 0,item.Before);
        if (Math.Abs(there-gap) > .8)
        {
            if (above != null && (gap < there || passage == null)) above.After = passage == null ? gap : Math.Min(above.After,gap);
            if (gap < there) item.Before = Math.Min(item.Before,gap);
            else if (passage != null || above == null) item.Before = gap;
            there = gap;
        }
        return parted ? item.Bottom : item.Bottom+there-(item.Top-y);
    }

    double Natural(FlowPassage passage) => Natural(passage.Look);

    double Natural(FlowLook look) => Letters.Height(look.Font,look.Bold,look.Italic) is var (up,down) ? (up+down)*look.Size : 0;

    void Measure(FlowItem item,(double Left,double Right) room)
    {
        item.Room = room;
        foreach (var figure in item.Figures) Measure(figure,room);
        switch (item)
        {
            case FlowPassage passage:
                var (first,last) = (passage.First,passage.Last);
                var (above,below) = (Height(first,true).Above,Height(last,false).Below);
                double factor = passage.Factor ?? 1, line = Natural(passage);
                if (passage.Exact is double exact) (passage.Top,passage.Bottom) = (first.First-.8*exact,last.Last+.2*exact);
                else (passage.Top,passage.Bottom) = (first.First-above*Math.Min(1,factor),last.Last+below*Math.Min(1,factor)+Math.Max(0,factor-1)*line);
                foreach (var piece in passage.Pieces)
                    foreach (var (_,inset) in piece.Text.Insets) (passage.Top,passage.Bottom) = (Math.Min(passage.Top,inset.Box.Y),Math.Max(passage.Bottom,inset.Box.T));
                // What ends at the edge of the text behind a tab does so on purpose.
                if (passage is { Backwards:false, Stops: [.., { Kind:PdfTextAlignment.Left, Leader:null } stop] } && passage.Last is { Flat:true, Rows:1 } tail && Math.Abs(tail.Box.R-room.Right) < 2 && tail.Box.R-stop.At < .5*(room.Right-room.Left))
                    passage.Stops[^1] = new(Math.Min(tail.Box.R,room.Right),PdfTextAlignment.Right,null);
                Align(passage,room);
                Indent(passage,room);
                if (passage.Frame is { } frame) Frame(passage,frame);
                break;
            case FlowLine: (item.Top,item.Bottom) = (item.Box.Y,item.Box.T+1); break;
            case FlowFigure { Body: { } body } figure:
                var only = body.Cells[0];
                Measure(body,only);
                // Nobody sees the edges of a box without lines: it begins where its first line needs it, and has some room left below the last one.
                if (figure.Marks.Count == 0 && only.Items.Count != 0)
                {
                    item.Box = (item.Box.X,Math.Min(item.Box.Y,only.Items[0].Top),item.Box.R,Math.Max(item.Box.T,only.Items.Max(i => i.Bottom))+4);
                    only.Room = only.Room with { Top = item.Box.Y, Bottom = item.Box.T };
                    only.Stands = 0;
                }
                (item.Top,item.Bottom) = (item.Box.Y,item.Box.T);
                break;
            case FlowTable table:
                (table.Top,table.Bottom) = (table.Box.Y-table.Lines[0]/2,(table.End ?? table.Box.T)+table.Lines[^1]/2);
                foreach (var cell in table.Cells) Measure(table,cell);
                break;
            default: (item.Top,item.Bottom) = (item.Box.Y,item.Box.T); break;
        }
    }

    void Measure(FlowTable table,FlowCell cell)
    {
        if (cell.Items.Count == 0) return;
        foreach (var item in cell.Items) Measure(item,(cell.Room.Left+table.PadLeft,cell.Room.Right-table.PadRight));
        double above = cell.Items[0].Top-cell.Room.Top-table.Lines[cell.Row]/2, under = cell.Room.Bottom-cell.Items[^1].Bottom-table.Lines[Math.Min(cell.LastRow+1,table.Lines.Count-1)]/2;
        // Whatever goes on on the next page begins at the top.
        cell.Stands = table.Cuts.Keys.Any(r => r >= cell.Row && r <= cell.LastRow) ? 0 : above > 2 && Math.Abs(above-under) < 1.6 ? 1 : above > 4 && under < 2 ? 2 : 0;
    }

    // 17.3.1.24. The lines around a paragraph lie outside of its text, at most 31 points away. A color goes as far as the lines, which can have the same one.
    static void Frame(FlowPassage passage,FlowFrame frame)
    {
        var (x,y,r,t) = frame.Box;
        double left = passage.Pieces.Min(p => p.Text.Box.X)-x, end = r-passage.Pieces.Max(p => p.Text.Box.R);
        FlowEdge? ground = frame.Ground is uint color ? new(.25,color,FlowStroke.Solid) : null;
        FlowSide? Side(FlowEdge? edge,double room) => (edge ?? (room > .7 ? ground : null)) is { } line ? new(line,Math.Clamp(Math.Round(room-line.Width),0,31)) : null;
        passage.Sides = [Side(frame.Left,left),Side(frame.Top,passage.Top-y),Side(frame.Right,Math.Min(end,Math.Max(4,left))),Side(frame.Bottom,t-passage.Bottom)];
        double Room(int side) => passage.Sides[side] is { } s ? s.Edge.Width+s.Space : 0;
        passage.Top -= Room(1);
        passage.Bottom += Room(3);
        double behind = passage.Room.Right-r+Room(2), before = x+Room(0)-passage.Room.Left;
        if (passage.Backwards) (before,behind) = (behind,before);
        // The text begins where it begins, but its lines end where the box does.
        passage.Right = behind;
        if (passage.Alignment == PdfTextAlignment.Center) passage.Left = before;
    }

    // A single line does not tell by itself whether it stands in the middle or at the end.
    void Align(FlowPassage passage,(double Left,double Right) room)
    {
        var text = passage.Main;
        if (passage.Settled || !text.Flat || text.Rows > 1 || passage.Pieces.Count > 1 || passage.Stops.Count != 0 || text.Label != null) return;
        var (before,behind) = Moved(text.Sheet,text.Source.Lines[0],room);
        double left = text.Box.X-room.Left-before, right = room.Right-text.Box.R-behind;
        bool begins = Math.Abs(text.Backwards ? right : left) < 2, centered = Math.Abs(left-right) < 2.4 && left > 4, ends = Math.Abs(text.Backwards ? left : right) < 1.6;
        passage.Alignment = begins ? text.Backwards ? PdfTextAlignment.Right : PdfTextAlignment.Left : centered ? PdfTextAlignment.Center :
            ends == text.Backwards ? PdfTextAlignment.Left : PdfTextAlignment.Right;
    }

    void Indent(FlowPassage passage,(double Left,double Right) room)
    {
        var (text,source) = (passage.Main,passage.Main.Source);
        (passage.Left,passage.Right,passage.Indent) = (0,0,0);
        if (!text.Flat) return;
        // From the edge where a line begins to its two ends.
        bool back = text.Backwards;
        double Begin(PageReading.Line line) => text.Cap is { } cap && source.Lines.IndexOf(line) < text.Beside ? cap.Source.Lines[0].From-room.Left : Moved(text.Sheet,line,room) is var (before,behind) && back ? room.Right-line.To-behind : line.From-room.Left-before;
        double End(PageReading.Line line) => Moved(text.Sheet,line,room) is var (before,behind) && back ? room.Right-line.From+before : line.To-room.Left+behind;
        // A little more than the letters fill, as programs measure them in different ways.
        double wide = room.Right-room.Left, widest = source.Lines.Max(l => End(l)-Begin(l)), enough = 1.003*widest+.5;
        // Other pages have longer numbers.
        if (passage.Pieces.Exists(p => p.Text.Numbers.Any())) enough += 1.5*passage.Look.Size;
        if (passage.Alignment == PdfTextAlignment.Center)
        {
            double shift = source.Lines.Average(l => Begin(l)+End(l))-wide;
            if (Math.Abs(shift) > 2) (passage.Left,passage.Right) = (Math.Max(0,shift),Math.Max(0,-shift));
            // Its lines end where they did, neither sooner nor later.
            double full = wide-passage.Left-passage.Right, next = double.MaxValue;
            for (int i = 0; i+1 < source.Lines.Count; i++) next = Math.Min(next,End(source.Lines[i])-Begin(source.Lines[i])+text.Sheet.Reading.Follower(source.Lines[i],source.Lines[i+1]));
            double spare = full < enough ? full-enough : full > next && next > enough ? full-Math.Min(next-.3,enough+(next-enough)/2) : 0;
            (passage.Left,passage.Right) = (passage.Left+spare/2,passage.Right+spare/2);
            return;
        }
        // Lines that are even where they end.
        if (passage.Alignment == (back ? PdfTextAlignment.Left : PdfTextAlignment.Right))
        {
            passage.Right = Near(wide-source.Lines.Max(End));
            if (wide-passage.Right < enough) passage.Left = wide-passage.Right-enough;
            return;
        }
        double from = Begin(passage.First.Source.Lines[0]);
        double left = text.Rows > 1 ? source.Uneven ? source.Lines.Min(Begin) : source.Lines.Skip(1).Min(Begin) : text.Label is var (_,_,_,_,body) ? body-room.Left : from;
        passage.Left = Near(left);
        passage.Indent = Near(from-passage.Left);
        if (text.Rows < 2)
        {
            if (passage.Pieces.Count == 1 && from+enough > wide) passage.Right = wide-from-enough;
            // What stands behind the last tab is not to begin a line of its own.
            else if (passage.Pieces.Count > 1 && passage.Last is { Flat:true, Rows:1 } tail && passage.Last.Sheet == text.Sheet && End(tail.Source.Lines[0]) is var end && end+1 > wide && end < wide+3) passage.Right = wide-end-1;
            return;
        }
        var (least,most) = text.Reach(l => Moved(text.Sheet,l,room) is var (before,behind) && back ? before : behind);
        (least,most) = back ? (least+room.Right,most+room.Right) : (least-room.Left,most-room.Left);
        if (passage.Alignment == PdfTextAlignment.Justify ? Math.Abs(least-wide) > 1 : wide >= most || wide < least)
            passage.Right = passage.Alignment == PdfTextAlignment.Justify || most <= least ? wide-least : wide-Math.Min(least+Math.Max(.6,(most-least)/3),most);
    }

    static double Near(double value) => Math.Abs(value) < 1 ? 0 : value;
}
