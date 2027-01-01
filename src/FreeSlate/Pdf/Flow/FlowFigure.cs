using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;

namespace FreeSlate.Pdf;

/// <summary>Where a figure stands in relation to the text.</summary>
enum FlowPlace
{
    /// <summary>In a line of its own.</summary>
    Inline,
    /// <summary>Text runs beside it.</summary>
    Beside,
    Behind,
    Front
}

/// <summary>A picture or a drawing with the texts that belong to it, or a text with a place of its own.</summary>
sealed class FlowFigure(FlowSheet sheet) : FlowItem
{
    internal override FlowSheet Sheet => sheet;
    /// <summary>In the order in which they are drawn.</summary>
    internal readonly List<FlowMark> Marks = [];
    internal readonly List<FlowText> Texts = [];
    internal FlowPlace Place;
    /// <summary>The distance that text beside it keeps, and on which side of it there is some: -1 on its left, 1 on its right.</summary>
    internal double Gap;
    internal int Side;
    /// <summary>Whether it keeps its place on the page wherever the text goes.</summary>
    internal bool Fixed;
    /// <summary>Whether it stands in the cell of a table.</summary>
    internal bool Celled;
    /// <summary>The text in it, if it is a box: a table of one cell.</summary>
    internal FlowTable? Body;
    /// <summary>Where a click on it leads.</summary>
    internal PdfTarget? Target => Marks.Count == 0 ? null : sheet.Target(Box);
    /// <summary>Whether it is only there so that others have something to belong to.</summary>
    internal bool Empty => Marks.Count == 0 && Texts.Count == 0 && Body == null;
}

/// <summary>A line across, between two other things.</summary>
sealed class FlowLine : FlowItem
{
    internal override FlowSheet Sheet { get; }
    internal readonly FlowRule Rule;

    internal FlowLine(FlowSheet sheet,FlowRule rule) => (Sheet,LastSheet,Rule,Box) = (sheet,sheet,rule,rule.Box);
}

/// <summary>A line beside a paragraph and its distance from the text.</summary>
sealed record FlowSide(FlowEdge Edge,double Space);

/// <summary>The color and the lines around a paragraph.</summary>
sealed record FlowFrame((double X,double Y,double R,double T) Box,uint? Ground,FlowEdge? Left,FlowEdge? Top,FlowEdge? Right,FlowEdge? Bottom);

sealed partial class FlowDocument
{
    /// <summary>What is drawn at the same place on several pages belongs to their headers. Each of them has a sign for what it is.</summary>
    readonly Dictionary<FlowMark,string> repeated = [];

    static IEnumerable<FlowMark> Marks(FlowSheet sheet) =>
        sheet.Pictures.Concat(sheet.Shapes).Concat(sheet.Surfaces.SelectMany(s => s.Marks)).Concat(sheet.Rules.SelectMany(r => r.Mark.Rest.Prepend(r.Mark))).Where(m => !m.Used).Distinct();

    void FindRepeated()
    {
        var known = new Dictionary<string,List<(int Page,FlowMark Mark)>>(StringComparer.Ordinal);
        for (int i = 0; i < Sheets.Count; i++)
            foreach (var mark in Marks(Sheets[i]))
            {
                var (x,y,r,t) = mark.Box;
                double wide = Sheets[i].Width, high = Sheets[i].Height;
                // Beside the text, or as large as the page.
                if (noting.Contains(mark) || t > .15*high && y < .85*high && r > .1*wide && x < .9*wide && (r-x)*(t-y) < .4*wide*high) continue;
                string key = Sign(mark);
                if (!known.TryGetValue(key,out var list)) known[key] = list = [];
                list.Add((i,mark));
            }
        foreach (var (key,list) in known)
            for (int i = 0; i < list.Count; i++)
            {
                var pages = new HashSet<int>();
                for (int k = i; k >= 0 && list[i].Page-list[k].Page <= 4; k--) pages.Add(list[k].Page);
                for (int k = i; k < list.Count && list[k].Page-list[i].Page <= 4; k++) pages.Add(list[k].Page);
                if (pages.Count > 2 || pages.Count == 2 && Sheets.Count <= 4) repeated[list[i].Mark] = key;
            }
    }

    // What is drawn there.
    static string Sign(FlowMark mark)
    {
        var (x,y,r,t) = mark.Box;
        return string.Create(CultureInfo.InvariantCulture,$"{Math.Round(x)} {Math.Round(y)} {Math.Round(r)} {Math.Round(t)} {Motif(mark)}");
    }

    static string Motif(FlowMark mark) => mark.Mark switch
    {
        ContentTrace.ImageMark image => RuntimeHelpers.GetHashCode(image.Image).ToString(CultureInfo.InvariantCulture),
        ContentTrace.PathMark path => $"{path.Fill} {path.Stroke} {path.Fills?.Color:x} {path.Strokes?.Color:x} {path.Figures} {path.Path?.Length/20}",
        _ => mark.Mark.GetType().Name
    };

    // What repeats itself, for the header or for the footer.
    List<FlowFigure> Ornaments(FlowSheet sheet,bool above,out string key)
    {
        var own = Marks(sheet).Where(m => repeated.ContainsKey(m) && (m.Box.Y+m.Box.T)/2 <= sheet.Height/2 == above).ToList();
        key = string.Join('\n',own.Select(m => repeated[m]).Order(StringComparer.Ordinal));
        foreach (var mark in own) mark.Used = true;
        Uncover(sheet,own);
        var result = Groups(sheet,own,2).ConvertAll(g => Figure(sheet,g,FlowPlace.Behind));
        foreach (var figure in result) figure.Fixed = true;
        return result;
    }

    static FlowFigure Figure(FlowSheet sheet,List<FlowMark> marks,FlowPlace place)
    {
        var figure = new FlowFigure(sheet) { Place = place, LastSheet = sheet, Box = marks.Select(m => m.Box).Aggregate(ContentTrace.Union) };
        figure.Marks.AddRange(marks.OrderBy(m => m.Mark.Look!.Order));
        foreach (var mark in marks) mark.Used = true;
        return figure;
    }

    static FlowFigure Figure(FlowText text)
    {
        var figure = new FlowFigure(text.Sheet) { Place = FlowPlace.Front, LastSheet = text.Sheet, Box = text.Box };
        figure.Texts.Add(text);
        return figure;
    }

    // White on white paper is not seen.
    static void Uncover(FlowSheet sheet,List<FlowMark> marks)
    {
        if (!marks.Exists(White)) return;
        var places = new PlaceIndex<FlowMark>(sheet.Width,sheet.Height);
        foreach (var mark in marks) places.Add(mark.Box,mark);
        marks.RemoveAll(m => White(m) && !places.Near(m.Box).Any(b => b.Mark.Look!.Order < m.Mark.Look!.Order && PathFigure.Meet(b.Box,m.Box)));

        static bool White(FlowMark mark) => mark.Mark is ContentTrace.PathMark { Stroke:false, Fill:true } path && (path.FillAlpha == 0 || path.Fills is { Pattern:null } paint && FlowSheet.Plain(paint.Color) == 0xffffff);
    }

    // What touches, or nearly does.
    static List<List<FlowMark>> Groups(FlowSheet sheet,List<FlowMark> marks,double gap)
    {
        var parents = Enumerable.Range(0,marks.Count).ToArray();
        var places = new PlaceIndex<int>(sheet.Width,sheet.Height);
        for (int i = 0; i < marks.Count; i++)
        {
            var (x,y,r,t) = marks[i].Box;
            foreach (int other in places.Near((x-gap,y-gap,r+gap,t+gap)).ToArray())
            {
                // Pictures beside each other are pictures of their own, unless they are parts of one.
                if (marks[i].Mark is ContentTrace.ImageMark && marks[other].Mark is ContentTrace.ImageMark && Apart(marks[i].Box,marks[other].Box) > .6) continue;
                parents[Root(i)] = Root(other);
            }
            places.Add((x-.01,y-.01,r+.01,t+.01),i);
        }
        return [.. Enumerable.Range(0,marks.Count).GroupBy(Root).Select(g => g.Select(i => marks[i]).ToList())];

        int Root(int i)
        {
            while (parents[i] != i) i = parents[i] = parents[parents[i]];
            return i;
        }
    }

    static double Apart((double X,double Y,double R,double T) a,(double X,double Y,double R,double T) b) => Math.Max(Math.Max(a.X-b.R,b.X-a.R),Math.Max(a.Y-b.T,b.Y-a.T));

    static bool Inside((double X,double Y,double R,double T) box,(double X,double Y,double R,double T) outer) =>
        (box.X+box.R)/2 is var x && (box.Y+box.T)/2 is var y && x > outer.X-1 && x < outer.R+1 && y > outer.Y-1 && y < outer.T+1;

    // Whether anything of it lies over a box, more than an edge.
    static bool Meets(Thing thing,(double X,double Y,double R,double T) box)
    {
        if (thing.Text is not { Flat:true } text) return PathFigure.Meet(Smaller(thing.Box),box);
        if (!PathFigure.Meet(thing.Box,box)) return false;
        foreach (var line in text.Source.Lines)
            if (PathFigure.Meet(Smaller((line.From,-line.Level-.72*line.Size,line.To,-line.Level+.1*line.Size)),box)) return true;
        return false;

        static (double X,double Y,double R,double T) Smaller((double X,double Y,double R,double T) box) =>
            (box.X+Math.Min(2,.2*(box.R-box.X)),box.Y+Math.Min(2,.2*(box.T-box.Y)),box.R-Math.Min(2,.2*(box.R-box.X)),box.T-Math.Min(2,.2*(box.T-box.Y)));
    }

    [GeneratedRegex(@"^(Fig(ure|\.)?|Abb(ildung|\.)?|Tab(le|elle|\.)?|Chart|Diagramm|Bild|Grafik|Source|Quelle|Figura|Tabla)\b",RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex Caption();

    /// <summary>What is drawn in some room. Boxes with text in them become tables of one cell, lines and figures take a place among the other things. Those that have
    /// none are returned.</summary>
    List<FlowFigure> Drawn(FlowSheet sheet,List<FlowMark> marks,List<Thing> things,FlowRoom room,bool page = false)
    {
        var floating = new List<FlowFigure>();
        marks.RemoveAll(m => m.Used);
        Uncover(sheet,marks);
        if (marks.Count == 0) return floating;
        double wide = room.Right-room.Left, high = room.Bottom-room.Top;
        // What fills the whole room, or goes from one side of the page to the other, lies behind everything.
        var whole = marks.FindAll(m => m.Box.R-m.Box.X > .97*wide && m.Box.T-m.Box.Y > 12 && things.Exists(t => Inside(t.Box,m.Box)) || m.Box.R-m.Box.X > .85*wide && m.Box.T-m.Box.Y > .7*high && things.Count(t => Inside(t.Box,m.Box)) > 1);
        // Lines around everything on the page as well.
        var known = marks.ToHashSet();
        if (page)
            foreach (var frame in Frames(sheet,known.Contains))
                if (frame.Cells.Count == 1 && frame.Right-frame.Left > .8*wide && frame.Bottom-frame.Top > .8*high)
                    whole.AddRange(sheet.Rules.Where(r => !r.Mark.Used && known.Contains(r.Mark) && !whole.Contains(r.Mark) && Math.Min(Math.Abs(r.At-(r.Across ? frame.Top : frame.Left)),Math.Abs(r.At-(r.Across ? frame.Bottom : frame.Right))) < 2.6).Select(r => r.Mark).Distinct());
        if (whole.Count != 0)
        {
            var ground = Figure(sheet,whole,FlowPlace.Behind);
            ground.Fixed = page;
            floating.Add(ground);
            // The words on a band along the upper or the lower edge of the page keep their places as well.
            if (page)
                foreach (var band in whole)
                {
                    if (band.Box.T-band.Box.Y > .35*high || band.Box.Y > 3 && band.Box.T < high-3) continue;
                    var own = things.FindAll(t => Inside(t.Box,band.Box));
                    if (own.Exists(t => t.Text is not { Rows:<4, Text.Length:<160 })) continue;
                    foreach (var thing in own)
                    {
                        var text = Figure(thing.Text!);
                        text.Fixed = true;
                        floating.Add(text);
                        things.Remove(thing);
                    }
                }
        }
        Boxes(sheet,marks,things,room);
        marks.RemoveAll(m => m.Used);
        Figures(sheet,marks,things,room,floating);
        marks.RemoveAll(m => m.Used);
        // 14.8.4. A line between two paragraphs, or one that parts what is above it from what is below it.
        // The sides of a box that is drawn at once do not leave it.
        var sides = sheet.Rules.Where(r => !r.Across && r.To-r.From > 3).Select(r => r.Mark).ToHashSet();
        foreach (var rule in sheet.Rules)
            if (rule.Across && !rule.Mark.Used && rule.To-rule.From >= 24 && known.Contains(rule.Mark) && !sides.Contains(rule.Mark) && !things.Exists(t => t.Box.Y+1.5 < rule.At && t.Box.T-1.5 > rule.At)) things.Add(Thing.Of(new FlowLine(sheet,rule)));
        return floating;
    }

    // Charts, and other drawings with a ground of their own. What is drawn on it and the words there stay together.
    static void Charts(FlowSheet sheet,List<Thing> things)
    {
        foreach (var ground in sheet.Surfaces.OrderByDescending(s => (s.Box.R-s.Box.X)*(s.Box.T-s.Box.Y)).ToArray())
        {
            var (x,y,r,t) = ground.Box;
            if (r-x < 60 || t-y < 40) break;
            if (ground.Used || ground.Marks.Any(m => m.Used) || (r-x)*(t-y) > .6*sheet.Width*sheet.Height) continue;
            bool Holds((double X,double Y,double R,double T) box) => box.X > x-2 && box.Y > y-2 && box.R < r+2 && box.T < t+2;
            int order = ground.Marks.Max(m => m.Mark.Look!.Order);
            var marks = Marks(sheet).Where(m => m.Mark.Look!.Order > order && Holds(m.Box)).ToList();
            if (marks.Count < 4) continue;
            var texts = things.FindAll(o => PathFigure.Meet(o.Box,(x+2,y+2,r-2,t-2)));
            if (texts.Exists(o => o.Text is not { } text || !Holds(text.Box) || text.Rows > 4 || text.Text.Length > 160) || texts.Sum(o => o.Text!.Text.Length) > 1500) continue;
            var known = marks.ToHashSet();
            int lines = sheet.Rules.Count(l => known.Contains(l.Mark)), shapes = sheet.Shapes.Count(known.Contains);
            int bars = sheet.Surfaces.Count(s => s.Color != ground.Color && s.Marks.All(known.Contains) && !texts.Exists(o => PathFigure.Meet(o.Box,s.Box)));
            if (!(bars > 1 && lines+shapes > 1 || shapes > 0 && lines > 2 || shapes > 2)) continue;
            // A table on white paper.
            if (Frames(sheet,known.Contains).Exists(f => f.Cells.Count > 1 && f.Cells.Count(c => texts.Exists(o => new FlowRoom(c.Left,c.Top,c.Right,c.Bottom).Holds(o.Box))) > .3*f.Cells.Count)) continue;
            var figure = Figure(sheet,[.. ground.Marks,.. marks],FlowPlace.Inline);
            figure.Box = ground.Box;
            ground.Used = true;
            foreach (var surface in sheet.Surfaces)
                if (surface.Marks.All(known.Contains)) surface.Used = true;
            foreach (var text in texts)
            {
                figure.Texts.Add(text.Text!);
                things.Remove(text);
            }
            things.Add(Thing.Of(figure));
        }
    }

    // Boxes in which text runs.
    void Boxes(FlowSheet sheet,List<FlowMark> marks,List<Thing> things,FlowRoom room)
    {
        if (Fixed) return;
        var known = marks.ToHashSet();
        var plain = sheet.Surfaces.SelectMany(s => s.Marks).Concat(sheet.Rules.Select(r => r.Mark)).ToHashSet();
        var boxes = sheet.Surfaces.Where(s => !s.Used && s.Marks.All(known.Contains)).Select(s => (s.Box,Surface:(FlowSurface?)s,Marks:(List<FlowMark>?)null)).ToList();
        // A frame without a color, and one with round corners.
        foreach (var frame in Frames(sheet,known.Contains))
            if (frame.Cells.Count == 1 && !boxes.Exists(b => Alike(b.Box,(frame.Left,frame.Top,frame.Right,frame.Bottom)))) boxes.Add(((frame.Left,frame.Top,frame.Right,frame.Bottom),null,null));
        foreach (var mark in marks)
            if (mark.Mark is ContentTrace.PathMark { Figures:1 } path && !plain.Contains(mark) && Rounded(path))
            {
                // Many programs draw the ground first and its border on its own.
                int same = boxes.FindIndex(b => b.Marks != null && Alike(b.Box,mark.Box));
                if (same < 0) boxes.Add((mark.Box,null,[mark]));
                else boxes[same] = (ContentTrace.Union(boxes[same].Box,mark.Box),null,[.. boxes[same].Marks!,mark]);
            }
        // The smallest ones first, which can stand in others.
        foreach (var (box,surface,round) in boxes.OrderBy(b => (b.Box.R-b.Box.X)*(b.Box.T-b.Box.Y)))
        {
            var (x,y,r,t) = box;
            if (r-x < 20 || t-y < 8 || surface?.Used == true || round?.Exists(m => m.Used) == true) continue;
            var inner = things.FindAll(o => Inside(o.Box,box) && o.Box.X > x-3 && o.Box.R < r+3 && o.Box.Y > y-6 && o.Box.T < t+6);
            if (inner.Count == 0 || things.Exists(o => !inner.Contains(o) && Meets(o,box)) || surface != null && Celled(box,inner)) continue;
            var texts = inner.FindAll(o => o.Text is { Flat:true });
            bool drawn = marks.Exists(m => !m.Used && round?.Contains(m) != true && !plain.Contains(m) && Inside(m.Box,box));
            bool runs = texts.Exists(o => o.Rows > 1 && o.Box.R-o.Box.X > .5*(r-x)) || texts.Sum(o => o.Text!.Text.Length) > 160 || inner.Exists(o => o.Item is FlowTable or FlowPassage);
            bool bar = texts.Count is > 0 and < 4 && r-x > .45*(room.Right-room.Left) && t-y < 60 && !drawn;
            // What somebody is to write has a box of its own.
            bool open = !drawn && texts.Count == 1 && inner.Count == 1 && texts[0].Text!.Insets.Exists(i => i.Inset.Field is { Control: PdfTextField { Multiline:true } });
            if (!runs && !bar && !open && !(round == null && !drawn && texts.Count == inner.Count && texts.Sum(o => o.Rows) > 1 && r-x > 100) || drawn && !runs) continue;
            // Neighbors that look the same are the cells of a table.
            if (!runs && boxes.Count(b => b.Surface?.Used != true && Math.Abs(b.Box.Y-y) < 1 && Math.Abs(b.Box.T-t) < 1 && b.Box != box) > 0) continue;
            // The text begins inside of a line with round corners.
            double line = Math.Min((round ?? []).Select(m => m.Mark).OfType<ContentTrace.PathMark>().Where(p => p is { Stroke:true, StrokeAlpha:>0 }).Select(Wide).DefaultIfEmpty().Max(),Math.Min(r-x,t-y)/4);
            var cell = new FlowCell(0,0,0,0) { Room = new(x+line,y+line,r-line,t-line), Ground = surface?.Color };
            cell.Things.AddRange(inner);
            foreach (var thing in inner) things.Remove(thing);
            if (surface != null) surface.Used = true;
            foreach (var mark in round ?? []) mark.Used = true;
            var table = new FlowTable(sheet,[x,r],[y,t]) { Ruled = true, Box = box, LastSheet = sheet };
            table.Cells.Add(cell);
            if (round == null) Edges(sheet,table);
            Settle(table);
            if (round != null)
            {
                var figure = new FlowFigure(sheet) { Place = FlowPlace.Inline, LastSheet = sheet, Box = box, Body = table };
                figure.Marks.AddRange(round);
                things.Add(Thing.Of(figure));
            }
            else things.Add(Framed(table) is { } passage ? Thing.Of(passage) with { Box = box } : Thing.Of(table));
        }

        static double Wide(ContentTrace.PathMark mark) => mark.Width*Math.Sqrt(Math.Abs(mark.Ctm.A*mark.Ctm.D-mark.Ctm.B*mark.Ctm.C));

        static bool Alike((double X,double Y,double R,double T) a,(double X,double Y,double R,double T) b) => Math.Abs(a.X-b.X)+Math.Abs(a.Y-b.Y)+Math.Abs(a.R-b.R)+Math.Abs(a.T-b.T) < 6;

        // Whether the color is that of cells beside each other: it consists of several parts, others with a text each lie on it, or the next row has the same columns.
        bool Celled((double X,double Y,double R,double T) box,List<Thing> inner)
        {
            var spans = Spans(inner,4);
            if (spans.Count < 2) return false;
            if (Divided(sheet,spans,box.Y,box.T)) return true;
            var held = boxes.FindAll(b => b.Surface is { Used:false } && b.Box != box && Inside(b.Box,box) && inner.Exists(t => Inside(t.Box,b.Box)));
            if (held.Exists(a => held.Exists(b => b.Box.X > a.Box.R-1 && Math.Min(a.Box.T,b.Box.T)-Math.Max(a.Box.Y,b.Box.Y) > .8*Math.Min(a.Box.T-a.Box.Y,b.Box.T-b.Box.Y)))) return true;
            var row = Rows(inner);
            if (row.Count != 1) return false;
            foreach (bool above in new[] { false,true })
            {
                double size = 2.2*row[0].Max(t => t.Size);
                var near = Rows(things.FindAll(o => !inner.Contains(o) && o.Box.X > box.X-5 && o.Box.R < box.R+5 && (above ? box.Y-o.Box.T : o.Box.Y-box.T) is var gap && gap > -1 && gap < size));
                if (near.Count != 0 && Spans(near[above ? ^1 : 0],4) is { Count:>1 } own && Fitted(spans,own) != null) return true;
            }
            return false;
        }

        // Whether it nearly fills its box.
        static bool Rounded(ContentTrace.PathMark path)
        {
            if (path.Path is not { Length:<2000 } said) return false;
            double sum = 0;
            (double X,double Y)? first = null, last = null;
            foreach (var piece in Metafiles.PathData.Read(said,path.Ctm))
            {
                if (piece.Kind == 'Z') continue;
                var to = piece.Kind == 'C' ? piece.End : piece.First;
                if (last is var (px,py)) sum += px*to.Y-to.X*py;
                first ??= to;
                last = to;
            }
            if (first is not var (fx,fy) || last is not var (lx,ly)) return false;
            sum += lx*fy-fx*ly;
            var box = ContentTrace.Mapped(path.Ctm,path.Box);
            return Math.Abs(sum/2) > .9*(box.R-box.X)*(box.T-box.Y);
        }
    }

    // A box with a single paragraph in it is a paragraph with a border.
    static FlowPassage? Framed(FlowTable table)
    {
        if (table.Cells is not [{ Items: [FlowPassage { First.Flat:true, Frame:null, Figures.Count:0 } passage] } cell]) return null;
        var (first,last) = (passage.First.Source.Lines[0],passage.Last.Source.Lines[^1]);
        double above = passage.First.First-.8*first.Size-table.Box.Y, below = table.Box.T-passage.Last.Last-.2*last.Size, before = passage.Box.X-table.Box.X, behind = table.Box.R-passage.Box.R;
        if (above > 28 || below > 28 || above < -4 || below < -4 || (passage.Backwards ? behind : before) > 30 || before < -2 || behind < -2) return null;
        passage.Frame = new(table.Box,cell.Ground,cell.Left,cell.Top,cell.Right,cell.Bottom);
        return passage;
    }

    /// <summary>The figures among some marks. Those that stand in the text take the place of their parts among the other things.</summary>
    static void Figures(FlowSheet sheet,List<FlowMark> marks,List<Thing> things,FlowRoom room,List<FlowFigure> floating)
    {
        double wide = room.Right-room.Left;
        var groups = Groups(sheet,marks,3).ConvertAll(g => (Marks:g,Box:g.Select(m => m.Box).Aggregate(ContentTrace.Union)));
        var plain = sheet.Surfaces.SelectMany(s => s.Marks).Concat(sheet.Rules.Select(r => r.Mark)).ToHashSet();
        bool Plain(List<FlowMark> group) => group.TrueForAll(plain.Contains);
        // Parts of a drawing that are close to each other, with nothing but short words between them.
        for (bool more = groups.Count < 1000; more;)
        {
            more = false;
            for (int i = 0; i < groups.Count; i++)
                for (int k = groups.Count-1; k > i; k--)
                {
                    var (a,b) = (groups[i],groups[k]);
                    if (Apart(a.Box,b.Box) > 18 || Plain(a.Marks) && Plain(b.Marks) || Alone(a.Marks) || Alone(b.Marks)) continue;
                    var both = ContentTrace.Union(a.Box,b.Box);
                    if (things.Exists(t => t.Item != null && PathFigure.Meet(t.Box,both) || t.Text is { } text && Inside(t.Box,both) && !Short(text,wide))) continue;
                    a.Marks.AddRange(b.Marks);
                    groups[i] = (a.Marks,both);
                    groups.RemoveAt(k);
                    more = true;
                }
        }
        foreach (var (own,box) in groups)
        {
            var inner = things.FindAll(t => t.Text != null && Inside(t.Box,box));
            if (Plain(own))
            {
                // Lines, and surfaces with text in them, for example those of the cells of a table.
                var parts = own.ToHashSet();
                var surfaces = sheet.Surfaces.FindAll(s => !s.Used && s.Marks.All(parts.Contains));
                if (surfaces.Count == 0 || inner.Count != 0 && 2*surfaces.Count(s => inner.Exists(t => PathFigure.Meet(t.Box,s.Box))) >= surfaces.Count || things.Exists(t => Meets(t,box) && !inner.Contains(t))) continue;
            }
            var figure = Figure(sheet,own,FlowPlace.Inline);
            if (inner.Exists(t => t.Text is { Rows:>2 } text && text.Box.R-text.Box.X > .7*(box.R-box.X)))
            {
                figure.Place = FlowPlace.Behind;
                floating.Add(figure);
                continue;
            }
            foreach (var thing in inner)
            {
                figure.Texts.Add(thing.Text!);
                things.Remove(thing);
            }
            // The words beside a drawing, for example the numbers of an axis.
            if (!Alone(own))
                for (bool more = true; more;)
                {
                    more = false;
                    foreach (var thing in things.ToArray())
                    {
                        if (thing.Text is not { Rows:<3 } text || !Short(text,.7*(figure.Box.R-figure.Box.X)) || Apart(thing.Box,figure.Box) > 10 || Caption().IsMatch(text.Text)) continue;
                        // A word above or below belongs to the text, unless it is small or stands there with others.
                        bool level = thing.Box.T > figure.Box.Y && thing.Box.Y < figure.Box.T, small = text.Look.Size < 10;
                        if (!level && !small && things.Count(t => Math.Abs(t.Box.Y-thing.Box.Y) < 3) < 2) continue;
                        figure.Texts.Add(text);
                        figure.Box = ContentTrace.Union(figure.Box,thing.Box);
                        things.Remove(thing);
                        more = true;
                    }
                }
            foreach (var text in figure.Texts) figure.Box = ContentTrace.Union(figure.Box,text.Box);
            if (things.Exists(t => Meets(t,figure.Box)))
            {
                figure.Place = FlowPlace.Behind;
                floating.Add(figure);
            }
            else things.Add(Thing.Of(figure));
        }

        // Nothing but a picture.
        static bool Alone(List<FlowMark> marks) => marks.TrueForAll(m => m.Mark is ContentTrace.ImageMark);

        static bool Short(FlowText text,double wide) => text.Rows < 3 && text.Box.R-text.Box.X < .5*wide || text.Rows < 5 && text.Text.Length < 90 || !text.Flat;
    }

    // Lines and colors for which no use has been found keep their place behind the text.
    static IEnumerable<FlowFigure> Left(FlowSheet sheet,IEnumerable<FlowMark> marks)
    {
        var left = marks.Where(m => !m.Used).ToList();
        Uncover(sheet,left);
        return Groups(sheet,left,2).Select(g => Figure(sheet,g,FlowPlace.Behind));
    }

    // Figures with text beside them: it runs around them.
    List<FlowItem> Around(FlowSheet sheet,List<Thing> row,FlowRoom room)
    {
        var texts = row.FindAll(t => t.Item is not FlowFigure);
        var result = Stack(sheet,texts,room);
        foreach (var thing in row)
        {
            if (thing.Item is not FlowFigure figure) continue;
            // On both of its sides the texts have their places without it.
            var beside = texts.FindAll(t => t.Box.T > figure.Box.Y+2 && t.Box.Y < figure.Box.T-2);
            double left = beside.Count == 0 ? double.MaxValue : beside.Min(t => Sideways(t,figure.Box).Left), right = beside.Count == 0 ? double.MaxValue : beside.Min(t => Sideways(t,figure.Box).Right), gap = Math.Min(left,right);
            figure.Place = Math.Max(left,right) == double.MaxValue && gap != double.MaxValue && beside.TrueForAll(t => t.Item is not FlowTable) ? FlowPlace.Beside : FlowPlace.Front;
            figure.Side = left < right ? -1 : 1;
            figure.Gap = figure.Place != FlowPlace.Beside ? 0 : Math.Clamp(figure.Side < 0 ? Before(beside,figure.Box,gap) : gap,0,18);
            Anchor(result,figure);
            if (figure.Place != FlowPlace.Beside) continue;
            if (!asides.TryGetValue(sheet,out var known)) asides[sheet] = known = [];
            known.Add(figure);
        }
        return result;

        // Lines end before a figure where the next word has no room, most often 9 points away from it.
        static double Before(List<Thing> beside,(double X,double Y,double R,double T) box,double gap)
        {
            double least = 0;
            foreach (var thing in beside)
            {
                if (thing.Text is not { Flat:true, Backwards:false } text) continue;
                var lines = text.Source.Lines;
                for (int i = 0; i+1 < lines.Count; i++)
                    if (Level(lines[i],box) && lines[i].To < box.X) least = Math.Max(least,box.X-lines[i].To-text.Sheet.Reading.Follower(lines[i],lines[i+1]));
            }
            return Math.Min(gap-.1,Math.Max(least+.1,9));
        }

        static bool Level(PageReading.Line line,(double X,double Y,double R,double T) box) => -line.Level > box.Y+2 && -line.Level-.7*line.Size < box.T-2;

        // The distance of the lines on the left and on the right of a box.
        static (double Left,double Right) Sideways(Thing thing,(double X,double Y,double R,double T) box)
        {
            double left = double.MaxValue, right = double.MaxValue;
            if (thing.Text is not { Flat:true } text) Side(thing.Box.X,thing.Box.R);
            else
                foreach (var line in text.Source.Lines)
                    if (Level(line,box)) Side(line.From,line.To);
            return (left,right);

            void Side(double from,double to)
            {
                if (to <= box.X+2) left = Math.Min(left,box.X-to);
                else if (from >= box.R-2) right = Math.Min(right,from-box.R);
            }
        }
    }

    /// <summary>The figures of each page beside which text runs.</summary>
    readonly Dictionary<FlowSheet,List<FlowFigure>> asides = [];

    // How much sooner a line begins, and how much farther it goes, if the figures beside it are not there.
    (double Before,double Behind) Moved(FlowSheet sheet,PageReading.Line line,(double Left,double Right) room)
    {
        double before = 0, behind = 0;
        if (asides.TryGetValue(sheet,out var figures))
            foreach (var figure in figures)
            {
                var (x,y,r,t) = figure.Box;
                if (-line.Level+.2*line.Size <= y || -line.Level-.8*line.Size >= t || r < room.Left-3 || x > room.Right+3) continue;
                if (r+figure.Gap <= line.From+2) before = Math.Max(before,Math.Min(r+figure.Gap,line.From)-room.Left);
                else if (x-figure.Gap >= line.To-2) behind = Math.Max(behind,room.Right-Math.Max(x-figure.Gap,line.To));
            }
        return (before,behind);
    }

    // What has a place of its own belongs to the last paragraph that begins above it.
    static void Anchor(List<FlowItem> items,FlowFigure figure)
    {
        if (items.Count == 0) return;
        var home = items.FindLast(i => i is not FlowTable && i.Sheet == figure.Sheet && i.Box.Y <= figure.Box.Y+6) ?? items.Find(i => i is not FlowTable && i.Sheet == figure.Sheet) ??
            items.Find(i => i is FlowPassage && i.LastSheet == figure.Sheet) ?? items.Find(i => i.Sheet == figure.Sheet) ?? items[0];
        home.Figures.Add(figure);
    }

    /// <summary>The figures of each page that do not stand in the text.</summary>
    readonly Dictionary<FlowSheet,List<FlowFigure>> floating = [];

    void Anchor()
    {
        var items = new Dictionary<FlowSheet,List<FlowItem>>();
        foreach (var section in Sections)
            foreach (var item in section.Items)
                foreach (var sheet in item is FlowPassage passage ? passage.Pieces.Select(p => p.Text.Sheet).Distinct() : [item.Sheet])
                {
                    if (!items.TryGetValue(sheet,out var own)) items[sheet] = own = [];
                    own.Add(item);
                }
        foreach (var (sheet,figures) in floating)
        {
            if (figures.Count == 0) continue;
            if (!items.TryGetValue(sheet,out var own))
            {
                // Nothing begins on this page but rows of a table that goes on. In a cell a place on the page counts from the cell, so it is told from the paragraph.
                own = [.. Passages.Where(p => p.Sheet == sheet)];
                if (own.Count != 0)
                    foreach (var figure in figures) figure.Fixed = false;
                else own = [.. Sections.SelectMany(s => s.Items).OrderBy(t => Math.Abs(t.Sheet.Number-sheet.Number)).Take(1)];
            }
            foreach (var figure in figures) Anchor(own,figure);
        }
    }
}
