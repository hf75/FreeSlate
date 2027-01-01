using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Text;

namespace FreeSlate.Pdf;

sealed partial class SlideWriter
{
    /// <summary>A paragraph with the height of its lines as PowerPoint sets them.</summary>
    /// <param name="Begin">The size of the largest letters of its first line, and which part of the line is above the letters' line.</param>
    /// <param name="End">The same for its last line.</param>
    /// <param name="Share">The distance of its lines as a part of the one that they would have by themselves.</param>
    /// <param name="Before">The space above it.</param>
    readonly record struct Set(FlowPassage Passage,(double Size,double Ratio) Begin,(double Size,double Ratio) End,double Share,double Before)
    {
        // Measured (TextLayout): by itself a line is 1.2 times as high as its letters are large, whatever the font. If it is to be less high the room above the letters goes first.
        static double Up((double Size,double Ratio) line,double share) => 1.2*line.Size*(share > 1 ? share*Math.Min(.75,line.Ratio) : Math.Max(line.Ratio-1+share,share*Math.Min(.75,line.Ratio)));
        internal double Size => Math.Max(Begin.Size,End.Size);
        internal double Above => Up(Begin,Share);
        internal double Below => 1.2*End.Size*Share-Up(End,Share);
        // A bullet can stand higher than the text behind it.
        internal double First => Passage.Pieces is [_,{ Tab:true } body,..] ? body.Text.First : Passage.First.First;
        internal double Last => Passage.Last.Last;
        internal double Top => First-Above;
        internal double Bottom => Last+Below;
    }

    /// <summary>Paragraphs that stand in one box, and the edges between which their lines are divided as on the page.</summary>
    sealed class Column
    {
        internal readonly List<Set> Sets = [];
        internal double Left = double.MaxValue, Right;
        internal double Top => Sets[0].Top;
        internal double Bottom => Sets[^1].Bottom;
        internal double Most = double.MaxValue;
        internal bool Title;
    }

    Set Measured(FlowPassage passage)
    {
        // Lines that are equally long only by chance: then the spaces in them are as wide as those of the font.
        if (passage is { Alignment:PdfTextAlignment.Justify, Backwards:false } && !Single(passage) && !Spread(passage.Main)) passage.Alignment = PdfTextAlignment.Left;
        var (begin,end) = (Line(first:true),Line(first:false));
        return new(passage,begin,end,double.IsNaN(passage.Step) ? 1 : Math.Round(Math.Clamp(passage.Step/(1.2*Math.Max(begin.Size,end.Size)),.1,13),2),0);

        // Measured (TextLayout): a line is as high as its largest letters make it, and all of its fonts divide it together. What is set higher or lower counts for nothing.
        (double Size,double Ratio) Line(bool first)
        {
            double size = 0, above = 0, below = 0;
            foreach (var piece in passage.Pieces)
            {
                var text = piece.Text;
                if (text.Rows > 1 && text.Places.Count != 0 && piece != (first ? passage.Pieces[0] : passage.Pieces[^1]) && !piece.Tab) continue;
                var line = text.Places.FindAll(p => p.Start >= piece.Start && p.End <= piece.End) is { Count:>0 } said ? said[first ? 0 : ^1].Letter.Line : null;
                var places = text.Places.Where(p => p.Letter.Line == line && p.Start >= piece.Start && p.End <= piece.End).ToArray();
                var (from,to) = places.Length == 0 ? (piece.Start,piece.End) : (places.Min(p => p.Start),places.Max(p => p.End));
                foreach (var run in text.Runs)
                    if (run.Start < to && run.End > from && run.Look.Script == 0) Take(run.Look);
            }
            if (size == 0) Take(passage.Look);
            return (size,above/(above+below));

            void Take(FlowLook look)
            {
                double ratio = flow.Letters.Ratio(look.Font,look.Bold,look.Italic);
                (size,above,below) = (Math.Max(size,look.Size),Math.Max(above,look.Size*ratio),Math.Max(below,look.Size*(1-ratio)));
            }
        }
    }

    static bool Single(FlowPassage passage) => double.IsNaN(passage.Step);

    // Whether the words in the lines of a text are moved apart until they fill them.
    bool Spread(FlowText text)
    {
        double space = flow.Letters.Wide(text.Look.Font,text.Look.Bold,text.Look.Italic,' ')*text.Look.Size;
        var full = text.Source.Lines.SkipLast(1).ToArray();
        // Several lines do not end at the same place to a twentieth of a point by chance.
        bool exact = full.Length > 1 && full.Max(l => l.To)-full.Min(l => l.To) < .05;
        foreach (var line in full)
        {
            var letters = line.Letters.Where(l => !l.Blank).ToArray();
            for (int i = 1; i < letters.Length; i++)
                if (letters[i].From-letters[i-1].To is var gap && gap > .6*space && Math.Abs(gap-space) > (exact ? .01 : .08)*text.Look.Size) return true;
        }
        return full.All(l => l.Letters.TrueForAll(c => c.Text.Length != 0 && TextFlow.Unspaced(c.Text[0])));
    }

    // Which paragraphs can share a box: their lines have to end where they do on the page, and none can begin above the end of the one before it.
    List<Column> Columns(IEnumerable<FlowPassage> passages,FlowPassage? title)
    {
        var result = new List<Column>();
        foreach (var passage in passages)
        {
            var set = Measured(passage);
            var column = result.Count == 0 || passage == title || result[^1].Title ? null : result[^1];
            if (column != null)
            {
                var above = column.Sets[^1];
                double gap = set.Top-above.Bottom;
                if (gap < -.05 && Single(passage))
                {
                    // Closer than by itself.
                    set = Closer(set,set.First-above.Bottom);
                    gap = set.Top-above.Bottom;
                }
                if (gap < -.05 || passage.Backwards != above.Passage.Backwards) column = null;
                else
                {
                    set = set with { Before = Math.Max(0,gap) };
                    if (!Meets(column,passage)) column = null;
                }
            }
            if (column == null)
            {
                result.Add(column = new() { Title = passage == title });
                set = set with { Before = 0 };
                Meets(column,passage);
            }
            column.Sets.Add(set);
        }
        return result;
    }

    // Nobody can see that a single line stands around a middle or ends at an edge if nothing else does. Then it begins where it begins.
    /// <param name="off">How far from the middle it can be and still mean it.</param>
    static void Settle(Column column,double middle,double off)
    {
        var even = column.Sets.Where(s => s.Passage.Alignment == PdfTextAlignment.Center).Select(s => (s.Passage,Middle:(Place(s.Passage).X+Place(s.Passage).R)/2)).ToArray();
        double main = even.Where(e => !Single(e.Passage)).Select(e => (double?)e.Middle).FirstOrDefault() ?? even.Where(e => even.Count(o => Math.Abs(o.Middle-e.Middle) < .6) > 1).Select(e => (double?)e.Middle).FirstOrDefault() ?? middle;
        foreach (var (passage,own) in even)
            if (passage.Entry != null || Single(passage) && Math.Abs(own-main) > (main == middle ? off : .6)) Begin(passage);
        foreach (var set in column.Sets)
            if (set.Passage is { Alignment:PdfTextAlignment.Right, Backwards:false } passage && Single(passage) && (passage.Entry != null || Place(passage).R < column.Right-.6)) Begin(passage);

        static void Begin(FlowPassage passage)
        {
            passage.Alignment = passage.Backwards ? PdfTextAlignment.Right : PdfTextAlignment.Left;
            if (passage.Entry == null && !passage.Backwards) (passage.Left,passage.Indent) = (Place(passage).X-passage.Room.Left,0);
        }
    }

    static (double X,double Y,double R,double T) Place(FlowPassage passage) => passage.Pieces.Select(p => p.Text.Box).Aggregate(ContentTrace.Union);

    // Measured (spacing probes at 11 and 18 points): PowerPoint takes the distances of lines and paragraphs in whole percents, or in whole points, of which a half becomes one.
    static double Whole(double share) => Math.Floor(share*100+1e-6)/100;

    // With less room above its letters.
    static Set Closer(Set set,double above)
    {
        var (size,ratio) = set.Begin;
        double single = 1.2*size, under = single*(1-ratio), share = (above+under)/single;
        if (share >= 1) return set;
        // Where nothing of the room above is left the letters' line goes up.
        if (single*share*Math.Min(.75,ratio) > above) share = above/(single*Math.Min(.75,ratio));
        return set with { Share = Whole(Math.Max(.1,share)) };
    }

    // Takes a paragraph into a column if there is a right edge with which all of them have the lines that they have on the page.
    bool Meets(Column column,FlowPassage passage)
    {
        var (from,to,most) = Edges(passage);
        double left = Math.Min(column.Left,from), right = Math.Max(column.Right,to), end = Math.Min(column.Most,most);
        if (right > end-.05) return false;
        // Lines around a middle or that end at an edge need it to be that of the box. A single one can begin somewhere instead.
        foreach (var other in column.Sets.Select(s => s.Passage).Append(passage))
            if (!Single(other) && !other.Backwards && Place(other) is var box && (other.Alignment == PdfTextAlignment.Center && box.X+box.R < left+right-.6 || Ends(other) && box.R < right-.6)) return false;
        (column.Left,column.Right,column.Most) = (left,right,end);
        return true;
    }

    // Whether the lines of a paragraph all end at the same place.
    static bool Ends(FlowPassage passage) => passage.Alignment == PdfTextAlignment.Right || passage.Alignment == PdfTextAlignment.Justify && !Single(passage);

    /// <summary>Where the lines of a paragraph begin, how far they reach, and how far they could reach before they would be divided in another way.</summary>
    (double From,double To,double Most) Edges(FlowPassage passage)
    {
        var box = Place(passage);
        if (!passage.Main.Flat) return (box.X,box.R,double.MaxValue);
        var (least,most) = Reach(passage);
        if (passage.Alignment != PdfTextAlignment.Center || most > 1e6) return (box.X,Math.Max(box.R,least),most);
        double middle = (box.X+box.R)/2;
        return (box.X,Math.Max(box.R,middle+least/2),middle+most/2);
    }

    // How far the lines of a paragraph reach and could reach, or how wide they are and could be if they stand around a middle.
    (double Least,double Most) Reach(FlowPassage passage)
    {
        var lines = Lines(passage);
        bool even = passage.Alignment == PdfTextAlignment.Center;
        double least = lines.Max(l => even ? l.To-l.From : l.To), most = double.MaxValue;
        if (passage.Backwards || Ends(passage)) return (least,most);
        for (int i = 0; i+1 < lines.Count; i++)
            if (Needed(passage.Main,lines[i],lines[i+1].Line,even) is var end && end > least+.1*lines[i].Line.Size) most = Math.Min(most,end);
        return (least,most);
    }

    // The lines of a paragraph, and where they begin and end. Of a part of a text it is only what belongs to it.
    static List<(PageReading.Line Line,double From,double To)> Lines(FlowPassage passage)
    {
        var text = passage.Main;
        var piece = passage.Pieces.Find(p => p.Text == text);
        if (piece.Start > 0 || piece.End < text.Text.Length)
        {
            var own = text.Places.Where(p => p.Start >= piece.Start && p.End <= piece.End && !p.Letter.Blank).GroupBy(p => p.Letter.Line,ReferenceEqualityComparer.Instance)
                .Select(g => (g.First().Letter.Line,g.Min(p => p.Letter.From),g.Max(p => p.Letter.To))).ToList();
            if (own.Count != 0) return own;
        }
        return text.Source.Lines.ConvertAll(l => (l,l.From,l.To));
    }

    // How far a line would reach, or how wide it would be, if the first word of the next one stood in it as well.
    double Needed(FlowText text,(PageReading.Line Line,double From,double To) own,PageReading.Line next,bool wide)
    {
        var (last,first) = (own.Line.Read.LastOrDefault(l => !l.Blank),next.Read.FirstOrDefault(l => !l.Blank));
        if (last == null || first == null) return double.MaxValue;
        bool joined = last.Text is "-" or "\u00ad" or "\u2010" || last.Text.Length != 0 && first.Text.Length != 0 && TextFlow.Unspaced(last.Text[^1]) && TextFlow.Unspaced(first.Text[0]);
        // Chinese and Japanese lines can end behind each letter.
        return (wide ? own.To-own.From : own.To)+(first.Text.Length != 0 && TextFlow.Unspaced(first.Text[0]) ? first.Advance : text.Sheet.Reading.Word(next))+(joined ? 0 : flow.Letters.Wide(text.Look.Font,text.Look.Bold,text.Look.Italic,' ')*text.Look.Size);
    }

    // The lines that end although the next word would have found room between the edges. They end by a sign of their own.
    List<(int From,int To,FlowLook? Look)> Broken(FlowPassage passage,double left,double right)
    {
        var result = new List<(int From,int To,FlowLook? Look)>();
        var text = passage.Main;
        var lines = Lines(passage);
        if (lines.Count < 2 || text.Backwards || text.Places.Count == 0) return result;
        bool even = passage.Alignment == PdfTextAlignment.Center, wide = even || passage.Alignment == PdfTextAlignment.Right;
        // Around a middle half of the room is on either side.
        double room = even ? Math.Min(right-left,2*right-lines.Min(l => l.From)-lines.Max(l => l.To)) : wide ? right-left : right;
        for (int i = 0; i+1 < lines.Count; i++)
        {
            var next = lines[i+1].Line;
            if ((passage.Alignment == PdfTextAlignment.Justify ? lines[i].To+text.Look.Size : Needed(text,lines[i],next,wide)) > room-.1) continue;
            if (text.Places.Find(p => p.Letter.Line == next && !p.Letter.Blank) is { Letter:not null, Start:>0 } place && text.Text[place.Start-1] is not ('\n' or '\u00ad')) result.Add((text.Text[place.Start-1] == ' ' ? place.Start-1 : place.Start,place.Start,null));
        }
        return result;
    }

    // The letters of another program are not exactly as wide. So there is room behind the lines, but not for another word.
    static double Spare(Column column) => Math.Min(column.Sets.Max(s => s.Size),(column.Most-column.Right)/2);

    protected override IEnumerable<XElement> TextBoxes(FlowFigure figure,FlowTable body) => Placed(body.Cells[0].Items,figure.Box.X,figure.Box.Y);

    // Each text with a box of its own, which begins at a place of the page, and tables and figures.
    IEnumerable<XElement> Placed(List<FlowItem> items,double x,double y)
    {
        var passages = new List<FlowPassage>();
        foreach (var item in items)
        {
            if (item is FlowPassage passage)
            {
                passages.Add(passage);
                continue;
            }
            foreach (var box in Boxes()) yield return box;
            passages.Clear();
            if (item is FlowTable table) yield return Table(table,x,y);
            else if (item is FlowFigure figure)
                foreach (var made in Drawn(figure)) yield return Moved(made,-x,-y);
            else if (item is FlowLine line)
            {
                var drawn = new FlowFigure(line.Sheet) { Marks = { line.Rule.Mark }, Box = line.Box };
                drawn.Marks.AddRange(line.Rule.Mark.Rest);
                foreach (var made in Drawn(drawn)) yield return Moved(made,-x,-y);
            }
        }
        foreach (var box in Boxes()) yield return box;

        IEnumerable<XElement> Boxes()
        {
            foreach (var column in Columns(passages,title))
            {
                Settle(column,passages[0].Sheet.Width/2,Math.Max(.6,.005*passages[0].Sheet.Width));
                yield return TextBox(column,x,y);
            }
        }
    }

    XElement TextBox(Column column,double x,double y)
    {
        int id = ++drawings;
        var (left,right) = Sides(column);
        var (top,bottom) = (column.Top,column.Bottom);
        return new(P+"sp",new XElement(P+"nvSpPr",new XElement(P+"cNvPr",Own("id",id),Own("name",column.Title ? $"Title {id}" : $"TextBox {id}")),
            new XElement(P+"cNvSpPr",column.Title ? new XElement(A+"spLocks",Own("noGrp",1)) : Own("txBox",1)),new XElement(P+"nvPr",column.Title ? new XElement(P+"ph",Own("type","title")) : null)),
            new XElement(P+"spPr",new XElement(A+"xfrm",new XElement(A+"off",Own("x",Emu(left-x)),Own("y",Emu(top-y))),new XElement(A+"ext",Own("cx",Emu(Math.Max(1,right-left))),Own("cy",Emu(Math.Max(1,bottom-top))))),
                new XElement(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst")),new XElement(A+"noFill")),
            new XElement(P+"txBody",new XElement(A+"bodyPr",Own("wrap","square"),Own("lIns",0),Own("tIns",0),Own("rIns",0),Own("bIns",0),Own("anchor","t"),new XElement(column.Title ? A+"noAutofit" : A+"spAutoFit")),
                new XElement(A+"lstStyle"),Paragraphs(column.Sets,left,right)));
    }

    // The edges of the box. What does not begin at the left one needs room there as well.
    static (double Left,double Right) Sides(Column column)
    {
        double spare = Spare(column);
        bool ends = column.Sets.Exists(s => Ends(s.Passage) && !s.Passage.Backwards);
        return (column.Sets.Exists(s => s.Passage.Alignment is PdfTextAlignment.Center or PdfTextAlignment.Right || s.Passage.Backwards) ? column.Left-spare : column.Left,
            ends || column.Sets.TrueForAll(s => s.Passage is { Backwards:true, Alignment:not PdfTextAlignment.Center }) ? column.Right+.05 : column.Right+spare);
    }

    // 21.1.2.1. The text of a shape. What it cannot hold as the page shows it stands in a box of its own above it.
    protected override void Hold(XElement shape,FlowTable body)
    {
        var place = shape.Element(P+"spPr")!.Element(A+"xfrm")!;
        var (x,y) = (Said("off","x"),Said("off","y"));
        var room = (X:x+origin.X,Y:y+origin.Y,R:x+origin.X+Said("ext","cx"),T:y+origin.Y+Said("ext","cy"));
        var items = body.Cells[0].Items;
        var columns = items.TrueForAll(i => i is FlowPassage) ? Columns(items.Cast<FlowPassage>(),title) : [];
        if (columns is [{ Title:false } only] && only.Left > room.X-.3 && only.Right < room.R+.3 && only.Top > room.Y-.3 && only.Bottom < room.T+.3)
        {
            Settle(only,(room.X+room.R)/2,1.5);
            var (left,right) = Sides(only);
            (left,right) = (Math.Max(room.X,left),Math.Min(room.R,right));
            // As much room as the text box on both sides if its text is in the middle.
            if (only.Sets.TrueForAll(s => s.Passage.Alignment == PdfTextAlignment.Center) && Math.Min(left-room.X,room.R-right) is > 0 and var even && only.Sets.TrueForAll(s => Single(s.Passage))) (left,right) = (left-Math.Max(0,even-3.6),right+Math.Max(0,even-3.6));
            var (stands,above,below) = Standing(body.Cells[0].Stands,only,room.Y,room.T);
            shape.Add(new XElement(P+"txBody",new XElement(A+"bodyPr",Own("wrap","square"),Own("lIns",Emu(left-room.X)),Own("tIns",Emu(above)),Own("rIns",Emu(Math.Max(0,room.R-right))),Own("bIns",Emu(below)),Own("anchor",stands)),
                new XElement(A+"lstStyle"),Paragraphs(only.Sets,left,right)));
            return;
        }
        above.AddRange(Placed(items,origin.X,origin.Y));

        double Said(string name,string of) => double.Parse(place.Element(A+name)!.Attribute(of)!.Value,CultureInfo.InvariantCulture)/12700;
    }

    // Where a text stands between two heights: at the top, in the middle or at the bottom, and how much of the room above and below is left free so that it is exactly there.
    static (string Stands,double Above,double Below) Standing(int stands,Column column,double top,double bottom)
    {
        double off = column.Top+column.Bottom-top-bottom;
        return stands switch
        {
            1 => ("ctr",Math.Max(0,off),Math.Max(0,-off)),
            2 => ("b",0,Math.Max(0,bottom-column.Bottom)),
            _ => ("t",Math.Max(0,column.Top-top),0)
        };
    }

    // 21.1.2.2.6.
    IEnumerable<XElement> Paragraphs(List<Set> sets,double left,double right)
    {
        (FlowList List,int Level,int Number,int Start)? open = null;
        // How much higher than on the page PowerPoint sets what follows, as it rounds the distances. The next space makes up for it.
        double owed = 0;
        foreach (var set in sets)
        {
            token.ThrowIfCancellationRequested();
            var passage = set.Passage;
            bool back = passage.Backwards;
            var box = Place(passage);
            var look = new XElement(A+"pPr");
            // From where the lines begin, and the first of them.
            var line = passage.Main.Source.Lines[^1];
            double begin = back ? right-(passage.Room.Right-passage.Left) : passage.Room.Left+passage.Left-left, first = passage.Indent;
            if (passage.Alignment is PdfTextAlignment.Center or PdfTextAlignment.Right && !back)
            {
                // The middle of its lines is not that of the box.
                begin = passage.Alignment == PdfTextAlignment.Center ? box.X+box.R-left-right : 0;
                first = 0;
            }
            if (begin+Math.Min(0,first) < .05) (begin,first) = (Math.Max(0,begin),begin < .05 ? Math.Max(0,begin+first) : Math.Max(-begin,first));
            if (begin > .05) look.Add(Own("marL",Emu(begin)));
            if (Math.Abs(first) > .05) look.Add(Own("indent",Emu(first)));
            string? aligned = passage.Alignment switch { PdfTextAlignment.Center => "ctr", PdfTextAlignment.Right => "r", PdfTextAlignment.Justify => "just", _ => back ? "l" : null };
            if (back && passage.Alignment == PdfTextAlignment.Right) aligned = "r";
            if (aligned != null) look.Add(Own("algn",aligned));
            if (back) look.Add(Own("rtl",1));
            if (Math.Abs(set.Share-1) > .004) look.Add(new XElement(A+"lnSpc",new XElement(A+"spcPct",Own("val",Number(set.Share*100_000)))));
            double single = 1.2*set.Begin.Size, before = set == sets[0] ? 0 : Math.Clamp(Math.Round((set.Before+owed)/single,2),0,132);
            if (before > 0) look.Add(new XElement(A+"spcBef",new XElement(A+"spcPct",Own("val",Number(before*100_000)))));
            owed += set.Before-before*single;
            if (!Single(passage) && passage.Main.Rows > 1) owed += (passage.Main.Rows-1)*(passage.Step-1.2*Math.Max(set.Begin.Size,set.End.Size)*set.Share);
            bool listed = false;
            if (passage.Entry is var (list,depth) && Listed(list,depth,passage,ref open) is { } signs)
            {
                listed = true;
                look.Add(signs);
            }
            else open = null;
            if (passage.Stops.Count != 0)
                look.Add(new XElement(A+"tabLst",passage.Stops.Select(s => (At:back ? right-s.At : s.At-left,s.Kind)).Where(s => s.At > .5).OrderBy(s => s.At).Take(32)
                    .Select(s => new XElement(A+"tab",Own("pos",Emu(s.At)),Own("algn",s.Kind switch { PdfTextAlignment.Right => "r", PdfTextAlignment.Center => "ctr", _ => "l" })))));
            var made = new XElement(A+"p");
            if (look.HasAttributes || look.HasElements) made.Add(look);
            Say(made,passage,listed,left,right);
            yield return made;
        }
    }

    // 21.1.2.4. What stands before an entry. PowerPoint only knows some ways to write a number, and counts by itself what follows directly.
    XElement[]? Listed(FlowList list,int depth,FlowPassage passage,ref (FlowList List,int Level,int Number,int Start)? open)
    {
        var level = list.Levels[depth];
        var said = new List<XElement>();
        if (level.Look.Color != passage.First.Look.Color) said.Add(new(A+"buClr",new XElement(A+"srgbClr",Own("val",Hex(level.Look.Color)))));
        if (Math.Abs(level.Look.Size/passage.First.Look.Size-1) > .03) said.Add(new(A+"buSzPct",Own("val",Number(Math.Clamp(level.Look.Size/passage.First.Look.Size,.25,4)*100_000))));
        if (level.Kind == FlowCounting.Bullet)
        {
            open = null;
            if (level.Text.Length is 0 or > 2) return null;
            // 21.1.2.4.3. Signs of fonts like Symbol have their numbers there.
            char sign = level.Text[0];
            said.Add(new(A+"buFont",Own("typeface",level.Look.Font),sign is >= '\uf000' and <= '\uf0ff' ? new[] { Own("pitchFamily",2),Own("charset",2) } : null));
            said.Add(new(A+"buChar",Own("char",sign is >= '\uf000' and <= '\uf0ff' ? ((char)(sign & 255)).ToString() : level.Text)));
            return [.. said];
        }
        string place = $"%{depth+1}", kind = level.Kind switch { FlowCounting.LowerLetter => "alphaLc", FlowCounting.UpperLetter => "alphaUc", FlowCounting.LowerRoman => "romanLc", FlowCounting.UpperRoman => "romanUc", _ => "arabic" };
        string? around = level.Text == place+"." ? "Period" : level.Text == place+")" ? "ParenR" : level.Text == "("+place+")" ? "ParenBoth" : level.Text == place && kind == "arabic" ? "Plain" : null;
        int number = level.Start+level.Entries.IndexOf(passage);
        if (around == null || number < 1 || number > 32767 || passage.Label is { } shown && level.Kind == FlowCounting.Decimal && !shown.Text.Contains(number.ToString(CultureInfo.InvariantCulture),StringComparison.Ordinal))
        {
            open = null;
            return null;
        }
        int start = open is var (same,deep,last,from) && same == list && deep == depth && last == number-1 ? from : number;
        open = (list,depth,number,start);
        said.Add(new(A+"buFont",Own("typeface",level.Look.Font)));
        said.Add(new(A+"buAutoNum",Own("type",kind+around),start != 1 ? Own("startAt",start) : null));
        return [.. said];
    }

    // 21.1.2.3. The letters of a paragraph.
    /// <param name="left">The edges between which its lines are divided.</param>
    void Say(XElement to,FlowPassage passage,bool listed,double left,double right)
    {
        FlowPassage.Piece? before = null;
        var broken = Broken(passage,left,right);
        reads = null;
        foreach (var said in passage.Pieces)
        {
            var piece = said;
            if (listed && before == null)
            {
                if (piece.Text.Label == null)
                {
                    before = piece with { End = 0 };
                    continue;
                }
                piece = piece with { Start = piece.Text.Label.Value.Text };
            }
            else if (listed && before is { End:0 }) piece = piece with { Tab = false };
            if (piece.Tab) Run(to,"\t",piece.Text.Look);
            else if (before is { Joint: { Length:>0 } joint } last) Run(to,joint,last.Text.Runs[^1].Look);
            var text = piece.Text;
            reads = Directions(text.Text,passage.Backwards);
            var gaps = passage.Alignment == PdfTextAlignment.Justify && text.Rows > 1 ? [] : Gaps(text);
            if (text == passage.Main && broken.Count != 0) gaps = [.. gaps.Where(g => !broken.Exists(b => b.From == g.From)).Concat(broken).OrderBy(g => g.From)];
            var numbers = text.Known.Running ? text.Numbers.Where(n => n.Kind == FlowNumber.Page && text.Text[n.Start..n.End] == shown).ToArray() : [];
            int insets = 0;
            foreach (var run in text.Runs)
            {
                int start = Math.Max(run.Start,piece.Start), end = Math.Min(run.End,piece.End);
                while (start < end)
                {
                    while (insets < text.Insets.Count && text.Insets[insets].At < start) insets++;
                    int next = end;
                    if (insets < text.Insets.Count && text.Insets[insets].At < end) next = text.Insets[insets].At;
                    if (Array.Find(numbers,n => n.Start >= start && n.End <= next) is { End:>0 } field)
                    {
                        if (field.Start > start) Run(to,text,start,field.Start,run.Look,gaps);
                        // 21.1.2.2.4. The number of the slide.
                        to.Add(new XElement(A+"fld",Own("id","{3C9F4B52-6D0E-4A7B-9E1C-5A2F8D7B6E31}"),Own("type","slidenum"),Letters(A+"rPr",run.Look),new XElement(A+"t",shown)));
                        start = field.End;
                        continue;
                    }
                    if (next > start) Run(to,text,start,next,run.Look,gaps);
                    start = next;
                    if (start >= end) break;
                    // A formula is a drawing above the room that the text leaves for it.
                    var inset = text.Insets[insets++].Inset;
                    Room(to,inset.Box.R-inset.Box.X,run.Look);
                    above.AddRange(Formula(inset));
                    start++;
                }
            }
            if (text.Leader is { } sign && piece.End == text.Text.Length) Lead(to,text,sign);
            before = piece;
        }
        // The end of a paragraph has a font as well, which has its part in how high the last line stands.
        to.Add(Letters(A+"endParaRPr",passage.Last.Runs is [..,var ending] ? ending.Look with { Script = 0, Spacing = 0, Wide = 100, Target = null, Ground = null, Below = false, Through = false } : passage.Last.Look));
    }

    // Which letters of the text that is being written are read from the right to the left. PowerPoint knows it by the language of a run, also for the signs between words.
    bool[]? reads;

    bool[]? Directions(string text,bool back)
    {
        if (!back && !Turned(flow.Language) && !Bidi.HasRightToLeft(text)) return null;
        var levels = Bidi.Levels(text,back);
        var result = Array.ConvertAll(levels,l => (l & 1) == 1);
        // Numbers go along with what stands before them.
        for (int i = 0; i < result.Length; i++)
        {
            if (result[i]) continue;
            int end = i;
            bool letters = false;
            for (; end < result.Length && !result[end]; end++) letters |= char.IsLetter(text[end]);
            if (!letters && (i > 0 || back)) Array.Fill(result,true,i,end-i);
            i = end-1;
        }
        return result;
    }

    static bool Turned(string language) => Pptx.TextRenderer.RightToLeftLanguage(language) == true;

    // 21.1.2.3.9. The language of letters, if it is to say which way they are read.
    string Spoken(string text,bool? back) => back == true && !Turned(flow.Language) ? text.Any(c => c is >= '\u0590' and < '\u0600' or >= '\ufb1d' and < '\ufb50') ? "he-IL" : "ar-SA" :
        back == false && Turned(flow.Language) ? "en-US" : flow.Language;

    // PowerPoint has no dots that lead to a tab stop by themselves. So they are written, and the tab follows them.
    void Lead(XElement to,FlowText text,char sign)
    {
        int tab = text.Text.LastIndexOf('\t');
        if (tab < 1 || text.Places.Count == 0) return;
        var left = text.Places.FindLast(p => p.End <= tab).Letter;
        var right = text.Places.Find(p => p.Start > tab).Letter;
        if (left == null || right == null || left.Line != right.Line) return;
        var look = text.Runs.Find(r => r.Start <= tab && r.End > tab).Look ?? text.Look;
        double wide = flow.Letters.Wide(look.Font,look.Bold,look.Italic,sign)*look.Size, gap = right.From-left.To;
        int count = wide > .1 ? (int)Math.Min(1000,(gap-wide)/wide) : 0;
        if (count < 2) return;
        foreach (var said in to.Elements(A+"r").Select(r => r.Element(A+"t")!).Reverse())
            if (said.Value.LastIndexOf('\t') is >= 0 and var at)
            {
                said.Value = said.Value.Insert(at,new(sign,count));
                break;
            }
    }

    static bool Signs(string font) => font is "Symbol" or "Wingdings" or "Wingdings 2" or "Wingdings 3" or "Webdings";

    // Gaps between words that are not as wide as the spaces there, and how much wider each of them has to be. They can have been tabs, or spaces of another font.
    List<(int From,int To,FlowLook? Look)> Gaps(FlowText text)
    {
        var result = new List<(int From,int To,FlowLook? Look)>();
        if (text.Backwards || text.Places.Count == 0) return result;
        var places = text.Places.FindAll(p => !p.Letter.Blank);
        int next = 0;
        foreach (var run in text.Runs)
            for (int i = run.Start; i < run.End; i++)
            {
                if (text.Text[i] != ' ') continue;
                int end = i+1;
                while (end < run.End && text.Text[end] == ' ') end++;
                while (next < places.Count && places[next].Start < end) next++;
                if (next > 0 && next < places.Count && places[next-1].End <= i && places[next-1].Letter is var left && places[next].Letter is var right && left.Line == right.Line && left.Line.Logical == null && !text.Insets.Exists(n => n.At >= places[next-1].End && n.At < places[next].Start))
                {
                    var look = run.Look with { Spacing = 0, Wide = 100 };
                    if (Signs(look.Font)) look = look with { Font = Signs(text.Look.Font) ? "Arial" : text.Look.Font };
                    double space = flow.Letters.Wide(look.Font,look.Bold,look.Italic,' ')*look.Size, more = (right.From-left.To)/(end-i)-space;
                    if (Math.Abs(more)*(end-i) > .25*look.Size || look.Font != run.Look.Font) result.Add((i,end,look with { Spacing = Math.Round(more,2) }));
                }
                i = end-1;
            }
        return result;
    }

    void Run(XElement to,FlowText text,int start,int end,FlowLook look,List<(int From,int To,FlowLook? Look)> gaps)
    {
        foreach (var (from,behind,own) in gaps)
        {
            if (from < start || behind > end) continue;
            if (from > start) Say(start,from);
            if (own == null) Run(to,"\n",look);
            else Run(to,text.Text[from..behind],own,reads?[from]);
            start = behind;
        }
        if (end > start) Say(start,end);

        void Say(int from,int behind)
        {
            for (int i = from+1; reads != null && i < behind; i++)
            {
                if (reads[i] == reads[from]) continue;
                Run(to,text.Text[from..i],look,reads[from]);
                from = i;
            }
            Run(to,text.Text[from..behind],look,reads?[from]);
        }
    }

    // Spaces that are not divided, as wide as something.
    void Room(XElement to,double wide,FlowLook look)
    {
        double space = flow.Letters.Wide(look.Font,look.Bold,look.Italic,'\u00a0')*look.Size;
        if (space < .1) return;
        int count = (int)Math.Clamp(Math.Round(wide/space),1,1000);
        Run(to,new('\u00a0',count),look with { Spacing = Math.Round((wide-count*space)/count,2), Wide = 100, Target = null, Below = false });
    }

    void Run(XElement to,string text,FlowLook look,bool? back = null)
    {
        int from = 0;
        for (int i = 0; i <= text.Length; i++)
        {
            if (i < text.Length && text[i] != '\n') continue;
            if (i > from) to.Add(new XElement(A+"r",Letters(A+"rPr",look,Spoken(text,back)),new XElement(A+"t",text[from..i].Replace("\u00ad","",StringComparison.Ordinal))));
            if (i < text.Length) to.Add(new XElement(A+"br",Letters(A+"rPr",look)));
            from = i+1;
        }
    }

    // 21.1.2.3.9.
    XElement Letters(XName name,FlowLook look,string? language = null)
    {
        language ??= flow.Language;
        var said = new XElement(name,language.Length != 0 ? Own("lang",language) : null,Own("sz",Number(Math.Clamp(look.Size,1,4000)*100)));
        if (look.Bold) said.Add(Own("b",1));
        if (look.Italic) said.Add(Own("i",1));
        if (look.Below) said.Add(Own("u","sng"));
        if (look.Through) said.Add(Own("strike","sngStrike"));
        // PowerPoint moves pairs of letters from the size on that it is told.
        if (flow.Kerned(look)) said.Add(Own("kern",Math.Min(1200,(int)(look.Size*100))));
        if (look.Script != 0) said.Add(Own("baseline",look.Script > 0 ? 30_000 : -25_000));
        // It cannot make letters wider or narrower, but place them so that they take the same room.
        double apart = look.Spacing+(look.Wide-100)/100d*.5*look.Size;
        if (Math.Abs(apart) > .004) said.Add(Own("spc",Number(Math.Clamp(apart,-4000,4000)*100)));
        said.Add(new XElement(A+"solidFill",new XElement(A+"srgbClr",Own("val",Hex(look.Color)))));
        if (look.Ground is uint ground) said.Add(new XElement(A+"highlight",new XElement(A+"srgbClr",Own("val",Hex(ground)))));
        said.Add(new XElement(A+"latin",Own("typeface",look.Font)),new XElement(A+"ea",Own("typeface",look.Font)),new XElement(A+"cs",Own("typeface",look.Font)));
        if (Signs(look.Font)) said.Add(new XElement(A+"sym",Own("typeface",look.Font)));
        if (look.Target is { } target && name.LocalName != "endParaRPr" && Link(target,true) is { } link) said.Add(link);
        return said;
    }

    // 21.1.3. A table. PowerPoint makes a row higher if its text does not find room in it, so this must never be.
    XElement Table(FlowTable table,double x,double y)
    {
        int id = ++drawings, columns = table.Columns.Length-1, rows = table.Heights.Count;
        var tops = Rows(table);
        var grid = new FlowCell?[rows,columns];
        foreach (var cell in table.Cells)
            for (int r = cell.Row; r <= cell.LastRow && r < rows; r++)
                for (int c = cell.Column; c <= cell.LastColumn && c < columns; c++) grid[r,c] = cell;
        var made = new XElement(A+"tbl",new XElement(A+"tblPr"),new XElement(A+"tblGrid",Enumerable.Range(0,columns).Select(c => new XElement(A+"gridCol",Own("w",Emu(Math.Max(.1,table.Columns[c+1]-table.Columns[c])))))));
        for (int r = 0; r < rows; r++)
        {
            token.ThrowIfCancellationRequested();
            var row = new XElement(A+"tr",Own("h",Emu(Math.Max(.1,tops[r+1]-tops[r]))));
            for (int c = 0; c < columns; c++)
            {
                var cell = grid[r,c];
                var box = new XElement(A+"tc");
                if (cell != null)
                {
                    if (r == cell.Row && c == cell.Column)
                    {
                        if (cell.LastRow > cell.Row) box.Add(Own("rowSpan",Math.Min(cell.LastRow,rows-1)-cell.Row+1));
                        if (cell.LastColumn > cell.Column) box.Add(Own("gridSpan",Math.Min(cell.LastColumn,columns-1)-cell.Column+1));
                    }
                    else
                    {
                        if (c > cell.Column) box.Add(Own("hMerge",1));
                        if (r > cell.Row) box.Add(Own("vMerge",1));
                    }
                }
                Fill(box,cell != null && r == cell.Row && c == cell.Column ? cell : null,table,(table.Columns[c],tops[r],table.Columns[Math.Min(columns,(cell?.LastColumn ?? c)+1)],tops[Math.Min(rows,(cell?.LastRow ?? r)+1)]),tops[r+1]-tops[r]);
                var look = box.Element(A+"tcPr")!;
                var ground = look.Elements().ToArray();
                look.RemoveNodes();
                // Both cells at an edge say how it looks. Of a cell that takes several places the first one says it for all sides.
                var (lastRow,lastColumn) = cell == null ? (r,c) : (Math.Min(rows-1,cell.LastRow),Math.Min(columns-1,cell.LastColumn));
                bool first = cell == null || r == cell.Row && c == cell.Column;
                look.Add(Line("lnL",first || c == cell!.Column ? cell?.Left ?? (c > 0 ? grid[r,c-1]?.Right : null) : null),Line("lnR",first || c == lastColumn ? cell?.Right ?? (lastColumn+1 < columns ? grid[r,lastColumn+1]?.Left : null) : null),
                    Line("lnT",first || r == cell!.Row ? cell?.Top ?? (r > 0 ? grid[r-1,c]?.Bottom : null) : null),Line("lnB",first || r == lastRow ? cell?.Bottom ?? (lastRow+1 < rows ? grid[lastRow+1,c]?.Top : null) : null),ground);
                row.Add(box);
            }
            made.Add(row);
        }
        return new(P+"graphicFrame",new XElement(P+"nvGraphicFramePr",new XElement(P+"cNvPr",Own("id",id),Own("name",$"Table {id}")),new XElement(P+"cNvGraphicFramePr",new XElement(A+"graphicFrameLocks",Own("noGrp",1))),new XElement(P+"nvPr")),
            new XElement(P+"xfrm",new XElement(A+"off",Own("x",Emu(table.Columns[0]-x)),Own("y",Emu(tops[0]-y))),new XElement(A+"ext",Own("cx",Emu(table.Columns[^1]-table.Columns[0])),Own("cy",Emu(tops[^1]-tops[0])))),
            new XElement(A+"graphic",new XElement(A+"graphicData",Own("uri","http://schemas.openxmlformats.org/drawingml/2006/table"),made)));

        static XElement Line(string name,FlowEdge? edge) => edge == null ? new(A+name,Own("w",0),new XElement(A+"noFill")) :
            new(A+name,Own("w",Emu(Math.Max(edge.Width,.12))),Own("cap","flat"),Own("cmpd","sng"),Own("algn","ctr"),new XElement(A+"solidFill",new XElement(A+"srgbClr",Own("val",Hex(edge.Color)))),
                new XElement(A+"prstDash",Own("val",edge.Stroke switch { FlowStroke.Dashed => "dash", FlowStroke.Dotted => "sysDot", _ => "solid" })));
    }

    // Where the rows begin and end. Where nobody sees the edge between two of them it goes where their lines have room in PowerPoint.
    double[] Rows(FlowTable table)
    {
        int rows = table.Heights.Count;
        var tops = new double[rows+1];
        tops[0] = table.Box.Y;
        for (int r = 0; r < rows; r++) tops[r+1] = tops[r]+table.Heights[r];
        var (low,high,seen) = (new double[rows+1],new double[rows+1],new bool[rows+1]);
        Array.Fill(low,double.MinValue);
        Array.Fill(high,double.MaxValue);
        foreach (var cell in table.Cells)
        {
            int end = Math.Min(rows,cell.LastRow+1);
            if (cell.Row >= rows) continue;
            seen[cell.Row] |= cell.Top != null || cell.Ground != null;
            seen[end] |= cell.Bottom != null || cell.Ground != null;
            var passages = cell.Items.OfType<FlowPassage>().ToList();
            if (cell.Turns != 0 || passages.Count == 0) continue;
            var column = One(passages,(table.Columns[cell.Column],-1e6,table.Columns[Math.Min(table.Columns.Length-1,cell.LastColumn+1)],1e6));
            (low[end],high[cell.Row]) = (Math.Max(low[end],column.Bottom),Math.Min(high[cell.Row],column.Top));
        }
        for (int i = 0; i <= rows; i++)
        {
            if (seen[i]) continue;
            tops[i] = low[i] > high[i] ? (low[i]+high[i])/2 : Math.Clamp(tops[i],low[i],high[i]);
            if (i > 0) tops[i] = Math.Max(tops[i],tops[i-1]+.5);
        }
        return tops;
    }

    // 21.1.3.16.
    void Fill(XElement box,FlowCell? cell,FlowTable table,(double X,double Y,double R,double T) room,double height)
    {
        var look = new XElement(A+"tcPr");
        var passages = new List<FlowPassage>();
        foreach (var item in cell?.Items ?? [])
            // Cells cannot turn their texts by any angle.
            if (item is FlowPassage passage && (passage.Main.Flat || cell!.Turns != 0)) passages.Add(passage);
            else if (item is FlowPassage turned)
                foreach (var piece in turned.Pieces) above.AddRange(Boxes(piece.Text,origin.X,origin.Y));
            else above.AddRange(Placed([item],origin.X,origin.Y));
        var body = new XElement(P+"none");
        if (cell == null || passages.Count == 0)
        {
            // An empty cell has a line as well, as high as the letters that could be written there.
            double size = Math.Clamp(Math.Floor((height-.2)/1.2*10)/10,1,flow.Normal.Look.Size);
            body = new(A+"txBody",new XElement(A+"bodyPr"),new XElement(A+"lstStyle"),new XElement(A+"p",new XElement(A+"endParaRPr",Own("sz",Number(size*100)))));
            look.Add(Own("marL",0),Own("marR",0),Own("marT",0),Own("marB",0));
        }
        else if (cell.Turns != 0)
        {
            bool down = cell.Turns == 1;
            var (x,y,r,t) = passages.Select(Place).Aggregate(ContentTrace.Union);
            // Whether they are nearer to the left or the right side, and to the top or the bottom.
            double across = x+r-room.X-room.R, along = y+t-room.Y-room.T;
            (across,along) = (Math.Abs(across) < 3 ? 0 : across,Math.Abs(along) < 3 ? 0 : along);
            body = new(A+"txBody",new XElement(A+"bodyPr"),new XElement(A+"lstStyle"),passages.Select(p =>
            {
                var made = new XElement(A+"p",along == 0 ? new XElement(A+"pPr",Own("algn","ctr")) : along < 0 == down ? null : new XElement(A+"pPr",Own("algn","r")));
                Say(made,p,false,p.Main.Source.Lines.Min(l => l.From),double.MaxValue);
                return made;
            }));
            // The lines begin at the top of the cell and the first one is on its right, or they begin at the bottom and the first one is on its left.
            look.Add(Own("marL",across < 0 ? Emu(Math.Max(0,x-room.X)) : 0),Own("marR",across > 0 ? Emu(Math.Max(0,room.R-r)) : 0),Own("marT",along < 0 ? Emu(Math.Max(0,y-room.Y)) : 0),Own("marB",along > 0 ? Emu(Math.Max(0,room.T-t)) : 0),
                Own("vert",down ? "vert" : "vert270"),across == 0 ? Own("anchor","ctr") : across > 0 == down ? null : Own("anchor","b"));
        }
        else
        {
            var column = One(passages,room);
            // A cell that is exactly as wide as its text would have to divide it in another program, whose letters are a little wider.
            double spare = Math.Max(0,Math.Min(.5*column.Sets.Max(s => s.Size),(column.Most-column.Right)/2));
            bool ends = column.Sets.Exists(s => Ends(s.Passage) && !s.Passage.Backwards), free = column.Sets.Exists(s => s.Passage.Alignment is PdfTextAlignment.Right or PdfTextAlignment.Center || s.Passage.Backwards);
            double left = Math.Clamp(Math.Min(table.PadLeft,column.Left-room.X-(free ? spare : 0)),0,1584), right = Math.Clamp(Math.Min(table.PadRight,room.R-column.Right-(ends ? 0 : spare)),0,1584);
            if (column.Most < room.R-right) right = Math.Max(0,room.R-(column.Right+column.Most)/2);
            // Around the middle of the cell there is as much room on both sides.
            if (column.Sets.TrueForAll(s => s.Passage.Alignment == PdfTextAlignment.Center) && Math.Abs(column.Left+column.Right-room.X-room.R) < 3) left = right = Math.Min(left,right);
            Settle(column,(room.X+left+room.R-right)/2,1.5);
            var (stands,over,under) = Standing(cell.Stands,column,room.Y,room.T);
            if (over+under+column.Bottom-column.Top > room.T-room.Y) (stands,over,under) = ("t",Math.Max(0,room.T-room.Y-(column.Bottom-column.Top)-.05),0);
            body = new(A+"txBody",new XElement(A+"bodyPr"),new XElement(A+"lstStyle"),Paragraphs(column.Sets,room.X+left,room.R-right));
            look.Add(Own("marL",Emu(left)),Own("marR",Emu(right)),Own("marT",Emu(over)),Own("marB",Emu(under)),stands != "t" ? Own("anchor",stands) : null);
        }
        if (cell?.Ground is uint ground) look.Add(new XElement(A+"solidFill",new XElement(A+"srgbClr",Own("val",Hex(ground)))));
        else look.Add(new XElement(A+"noFill"));
        box.Add(body,look);
    }

    // All the paragraphs of a cell. They share its edges, whatever their lines do, and must not be higher than it is.
    Column One(List<FlowPassage> passages,(double X,double Y,double R,double T) room)
    {
        var column = new Column();
        foreach (var passage in passages)
        {
            var set = Measured(passage);
            double from = column.Sets.Count == 0 ? room.Y : column.Sets[^1].Bottom;
            if (set.Top < from && Single(passage)) set = Closer(set,set.First-from);
            set = set with { Before = column.Sets.Count == 0 ? 0 : Math.Max(0,set.Top-from) };
            var (left,right,most) = Edges(passage);
            (column.Left,column.Right) = (Math.Min(column.Left,left),Math.Max(column.Right,right));
            if (most > column.Right) column.Most = Math.Min(column.Most,most);
            column.Sets.Add(set);
        }
        double high = column.Sets.Sum(s => s.Above+s.Below+s.Before)+column.Sets.Sum(s => s.Last-s.First), free = room.T-room.Y;
        if (high > free-.1)
            for (int i = 0; i < column.Sets.Count; i++) column.Sets[i] = column.Sets[i] with { Share = Whole(column.Sets[i].Share*Math.Max(.1,(free-.1)/high)), Before = column.Sets[i].Before*Math.Max(0,(free-.1)/high) };
        return column;
    }
}
