using System.Globalization;
using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Pdf;

/// <summary>What is written on a page: its letters, the lines they stand in, and the paragraphs these lines make. A PDF file only
/// says where each letter stands. The rest is concluded from their places, from the lines and boxes between them, and from the tags
/// of the document, if it has some.</summary>
sealed class PageReading
{
    /// <summary>How a letter looks.</summary>
    internal sealed record Style(PdfFont? Font,double Size,uint Color,bool Bold,bool Italic);

    /// <summary>A letter, or a few of them that the font shows with a single sign.</summary>
    internal sealed class Letter(ContentTrace.TextMark mark,int index,int start,int end,string text)
    {
        internal readonly ContentTrace.TextMark Mark = mark;
        /// <summary>Its number in the string.</summary>
        internal readonly int Index = index;
        /// <summary>What it stands for in the text of the page.</summary>
        internal readonly int Start = start, End = end;
        internal string Text = text;
        /// <summary>What the file says about it. In words that are read from right to left the other bracket of a pair can be meant.</summary>
        internal readonly string Named = text;
        /// <summary>Where the pen stands, and the direction of the line.</summary>
        internal double X, Y, DirX, DirY;
        /// <summary>How far the letter itself reaches, and how far the pen moves for it.</summary>
        internal double Advance, Step;
        /// <summary>How far an em of its font goes along the line, against it for one that is written backwards.</summary>
        internal double Em;
        internal double Size, Above, Below;
        internal bool Blank;
        internal Style Style = null!;
        internal Line Line = null!;
        /// <summary>The same letter once more at the same place, or directly beside it.</summary>
        internal List<(ContentTrace.TextMark Text,int Index)>? Twins;
        /// <summary>What it is there for, if it is no letter.</summary>
        internal Inset? Inset;

        internal ContentTrace.Letter Traced => Mark.Letters[Index];
        internal double Along => Line.Along(X,Y);
        internal double From => Along+Math.Min(0,Advance);
        internal double To => Along+Math.Max(0,Advance);
    }

    /// <summary>Something that stands in a line like a single letter although it consists of several of them, as a formula does.</summary>
    /// <param name="Marks">The lines that belong to it.</param>
    /// <param name="Level">The height of the line on which it stands, from the top of the page.</param>
    internal sealed record Inset(IReadOnlyList<Letter> Letters,IReadOnlyList<ContentTrace.PathMark> Marks,(double X,double Y,double R,double T) Box,double Level,double Size)
    {
        internal string Text { get; init; } = "";
        /// <summary>The field of a form that it is.</summary>
        internal FlowField? Field { get; init; }
        /// <summary>What a formula consists of, if there is no doubt about it.</summary>
        internal List<FlowMath>? Tree { get; init; }
    }

    /// <summary>Letters beside each other. The direction is the one in which they follow each other, the numbers are distances
    /// along it and across it, upwards.</summary>
    internal sealed class Line(double x,double y)
    {
        internal readonly double X = x, Y = y;
        /// <summary>From one end of the line to the other.</summary>
        internal readonly List<Letter> Letters = [];
        internal double From = double.PositiveInfinity, To = double.NegativeInfinity, Level, Above, Below, Size;
        /// <summary>How much further something in it reaches above and below than its letters do.</summary>
        internal double Rise, Drop;
        /// <summary>Whether its letters have been written in several goes, each into the gaps of the one before.</summary>
        internal bool Mixed;
        /// <summary>Whether it is read from its end to its beginning, apart from words of other scripts.</summary>
        internal bool Backwards;
        internal Paragraph Owner = null!;
        internal int Order;

        internal double Along(double x,double y) => x*X+y*Y;
        internal double Across(double x,double y) => x*Y-y*X;
        internal (double X,double Y) At(double along,double across) => (along*X+across*Y,along*Y-across*X);

        /// <summary>The letters in the order in which they are read.</summary>
        internal IReadOnlyList<Letter> Read => Logical ?? Letters;
        /// <summary>This order for a line with words that are read from right to left, and what a space stands before there that has no letter of its own.</summary>
        internal List<Letter>? Logical;
        internal HashSet<Letter>? Gaps;

        internal PdfQuad Area(double from,double to)
        {
            PdfPoint Corner(double along,double across) => At(along,across) is var (x,y) ? new(x,y) : default;
            return new(Corner(from,Level+Above),Corner(to,Level+Above),Corner(from,Level+Below),Corner(to,Level+Below));
        }

        internal (double X,double Y,double R,double T) Box => ContentTrace.Mapped(new(X,Y,Y,-X,0,0),(From,Level+Below,To,Level+Above));
    }

    /// <summary>Lines that belong together.</summary>
    internal sealed class Paragraph
    {
        internal readonly List<Line> Lines = [];
        internal PdfTextAlignment Alignment;
        /// <summary>Where the lines begin, apart from the first one, and how far they could go.</summary>
        internal double Left, Right;
        /// <summary>The distance of the lines.</summary>
        internal double Step;
        /// <summary>The paragraph that stands directly below.</summary>
        internal Paragraph? Below;
        /// <summary>Whether it is a part of a table or stands in a box of its own.</summary>
        internal bool Cell;
        /// <summary>Whether its lines begin at different places, for example beside a picture.</summary>
        internal bool Uneven;
        /// <summary>The paragraph, heading or cell of the tags it is.</summary>
        internal Dict? Element;
        internal int Order;
    }

    /// <summary>A thin line, or the side of a box.</summary>
    internal sealed record Rule(ContentTrace.PathMark Mark,(double X,double Y,double R,double T) Box,bool Side)
    {
        /// <summary>The dashes and dots of a line, if each of them is drawn by itself.</summary>
        internal List<Rule>? Pieces { get; init; }
    }

    readonly double width, height;
    readonly PlaceIndex<Rule> rules;
    readonly ContentTags? tags;
    readonly Dict page;
    readonly CancellationToken token;
    /// <summary>Whether what stands in different cells of a table is kept apart even where the distance between them is that of words.</summary>
    readonly bool cells;

    internal string Text { get; }
    /// <summary>In the order in which they are drawn.</summary>
    internal List<Letter> Letters { get; } = [];
    internal List<Line> Lines { get; private set; } = [];
    internal List<Paragraph> Paragraphs { get; } = [];
    internal ContentTags? Tags => tags;

    /// <param name="insets">Letters and lines that count as one.</param>
    internal PageReading(string text,TextRangeMap map,ContentTrace trace,PdfPage view,ContentTags? tags,CancellationToken token,IReadOnlyList<Inset>? insets = null,bool cells = false)
    {
        (Text,width,height,page,this.tags,this.token,this.cells) = (text,view.Width,view.Height,view.Page,tags,token,cells);
        (rules,pictures) = (new(width,height),new(width,height));
        var ruled = (trace.Rules ?? []).Select(r => r.Mark).ToHashSet();
        foreach (var run in trace.Runs)
            if (!PageSight.Apart(run))
                foreach (var mark in run.Marks)
                {
                    if (mark.Hidden || mark.Look?.Blank == true) continue;
                    (double X,double Y,double R,double T)? box = mark switch
                    {
                        ContentTrace.ImageMark image => ContentTrace.Mapped(image.Ctm,(0,0,1,1)), ContentTrace.ShadingMark { Pattern:null } shading => shading.Clip,
                        ContentTrace.PathMark { Unpainted:false } path when !ruled.Contains(path) => ContentTrace.Mapped(path.Ctm,path.Box), _ => null
                    };
                    if (box is { } whole && ContentTrace.Common(whole,mark.Look?.Clip ?? (0,0,width,height)) is var seen && seen.R > seen.X && seen.T > seen.Y) pictures.Add(seen,seen);
                }
        var within = (insets ?? []).SelectMany(i => i.Marks).ToHashSet();
        foreach (var rule in Lined((trace.Rules ?? []).Where(r => !r.Mark.Hidden && r.Mark.Look?.Blank != true && !within.Contains(r.Mark))))
            if (ContentTrace.Common(rule.Box,rule.Mark.Look?.Clip ?? rule.Box) is var seen && seen.R >= seen.X && seen.T >= seen.Y)
            {
                rules.Add(Wider(seen),rule);
                drawings.Add(rule);
            }
        Gather(map);
        if (insets != null) Replace(insets);
        MakeLines();
        Join();
        foreach (var line in Lines) Settle(line);
        MakeParagraphs();
    }

    static (double X,double Y,double R,double T) Wider((double X,double Y,double R,double T) box) => (box.X-.01,box.Y-.01,box.R+.01,box.T+.01);

    // Some programs draw each dash of a line as a box.
    static List<Rule> Lined(IEnumerable<Rule> all)
    {
        const double same = .15, wide = 12, thin = 3, apart = 8;
        var result = all.ToList();
        foreach (bool flat in new[] { true,false })
        {
            var open = new Dictionary<(bool,uint?,int),List<List<Rule>>>();
            var lines = new List<List<Rule>>();
            // The last dash of a line can be so short that it is higher than wide.
            foreach (var (rule,box) in result.Where(r => !r.Side && r.Pieces == null).Select(r => (Rule:r,Box:Turned(r,flat)))
                .Where(r => r.Box is var (x,y,to,t) && t-y < thin && to-x < wide && (to-x >= t-y || t-y < 1)).OrderBy(r => r.Box.X))
            {
                var (fill,color,level) = (rule.Mark.Fill,(rule.Mark.Fill ? rule.Mark.Fills : rule.Mark.Strokes)?.Color,(int)Math.Round(box.Y));
                List<Rule>? line = null;
                for (int i = -1; i <= 1 && line == null; i++)
                    line = open.GetValueOrDefault((fill,color,level+i))?.FindLast(l => Turned(l[0],flat) is var a && Turned(l[^1],flat) is var b &&
                        Math.Abs(a.Y-box.Y) < same && Math.Abs(a.T-box.T) < same && box.X-b.R is > 0 and < apart);
                if (line == null)
                {
                    lines.Add(line = []);
                    if (!open.TryGetValue((fill,color,level),out var list)) open[(fill,color,level)] = list = [];
                    // Those that have ended long ago are not needed any more.
                    if (list.Count > 50) list.RemoveAt(0);
                    list.Add(line);
                }
                line.Add(rule);
            }
            var pieces = new HashSet<Rule>(ReferenceEqualityComparer.Instance);
            foreach (var line in lines)
            {
                if (line.Count < 3) continue;
                var box = line[0].Box;
                foreach (var piece in line) box = ContentTrace.Union(box,piece.Box);
                pieces.UnionWith(line);
                result.Add(new(line[0].Mark,box,false) { Pieces = line });
            }
            if (pieces.Count != 0) result.RemoveAll(pieces.Contains);
        }
        return result;

        static (double X,double Y,double R,double T) Turned(Rule rule,bool flat) => rule.Box is var (x,y,r,t) && flat ? (x,y,r,t) : (rule.Box.Y,rule.Box.X,rule.Box.T,rule.Box.R);
    }

    /// <summary>The line of which something that a path draws is a dash.</summary>
    internal Rule? Whole(ContentTrace.PathMark mark,(double X,double Y,double R,double T) box)
    {
        if (dashed == null)
        {
            dashed = [];
            foreach (var rule in drawings)
                foreach (var piece in (rule.Pieces ?? []).Select(p => p.Mark).Distinct())
                {
                    if (!dashed.TryGetValue(piece,out var list)) dashed[piece] = list = [];
                    list.Add(rule);
                }
        }
        return dashed.GetValueOrDefault(mark)?.Find(r => r.Pieces!.Exists(p => p.Mark == mark && Math.Abs(p.Box.X-box.X)+Math.Abs(p.Box.Y-box.Y) < .1));
    }

    Dictionary<ContentTrace.PathMark,List<Rule>>? dashed;

    void Gather(TextRangeMap map)
    {
        var styles = new Dictionary<Style,Style>();
        foreach (var cell in map.Cells)
        {
            if (cell.Source is not var (mark,index)) continue;
            var traced = mark.Letters[index];
            double length = double.Hypot(traced.Place.A,traced.Place.B);
            var style = new Style(mark.Font,Math.Round(cell.Size,2),Color(mark),Bold(mark),Italic(mark));
            if (!styles.TryGetValue(style,out var known)) styles[style] = known = style;
            // The place of a letter counts in units of its own size, the way of the pen in thousandths of the size of the font.
            double unit = mark.Size == 0 ? 0 : (mark.Font?.Vertical == true ? CharacterProperties.Height(traced.Place) : length)*Math.Sign(mark.Size);
            // Word names the dots that it draws beside an Arabic ligature after whatever comes behind it, which can be a space.
            string text = traced is { Text:" ", Width:< .001, Ink:not null } ? "" : traced.Text;
            Letters.Add(new(mark,index,cell.Start,cell.End,text)
            {
                X = cell.At.X, Y = cell.At.Y, DirX = cell.X, DirY = cell.Y, Advance = cell.Advance, Step = -traced.Back/1000*unit, Em = unit,
                Size = cell.Size, Above = cell.Above, Below = cell.Below, Style = known,
                Blank = text.Length == 0 ? traced.Ink == null : string.IsNullOrWhiteSpace(text)
            });
        }
        foreach (var (cell,mark,index) in map.Twins)
            if (cell < Letters.Count) (Letters[cell].Twins ??= []).Add((mark,index));
        copies = LetterCopies.Merge(Letters);
    }

    void Replace(IReadOnlyList<Inset> insets)
    {
        var parts = new Dictionary<(ContentTrace.TextMark,int),Inset>();
        foreach (var inset in insets)
            foreach (var letter in inset.Letters) parts[(letter.Mark,letter.Index)] = inset;
        var known = new HashSet<Inset>(ReferenceEqualityComparer.Instance);
        for (int i = 0; i < Letters.Count; i++)
        {
            var letter = Letters[i];
            if (!parts.TryGetValue((letter.Mark,letter.Index),out var inset) || !known.Add(inset)) continue;
            var (x,_,r,_) = inset.Box;
            var like = inset.Letters.Where(l => l.Size > .85*inset.Size).GroupBy(l => l.Style).MaxBy(g => g.Count())?.Key ?? letter.Style;
            Letters[i] = new(letter.Mark,letter.Index,letter.Start,letter.End,"\ufffc")
            {
                X = x, Y = inset.Level, DirX = 1, DirY = 0, Advance = r-x, Step = r-x, Em = inset.Size, Size = inset.Size, Above = .9*inset.Size, Below = -.2*inset.Size, Style = like, Inset = inset
            };
        }
        // The spaces between them go as well.
        Letters.RemoveAll(l => l.Inset == null && (parts.ContainsKey((l.Mark,l.Index)) || l.Blank && insets.Any(i => l.X+l.Advance/2 is var x && x > i.Box.X && x < i.Box.R && l.Y > i.Box.Y && l.Y < i.Box.T+.3*l.Size)));
    }

    List<(int Start,int End,int By)> copies = [];

    /// <summary>A part of the text of the page, or what lies above it if that is only a copy.</summary>
    internal PdfTextRange Seen(PdfTextRange range)
    {
        foreach (var (start,end,by) in copies)
            if (range.Start >= start && range.End <= end) range = range with { Start = range.Start+by };
        return range;
    }

    static uint Color(ContentTrace.TextMark mark) => ((mark.Mode & 3) == 1 ? mark.Strokes : mark.Fills)?.Color ?? 0xff000000;

    // Many programs make letters bold with a line around them, and slanted by a matrix.
    static bool Bold(ContentTrace.TextMark mark) => mark.Font?.Bold == true ||
        (mark.Mode & 3) == 2 && mark.Fills?.Color == mark.Strokes?.Color && mark.Pen > 0;

    static bool Italic(ContentTrace.TextMark mark)
    {
        if (mark.Font?.Slanted == true) return true;
        var m = mark.Ctm.Then(mark.Text);
        double across = m.A*m.C+m.B*m.D, size = Math.Abs(m.A*m.D-m.B*m.C);
        return size > 0 && Math.Abs(across)/size is > .1 and < 1;
    }

    // Lines.

    void MakeLines()
    {
        Line? line = null;
        Letter? before = null;
        foreach (var letter in Letters)
        {
            if (line == null || !Continues(line,before!,letter) || cells && Foreign(before!,letter)) Lines.Add(line = new(letter.DirX,letter.DirY));
            Add(line,letter);
            before = letter;
        }
        // 14.8.2.5.3. A line between two words, as tables have them, separates more than a space.
        if (rules.Count == 0) return;
        for (int i = 0; i < Lines.Count; i++)
            if (Divided(Lines[i]) is { } rest) Lines.Insert(i+1,rest);
    }

    // Whether two letters beside each other are parts of different cells. The tags tell it, or the box in which a program has drawn the text of a cell,
    // or the distance, if there is no space between them.
    bool Foreign(Letter a,Letter b)
    {
        if (a.Mark == b.Mark) return false;
        double size = Math.Min(a.Size,b.Size), end = a.To, begin = a.Line.Along(b.X,b.Y)+Math.Min(0,b.Advance);
        if (tags != null && Element(a) is { } one && Element(b) is { } other)
            return one != other && (CellOf(one) != CellOf(other) || begin-end > .1*size || begin < a.From);
        if (a.DirX > .9998 && a.Mark.Look is { } left && b.Mark.Look is { } right && left.Clip != right.Clip)
        {
            // A text that is too long for its cell is cut off there, and what follows it can stand upon its end.
            if (a.From > left.Clip.R-.5 || begin+Math.Abs(b.Advance) < right.Clip.X+.5) return true;
            double from = Math.Min(end,left.Clip.R), to = Math.Max(begin,right.Clip.X);
            (from,to) = (Math.Min(from,to)-.5,Math.Max(from,to)+.5);
            if (left.Clip.R > from && left.Clip.R < to || right.Clip.X > from && right.Clip.X < to) return true;
        }
        return !a.Blank && !b.Blank && begin-end > (a.Mark.Object != b.Mark.Object && !(spread ??= Spread()) ? .19 : .42)*size;
    }

    bool? spread;

    // Whether the program places each word for itself and writes no spaces. Few cells begin with a small letter.
    bool Spread()
    {
        int moves = 0, small = 0;
        for (int i = 1; i < Letters.Count; i++)
        {
            var (a,b) = (Letters[i-1],Letters[i]);
            if (a.Blank || b.Blank || a.Mark == b.Mark || a.Mark.Object == b.Mark.Object || a.DirX*b.DirX+a.DirY*b.DirY < .9998) continue;
            double gap = (b.X-a.X)*a.DirX+(b.Y-a.Y)*a.DirY-a.Advance;
            if (Math.Abs((b.Y-a.Y)*a.DirX-(b.X-a.X)*a.DirY) > .1*a.Size || gap < .12*a.Size || gap > .6*a.Size) continue;
            moves++;
            if (b.Text is [var first,..] && char.IsLower(first)) small++;
        }
        return small > 5 && small > .3*moves;
    }

    /// <summary>14.8.4.8.3. The cell of a table that an element belongs to, if the document says it. A note at the foot of the page has its place where its sign stands, but it is not in the cell.</summary>
    Dict? CellOf(Dict element) => tags!.Around(element,"TD","TH","Note","FENote") is { } cell && tags.Role(cell) is "TD" or "TH" ? cell : null;

    /// <summary>The element with some role that something on the page belongs to, if the document has one.</summary>
    internal Dict? Around(ContentTrace.Mark mark,string role) => tags?.Element(mark.Within,page) is { } element ? tags.Around(element,role) : null;

    /// <summary>The sheet of a workbook that the page shows, if the program that printed it says so.</summary>
    /// <param name="marks">What it shows beside its text.</param>
    internal object? Worksheet(IEnumerable<ContentTrace.Mark> marks)
    {
        if (tags == null) return null;
        foreach (var mark in Paragraphs.SelectMany(p => p.Lines).Take(200).Select(l => l.Letters.Find(l => !l.Blank)?.Mark).Concat(marks))
            if (mark != null && tags.Element(mark.Within,page) is { } element && tags.Within(element,"Worksheet") is { } sheet) return sheet;
        return null;
    }

    /// <summary>The cell of a table that a line belongs to, if the document says it.</summary>
    internal Dict? CellOf(Line line) => tags != null && line.Letters.Find(l => !l.Blank) is { } letter && tags.Element(letter.Mark.Within,page) is { } element ? CellOf(element) : null;

    /// <summary>Whether the document says that a line stands in the row of a table right below that of another one.</summary>
    internal bool Follows(Line above,Line below) => CellOf(above) is { } one && CellOf(below) is { } other && tags!.Around(one,"TR") is { } row && tags.Around(other,"TR") is { } next && tags.Next(row) == next;

    /// <summary>The table that a line belongs to, if the document says it.</summary>
    internal Dict? TableOf(Line line) => CellOf(line) is { } cell ? tags!.Around(cell,"Table") : null;

    static void Add(Line line,Letter letter)
    {
        double level = line.Across(letter.X,letter.Y);
        // The largest letters say where the line is. A small one can stand above it or below. Brackets are as high as what they hold.
        bool bracket = Bracket(letter), first = line.Letters.Count != 0 && !bracket && !letter.Blank && line.Letters.TrueForAll(l => l.Blank || Bracket(l));
        if (first ? letter.Size < line.Size*.95 || letter.Size > line.Size*1.05 : letter.Size > line.Size*1.05 && !(bracket && line.Letters.Exists(l => !l.Blank && !Bracket(l))))
        {
            (line.Above,line.Below) = (line.Above+line.Level-level,line.Below+line.Level-level);
            (line.Level,line.Size) = (level,letter.Size);
        }
        if (line.Letters.Count == 0) (line.Above,line.Below) = (letter.Above,letter.Below);
        else if (!letter.Blank) (line.Above,line.Below) = (Math.Max(line.Above,level-line.Level+letter.Above),Math.Min(line.Below,level-line.Level+letter.Below));
        line.Letters.Add(letter);
        letter.Line = line;
        (line.From,line.To) = (Math.Min(line.From,letter.From),Math.Max(line.To,letter.To));
    }

    /// <summary>The signs of sums, products, integrals and others that are larger than the letters beside them.</summary>
    internal static bool Operator(char sign) => sign is '\u2211' or '\u220f' or '\u2210' or >= '\u222b' and <= '\u2233' or >= '\u22c0' and <= '\u22c3' or >= '\u2a00' and <= '\u2a11' or '\uf0e5' or '\uf0d5' or '\uf0f2';

    /// <summary>Whether a letter does not tell how large the text of its line is.</summary>
    internal static bool Large(Letter letter) => Bracket(letter) || letter.Text is [var sign] && Operator(sign);

    /// <summary>Whether a letter is a bracket, or a part of a tall one.</summary>
    internal static bool Bracket(Letter letter)
    {
        if (letter.Text is not [var sign]) return false;
        // The numbers of the font Symbol, from programs that give no other ones.
        if (sign is >= '\uf020' and <= '\uf07e') sign -= '\uf000';
        return sign is '(' or ')' or '[' or ']' or '{' or '}' or '|' or >= '\u239b' and <= '\u23b3' or >= '\u2308' and <= '\u230b' or >= '\u27e6' and <= '\u27ef' or >= '\uf0e6' and <= '\uf0fe' or >= '\uf8e6' and <= '\uf8fe';
    }

    static bool Parallel(Line a,double x,double y) => a.X*x+a.Y*y > .9998;

    static bool Continues(Line line,Letter before,Letter next)
    {
        if (!Parallel(line,next.DirX,next.DirY)) return false;
        double size = Math.Max(line.Size,next.Size), at = line.Along(next.X,next.Y), from = at+Math.Min(0,next.Advance), to = at+Math.Max(0,next.Advance), up = line.Across(next.X,next.Y)-line.Level;
        if (Initial(line.Size,next.Size) || Math.Abs(up) > .5*size && !Raised(line.Size,next.Size,up)) return false;
        // What goes back is written over something, or is a word to the left of one that is read before it.
        return from-line.To < 1.5*size && line.From-to < 1.5*size && at > before.Along-1.5*size;
    }

    // Whether letters stand above a line, or below it, as an exponent or an index does.
    static bool Raised(double size,double small,double up) => small < .85*size && small > .4*size && up > -.45*size && up < (small < .56*size ? .82 : .7)*size;

    // Whether one of two sizes is that of a letter beside which several lines of the other one have room.
    static bool Initial(double a,double b) => Math.Min(a,b) <= .4*Math.Max(a,b);

    Line? Divided(Line line)
    {
        if (Math.Abs(line.X) < .9998 || line.Letters.Count < 2) return null;
        for (int i = 1; i < line.Letters.Count; i++)
        {
            var (a,b) = (line.Letters[i-1],line.Letters[i]);
            if (b.From-a.To < .1*line.Size && !b.Blank) continue;
            var (x,y) = line.At(a.To,line.Level);
            var (r,t) = line.At(Math.Max(b.From,a.To+.1),line.Level+.3*line.Size);
            if (!Crossed((Math.Min(x,r),Math.Min(y,t),Math.Max(x,r),Math.Max(y,t)),upright:true)) continue;
            var rest = new Line(line.X,line.Y);
            var all = line.Letters.ToArray();
            line.Letters.Clear();
            (line.From,line.To,line.Size,line.Above,line.Below,line.Level) = (double.PositiveInfinity,double.NegativeInfinity,0,0,0,0);
            for (int k = 0; k < all.Length; k++) Add(k < i ? line : rest,all[k]);
            return rest;
        }
        return null;
    }

    /// <summary>Whether a line that goes upright, or across, passes through a box from one side to the other.</summary>
    bool Crossed((double X,double Y,double R,double T) box,bool upright)
    {
        foreach (var rule in rules.Near(Wider(box)))
        {
            var (x,y,r,t) = rule.Box;
            if (upright ? r-x < 3 && t-y > r-x && y <= box.Y+.5 && t >= box.T-.5 : t-y < 3 && r-x > t-y && x <= box.X+.5 && r >= box.R-.5) return true;
        }
        return false;
    }

    // Many programs do not draw a line from one end to the other.
    void Join()
    {
        Interlace();
        Attach();
        if (Interlace()) Attach();
        Lines.RemoveAll(l => l.Letters.Count == 0);
        Insert();
        // Spaces alone are no line.
        Lines.RemoveAll(l => l.Letters.All(c => c.Blank));
        Stretch();
        Lines = Lines.OrderBy(l => l.Letters.Min(c => c.Start)).ToList();
        for (int i = 0; i < Lines.Count; i++) Lines[i].Order = i;
    }

    // Some programs write the signs of a formula first, and the letters between them in another font behind that.
    bool Interlace()
    {
        bool any = false;
        foreach (var group in Lines.Where(l => l.Letters.Count != 0 && l.Letters.Count < 200).GroupBy(l => (Math.Round(l.X*200),Math.Round(l.Y*200))).Where(g => g.Count() > 1).ToArray())
        {
            token.ThrowIfCancellationRequested();
            var sorted = group.OrderByDescending(l => l.Level).ToList();
            for (int i = 0; i < sorted.Count; i++)
                for (int k = i+1; k < sorted.Count; k++)
                {
                    var (a,b) = (sorted[i],sorted[k]);
                    if (a.Level-b.Level > .1*Math.Max(a.Size,b.Size)) break;
                    if (a.From >= b.To || b.From >= a.To || Math.Max(a.Size,b.Size) > 1.7*Math.Min(a.Size,b.Size) || !Filled(a,b)) continue;
                    Unite(a,b);
                    a.Mixed = any = true;
                    sorted.RemoveAt(k);
                    k = i;
                }
        }
        if (any) Lines.RemoveAll(l => l.Letters.Count == 0);
        return any;

        // Whether the letters of one line stand in the gaps of the other, and leave no wide ones there.
        static bool Filled(Line a,Line b)
        {
            Letter? before = null;
            int turns = 0;
            double size = Math.Min(a.Size,b.Size);
            foreach (var letter in a.Letters.Concat(b.Letters).Where(l => !l.Blank).OrderBy(l => l.From))
            {
                if (before != null && before.Line != letter.Line)
                {
                    if (letter.From-before.To is < 0 and var over && over < -.25*size || letter.From-before.To > .6*size) return false;
                    turns++;
                }
                before = letter;
            }
            return turns > 1;
        }
    }

    void Attach()
    {
        foreach (var group in Lines.GroupBy(l => (Math.Round(l.X*200),Math.Round(l.Y*200))).Where(g => g.Count() > 1).ToArray())
        {
            token.ThrowIfCancellationRequested();
            var open = new List<Line>();
            foreach (var line in group.OrderBy(l => l.From))
            {
                Line? best = null;
                double least = double.MaxValue;
                for (int i = open.Count-1; i >= 0; i--)
                {
                    var other = open[i];
                    double size = Math.Max(other.Size,line.Size), gap = line.From-other.To;
                    if (gap > 4*size+100)
                    {
                        // Nothing that comes later is nearer to it.
                        if (gap > 400) open.RemoveAt(i);
                        continue;
                    }
                    if (Math.Abs(other.Level-line.Level) > .35*size && !(gap < .35*size && (Few(line) && Raised(other.Size,line.Size,line.Level-other.Level) || Few(other) && Raised(line.Size,other.Size,other.Level-line.Level))) ||
                        gap < -.3*size || gap > .6*size || Math.Abs(gap) >= least || Initial(other.Size,line.Size) || cells && Foreign(other.Letters.MaxBy(l => l.To)!,line.Letters.MinBy(l => l.From)!)) continue;
                    if (gap > .1*size && Math.Abs(line.X) > .9998)
                    {
                        var (x,y) = line.At(other.To,line.Level);
                        var (r,t) = line.At(line.From,line.Level+.3*size);
                        if (Crossed((Math.Min(x,r),Math.Min(y,t),Math.Max(x,r),Math.Max(y,t)),upright:true)) continue;
                    }
                    (best,least) = (other,Math.Abs(gap));
                }
                if (best == null)
                {
                    open.Add(line);
                    continue;
                }
                Unite(best,line);
            }
        }
    }

    // The words of a line that goes from edge to edge can be far from each other. The distance is the same everywhere then, a line above or below ends at the
    // same place, and its words do not stand below those of this one, as those of a table do.
    void Stretch()
    {
        foreach (var group in Lines.GroupBy(l => (Math.Round(l.X*200),Math.Round(l.Y*200))).Where(g => g.Count() > 3).ToArray())
        {
            var rows = new List<List<Line>>();
            foreach (var line in group.OrderByDescending(l => l.Level))
                if (rows.Count != 0 && rows[^1][0].Level-line.Level < .1*line.Size) rows[^1].Add(line);
                else rows.Add([line]);
            var runs = new List<(int Row,List<Line> Words,double From,double To)>();
            for (int r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                if (row.Count < 3) continue;
                row.Sort((a,b) => a.From.CompareTo(b.From));
                for (int i = 0; i+2 < row.Count; i++)
                {
                    int last = i+1;
                    double size = row[i].Size, gap = row[last].From-row[i].To, near = .015*size+.12;
                    if (gap <= (cells ? .19 : .6)*size || gap > (cells ? 2 : 40)*size) continue;
                    while (last+1 < row.Count && Math.Abs(row[last+1].From-row[last].To-gap) <= near && Math.Abs(row[last+1].Size-size) < .05*size) last++;
                    if (last > i+1 && Math.Abs(row[i+1].Size-size) < .05*size) runs.Add((r,row[i..(last+1)],row[i].From,row[last].To));
                    i = last-1;
                }
            }
            foreach (var (r,words,from,to) in runs)
            {
                token.ThrowIfCancellationRequested();
                double size = words[0].Size;
                bool full = false, table = false;
                foreach (int way in new[] { -1,1 })
                    for (int k = r+way, seen = 0; k >= 0 && k < rows.Count && seen < 1 && Math.Abs(rows[k][0].Level-words[0].Level) < 2.4*size; k += way)
                    {
                        var other = rows[k].FindAll(l => l.To > from-.5 && l.From < to+.5 && l.Letters.Count != 0);
                        if (other.Count == 0) continue;
                        seen++;
                        // One line without gaps, or another one like this.
                        full |= (other.Count == 1 || runs.Exists(o => o.Row == k && Math.Abs(o.To-to) < .6)) && Math.Abs(other.Max(l => l.To)-to) < .6 && other.Min(l => l.From) < from+3*size && other.Min(l => l.From) > from-4*size;
                        table |= words.Skip(1).SkipLast(1).Any(w => other.Exists(o => o.From > from+1 && Math.Abs(o.From-w.From) < .4 || o.To < to-1 && Math.Abs(o.To-w.To) < .4));
                    }
                if (!full || table) continue;
                foreach (var word in words.Skip(1)) Unite(words[0],word);
            }
        }
        Lines.RemoveAll(l => l.Letters.Count == 0);
    }

    static bool Few(Line line) => line.Letters.Count < (line.Mixed ? 40 : 10);

    // A space that has been written before a gap stands in the way of what fills it.
    static void Unite(Line line,Line other)
    {
        var (from,to) = (double.MaxValue,double.MinValue);
        foreach (var letter in other.Letters)
            if (!letter.Blank) (from,to) = (Math.Min(from,letter.From),Math.Max(to,letter.To));
        double near = .1*other.Size;
        line.Letters.RemoveAll(c => c.Blank && c.To > from+near && c.From < to-near);
        foreach (var letter in other.Letters) Add(line,letter);
        other.Letters.Clear();
    }

    // Many programs write the exponents and the indices of a line after everything else and leave a gap for them.
    void Insert()
    {
        var small = Lines.Where(l => Few(l) && l.Letters.Exists(c => !c.Blank)).ToArray();
        if (small.Length == 0 || small.Length == Lines.Count && Lines.Count < 2) return;
        var index = new PlaceIndex<Line>(width,height);
        foreach (var line in Lines)
            if (line.Letters.Count(c => !c.Blank) > 1) index.Add(line.Box,line);
        foreach (var line in small)
        {
            token.ThrowIfCancellationRequested();
            double from = line.Letters.Where(c => !c.Blank).Min(c => c.From), to = line.Letters.Where(c => !c.Blank).Max(c => c.To);
            if (line.Letters.TrueForAll(c => c.Blank || Floats(c)))
            {
                // Marks stand as far above their letters as these need it, few of them below.
                bool low = line.Letters.Exists(c => c.Text is "\u0650" or "\u064d");
                if (index.Near(Wider(line.Box)).Where(o => o != line && Parallel(line,o.X,o.Y) && Math.Abs(o.Level-line.Level) < o.Size && o.Letters.Exists(c => !c.Blank && c.From-.1*c.Size < to && c.To+.1*c.Size > from))
                    .MinBy(o => line.Level-o.Level is var up && up < 0 && !low ? -3*up : Math.Abs(up)) is { } home) Unite(home,line);
                continue;
            }
            foreach (var other in index.Near(Wider(line.Box)))
            {
                if (other == line || other.Letters.Count == 0 || !Parallel(line,other.X,other.Y) || !Raised(other.Size,line.Size,line.Level-other.Level)) continue;
                double near = .15*other.Size;
                var before = other.Letters.Where(c => !c.Blank && c.From < from).MaxBy(c => c.From);
                var after = other.Letters.Where(c => !c.Blank && c.From >= from).MinBy(c => c.From);
                if (before == null || after == null || from-before.To < -near || from-before.To > .35*other.Size || after.From-to < -near) continue;
                Unite(other,line);
                break;
            }
        }
        Lines.RemoveAll(l => l.Letters.Count == 0);
    }

    void Settle(Line line)
    {
        line.Letters.Sort((a,b) => a.Along != b.Along ? a.Along.CompareTo(b.Along) : a.Start.CompareTo(b.Start));
        // What comes behind the last letter does not show.
        int first = line.Letters.FindIndex(l => !l.Blank), last = line.Letters.FindLastIndex(l => !l.Blank);
        (line.From,line.To) = (line.Letters[first].From,line.Letters.Skip(first).Take(last-first+1).Max(l => l.To));
        // Word ends a paragraph with a space, which can be larger than the text.
        line.Size = line.Letters.Max(l => l.Blank || Large(l) ? 0 : l.Size);
        if (line.Size == 0) line.Size = line.Letters.Max(l => l.Blank ? 0 : l.Size);
        foreach (var letter in line.Letters)
            if (letter.Inset is { } inset) (line.Rise,line.Drop) = (Math.Max(line.Rise,inset.Level-inset.Box.Y-.9*line.Size),Math.Max(line.Drop,inset.Box.T-inset.Level-.25*line.Size));
        foreach (var letter in line.Letters) letter.Text = letter.Named;
        if (line.Letters.Exists(l => l.Text.Length != 0 && TextEdit.Backwards(l.Text[0]))) Turn(line);
    }

    // UAX #9. Many programs draw words that are read from right to left with their last letter first. The rules that lead from what is
    // written to its places on the line lead back as well.
    void Turn(Line line)
    {
        var parts = new List<Letter?>();
        var said = new StringBuilder();
        Letter? before = null;
        // From here on each bracket is the one that it looks like.
        foreach (var letter in line.Letters)
            if (letter.Inset == null && letter.Traced.Leans < 0) letter.Text = FreeSlate.Text.Bidi.Mirror(letter.Text[0]).ToString();
        // Word writes the space behind the last letter over it.
        var over = line.Letters.Where(l => l.Blank && line.Letters.Exists(o => !o.Blank && Math.Min(o.To,l.To)-Math.Max(o.From,l.From) > .5*(l.To-l.From))).ToHashSet();
        var marks = Marks(line.Letters);
        var above = marks.Values.SelectMany(m => m).ToHashSet();
        foreach (var letter in line.Letters)
        {
            if (above.Contains(letter) || over.Contains(letter)) continue;
            if (before != null && !before.Blank && !letter.Blank && Apart(before,letter)) Next(null,' ');
            // Marks above and below letters stand before them here, so that they come behind them in the end.
            foreach (var mark in marks.GetValueOrDefault(letter) ?? []) Next(mark,Sign(mark));
            Next(letter,Sign(letter));
            before = letter;
        }
        var ways = said.ToString().Select(c => FreeSlate.Text.Bidi.Classify(c)).Where(t => t is FreeSlate.Text.Bidi.Type.L or FreeSlate.Text.Bidi.Type.R or FreeSlate.Text.Bidi.Type.AL).Select(t => t != FreeSlate.Text.Bidi.Type.L).ToArray();
        line.Backwards = ways.Length != 0 && (ways[0] && ways[^1] || ways[0] != ways[^1] && 2*ways.Count(w => w) > ways.Length);
        (line.Logical,line.Gaps) = ([],[]);
        bool gap = false;
        var levels = FreeSlate.Text.Bidi.Levels(said.ToString(),line.Backwards);
        foreach (int i in FreeSlate.Text.Bidi.Reorder(levels))
        {
            if (parts[i] is { } letter)
            {
                line.Logical.Add(letter);
                // L4. They are shown mirrored within such words. Where nobody sees one, as over a scan, it is what it says.
                if ((levels[i] & 1) != 0 && letter.Text.Length == 1 && letter.Traced.Leans != 0) letter.Text = FreeSlate.Text.Bidi.Mirror(letter.Text[0]).ToString();
                if (gap) line.Gaps.Add(letter);
            }
            gap = parts[i] == null;
        }
        line.Logical.AddRange(over);

        void Next(Letter? letter,char sign)
        {
            parts.Add(letter);
            said.Append(sign);
        }
    }

    // One character that has the direction of a letter.
    static char Sign(Letter letter) => letter.Blank ? ' ' : letter.Text.Length == 0 ? '\ufffc' : !char.IsSurrogate(letter.Text[0]) ? letter.Text[0] :
        letter.Text.Length > 1 && FreeSlate.Text.Bidi.HasRightToLeft(letter.Text) ? '\u05d0' : 'a';

    // A mark of an Arabic or Hebrew letter, or dots that are drawn on their own.
    static bool Floats(Letter l) => !l.Blank && l.Inset == null && (l.Text.Length == 0 ? l.Advance < .01*l.Size : TextEdit.Backwards(l.Text[0]) &&
        (l.Advance < .01*l.Size || char.GetUnicodeCategory(l.Text[0]) == System.Globalization.UnicodeCategory.NonSpacingMark));

    // Which marks belong to which letters.
    static Dictionary<Letter,List<Letter>> Marks(List<Letter> letters)
    {
        var marks = new Dictionary<Letter,List<Letter>>();
        // The dots of an Arabic ligature can be drawn on their own. Then they stand for its second letter.
        var above = letters.Where(l => Floats(l) && (l.Text.Length != 0 && char.GetUnicodeCategory(l.Text[0]) == System.Globalization.UnicodeCategory.NonSpacingMark ||
            letters.Exists(o => !o.Blank && o.Advance > .01*o.Size && o.From <= l.Along && l.Along <= o.To))).ToHashSet();
        if (above.Count == 0) return marks;
        // Many of them begin where their letter does, although they do not move the pen.
        foreach (var mark in letters.Where(above.Contains))
            if (letters.Where(l => !l.Blank && !above.Contains(l)).MinBy(l => Math.Abs(l.From-mark.Along) is var near && near < .05*l.Size ? near-1e6 : Math.Max(0,Math.Max(l.From-mark.Along,mark.Along-l.To))) is { } own) (marks.TryGetValue(own,out var list) ? list : marks[own] = []).Add(mark);
        return marks;
    }

    /// <summary>Whether a space lies between two letters of a line that are read after each other.</summary>
    internal bool Parts(Letter before,Letter letter) => letter.Line.Gaps?.Contains(letter) ?? Apart(before,letter);

    /// <summary>Whether a new word begins between two letters that follow each other in a line.</summary>
    internal bool Apart(Letter left,Letter right)
    {
        if (left.Blank || right.Blank) return true;
        double size = Math.Max(left.Size,right.Size), gap = right.Along-left.Along-Math.Max(left.Advance,left.Step);
        if (left.Line == right.Line && Tracking(left.Line) is > 0 and var spread) return gap > (spread+.15)*size;
        var (first,second) = left.Start <= right.Start ? (left,right) : (right,left);
        int between = second.Start-first.End;
        // An exponent is read as a line of its own, wherever it stands, and the way of the pen says nothing about words that are read from right to left.
        bool level = Math.Abs(left.Line.Across(left.X,left.Y)-left.Line.Across(right.X,right.Y)) < .1*size;
        if (level && left.Inset == null && right.Inset == null && !Turned(left) && !Turned(right) && between is >= 0 and <= 2) return Text.AsSpan(first.End,between).IndexOfAny(' ','\n') >= 0;
        return gap > .15*size;

        static bool Turned(Letter letter) => letter.Text.Length != 0 && TextEdit.Backwards(letter.Text[0]);
    }

    readonly Dictionary<Line,(int Letters,double Value)> trackings = new(ReferenceEqualityComparer.Instance);

    // How far apart the letters of a line are, in ems, if they are spaced as those of many titles are, or 0.
    double Tracking(Line line)
    {
        if (trackings.TryGetValue(line,out var known) && known.Letters == line.Letters.Count) return known.Value;
        double value = 0;
        if (!line.Backwards && line.Logical == null && line.Letters.Count > 4)
        {
            var gaps = new List<double>();
            int letters = 0, words = 0, others = 0, alphabet = 0;
            Letter? before = null;
            foreach (var letter in line.Letters)
            {
                if (letter.Blank) { before = null; continue; }
                letters++;
                if (letter.Text.Length != 1 || !char.IsLetter(letter.Text[0])) others++;
                if (before == null) words++;
                else
                {
                    gaps.Add((letter.Along-before.Along-Math.Max(before.Advance,before.Step))/Math.Max(before.Size,letter.Size));
                    if (letter.Text.Length == 1 && before.Text.Length == 1 && letter.Text[0] == before.Text[0]+1) alphabet++;
                }
                before = letter;
            }
            if (gaps.Count > 3 && others < .4*letters && alphabet < .5*gaps.Count && gaps.Order().ElementAt(gaps.Count/2) is > .06 and < .8 and var middle)
            {
                double slack = Math.Max(.05,.2*middle);
                words += gaps.Count(g => g > middle+.15);
                if (gaps.Count(g => Math.Abs(g-middle) < slack) >= .7*gaps.Count && letters >= 2.5*words) value = middle;
            }
        }
        trackings[line] = (line.Letters.Count,value);
        return value;
    }

    // Paragraphs.

    void MakeParagraphs()
    {
        var below = new Dictionary<Line,Line>();
        var above = new Dictionary<Line,Line>();
        foreach (var group in Lines.GroupBy(l => (Math.Round(l.X*200),Math.Round(l.Y*200))))
        {
            var sorted = group.OrderByDescending(l => l.Level).ToArray();
            FindRows(sorted);
            for (int i = 0; i < sorted.Length; i++)
            {
                if ((i & 255) == 0) token.ThrowIfCancellationRequested();
                if (Nearest(sorted,i,1) is { } next && Nearest(sorted,System.Array.IndexOf(sorted,next),-1) == sorted[i]) (below[sorted[i]],above[next]) = (next,sorted[i]);
            }
        }
        var reach = Reaches();
        foreach (var first in Lines)
        {
            if (above.ContainsKey(first)) continue;
            // The lines that stand directly below each other.
            var column = new List<Line> { first };
            while (below.TryGetValue(column[^1],out var next)) column.Add(next);
            Split(column,reach);
        }
        Paragraphs.Sort((a,b) => a.Lines[0].Order.CompareTo(b.Lines[0].Order));
        for (int i = 0; i < Paragraphs.Count; i++) Paragraphs[i].Order = i;
        foreach (var paragraph in Paragraphs)
        {
            foreach (var line in paragraph.Lines) line.Owner = paragraph;
            if (paragraph.Element == null) paragraph.Element = Element(paragraph.Lines[0].Letters.Find(l => !l.Blank)!);
        }
        foreach (var paragraph in Paragraphs) paragraph.Below = below.TryGetValue(paragraph.Lines[^1],out var next) ? next.Owner : null;
        foreach (var paragraph in Paragraphs) Align(paragraph,reach);
        // Two lines do not tell much about whether they go from edge to edge. Longer paragraphs with letters of the same size do.
        foreach (var paragraph in Paragraphs)
        {
            if (paragraph.Lines.Count != 2 || paragraph.Alignment is not (PdfTextAlignment.Left or PdfTextAlignment.Justify)) continue;
            var first = paragraph.Lines[0];
            int left = 0, spread = 0;
            foreach (var other in Paragraphs)
                if (other.Lines.Count > 2 && Math.Abs(other.Lines[0].Size-first.Size) < .05*first.Size) (left,spread) = (left+(other.Alignment == PdfTextAlignment.Left ? 1 : 0),spread+(other.Alignment == PdfTextAlignment.Justify ? 1 : 0));
            if (paragraph.Alignment == PdfTextAlignment.Justify && left > spread) (paragraph.Alignment,paragraph.Right) = (PdfTextAlignment.Left,Room(paragraph,reach));
            else if (paragraph.Alignment == PdfTextAlignment.Left && spread > left && Math.Abs(first.To-reach[first]) <= Tolerance(first,first)) (paragraph.Alignment,paragraph.Right) = (PdfTextAlignment.Justify,first.To);
        }
    }

    // The next line in a direction that has something in common with this one, unless there are several beside each other.
    static Line? Nearest(Line[] sorted,int at,int step)
    {
        var line = sorted[at];
        Line? found = null;
        for (int i = at+step; i >= 0 && i < sorted.Length; i += step)
        {
            var other = sorted[i];
            double size = Math.Max(line.Size,other.Size), way = Way(line,other);
            if (way > 2.6*Math.Max(size,line.Size) && way > 100) break;
            if (way < .35*size || Math.Min(line.To,other.To)-Math.Max(line.From,other.From) <= .05*size) continue;
            if (found != null) return Math.Abs(found.Level-other.Level) < .35*size ? null : Fits(line,found);
            found = other;
        }
        return found == null ? null : Fits(line,found);

        static Line? Fits(Line a,Line b) => Way(a,b) <= 2.6*Math.Max(a.Size,b.Size) ? b : null;
    }

    // How far two lines are from each other, without what others than letters add to it.
    static double Way(Line a,Line b) => Math.Abs(a.Level-b.Level)-(a.Level > b.Level ? a.Drop+b.Rise : a.Rise+b.Drop);

    // How far the lines go that begin at the same place, from top to bottom.
    Dictionary<Line,double> Reaches()
    {
        var result = new Dictionary<Line,double>();
        foreach (var group in Lines.GroupBy(l => (Math.Round(l.X*200),Math.Round(l.Y*200))))
        {
            var sorted = group.OrderBy(l => l.From).ToArray();
            for (int first = 0,last; first < sorted.Length; first = last)
            {
                for (last = first+1; last < sorted.Length && sorted[last].From-sorted[last-1].From <= .12*sorted[last].Size;) last++;
                // Those that are not far away count, because a page can have several tables.
                var column = sorted[first..last].OrderBy(l => l.Level).ToArray();
                for (int i = 0; i < column.Length; i++)
                {
                    double to = column[i].To, far = 20*column[i].Size, wall = Obstacle(column[i]), own = to, others = to;
                    int beside = 1, alike = 1;
                    bool beyond = false;
                    foreach (int way in new[] { -1,1 })
                    {
                        double limit = double.NaN;
                        int same = 0;
                        for (int k = i+way; k >= 0 && k < column.Length && Math.Abs(column[i].Level-column[k].Level) < far; k += way)
                        {
                            // A line above both columns of a text says nothing about one of them.
                            if (same > 3 && column[k].To > limit)
                            {
                                beyond |= wall < limit+column[i].Size;
                                break;
                            }
                            if (column[k].To-column[k].From > 8*column[k].Size && Obstacle(column[k]) is var next) (limit,same) = (next,Math.Abs(next-limit) <= column[k].Size ? same+1 : 1);
                            Reach(column[k]);
                        }
                    }
                    // Neither does a title in larger letters.
                    if (alike < 4) to = Math.Max(to,others);
                    // The distance between two columns of text belongs to none of them.
                    result[column[i]] = to <= wall && !beyond ? to : beside > 3 && own-column[i].From > 8*column[i].Size ? own : wall;

                    void Reach(Line line)
                    {
                        if (line.Size/column[i].Size is < .8 or > 1.25) others = Math.Max(others,line.To);
                        else (to,alike) = (Math.Max(to,line.To),alike+1);
                        if (Math.Abs(Obstacle(line)-wall) > line.Size) return;
                        own = Math.Max(own,line.To);
                        beside++;
                    }
                }
            }
        }
        return result;
    }

    readonly Dictionary<Line,double> obstacles = [];
    PlaceIndex<Line>? places;

    /// <summary>How far a line could go before it meets something else.</summary>
    internal double Obstacle(Line line)
    {
        if (obstacles.TryGetValue(line,out double known)) return known;
        if (places == null)
        {
            places = new(width,height);
            foreach (var other in Lines) places.Add(other.Box,other);
        }
        double edge = Edge(line), way = Math.Max(0,edge-line.To);
        var corners = new[] { line.At(line.To,line.Level),line.At(line.To+way,line.Level+.5*line.Size) };
        (double X,double Y,double R,double T) box = (Math.Min(corners[0].X,corners[1].X),Math.Min(corners[0].Y,corners[1].Y),Math.Max(corners[0].X,corners[1].X),Math.Max(corners[0].Y,corners[1].Y));
        foreach (var other in places.Near(box))
        {
            if (other == line) continue;
            var (x,y,r,t) = other.Box;
            foreach (var (cx,cy) in ContentTrace.Corners((x,y,r,t)))
                if (line.Along(cx,cy) is var at && at > line.To && at-.5*line.Size < edge) edge = Math.Max(line.To,at-.5*line.Size);
        }
        if (Math.Abs(line.X) > .9998)
            foreach (var rule in rules.Near(box))
            {
                var (x,y,r,t) = rule.Box;
                if (r-x > 3 || t-y < .5*line.Size) continue;
                double at = line.Along((x+r)/2,0);
                if (at > line.To-.2*line.Size && at-.15*line.Size < edge) edge = Math.Max(line.To,at-.15*line.Size);
            }
        foreach (var picture in pictures.Near(box))
            if (ContentTrace.Corners(picture).Min(c => line.Along(c.X,c.Y)) is var at && at > line.To-.2*line.Size && at-.15*line.Size < edge) edge = Math.Max(line.To,at-.15*line.Size);
        return obstacles[line] = edge;
    }

    /// <summary>How far a line could go in the other direction.</summary>
    internal double Wall(Line line)
    {
        Obstacle(line);
        double edge = ContentTrace.Corners((0,0,width,height)).Min(c => line.Along(c.X,c.Y)), way = Math.Max(0,line.From-edge);
        var corners = new[] { line.At(line.From-way,line.Level),line.At(line.From,line.Level+.5*line.Size) };
        (double X,double Y,double R,double T) box = (Math.Min(corners[0].X,corners[1].X),Math.Min(corners[0].Y,corners[1].Y),Math.Max(corners[0].X,corners[1].X),Math.Max(corners[0].Y,corners[1].Y));
        foreach (var other in places!.Near(box))
        {
            if (other == line) continue;
            foreach (var (cx,cy) in ContentTrace.Corners(other.Box))
                if (line.Along(cx,cy) is var at && at < line.From && at+.5*line.Size > edge) edge = Math.Min(line.From,at+.5*line.Size);
        }
        if (Math.Abs(line.X) > .9998)
            foreach (var rule in rules.Near(box))
            {
                var (x,y,r,t) = rule.Box;
                if (r-x > 3 || t-y < .5*line.Size) continue;
                double at = line.Along((x+r)/2,0);
                if (at < line.From+.2*line.Size && at+.15*line.Size > edge) edge = Math.Min(line.From,at+.15*line.Size);
            }
        foreach (var picture in pictures.Near(box))
            if (ContentTrace.Corners(picture).Max(c => line.Along(c.X,c.Y)) is var at && at < line.From+.2*line.Size && at+.15*line.Size > edge) edge = Math.Min(line.From,at+.15*line.Size);
        return edge;
    }

    // The edge of the page in the direction of a line.
    double Edge(Line line) => ContentTrace.Corners((0,0,width,height)).Max(c => line.Along(c.X,c.Y));

    /// <summary>Between which places the lines of a paragraph can stand.</summary>
    /// <param name="wrap">Whether its lines are broken where the column ends. Otherwise they can go as far as nothing is in their way.</param>
    internal (double Left,double Right) Bounds(Paragraph paragraph,bool wrap)
    {
        var first = paragraph.Lines[0];
        double left = paragraph.Lines.Min(l => l.From), right = paragraph.Lines.Max(l => l.To);
        double wall = Math.Min(left,paragraph.Lines.Max(Wall)), obstacle = Math.Max(right,paragraph.Lines.Min(Obstacle)-(wrap ? Margin(paragraph) : 0));
        bool begins = paragraph.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify;
        if (paragraph.Lines.Count == 1 && Severed(first)) return paragraph.Alignment switch
        {
            PdfTextAlignment.Center => ((left+right)/2-Unlimited,(left+right)/2+Unlimited), PdfTextAlignment.Right => (right-Unlimited,right), _ => (paragraph.Left,Unlimited)
        };
        if (!wrap) return (begins ? paragraph.Left : wall,obstacle);
        if (begins && paragraph.Lines.Count > 1) return (paragraph.Left,paragraph.Right);
        // New letters are never precisely as wide as the ones before.
        double spare = Math.Min(.5*first.Size,Math.Max(0,obstacle-right)/2);
        // The part of the page that has text on it, or the same distance from both of its edges.
        double from = double.MaxValue, to = 0, start = ContentTrace.Corners((0,0,width,height)).Min(c => first.Along(c.X,c.Y)), edge = Edge(first);
        foreach (var line in Lines)
            if (Parallel(line,first.X,first.Y)) (from,to) = (Math.Min(from,line.From),Math.Max(to,line.To));
        (from,to) = (Math.Min(from,start+Math.Max(0,edge-to)),Math.Max(to,edge-Math.Max(0,from-start)));
        switch (paragraph.Alignment)
        {
            case PdfTextAlignment.Center:
                double middle = (first.From+first.To)/2, half = Math.Min(Math.Min(middle-from,to-middle),Math.Min(middle-wall,obstacle-middle));
                half = Math.Max(half,paragraph.Lines.Max(l => (l.To-l.From)/2)+Math.Min(spare,Math.Max(0,left-wall)/2));
                return (middle-half,middle+half);
            case PdfTextAlignment.Right: return (Math.Min(left-Math.Min(.5*first.Size,Math.Max(0,left-wall)/2),Math.Max(from,wall)),right);
            // A line that others of its column are longer than by far can go as far as they do. If all of them are single lines nobody
            // knows where the column ends.
            default:
                bool column = paragraph.Right-first.From > .35*(edge-start) && Paragraphs.Exists(p => p.Lines.Count > 1 && Parallel(p.Lines[0],first.X,first.Y) &&
                    Math.Abs(p.Left-paragraph.Left) < 3*first.Size && p.Right > paragraph.Right-.5*first.Size);
                return (paragraph.Left,Math.Max(right+spare,column ? paragraph.Right : Math.Max(paragraph.Right,Math.Min(to,obstacle))));
        }
    }

    internal const double Unlimited = 100_000;

    // Whether a line reaches beyond the page, or beyond the clip path of its table cell. So there never was a limit for it.
    bool Severed(Line line)
    {
        double from = double.MaxValue, to = double.MinValue, spare = .3*line.Size;
        foreach (var corner in ContentTrace.Corners((0,0,width,height))) (from,to) = (Math.Min(from,line.Along(corner.X,corner.Y)),Math.Max(to,line.Along(corner.X,corner.Y)));
        foreach (var letter in line.Letters)
        {
            if (letter.Blank) continue;
            var (least,most) = (from,to);
            if (letter.Mark.Look is { } look)
            {
                var corners = ContentTrace.Corners(look.Clip);
                (least,most) = (Math.Max(from,corners.Min(c => line.Along(c.X,c.Y))),Math.Min(to,corners.Max(c => line.Along(c.X,c.Y))));
            }
            if (letter.To > most+spare || letter.From < least-spare) return true;
        }
        return false;
    }

    /// <summary>How far a line can move down before it meets something that does not move.</summary>
    /// <param name="from">How far the line reaches.</param>
    /// <param name="down">How far others have moved already.</param>
    internal double Room(Line line,double from,double to,Func<Line,bool> moves,Func<Line,double> down)
    {
        double bottom = line.Level-.2*line.Size-down(line), free = double.MaxValue, near = .05*line.Size;
        foreach (var other in Lines)
        {
            if (moves(other)) continue;
            if (Parallel(line,other.X,other.Y))
            {
                if (other.Level < line.Level-.3*line.Size && Math.Min(to,other.To)-Math.Max(from,other.From) > near) free = Math.Min(free,bottom-(other.Level-down(other)+.75*other.Size));
            }
            else Box(other.Box);
        }
        var (low,high) = (line.At(from,line.Level),line.At(to,line.Level-width-height));
        foreach (var picture in pictures.Near((Math.Min(low.X,high.X),Math.Min(low.Y,high.Y),Math.Max(low.X,high.X),Math.Max(low.Y,high.Y)))) Box(picture);
        foreach (var other in Fixed) Box(other);
        foreach (var rule in drawings) Box(rule.Box,rule);
        // The edge of the page, or how near to it other text is.
        double edge = ContentTrace.Corners((0,0,width,height)).Min(c => line.Across(c.X,c.Y)), least = Lines.Min(l => ContentTrace.Corners(l.Box).Min(c => line.Across(c.X,c.Y)));
        return Math.Min(free,bottom-Math.Max(edge,Math.Min(edge+18,least)));

        void Box((double X,double Y,double R,double T) box,Rule? rule = null)
        {
            var corners = ContentTrace.Corners(box);
            double top = corners.Max(c => line.Across(c.X,c.Y));
            if (top >= line.Level || bottom-top >= free || Math.Min(to,corners.Max(c => line.Along(c.X,c.Y)))-Math.Max(from,corners.Min(c => line.Along(c.X,c.Y))) <= near) return;
            // The line below a word goes with it.
            if (rule == null || !Lines.Exists(l => moves(l) && Underlines(rule,l))) free = bottom-top;
        }
    }

    /// <summary>Boxes of what stays where it is, like the fields of a form.</summary>
    internal List<(double X,double Y,double R,double T)> Fixed { get; } = [];
    readonly List<Rule> drawings = [];
    internal IReadOnlyList<Rule> Drawings => drawings;
    readonly PlaceIndex<(double X,double Y,double R,double T)> pictures;

    /// <summary>Whether something between two paragraphs, one below the other, says that the second one does not follow the text of the
    /// first one: a line or the side of a box, or that they are parts of a table.</summary>
    /// <param name="labels">What stands beside the lines of the second one as their number or their bullet.</param>
    internal bool Parted(Paragraph above,Paragraph below,out List<Line> labels)
    {
        labels = [];
        var (a,b) = (above.Lines[^1],below.Lines[0]);
        if (above.Cell != below.Cell) return true;
        if (Math.Abs(a.X) > .9998 && Overlap(a,b) is var (from,_,to,_) && to > from && Separated(a,b,from,to)) return true;
        if (tags != null && Cell(a) != Cell(b)) return true;
        foreach (var line in below.Lines)
            if (Fixed.Exists(f => ContentTrace.Corners(f) is var corners && corners.Min(c => line.Across(c.X,c.Y)) < line.Level+line.Above && corners.Max(c => line.Across(c.X,c.Y)) > line.Level+line.Below)) return true;
        // What has something beside it on the same height is a part of a table, unless it is a column of text.
        bool column = below.Lines.Max(l => l.To-l.From) > 20*b.Size;
        foreach (var line in below.Lines)
        {
            Obstacle(line);
            foreach (var other in Lines)
            {
                if (other == line || Math.Abs(other.Level-line.Level) > .3*line.Size || !Parallel(line,other.X,other.Y)) continue;
                if (other.To <= line.From && line.From-other.To < 8*line.Size && other.Owner.Lines.Count == 1 && Marker(other)) labels.Add(other);
                else if (!column) return true;
            }
        }
        return false;

        Dict? Cell(Line line) => tags!.Element(line.Letters.Find(l => !l.Blank)!.Mark.Within,page) is { } element ? tags.Around(element,"TD","TH") : null;
    }

    static bool Marker(Line line)
    {
        string text = string.Concat(line.Letters.Where(l => !l.Blank).Select(l => l.Text));
        return text.Length <= 2 || Numbered(text);
    }

    /// <summary>The distance from one line of a paragraph to the next. If it has only one, others with letters of the same size tell it.</summary>
    internal double Step(Paragraph paragraph)
    {
        if (!double.IsNaN(paragraph.Step)) return paragraph.Step;
        double size = paragraph.Lines[0].Size;
        var others = Paragraphs.Where(p => !double.IsNaN(p.Step) && Math.Abs(p.Lines[0].Size-size) < .05*size).Select(p => p.Step).Order().ToArray();
        return others.Length != 0 ? others[others.Length/2] : 1.2*size;
    }

    static double Tolerance(Line a,Line b) => Math.Max(.6,.12*Math.Min(a.Size,b.Size));

    void Split(List<Line> column,Dictionary<Line,double> reach)
    {
        // The usual distance, and where most of the lines end.
        double widest = column.Max(l => l.To);
        var ends = column.Count(l => Math.Abs(l.To-widest) <= Tolerance(l,l));
        bool justified = ends >= 2 && ends >= .4*column.Count && column.Count >= 3;
        var steps = new double[column.Count];
        for (int i = 1; i < column.Count; i++) steps[i] = Way(column[i-1],column[i]);
        var paragraph = new Paragraph();
        Paragraphs.Add(paragraph);
        paragraph.Lines.Add(column[0]);
        for (int i = 1; i < column.Count; i++)
        {
            double usual = paragraph.Lines.Count > 1 ? steps[i-1] : i+1 < column.Count ? Math.Min(steps[i],steps[i+1]) : steps[i];
            if (Together(paragraph,column[i],i+1 < column.Count ? column[i+1] : null,steps[i],usual,justified,reach) <= 0) Paragraphs.Add(paragraph = new());
            paragraph.Lines.Add(column[i]);
        }
    }

    // How much speaks for a line going on with the paragraph above it.
    double Together(Paragraph paragraph,Line b,Line? after,double step,double usual,bool justified,Dictionary<Line,double> reach)
    {
        var a = paragraph.Lines[^1];
        double size = Math.Max(a.Size,b.Size), score = 0, tolerance = Tolerance(a,b);
        if (a.Size/b.Size is < .8 or > 1.25 || a.Backwards != b.Backwards) return -10;
        // Lines and boxes between them.
        var (ax,_,ar,_) = Overlap(a,b);
        if (Math.Abs(a.X) > .9998 && ar > ax && Separated(a,b,ax,ar)) return -10;
        var (last,first) = (a.Read.Last(l => !l.Blank),b.Read.First(l => !l.Blank));
        if (tags != null)
        {
            var (one,other) = (Element(last),Element(first));
            if (one != null && other != null) score += one == other ? 6 : -6;
            else if (one != null || other != null) score -= 2;
        }
        if (step > 1.9*size) score -= 2;
        if (step > usual*1.18+.5) score -= 5;
        int length = a.Letters.Count(l => !l.Blank);
        string end = last.Text, begin = first.Text;
        bool ended = end is "." or "!" or "?" or ":" or ";", lower = begin.Length != 0 && char.IsLower(begin,0);
        // "See section" can be followed by a number that begins no entry of a list.
        if (Label(b) != null && !Opened(a)) score -= ended || length < 30 || Label(paragraph.Lines[0]) != null ? 6 : 0;
        // An entry of a list ends with the number that dots lead to. Numbers below each other are a column of a table, and so is what
        // is the same in each line. Programs are written in lines.
        if (Leads(a)) score -= 10;
        if (Bare(a) && Bare(b) || Same(a,b)) score -= 6;
        if (Even(a) && Even(b)) score -= 4;
        // In the rows of a table something short stands beside each line.
        if (length < 30 && Rowed(a) && Rowed(b)) score -= 3;
        if (length < 4 || length < 20 && begin.Length != 0 && char.IsDigit(begin,0)) score -= 2;
        bool ends = Whole(a) is { } bold && Whole(b) is { } plain && bold != plain;
        if (ends) score -= 4;
        int label = Label(a) ?? 0;
        double left = paragraph.Lines.Count > 1 ? paragraph.Lines[1].From : label != 0 ? a.Letters[label].From : a.From;
        // What stands beside any of the lines leaves no room for the others either.
        double limit = reach[a];
        foreach (var line in after == null ? paragraph.Lines.Append(b) : paragraph.Lines.Append(b).Append(after))
            if (Obstacle(line) is var wall && wall >= a.To) limit = Math.Min(limit,wall);
        bool same = Math.Abs(b.From-left) <= tolerance || Initial(a) is { } initial && Initial(b) == null && Math.Abs(b.From-initial.From) < .25*initial.Size, center = Math.Abs(b.From+b.To-a.From-a.To) <= 2*tolerance, right = Math.Abs(b.To-a.To) <= tolerance;
        if (!same)
        {
            // The first line can begin further to the right than the others, or further to the left.
            double before = b.From-a.From;
            bool indented = paragraph.Lines.Count == 1 && before < 0 && before > -6*size, hanging = paragraph.Lines.Count == 1 && before > 0 && before < 8*size && label == 0;
            // The lines below one with a number begin below the number as well.
            bool flush = paragraph.Lines.Count == 1 && label != 0 && Math.Abs(before) <= tolerance;
            if (!indented && !center && !right && !flush) score -= hanging ? 1 : before > 0 ? 6 : 4;
        }
        // Whether the first word of the line would still have found room above.
        double needed = Word(b)+(Joined(last,first) ? 0 : Space(a));
        double room = b.Backwards ? Math.Max(0,a.From-b.From) : same || !center && !right ? limit-a.To : Math.Max(0,b.To-b.From-(a.To-a.From));
        if (needed <= room)
        {
            // Good programs weigh all lines of a paragraph, so that one of them can be shorter than it had to be.
            double spare = (room-needed)/Math.Max(1,limit-left);
            score -= lower && !ended && length >= 20 ? spare < .12 ? 1 : spare < .3 ? 4 : 10 : spare < .02 ? 1 : spare < .05 && length >= 30 ? 3 : 10;
        }
        bool full = justified && Math.Abs(a.To-limit) <= Math.Max(tolerance,.05*size) && same;
        if (full) score += 4;
        // Short lines are the rule where something beside them leaves no more room.
        bool narrow = Obstacle(a) < Edge(a)-.5*a.Size && a.To-left > .6*(Obstacle(a)-left);
        score += length >= 30 ? 2 : narrow ? 1 : length < 20 ? -2 : 0;
        if (end is "-" or "\u00ad" or "\u2010" && lower) score += 4;
        else if (lower && !ended) score += 3;
        else if (begin.Length != 0 && char.IsUpper(begin,0) && end.Length != 0 && char.IsDigit(end[^1])) score -= length < 60 ? 2 : 1;
        if (ended && a.To < limit-.1*(limit-left) && !lower) score -= 2;
        return score;
    }

    // The large letter at the beginning of a text that a line stands beside.
    Line? Initial(Line line)
    {
        Obstacle(line);
        var (x,y) = line.At(line.From,line.Level+.3*line.Size);
        foreach (var other in places!.Near((x-1.5*line.Size,y-.5,x+.5,y+.5)))
            if (other.Size > 1.8*line.Size && Parallel(line,other.X,other.Y) && other.To < line.From+.1*other.Size && line.Level > other.Level-.3*line.Size && other.Letters.Count(l => !l.Blank) < 3 && other.Letters.Exists(l => !l.Blank && char.IsLetter(l.Text[0]))) return other;
        return null;
    }

    // Whether something is drawn between two lines: a line, or the side of a box that holds only one of them.
    bool Separated(Line a,Line b,double from,double to)
    {
        List<Rule>? sides = null;
        foreach (var rule in rules.Near(Band(a,b,from,to)))
        {
            var (x,y,r,t) = rule.Box;
            if (t-y > 3 || r-x < .5*(to-from) || Underlines(rule,a)) continue;
            if (!rule.Side || rule.Mark.Stroke) return true;
            // The color behind the letters of a line does not go beyond them.
            if (Within(a) || Within(b)) continue;

            bool Within(Line line) => line.Along(x,y) is var one && line.Along(r,y) is var other && Math.Min(one,other) > line.From-1.5 && Math.Max(one,other) < line.To+.6*line.Size;

            (sides ??= []).Add(rule);
        }
        // Some programs give each line of a cell a background of its own.
        return sides != null && !sides.Exists(s => sides.Exists(o => o.Mark != s.Mark && o.Mark.Look!.Color == s.Mark.Look!.Color));
    }

    /// <summary>Whether a line of dots leads to the end of a line.</summary>
    internal static bool Leads(Line line) => Leader(line) is not null;

    /// <summary>Four equal signs or more that lead from a word to the end of its line, by the numbers of the first letter and the
    /// one behind the last.</summary>
    internal static (int First,int Behind)? Leader(Line line)
    {
        for (int end = line.Letters.Count; end > 3; end--)
        {
            string sign = line.Letters[end-1].Text;
            if (sign.Length == 0 || sign[0] is not ('.' or '…' or '·' or '_' or '-' or '‥')) continue;
            int first = end, count = 0;
            while (first > 0 && (line.Letters[first-1].Text == sign || line.Letters[first-1].Blank))
                if (!line.Letters[--first].Blank) count += sign.Length;
            while (line.Letters[first].Blank) first++;
            if (count > 3 || count > 1 && sign[0] == '…') return line.Letters.Take(first).Any(l => !l.Blank) ? (first,end) : null;
            end = first+1;
        }
        return null;
    }

    readonly HashSet<Line> rowed = [];

    bool Rowed(Line line) => rowed.Contains(line);

    // Which lines have a short one beside them on the same height.
    void FindRows(Line[] sorted)
    {
        for (int first = 0,last; first < sorted.Length; first = last)
        {
            for (last = first+1; last < sorted.Length && sorted[last-1].Level-sorted[last].Level < .3; last++) ;
            var row = sorted[first..last];
            for (int i = 0; i < row.Length; i++)
                for (int k = 0; k < row.Length; k++)
                    if (i != k && row[k].Letters.Count(l => !l.Blank) < 20)
                    {
                        rowed.Add(row[i]);
                        break;
                    }
        }
    }

    // Whether a parenthesis has not been closed.
    static bool Opened(Line line)
    {
        int open = 0;
        foreach (var letter in line.Letters) open = letter.Text == "(" ? open+1 : letter.Text == ")" ? Math.Max(0,open-1) : open;
        return open > 0;
    }

    static bool Same(Line a,Line b)
    {
        var (one,other) = (a.Letters.Where(l => !l.Blank),b.Letters.Where(l => !l.Blank));
        return one.Select(l => l.Text).SequenceEqual(other.Select(l => l.Text));
    }

    // Whether all letters are equally wide. Many fonts that are made so do not say it, and the signs of East Asia do not count.
    static bool Even(Line line)
    {
        double least = double.MaxValue, most = 0;
        var signs = new HashSet<string>();
        foreach (var letter in line.Letters)
        {
            if (letter.Blank || letter.Size == 0) continue;
            double wide = letter.Advance/letter.Size;
            (least,most) = (Math.Min(least,wide),Math.Max(most,wide));
            signs.Add(letter.Text);
        }
        return signs.Count > 4 && most-least < .01 && most < .8;
    }

    static bool Bare(Line line) => !line.Letters.Exists(l => l.Text.Length != 0 && char.IsLetter(l.Text,0));

    static (double X,double Y,double R,double T) Overlap(Line a,Line b) => (Math.Max(a.From,b.From),0,Math.Min(a.To,b.To),0);

    // The space between two lines, from below the letters of the upper one to the middle of the lower one.
    static (double X,double Y,double R,double T) Band(Line a,Line b,double from,double to)
    {
        var (x,y) = a.At(from,a.Level-.05*a.Size);
        var (r,t) = a.At(to,b.Level+.45*b.Size);
        return (Math.Min(x,r),Math.Min(y,t),Math.Max(x,r),Math.Max(y,t));
    }

    /// <summary>Whether a rule or a box is drawn for some letters of a line: it stands close to them and ends where they do. A box lies
    /// behind them and has about their height.</summary>
    internal static bool Underlines(Rule rule,Line line)
    {
        var (x,y,r,t) = rule.Box;
        double from = line.Along(x,y), to = line.Along(r,t), low = line.Across(x,y)-line.Level, high = line.Across(r,t)-line.Level, size = line.Size;
        if (from > to) (from,to) = (to,from);
        if (low > high) (low,high) = (high,low);
        bool thin = high-low < .25*size;
        if (to-from < .15*size || (thin ? low+high < -.8*size || low+high > 1.4*size : low > .1*size || high < .5*size || high-low > 2.7*size)) return false;
        // Within a word it is only by chance that a line ends where a letter does, unless it does so exactly.
        double near = thin ? .12*size+.5 : .06*size+.3, close = Math.Min(near,.04*size+.25), gap = 0;
        // The last dash can end before the word does.
        if (rule.Pieces is [{ Box:var one },{ Box:var two },..]) gap = Math.Max(line.Along(two.X,two.Y)-line.Along(one.R,one.T),line.Along(one.X,one.Y)-line.Along(two.R,two.T));
        bool begins = false, ends = false, within = false;
        for (int i = 0; i < line.Letters.Count; i++)
        {
            var letter = line.Letters[i];
            if (Math.Abs(letter.From-from) is var before && before <= near)
                if (letter.Blank || i == 0 || line.Letters[i-1] is var last && (last.Blank || letter.From-last.To > .15*size)) begins = true;
                else if (before <= close) begins = within = true;
            if (Math.Min(Math.Abs(letter.To-to),Math.Abs(letter.Along+letter.Step-to)) is var after && after <= near+gap)
                if (letter.Blank || i == line.Letters.Count-1 || line.Letters[i+1] is var next && (next.Blank || next.From-letter.To > .15*size)) ends = true;
                else if (after <= close) ends = within = true;
        }
        if (!begins || !ends) return false;
        return thin || (!within || high-low < 1.7*size) && rule.Mark.Look is { } look &&
            line.Letters.TrueForAll(l => l.Blank || l.To < from+near || l.From > to-near || l.Mark.Look is not { } above || above.Order > look.Order);
    }

    readonly Dictionary<Line,List<(double From,double To,bool Below)>> lined = [];

    /// <summary>Whether a thin line runs below a letter, or through it.</summary>
    internal (bool Below,bool Through) Lined(Letter letter)
    {
        var line = letter.Line;
        if (!lined.TryGetValue(line,out var list))
        {
            lined[line] = list = [];
            var box = line.Box;
            foreach (var rule in rules.Near((box.X-2,box.Y-2,box.R+2,box.T+2)))
            {
                // A box around a word, or behind it, does not underline it.
                if (rule.Side) continue;
                var (x,y,r,t) = rule.Box;
                double from = line.Along(x,y), to = line.Along(r,t), low = line.Across(x,y), high = line.Across(r,t);
                if (Math.Abs(high-low) < .25*line.Size && Underlines(rule,line)) list.Add((Math.Min(from,to),Math.Max(from,to),(low+high)/2-line.Level < .1*line.Size));
            }
        }
        double middle = (letter.From+letter.To)/2;
        return (list.Exists(l => l.Below && l.From < middle && l.To > middle),list.Exists(l => !l.Below && l.From < middle && l.To > middle));
    }

    /// <summary>What draws nothing but lines below words or through them.</summary>
    internal HashSet<ContentTrace.PathMark> Underlining()
    {
        var result = new HashSet<ContentTrace.PathMark>(ReferenceEqualityComparer.Instance);
        foreach (var line in Lines)
        {
            var box = line.Box;
            foreach (var rule in rules.Near((box.X-2,box.Y-2,box.R+2,box.T+2)))
                if (!rule.Side && rule.Box is var (x,y,r,t) && Math.Abs(line.Across(x,y)-line.Across(r,t)) < .25*line.Size && Underlines(rule,line))
                    result.UnionWith(rule.Pieces?.Select(p => p.Mark) ?? (rule.Mark.Figures == 1 ? [rule.Mark] : []));
        }
        return result;
    }

    internal Dict? ElementOf(Line line) => Element(line.Letters.Find(l => !l.Blank)!);

    Dict? Element(Letter letter) => tags?.Element(letter.Mark.Within,page) is { } element ? tags.Block(element) : null;

    // Whether all of a line is bold, or none of it.
    static bool? Whole(Line line)
    {
        int bold = 0, all = 0;
        foreach (var letter in line.Letters)
        {
            if (letter.Blank) continue;
            all++;
            if (letter.Style.Bold) bold++;
        }
        return bold == all ? true : bold == 0 ? false : null;
    }

    /// <summary>The width of the first word that is read in a line.</summary>
    internal double Word(Line line)
    {
        double from = double.NaN, to = 0;
        Letter? before = null;
        foreach (var letter in line.Read)
        {
            if (letter.Blank && before == null) continue;
            if (before != null && (letter.Blank || Parts(before,letter))) break;
            (from,to) = double.IsNaN(from) ? (letter.From,letter.To) : (Math.Min(from,letter.From),Math.Max(to,letter.To));
            before = letter;
        }
        return to-from;
    }

    // 14.8.2.5.3. Whether two lines go on without a space.
    static bool Joined(Letter last,Letter first) => last.Text is "-" or "\u00ad" or "\u2010" || last.Text.Length != 0 && first.Text.Length != 0 && TextFlow.Unspaced(last.Text[^1]) && TextFlow.Unspaced(first.Text[0]);

    /// <summary>Whether the text of a line goes on in another one without a space.</summary>
    internal static bool Joined(Line line,Line next)
    {
        var last = line.Read.LastOrDefault(l => !l.Blank);
        return last != null && last == line.Read[^1] && next.Read.FirstOrDefault(l => !l.Blank) is { } first && Joined(last,first);
    }

    /// <summary>How wide a space usually is in a line.</summary>
    internal double Space(Line line)
    {
        var blank = line.Letters.Find(l => l.Blank && l.Text is " " or "\u00a0" && l.Advance > 0);
        if (blank != null) return Math.Clamp(blank.Advance,.15*line.Size,.6*line.Size);
        var gaps = new List<double>();
        for (int i = 1; i < line.Letters.Count; i++)
            if (Apart(line.Letters[i-1],line.Letters[i])) gaps.Add(line.Letters[i].From-line.Letters[i-1].To);
        gaps.Sort();
        return Math.Clamp(gaps.Count == 0 ? .25*line.Size : gaps[gaps.Count/2],.15*line.Size,.5*line.Size);
    }

    // Distances between letters.

    Dictionary<(PdfFont,double,string,string),double>? pairs;
    readonly Dictionary<(PdfFont,double),double> tracks = [];

    static (PdfFont,double) Kind(Letter letter) => (letter.Style.Font!,Math.Round(letter.Size,1));

    /// <summary>How much further the pen goes from one letter to the next than the font says, in ems. Programs move letters together
    /// that would leave a gap between them, and some fit all of them to the dots of a printer.</summary>
    internal double Kerning(Letter like,string first,string second)
    {
        FindPairs();
        if (like.Style.Font == null) return 0;
        var own = Kind(like);
        return pairs!.TryGetValue((own.Item1,own.Item2,first,second),out double known) ? known : tracks.GetValueOrDefault(own);
    }

    /// <summary>The letters that follow each other within words, how much further they are from each other than others of their font and size, in ems, and how often.</summary>
    internal List<(PdfFont Font,double Size,string First,string Second,double More,int Count)> Pairs
    {
        get
        {
            FindPairs();
            return neighbors!;
        }
    }

    List<(PdfFont Font,double Size,string First,string Second,double More,int Count)>? neighbors;

    void FindPairs()
    {
        if (pairs == null)
        {
            var found = new Dictionary<(PdfFont,double,string,string),List<double>>();
            var all = new Dictionary<(PdfFont,double),(double Sum,int Count)>();
            foreach (var line in Lines)
                for (int i = 1; i < line.Letters.Count && line.Logical == null; i++)
                {
                    var (a,b) = (line.Letters[i-1],line.Letters[i]);
                    if (a.Blank || b.Blank || a.Style.Font == null || a.Em <= 0 || Kind(a) != Kind(b) || Apart(a,b)) continue;
                    double more = (b.Along-a.Along-a.Step)/a.Em;
                    if (!(Math.Abs(more) < .15)) continue;
                    var (font,size) = Kind(a);
                    if (!found.TryGetValue((font,size,a.Text,b.Text),out var list)) found[(font,size,a.Text,b.Text)] = list = [];
                    list.Add(more);
                    var (sum,count) = all.GetValueOrDefault(Kind(a));
                    all[Kind(a)] = (sum+more,count+1);
                }
            pairs = found.ToDictionary(p => p.Key,p => Middle(p.Value));
            foreach (var (kind,(sum,count)) in all)
                if (count > 7) tracks[kind] = sum/count;
            neighbors = [];
            foreach (var group in found.GroupBy(p => (p.Key.Item1,p.Key.Item2)))
            {
                double usual = Middle(group.SelectMany(p => p.Value));
                foreach (var (key,values) in group) neighbors.Add((key.Item1,key.Item2,key.Item3,key.Item4,pairs[key]-usual,values.Count));
            }
        }
    }

    readonly Dictionary<(PdfFont,double),double?> loose = [];
    readonly Dictionary<(Line,(PdfFont,double)),double?> narrow = [];

    /// <summary>The distance between two words of a paragraph, as long as its lines are not stretched to its edge.</summary>
    internal double Gap(Paragraph paragraph,Letter like)
    {
        if (like.Style.Font is not { } font) return .25*like.Size;
        var kind = Kind(like);
        if (paragraph.Alignment != PdfTextAlignment.Justify)
        {
            // Some programs make the spaces of single lines narrower.
            if (!narrow.TryGetValue((like.Line,kind),out var here)) narrow[(like.Line,kind)] = here = Usual([like.Line],true);
            if ((here ?? Usual(paragraph.Lines)) is double own) return own;
        }
        if (!loose.TryGetValue(kind,out var known))
            loose[kind] = known = Usual(Paragraphs.SelectMany(p => p.Alignment != PdfTextAlignment.Justify ? p.Lines : p.Lines[^1] is var last && last.To < p.Right-last.Size ? [last] : []));
        if (known is double other) return other;
        return font.Code(new(' ')) is { } space && !font.Vertical && like.Em > 0 ? space.Letter.Width*like.Em : .25*like.Size;

        double? Usual(IEnumerable<Line> lines,bool same = false)
        {
            var gaps = new List<double>();
            foreach (var line in lines)
            {
                Letter? before = null;
                int blanks = 0, label = Label(line) ?? 0;
                foreach (var letter in line.Letters.Skip(label))
                {
                    if (letter.Blank)
                    {
                        blanks++;
                        continue;
                    }
                    if (before != null && blanks < 2 && before.Style.Font != null && letter.Style.Font != null && Kind(before) == kind && Kind(letter) == kind && (blanks == 1 || Apart(before,letter)) &&
                        letter.From-before.To is var gap && gap > .05*like.Size && gap < like.Size) gaps.Add(gap);
                    (before,blanks) = (letter,0);
                }
            }
            // Distances like those of a table do not count.
            double least = gaps.Where(g => g > .12*like.Size).DefaultIfEmpty(0).Min();
            gaps.RemoveAll(g => g > 2.2*least);
            return gaps.Count > 1 && !(same && (gaps.Count < 4 || gaps.Max()-gaps.Min() > .08*like.Size)) ? Middle(gaps) : null;
        }
    }

    /// <summary>9.3.2. The distance that a program adds between the letters of the words around one, which some of them also use to
    /// get from a number to the text behind it.</summary>
    internal double Spacing(Letter like)
    {
        var mark = like.Mark;
        if (Math.Abs(mark.CharSpace) < .12*Math.Abs(mark.Size)) return mark.CharSpace;
        var letters = like.Line.Letters;
        int at = letters.IndexOf(like);
        for (int way = 0; way < 200; way++)
            foreach (int i in new[] { at+way,at-way-1 })
                if (i >= 0 && i+1 < letters.Count && letters[i] is var a && letters[i+1] is var b && a.Mark.CharSpace == mark.CharSpace && a.Mark.Size == mark.Size && !a.Blank && !b.Blank && !Apart(a,b) &&
                    Math.Abs(b.Along-a.Along-a.Step) < .1*a.Size) return mark.CharSpace;
        return 0;
    }

    /// <summary>The first letter behind the bullet or the number at the beginning of a line.</summary>
    internal int? Label(Line line)
    {
        if (line.Backwards) return null;
        int first = line.Letters.FindIndex(l => !l.Blank), end = first;
        var label = new StringBuilder();
        while (end < line.Letters.Count && label.Length < 12 && (end == first || !line.Letters[end].Blank && !Apart(line.Letters[end-1],line.Letters[end])))
        {
            label.Append(line.Letters[end].Text);
            end++;
        }
        int next = end;
        while (next < line.Letters.Count && line.Letters[next].Blank) next++;
        if (next >= line.Letters.Count || line.Letters[next].From-line.Letters[end-1].To is var gap && gap < .1*line.Size) return null;
        string text = label.ToString();
        if (text.Length == 0) return null;
        bool bullet = text.Length == 1 && (text[0] is '•' or '◦' or '▪' or '●' or '■' or '□' or '–' or '—' or '-' or '*' or '·' or '‣' or '⁃' or '➢' or '✓' or '►' or '○' or '\u2212' or >= '\ue000' and <= '\uf8ff' ||
            text[0] == 'o' && line.Letters[first].Style.Font != line.Letters[next].Style.Font);
        // A number without a point is one as well if its text stands behind a tab.
        return bullet || Numbered(text) || text.Length < 4 && text.All(char.IsAsciiDigit) && gap > .7*line.Size && gap > 2*Space(line) && char.IsLetter(line.Letters[next].Text[0]) ? next : null;
    }

    // "3.", "3)", "(3)", "a)", "iv." or "3.1".
    static bool Numbered(string text)
    {
        var inner = text.AsSpan().TrimStart('(').TrimEnd(".)");
        if (inner.Length is 0 or > 9) return false;
        bool marked = inner.Length != text.Length;
        if (inner.IndexOfAnyExceptInRange('0','9') < 0) return marked && inner.Length <= 3;
        if (inner.IndexOfAnyExcept("0123456789.") < 0) return inner[0] != '.' && inner.Contains('.') && inner.Length <= 8 && inner.IndexOf("..") < 0 && (marked || inner.Count('.') >= 1);
        return marked && (inner.Length == 1 && char.IsAsciiLetter(inner[0]) || inner.Length <= 6 && inner.IndexOfAnyExcept("ivxlc") < 0);
    }

    void Align(Paragraph paragraph,Dictionary<Line,double> reach)
    {
        var lines = paragraph.Lines;
        var first = lines[0];
        double tolerance = Tolerance(first,first);
        int? label = Label(first);
        double begin = label is int behind ? first.Letters[behind].From : first.From;
        paragraph.Cell = Celled(paragraph);
        paragraph.Step = lines.Count > 1 ? Middle(lines.Zip(lines.Skip(1),Way)) : double.NaN;
        if (lines.Count > 1)
        {
            var rest = lines.Skip(1).ToArray();
            bool lefts = rest.Max(l => l.From)-rest.Min(l => l.From) <= tolerance && (rest.Length > 1 || Math.Abs(rest[0].From-begin) < 8*first.Size && Math.Abs(rest[0].From+rest[0].To-first.From-first.To) > 2*tolerance || Math.Abs(rest[0].From-begin) <= tolerance);
            bool rights = lines.SkipLast(1).Max(l => l.To)-lines.SkipLast(1).Min(l => l.To) <= tolerance, all = lines.Max(l => l.To)-lines.Min(l => l.To) <= tolerance;
            bool centers = lines.Max(l => l.From+l.To)-lines.Min(l => l.From+l.To) <= 3*tolerance;
            paragraph.Left = rest.Min(l => l.From);
            paragraph.Right = lines.Max(l => l.To);
            // The last line of a paragraph that is read from right to left ends on the left.
            bool turned = first.Backwards && lines.SkipLast(1).Max(l => l.From)-lines.SkipLast(1).Min(l => l.From) <= tolerance && lines.Skip(1).Max(l => l.To)-lines.Skip(1).Min(l => l.To) <= tolerance;
            if (turned && (lines.Count > 3 || lines.Count > 2 && Spread(first))) paragraph.Alignment = PdfTextAlignment.Justify;
            else if (first.Backwards && lines.Skip(1).Max(l => l.To)-lines.Skip(1).Min(l => l.To) <= tolerance && !centers) paragraph.Alignment = PdfTextAlignment.Right;
            else if (lefts && (rights && (lines.Count > 3 || Spread(first) || Math.Abs(first.To-reach[first]) <= tolerance && lines.Count > 2) || all && lines.Count > 2)) paragraph.Alignment = PdfTextAlignment.Justify;
            else if (lefts) paragraph.Alignment = PdfTextAlignment.Left;
            else if (centers) paragraph.Alignment = PdfTextAlignment.Center;
            else if (all) paragraph.Alignment = PdfTextAlignment.Right;
            else (paragraph.Alignment,paragraph.Uneven) = (PdfTextAlignment.Left,true);
            if (paragraph.Alignment == PdfTextAlignment.Left) paragraph.Right = Room(paragraph,reach);
            return;
        }
        (paragraph.Left,paragraph.Right) = (begin,first.To);
        // A single line stands like the others of its column.
        int left = 0, center = 0, right = 0;
        foreach (var other in Neighbors(first))
        {
            double near = Tolerance(first,other);
            if (Math.Abs(other.From-first.From) <= near) left++;
            else if (Math.Abs(other.To-first.To) <= near) right++;
            else if (Math.Abs(other.From+other.To-first.From-first.To) <= 2*near) center++;
        }
        if (left == 0 && right == 0 && center == 0 && Math.Abs(first.X) > .9998)
        {
            // In the middle of the page, if nothing else stands where it begins.
            double middle = first.Along(width/2,0);
            if (Math.Abs((first.From+first.To)/2-middle) <= Math.Max(tolerance,1) && !Lines.Exists(l => l != first && Math.Abs(l.From-first.From) <= tolerance)) center = 1;
        }
        paragraph.Alignment = first.Backwards ? left > right && left >= center ? PdfTextAlignment.Left : center > right ? PdfTextAlignment.Center : PdfTextAlignment.Right :
            Leads(first) ? PdfTextAlignment.Left : right > left && right >= center ? PdfTextAlignment.Right : center > left ? PdfTextAlignment.Center : PdfTextAlignment.Left;
        if (paragraph.Alignment == PdfTextAlignment.Left) paragraph.Right = Math.Max(first.To,reach[first]);
    }

    // The next lines above and below in the same direction, as far as nothing large lies between.
    IEnumerable<Line> Neighbors(Line line)
    {
        Obstacle(line);
        var (x,y,r,t) = line.Box;
        double far = 6*line.Size;
        foreach (var other in places!.Near((x-far,y-far,r+far,t+far)))
            if (other != line && Parallel(line,other.X,other.Y) && Math.Abs(other.Level-line.Level) is var way && way > .35*line.Size && way < far &&
                Math.Min(line.To,other.To)-Math.Max(line.From,other.From) > 0) yield return other;
    }

    // Whether the spaces of a line are wider or narrower than usual, because it goes from one edge to the other.
    bool Spread(Line line)
    {
        double usual = Space(line);
        var gaps = new List<double>();
        Letter? before = null;
        foreach (var letter in line.Letters)
        {
            if (letter.Blank) continue;
            if (before != null && Apart(before,letter) || before != null && line.Letters.IndexOf(letter) > line.Letters.IndexOf(before)+1) gaps.Add(letter.From-before.To);
            before = letter;
        }
        if (gaps.Count == 0) return false;
        gaps.Sort();
        return Math.Abs(gaps[gaps.Count/2]-usual) > .04*line.Size;
    }

    static double Middle(IEnumerable<double> values)
    {
        var sorted = values.Order().ToArray();
        return sorted[sorted.Length/2];
    }

    /// <summary>How much room the first word of a line would need at the end of the one before.</summary>
    /// <param name="other">The page of the next line, if it is another one.</param>
    internal double Follower(Line line,Line next,PageReading? other = null) => (other ?? this).Word(next)+(Joined(line.Read.Last(l => !l.Blank),next.Read.First(l => !l.Blank)) ? 0 : Space(line));

    // How far the lines of a paragraph can go whose words have not been spread. Each word that has not found room any more says that
    // the edge is before its end, and each line that it is behind the end of that one.
    double Room(Paragraph paragraph,Dictionary<Line,double> reach)
    {
        double least = paragraph.Lines.Max(l => l.To), most = double.MaxValue;
        for (int i = 0; i+1 < paragraph.Lines.Count; i++)
        {
            var (a,b) = (paragraph.Lines[i],paragraph.Lines[i+1]);
            most = Math.Min(most,a.To+Follower(a,b));
        }
        // The longest line has hardly ever used all the room there was, and the word that has not found any needs more than that.
        double column = paragraph.Lines.Max(l => reach[l]), mirrored = Edge(paragraph.Lines[0])-Math.Max(0,paragraph.Left), spare = Math.Min(.5*paragraph.Lines[0].Size,(most-least)/2), found = least;
        foreach (double edge in new[] { column,mirrored })
            if (edge > found && edge < most) found = edge;
        return Math.Max(least,Math.Min(Math.Clamp(found,least+Math.Max(0,spare),Math.Max(least+Math.Max(0,spare),most-spare)),paragraph.Lines.Max(Obstacle)-Margin(paragraph)));
    }

    // Text in a table keeps the same distance from the line on its right that it has from the one on its left.
    double Margin(Paragraph paragraph) => paragraph.Cell ? Math.Clamp(paragraph.Lines.Min(l => l.From)-paragraph.Lines.Max(Wall),0,.6*paragraph.Lines[0].Size) : 0;

    // Whether it stands in a row of a table: between lines, or beside single lines on the same height.
    bool Celled(Paragraph paragraph)
    {
        if (tags != null && paragraph.Lines[0].Letters.Find(l => !l.Blank) is { } letter && tags.Element(letter.Mark.Within,page) is { } element && tags.Around(element,"TD","TH","Table") != null) return true;
        if (Math.Abs(paragraph.Lines[0].X) < .9998 || rules.Count == 0) return false;
        // Something drawn above it, below it and beside it, all of them close.
        double left = paragraph.Lines.Min(l => l.From), right = paragraph.Lines.Max(l => l.To);
        var (top,bottom) = (paragraph.Lines[0],paragraph.Lines[^1]);
        double far = 1.5*top.Size;
        var (x,y) = top.At(left,top.Level+top.Above);
        var (r,t) = bottom.At(right,bottom.Level+bottom.Below);
        (x,r) = (Math.Min(x,r),Math.Max(x,r));
        (y,t) = (Math.Min(y,t),Math.Max(y,t));
        bool Lies((double X,double Y,double R,double T) box) => rules.Near(box).Any(rule => rule.Box is var b && b.T-b.Y <= 3 && b.X <= x+1 && b.R >= r-1 && !Underlines(rule,top) && !Underlines(rule,bottom));
        return Lies((x,y-far,r,y+.1*top.Size)) && Lies((x,t-.1*top.Size,r,t+far));
    }

    /// <summary>A part of what a paragraph says.</summary>
    /// <param name="Letter">None for a space that is only a distance, or the end of a line.</param>
    /// <param name="Start">Where it begins in the text of the paragraph. Some letters say nothing there.</param>
    /// <param name="Ends">Whether a line ends with it.</param>
    /// <param name="Fold">Whether it is the hyphen of a word that has been divided.</param>
    internal readonly record struct Piece(Letter? Letter,int Start,int End,bool Ends = false,bool Fold = false);

    /// <summary>What a paragraph says, its lines one after the other. Words that have been divided at the end of a line are whole again.</summary>
    internal (string Text,List<Piece> Pieces) Say(Paragraph paragraph)
    {
        var said = new StringBuilder();
        var pieces = new List<Piece>();
        Letter? before = null;
        for (int i = 0; i < paragraph.Lines.Count; i++)
        {
            var line = paragraph.Lines[i];
            var fold = i+1 < paragraph.Lines.Count ? Fold(paragraph,line,paragraph.Lines[i+1]) : null;
            Letter? group = null;
            foreach (var letter in line.Read)
            {
                if (group != null && letter.Start == group.Start && letter.End == group.End && letter.End > letter.Start && letter.Text != Text[letter.Start..letter.End])
                {
                    // One of several signs that stand for a text together.
                    pieces.Add(pieces.FindLast(p => p.Letter == group) with { Letter = letter });
                    before = letter;
                    continue;
                }
                if (before?.Line == line && !letter.Blank && !before.Blank && Parts(before,letter)) Gap();
                int start = said.Length;
                string own = letter.Inset != null || letter.Text != letter.Named || letter.Text.Length == 0 && !letter.Blank && Text.AsSpan(letter.Start,letter.End-letter.Start) is " " ? letter.Text : letter.End > letter.Start ? Plain(Text[letter.Start..letter.End]) : "";
                if (letter == fold) own = "";
                if (!letter.Blank) said.Append(own);
                else if (Open()) said.Append(' ');
                pieces.Add(new(letter,start,said.Length,Fold:letter == fold));
                before = group = letter;
            }
            if (i+1 == paragraph.Lines.Count) break;
            int end = said.Length;
            if (fold == null && Open() && !Joined(line,paragraph.Lines[i+1])) said.Append(' ');
            pieces.Add(new(null,end,said.Length,Ends:true));
        }
        while (said.Length != 0 && said[^1] == ' ') said.Length--;
        for (int i = pieces.Count-1; i >= 0 && pieces[i].End > said.Length; i--) pieces[i] = pieces[i] with { Start = Math.Min(pieces[i].Start,said.Length), End = said.Length };
        return (said.ToString(),pieces);

        // The fonts of some files only name the shapes that Arabic letters have within a word.
        static string Plain(string text) => text.AsSpan().ContainsAnyInRange('\ufb1d','\ufdff') || text.AsSpan().ContainsAnyInRange('\ufe70','\ufefc') ? text.Normalize(NormalizationForm.FormKC) : text;

        bool Open() => said.Length != 0 && said[^1] != ' ';

        void Gap()
        {
            if (!Open()) return;
            said.Append(' ');
            pieces.Add(new(null,said.Length-1,said.Length));
        }
    }

    bool? divides;

    // Whether words are divided on this page at all. The hyphens of "well-known" and the like end one line in a hundred.
    bool Divides
    {
        get
        {
            if (divides is bool known) return known;
            int lines = 0, hyphens = 0;
            foreach (var paragraph in Paragraphs)
                for (int i = 0; i+1 < paragraph.Lines.Count; i++)
                {
                    lines++;
                    if (paragraph.Lines[i].Read.Last(l => !l.Blank).Text is "-" or "\u2010" && paragraph.Lines[i+1].Read.First(l => !l.Blank).Text is { Length:>0 } after && char.IsLower(after[0])) hyphens++;
                }
            return (divides = hyphens > 1 && hyphens > .03*lines || hyphens == 1 && lines < 12).Value;
        }
    }

    /// <summary>14.8.2.5.3. The hyphen at the end of a line that is only there because the line ends.</summary>
    /// <param name="beyond">The page on which the other line stands, if it is another one.</param>
    internal Letter? Fold(Paragraph paragraph,Line line,Line next,PageReading? beyond = null)
    {
        bool Said(string word) => Text.Contains(word,StringComparison.OrdinalIgnoreCase) || beyond?.Text.Contains(word,StringComparison.OrdinalIgnoreCase) == true;
        var letters = line.Read.ToArray();
        int last = Array.FindLastIndex(letters,l => !l.Blank);
        var hyphen = letters[last];
        string own = hyphen.End > hyphen.Start ? Text[hyphen.Start..hyphen.End] : hyphen.Text;
        if (own == "\u00ad") return hyphen;
        // "Haupt- und Nebensatz"
        if (own is not ("-" or "\u2010") || last == 0 || last+1 < letters.Length || !Letters(letters[last-1])) return null;
        string before = string.Concat(letters.Take(last).Reverse().TakeWhile(Letters).Reverse().Select(l => l.Text));
        string after = string.Concat(next.Read.SkipWhile(l => l.Blank).TakeWhile(Letters).Select(l => l.Text));
        // The hyphens in an address belong to it.
        if (letters.Take(last).Reverse().TakeWhile(l => !l.Blank).Concat(next.Read.SkipWhile(l => l.Blank).TakeWhile(l => !l.Blank)).Any(l => l.Text is "/" or "\\" or "@" or "=" or "_")) return null;
        if (before.Length < 2 || after.Length == 0 || !char.IsLower(after[0]) || after is "und" or "oder" or "bis" or "bzw" or "sowie" or "and" or "or" or "to" or "et" or "ou" or "y" or "o" or "e") return null;
        if (Said(before+own+after)) return null;
        return Divides || beyond?.Divides == true || paragraph.Alignment == PdfTextAlignment.Justify || Said(before+after) ? hyphen : null;

        static bool Letters(Letter letter) => letter.Text.Length != 0 && letter.Text.All(char.IsLetter);
    }
}
