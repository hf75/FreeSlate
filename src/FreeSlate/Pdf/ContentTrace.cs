using System.Text;
using FreeSlate.Html;
using FreeSlate.Metafiles;

namespace FreeSlate.Pdf;

/// <summary>What the programs of a page draw, and which of their operators do it. Everything counts, also what is covered,
/// clipped away, invisible or on a hidden layer. Places are those on the page as it is shown.</summary>
sealed class ContentTrace(CancellationToken token)
{
    /// <summary>A content stream that is carried out: the page itself, or a form, a pattern or a mask that an operator of
    /// another one calls. One that is called twice is there twice.</summary>
    internal sealed class Run(byte[] data,Dict resources,Dict? owner,string kind,Run? caller,int at)
    {
        internal readonly byte[] Data = data;
        internal readonly Dict Resources = resources;
        internal readonly Dict? Owner = owner;
        internal readonly string Kind = kind;
        internal readonly Run? Caller = caller;
        /// <summary>Where the operator of the caller stands in its program.</summary>
        internal readonly int At = at;
        /// <summary>The cell of a pattern that shows up in several places.</summary>
        internal bool Repeated;
        internal readonly List<Mark> Marks = [];
    }

    /// <param name="at">Where the operator stands in the program.</param>
    /// <param name="ctm">From the space of the program at this moment to the page.</param>
    internal abstract class Mark(int at,Matrix ctm)
    {
        internal readonly int At = at;
        internal readonly Matrix Ctm = ctm;
    }

    internal sealed class PathMark(int at,Matrix ctm,bool fill,bool stroke,bool evenOdd,bool? clip,(double X,double Y,double R,double T) box) : Mark(at,ctm)
    {
        internal readonly bool Fill = fill, Stroke = stroke, EvenOdd = evenOdd;
        /// <summary>Whether it becomes the clip path as well, and then whether by the even-odd rule.</summary>
        internal readonly bool? Clip = clip;
        internal readonly (double X,double Y,double R,double T) Box = box;
        internal double Width, Miter, Phase;
        internal int Cap, Join;
        internal double[] Dash = [];
    }

    internal sealed class ImageMark(int at,Matrix ctm,Dict image) : Mark(at,ctm)
    {
        internal readonly Dict Image = image;
    }

    /// <param name="pattern">The pattern whose shading it is, if the operator only chooses it. Then the matrix is the one of the
    /// pattern.</param>
    internal sealed class ShadingMark(int at,Matrix ctm,Dict shading,(double X,double Y,double R,double T) clip,Dict? pattern = null) : Mark(at,ctm)
    {
        internal readonly Dict Shading = shading;
        internal readonly Dict? Pattern = pattern;
        /// <summary>What the clip paths leave of the page at most.</summary>
        internal readonly (double X,double Y,double R,double T) Clip = clip;
    }

    /// <summary>What is not drawn because nobody can read it.</summary>
    internal sealed class UnreadMark(int at,Matrix ctm) : Mark(at,ctm);

    /// <summary>A string that is shown. An operator can show several of them, which are the parts of its array.</summary>
    internal sealed class TextMark(int at,Matrix ctm,int part,byte[] bytes) : Mark(at,ctm)
    {
        internal readonly int Part = part;
        internal readonly byte[] Bytes = bytes;
        /// <summary>None if the program names a font that is not there.</summary>
        internal PdfFont? Font;
        internal double Size, CharSpace, WordSpace, Scale = 1, Rise;
        internal int Mode;
        /// <summary>The text matrix before the first letter.</summary>
        internal Matrix Text;
        internal readonly List<Letter> Letters = [];
    }

    /// <param name="At">Where its code begins in the string.</param>
    /// <param name="Back">The number of an array that moves the pen as far as the letter does.</param>
    /// <param name="Place">From the em of the letter, which stands on the line at its origin, to the page.</param>
    /// <param name="Ink">What it covers in this em: left, bottom, right, top. None if it draws nothing.</param>
    internal readonly record struct Letter(int At,int Length,string Text,double Back,Matrix Place,double Width,
        (double X,double Y,double R,double T)? Ink);

    internal readonly List<Run> Runs = [];
    /// <summary>Patterns whose cell shows up in several places.</summary>
    internal readonly HashSet<Dict> Repeated = new(ReferenceEqualityComparer.Instance);
    /// <summary>Marks of pictures and shadings whose operator does not draw them any more.</summary>
    internal readonly HashSet<Mark> Gone = new(ReferenceEqualityComparer.Instance);
    internal Run? Current;
    internal int At, Part;
    int remaining = 4_000_000;

    internal void Charge()
    {
        if (--remaining < 0) throw new InvalidDataException("PDF content object limit.");
        if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
    }

    internal void Add(Mark mark)
    {
        Charge();
        Current!.Marks.Add(mark);
    }

    internal (Run? Run,int At) Enter(byte[] data,Dict resources,Dict? owner,string kind)
    {
        Charge();
        var before = (Current,At);
        Runs.Add(Current = new(data,resources,owner,kind,before.Current,before.At));
        return before;
    }

    internal void Leave((Run? Run,int At) before) => (Current,At) = before;

    // The path that is being made.
    (double X,double Y,double R,double T) box = Nothing;
    internal static (double X,double Y,double R,double T) Nothing => (double.MaxValue,double.MaxValue,double.MinValue,double.MinValue);

    internal void Reach(double x,double y) => box = Around(box,x,y);

    internal static (double X,double Y,double R,double T) Around((double X,double Y,double R,double T) box,double x,double y) =>
        (Math.Min(box.X,x),Math.Min(box.Y,y),Math.Max(box.R,x),Math.Max(box.T,y));

    internal (double X,double Y,double R,double T) TakeBox()
    {
        var made = box;
        box = Nothing;
        return made;
    }

    /// <summary>The cells of patterns, by the operator that chose the pattern.</summary>
    internal readonly Dictionary<(Run Run,int At),(Run? Cell,int X,int Y)> Cells = [];

    readonly Dictionary<string,(double X,double Y,double R,double T)?> outlines = new(ReferenceEqualityComparer.Instance);
    internal readonly Dictionary<Dict,(double X,double Y,double R,double T)?> Procedures = [];

    /// <summary>What an outline covers in its own units.</summary>
    internal (double X,double Y,double R,double T)? Extent(string path)
    {
        if (outlines.TryGetValue(path,out var known)) return known;
        var box = Nothing;
        foreach (var piece in PathData.Read(path,Matrix.Identity))
        {
            if (piece.Kind == 'Z') continue;
            box = Around(box,piece.First.X,piece.First.Y);
            if (piece.Kind == 'C') box = Around(Around(box,piece.Second.X,piece.Second.Y),piece.End.X,piece.End.Y);
        }
        return outlines[path] = box.R < box.X ? null : box;
    }

    internal static (double X,double Y,double R,double T) Mapped(Matrix m,(double X,double Y,double R,double T) box)
    {
        var result = Nothing;
        foreach (var corner in Corners(box))
        {
            var (x,y) = m.Map(corner);
            result = Around(result,x,y);
        }
        return result;
    }

    internal static (double X,double Y,double R,double T) Common((double X,double Y,double R,double T) a,(double X,double Y,double R,double T) b) =>
        (Math.Max(a.X,b.X),Math.Max(a.Y,b.Y),Math.Min(a.R,b.R),Math.Min(a.T,b.T));

    internal static (double X,double Y,double R,double T) Union((double X,double Y,double R,double T) a,(double X,double Y,double R,double T) b) =>
        (Math.Min(a.X,b.X),Math.Min(a.Y,b.Y),Math.Max(a.R,b.R),Math.Max(a.T,b.T));

    internal static (double X,double Y)[] Corners((double X,double Y,double R,double T) box) => [(box.X,box.Y),(box.R,box.Y),(box.R,box.T),(box.X,box.T)];

    internal int Depth { get; init; }

    /// <summary>The corners of what a mark covers at most.</summary>
    internal static IEnumerable<(double X,double Y)> Covered(Mark mark) => mark switch
    {
        PathMark p => Corners(p.Stroke ? (p.Box.X-p.Width/2,p.Box.Y-p.Width/2,p.Box.R+p.Width/2,p.Box.T+p.Width/2) : p.Box).Select(p.Ctm.Map),
        ImageMark i => Corners((0,0,1,1)).Select(i.Ctm.Map),
        TextMark t => t.Letters.Where(l => l.Ink != null).SelectMany(l => Corners(l.Ink!.Value).Select(l.Place.Map)),
        _ => []
    };
}

sealed partial class Interpreter
{
    internal ContentTrace? Trace { get; init; }

    /// <summary>Carry out the program of the page for its trace, without drawing anything.</summary>
    internal void TracePage()
    {
        colorResources = file.Dictionary(page.Resources.Get("ColorSpace"));
        var (program,_) = PageProgram();
        if (program != null) Execute(program,new State(page.Transform,[]) { ClipBox = (-1e6,-1e6,1e6,1e6) },page.Resources);
    }

    void TracePath(State s,Dict resources,bool fill,bool stroke,bool evenOdd,bool? clip)
    {
        var box = Trace!.TakeBox();
        if (box.R < box.X) return;
        Trace.Add(new ContentTrace.PathMark(Trace.At,s.Ctm,fill,stroke,evenOdd,clip,box)
        {
            Width = s.Width, Miter = s.Miter, Cap = s.Cap, Join = s.Join, Dash = s.Dash, Phase = s.Offset
        });
        var shape = ContentTrace.Mapped(s.Ctm,box);
        if (fill) TracePattern(s,s.Pattern,s.FillSetter,ContentTrace.Common(shape,s.ClipBox),resources);
        if (stroke) TracePattern(s,s.StrokePattern,s.StrokeSetter,ContentTrace.Common(shape,s.ClipBox),resources);
        if (clip != null) s.ClipBox = ContentTrace.Common(s.ClipBox,shape);
    }

    void TraceImage(State s,Dict image,Dict resources)
    {
        Trace!.Add(new ContentTrace.ImageMark(Trace.At,s.Ctm,image));
        if (file.Resolve(image.Get("ImageMask")) is true) TracePattern(s,s.Pattern,s.FillSetter,ContentTrace.Mapped(s.Ctm,(0,0,1,1)),resources);
    }

    // 8.7.3. The cell of a pattern that shows up once on the page is like a form.
    void TracePattern(State s,Dict? pattern,(ContentTrace.Run Run,int At)? setter,(double X,double Y,double R,double T) shape,Dict resources)
    {
        if (pattern == null || setter is not { } key || active.Contains(pattern) || shape.R <= shape.X || shape.T <= shape.Y) return;
        if (pattern.Stream == null)
        {
            // 8.7.4.3. Only a mesh can say something about a part of the page.
            if (file.Dictionary(pattern.Get("Shading")) is { Stream:not null } mesh && Trace!.Cells.TryAdd(key,default))
                key.Run.Marks.Add(new ContentTrace.ShadingMark(key.At,s.PatternBase.Then(MatrixOf(file.Numbers(pattern.Get("Matrix")))),mesh,ContentTrace.Nothing,pattern));
            return;
        }
        double dx = Math.Abs(file.Num(pattern.Get("XStep"))), dy = Math.Abs(file.Num(pattern.Get("YStep")));
        var matrix = MatrixOf(file.Numbers(pattern.Get("Matrix")));
        var cell = s.PatternBase.Then(matrix);
        if (dx == 0 || dy == 0 || file.Rectangle(pattern.Get("BBox")) is not [var a,var b,var c,var d] || Math.Abs(cell.A*cell.D-cell.B*cell.C) < 1e-12) return;
        var (x,y,r,t) = ContentTrace.Mapped(cell.Invert(),shape);
        // Neighbors that only touch the border of the shape do not count.
        double sideways = Math.Min(dx/50,(r-x)/4), upwards = Math.Min(dy/50,(t-y)/4);
        double first = Math.Ceiling((x+sideways-c)/dx), last = Math.Floor((r-sideways-a)/dx), low = Math.Ceiling((y+upwards-d)/dy), high = Math.Floor((t-upwards-b)/dy);
        if (last < first || high < low || !double.IsFinite(first+last+low+high) || Math.Abs(first) > 1e6 || Math.Abs(low) > 1e6) return;
        bool several = last > first || high > low, seen = Trace!.Cells.TryGetValue(key,out var known);
        if (seen)
        {
            if (known.Cell == null || !several && known.X == (int)first && known.Y == (int)low) return;
            known.Cell.Repeated = true;
            Trace.Repeated.Add(pattern);
            return;
        }
        Trace.Cells[key] = default;
        if (several)
        {
            Trace.Repeated.Add(pattern);
            return;
        }
        var before = (Trace.Current,Trace.At);
        int number = Trace.Runs.Count;
        patternDepth++;
        try
        {
            Trace.Leave(key);
            var place = cell.Then(Matrix.Translate(first*dx,low*dy)).Then(matrix.Invert());
            Form((s.PatternParent ?? s) with { Ctm = place,Pattern = null,StrokePattern = null },pattern,resources,kind:"Pattern");
        }
        finally
        {
            patternDepth--;
            Trace.Leave(before);
        }
        if (Trace.Runs.Count > number) Trace.Cells[key] = (Trace.Runs[number],(int)first,(int)low);
    }

    // A string whose font is not there still says something. It is known where it begins.
    void TraceLost(State s,byte[] bytes) => Trace!.Add(new ContentTrace.TextMark(Trace.At,s.Ctm,Trace.Part,bytes) { Size = s.Size, Text = s.Text });

    ContentTrace.TextMark TraceText(State s,byte[] bytes)
    {
        var mark = new ContentTrace.TextMark(Trace!.At,s.Ctm,Trace.Part,bytes)
        {
            Font = s.Font, Size = s.Size, CharSpace = s.CharSpace, WordSpace = s.WordSpace, Scale = s.Scale, Rise = s.Rise, Mode = s.Mode, Text = s.Text
        };
        Trace.Add(mark);
        return mark;
    }

    void TraceLetter(State s,ContentTrace.TextMark mark,PdfFont.Letter g,int at,int length)
    {
        Trace!.Charge();
        var font = s.Font!;
        var local = s.Text.Then(Matrix.Translate(0,s.Rise)).Then(Matrix.Scale(s.Size*s.Scale,s.Size));
        if (font.Vertical) local = local.Then(Matrix.Translate(-g.OriginX,-g.OriginY));
        (double X,double Y,double R,double T)? ink = null;
        if (font.Type3 is { } type3) ink = type3.Lookup(g.Procedure) is { } program ? ProcedureInk(type3,program) : null;
        else if (g.Path.Length != 0 && Trace.Extent(g.Path) is { } box) ink = ContentTrace.Mapped(g.InkTransform(1),box);
        double spacing = s.CharSpace+(g.Space ? s.WordSpace : 0), advance = font.Vertical ? g.AdvanceY : g.Width;
        mark.Letters.Add(new(at,length,g.Text,s.Size == 0 ? 0 : -1000*(advance+spacing/s.Size),s.Ctm.Then(local),g.Width,ink));
    }

    // 9.6.5. The glyph says what it covers, or it is found out by carrying it out.
    (double X,double Y,double R,double T)? ProcedureInk(PdfType3 font,PdfType3.Program program)
    {
        if (Trace!.Procedures.TryGetValue(program.Stream,out var known)) return known;
        (double X,double Y,double R,double T)? ink = null;
        if (program.Bounds is [var x,var y,var r,var t] && r > x && t > y) ink = (x,y,r,t);
        else if (Trace.Depth < 4)
        {
            var inner = new ContentTrace(TraceToken) { Depth = Trace.Depth+1 };
            var reader = new Interpreter(file,fonts,hidden,page,destination) { Trace = inner,TraceToken = TraceToken };
            reader.Execute(file.Decode(program.Stream),new State(Matrix.Identity,[]),file.ProgramResources(program.Stream,page.Resources,true,font.Resources),program.Stream,kind:"Type3");
            var box = ContentTrace.Nothing;
            foreach (var run in inner.Runs)
                foreach (var part in run.Marks)
                    foreach (var (px,py) in ContentTrace.Covered(part))
                        box = ContentTrace.Around(box,px,py);
            if (box.R >= box.X) ink = box;
        }
        return Trace.Procedures[program.Stream] = ink is { } own ? ContentTrace.Mapped(font.Transform,own) : null;
    }
}
