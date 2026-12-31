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
        /// <summary>The layers around it, those that the program itself has parts on, and how many parts of the callers are open.</summary>
        internal Scope? Around;
        internal Part? Within;
        internal readonly List<Dict> Layers = [];
        internal int Depth;
    }

    /// <summary>8.11. The layers on which something is drawn, the innermost one first. It is seen where all of them are.</summary>
    internal sealed record Scope(Dict Layer,Scope? Outer);

    /// <summary>14.6. A part of a program that says something about what it draws, and the one around it, which can be one of the caller.</summary>
    /// <param name="Content">The number by which the tags of the document refer to it.</param>
    internal sealed record Part(Run Run,int At,string Tag,Dict? Properties,int? Content,Part? Outer);

    /// <summary>The operators that have chosen a color, which can stand in the program of a caller: first the one for its space, if the
    /// other one relies on it.</summary>
    /// <param name="Base">The space in which a pattern lies.</param>
    internal sealed record Paint(uint Color,Dict? Pattern,Matrix Base,(Run Run,int At)? Space,(Run Run,int At)? Value);

    /// <summary>8.5.4. A clip path, and the one that was there before. That of a form has no operator.</summary>
    /// <param name="Exact">Whether it is precisely the box.</param>
    internal sealed record Cut(Run Run,int At,(double X,double Y,double R,double T) Box,bool Exact,Cut? Outer)
    {
        /// <summary>The path. Only there if the trace takes note of paths.</summary>
        internal PathMark? Shape { get; init; }
    }

    /// <summary>How a mark looks on the page, as far as it matters for whether anybody can see it.</summary>
    /// <param name="order">When it is drawn. What comes later lies above it.</param>
    /// <param name="exact">Whether the clip path is precisely the box.</param>
    internal sealed class Look(int order,Scope? layer,(double X,double Y,double R,double T) clip,bool exact)
    {
        internal readonly int Order = order;
        internal readonly Scope? Layer = layer;
        /// <summary>What the clip paths leave of the page at most.</summary>
        internal readonly (double X,double Y,double R,double T) Clip = clip;
        internal readonly bool Exact = exact;
        /// <summary>Whether it leaves no trace on the page: text that is only there to be found, or something completely transparent.</summary>
        internal bool Blank;
        /// <summary>The color of all of it, if there is just one.</summary>
        internal uint? Color;
        /// <summary>The surfaces it has that let nothing through.</summary>
        internal IReadOnlyList<ConvexArea> Covers = [];
    }

    /// <param name="at">Where the operator stands in the program.</param>
    /// <param name="ctm">From the space of the program at this moment to the page.</param>
    internal abstract class Mark(int at,Matrix ctm)
    {
        internal readonly int At = at;
        internal readonly Matrix Ctm = ctm;
        /// <summary>Only there if the trace takes note of it.</summary>
        internal Look? Look;
        /// <summary>Whether it is on a layer that is off.</summary>
        internal bool Hidden;
        internal Part? Within;
        internal Cut? Cut;
        internal Paint? Fills, Strokes;
    }

    internal sealed class PathMark(int at,Matrix ctm,bool fill,bool stroke,bool evenOdd,bool? clip,(double X,double Y,double R,double T) box) : Mark(at,ctm)
    {
        internal readonly bool Fill = fill, Stroke = stroke, EvenOdd = evenOdd;
        /// <summary>Whether it is only a clip path.</summary>
        internal bool Unpainted => !Fill && !Stroke;
        /// <summary>Whether it becomes the clip path as well, and then whether by the even-odd rule.</summary>
        internal readonly bool? Clip = clip;
        internal readonly (double X,double Y,double R,double T) Box = box;
        internal double Width, Miter, Phase;
        internal int Cap, Join, Figures;
        /// <summary>Whether lines meet in it, whose corner can reach far beyond them.</summary>
        internal bool Corners;
        internal double[] Dash = [];
        /// <summary>Only there if the trace takes note of it.</summary>
        internal Form? Form;
        /// <summary>The path itself, in the units of its program. Only there if the trace takes note of it.</summary>
        internal string? Path;
        /// <summary>How much of what lies below cannot be seen any more, from 0 to 1.</summary>
        internal double FillAlpha = 1, StrokeAlpha = 1;
    }

    /// <summary>What tells the shape of a path from others, wherever it stands on the page and whatever its operators are: how long its
    /// lines are, the area inside of them, where their middle is in its box, and how far they are from it.</summary>
    /// <param name="Upright">Whether all of its lines go across or upright.</param>
    internal sealed record Form(double Length,double Area,double X,double Y,double Wide,double High,double Skew,bool Upright)
    {
        internal static Form Of(string path,Matrix ctm)
        {
            double length = 0, area = 0, x = 0, y = 0, xx = 0, yy = 0, xy = 0;
            bool upright = true;
            var box = Nothing;
            (double X,double Y) start = default, pen = default;
            foreach (var piece in PathData.Read(path,ctm))
                switch (piece.Kind)
                {
                    case 'M': start = pen = piece.First; break;
                    case 'L': Go(piece.First); break;
                    case 'Z': Go(start); break;
                    default:
                        Go(piece.First);
                        Go(piece.Second);
                        Go(piece.End);
                        upright = false;
                        break;
                }
            if (length == 0) return new(0,0,0,0,0,0,0,true);
            (x,y) = (x/length,y/length);
            static double Spread(double sum) => Math.Sign(sum)*Math.Sqrt(Math.Abs(sum));
            return new(length,area,x-box.X,y-box.Y,Spread(xx/length-x*x),Spread(yy/length-y*y),Spread(xy/length-x*y),upright);

            void Go((double X,double Y) to)
            {
                double way = double.Hypot(to.X-pen.X,to.Y-pen.Y), mx = (to.X+pen.X)/2, my = (to.Y+pen.Y)/2;
                area += ((pen.X-start.X)*(to.Y-start.Y)-(to.X-start.X)*(pen.Y-start.Y))/2;
                (length,x,y,xx,yy,xy) = (length+way,x+way*mx,y+way*my,xx+way*mx*mx,yy+way*my*my,xy+way*mx*my);
                upright &= Math.Abs(to.X-pen.X) < .05 || Math.Abs(to.Y-pen.Y) < .05;
                box = Around(Around(box,pen.X,pen.Y),to.X,to.Y);
                pen = to;
            }
        }

        internal bool Alike(Form other)
        {
            double near = .3+.002*Math.Max(Wide+High,other.Wide+other.High);
            return Math.Abs(Length-other.Length) <= .5+.004*Length && Math.Abs(Area-other.Area) <= 1+.6*Math.Sqrt(Math.Abs(Area))+.004*Math.Abs(Area) && Math.Abs(X-other.X) <= near && Math.Abs(Y-other.Y) <= near &&
                Math.Abs(Wide-other.Wide) <= near && Math.Abs(High-other.High) <= near && Math.Abs(Skew-other.Skew) <= 3*near;
        }
    }

    /// <summary>Whether it takes note of the shapes of paths.</summary>
    internal bool Forms { get; init; }

    /// <summary>Whether it takes note of the paths themselves, for drawing them again.</summary>
    internal bool Paths { get; init; }

    internal sealed class ImageMark(int at,Matrix ctm,Dict image) : Mark(at,ctm)
    {
        internal readonly Dict Image = image;
        /// <summary>In pixels.</summary>
        internal int Width, Height;
        internal double Alpha = 1;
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
        /// <summary>9.4.1. Which text object of the page it is drawn in, counted from the first one.</summary>
        internal int Object;
        /// <summary>The text matrix before the first letter, and the one that the next line begins from.</summary>
        internal Matrix Text, Line;
        /// <summary>The operator that has chosen the font, unless it came with other parameters.</summary>
        internal (Run Run,int At)? Setter;
        /// <summary>The width of lines, with which some programs make letters bold.</summary>
        internal double Pen;
        /// <summary>9.3.6. The clip path that its letters are a part of.</summary>
        internal Cut? Shape;
        internal readonly List<Letter> Letters = [];
    }

    /// <param name="At">Where its code begins in the string.</param>
    /// <param name="Back">The number of an array that moves the pen as far as the letter does.</param>
    /// <param name="Place">From the em of the letter, which stands on the line at its origin, to the page.</param>
    /// <param name="Ink">What it covers in this em: left, bottom, right, top. None if it draws nothing.</param>
    internal readonly record struct Letter(int At,int Length,string Text,double Back,Matrix Place,double Width,
        (double X,double Y,double R,double T)? Ink)
    {
        /// <summary>The number of what draws it in the program of the font.</summary>
        internal uint Glyph { get; init; }
        /// <summary>Its outline. Only there if the trace takes note of paths.</summary>
        internal Outline? Shape { get; init; }
        /// <summary>Whether a bracket looks like what the program says that it is (1) or like the other one of its pair (-1), because some say what they meant and others what stands on the page. Zero if its outline does not tell it.</summary>
        internal int Leans { get; init; }
    }

    /// <param name="Place">From the units of the path to the page.</param>
    internal sealed record Outline(string Path,Matrix Place);

    internal readonly List<Run> Runs = [];
    /// <summary>Patterns whose cell shows up in several places.</summary>
    internal readonly HashSet<Dict> Repeated = new(ReferenceEqualityComparer.Instance);
    /// <summary>Marks of pictures and shadings whose operator does not draw them any more.</summary>
    internal readonly HashSet<Mark> Gone = new(ReferenceEqualityComparer.Instance);
    /// <summary>Forms whose operator does not draw them any more.</summary>
    internal readonly HashSet<Run> Left = new(ReferenceEqualityComparer.Instance);

    /// <summary>The pictures that show on the page, without masks and patterns.</summary>
    internal IEnumerable<(Run Run,ImageMark Mark)> Pictures()
    {
        foreach (var run in Runs)
            if (!PageSight.Apart(run))
                foreach (var mark in run.Marks)
                    if (mark is ImageMark { Hidden:false,Look.Blank:false } picture) yield return (run,picture);
    }

    /// <summary>Whether the page does not get to a program any more.</summary>
    internal bool IsLeft(Run? run)
    {
        for (; run != null && Left.Count != 0; run = run.Caller)
            if (Left.Contains(run)) return true;
        return false;
    }
    internal Run? Current;
    internal int At, Item;
    int remaining = 4_000_000, order;

    /// <summary>Whether to take note of how everything looks.</summary>
    internal bool Looks { get; init; }
    /// <summary>How many text objects have begun.</summary>
    internal int Objects;

    /// <summary>The thin lines that paths draw, and the sides of boxes, as far as they go across or down.</summary>
    internal List<PageReading.Rule>? Rules { get; init; }

    internal void Rule(PathMark mark,StringBuilder path)
    {
        if (path.Length > 200_000) return;
        var points = new List<(double X,double Y)>();
        bool curved = false, closed = false;
        foreach (var piece in PathData.Read(path.ToString(),mark.Ctm))
        {
            if (piece.Kind == 'M') Finish();
            if (piece.Kind == 'Z') closed = true;
            else points.Add(piece.Kind == 'C' ? piece.End : piece.First);
            curved |= piece.Kind == 'C';
        }
        Finish();

        void Finish()
        {
            if (points.Count > 1 && !curved && points.Count < 1000 && Rules!.Count < 200_000)
            {
                var box = Nothing;
                foreach (var (x,y) in points) box = Around(box,x,y);
                bool upright = true;
                int count = closed || mark.Fill ? points.Count : points.Count-1;
                for (int i = 0; i < count && upright; i++)
                {
                    var (a,b) = (points[i],points[(i+1)%points.Count]);
                    upright = Math.Abs(a.X-b.X) < .05 || Math.Abs(a.Y-b.Y) < .05;
                }
                if (upright && (box.R-box.X < 3 || box.T-box.Y < 3)) Rules.Add(new(mark,box,false));
                else if (upright)
                    for (int i = 0; i < count; i++)
                    {
                        var (a,b) = (points[i],points[(i+1)%points.Count]);
                        Rules.Add(new(mark,Around(Around(Nothing,a.X,a.Y),b.X,b.Y),mark.Fill && !mark.Stroke || points.Count > 2));
                    }
            }
            points.Clear();
            (curved,closed) = (false,false);
        }
    }
    Scope? layer;
    internal Scope? Layer
    {
        get => layer;
        set
        {
            if (layer == value) return;
            layer = value;
            Hidden = false;
            for (var scope = value; scope != null && Shown != null && !Hidden; scope = scope.Outer) Hidden = !Shown(scope.Layer);
        }
    }

    /// <summary>Whether a layer is on. The trace goes through all of them.</summary>
    internal Func<Dict,bool>? Shown { get; init; }
    /// <summary>Whether what is drawn now is on a layer that is off.</summary>
    internal bool Hidden { get; private set; }
    internal Part? Within;
    readonly Stack<(Scope? Layer,Part? Within)> parts = new();

    /// <summary>14.6.2. A part of a program begins, which can belong to a layer.</summary>
    internal void Open(string tag,Dict? properties,int? content,bool layer)
    {
        parts.Push((Layer,Within));
        Within = new(Current!,At,tag,properties,content,Within);
        if (!layer || properties == null) return;
        Layer = new(properties,Layer);
        Current!.Layers.Add(properties);
    }

    internal void Close() => (Layer,Within) = parts.Pop();

    internal int Next() => order++;

    internal void Charge()
    {
        if (--remaining < 0) throw new InvalidDataException("PDF content object limit.");
        if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
    }

    internal void Add(Mark mark)
    {
        Charge();
        (mark.Hidden,mark.Within) = (Hidden,Within);
        Current!.Marks.Add(mark);
    }

    internal (Run? Run,int At) Enter(byte[] data,Dict resources,Dict? owner,string kind)
    {
        Charge();
        var before = (Current,At);
        Runs.Add(Current = new(data,resources,owner,kind,before.Current,before.At) { Around = Layer, Within = Within, Depth = parts.Count });
        return before;
    }

    internal void Leave((Run? Run,int At) before)
    {
        (Layer,Within) = (Current!.Around,Current.Within);
        while (parts.Count > Current.Depth) parts.Pop();
        (Current,At) = before;
    }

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
    /// <summary>The resources of the font whose letters these programs are.</summary>
    internal readonly Dictionary<Dict,Dict?> Lettering = [];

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

    readonly Dictionary<string,int> leans = new(ReferenceEqualityComparer.Instance);

    /// <summary>Whether the middle of an outline lies further to the left (-1) or to the right (1) than its ends, as that of a bracket does.</summary>
    internal int Lean(string path)
    {
        if (leans.TryGetValue(path,out int known)) return known;
        if (Extent(path) is not { } box) return leans[path] = 0;
        double middle = (box.Y+box.T)/2, first = double.PositiveInfinity, last = double.NegativeInfinity;
        (double X,double Y) start = default, pen = default;
        foreach (var piece in PathData.Read(path,Matrix.Identity))
        {
            if (piece.Kind == 'M') start = pen = piece.First;
            else if (piece.Kind == 'L') To(piece.First);
            else if (piece.Kind == 'Z') To(start);
            else
            {
                var from = pen;
                for (int i = 1; i <= 8; i++)
                {
                    double t = i/8.0, u = 1-t, a = u*u*u, b = 3*u*u*t, c = 3*u*t*t, d = t*t*t;
                    To((a*from.X+b*piece.First.X+c*piece.Second.X+d*piece.End.X,a*from.Y+b*piece.First.Y+c*piece.Second.Y+d*piece.End.Y));
                }
            }
        }
        double lean = first > last ? 0 : ((first+last)/2-(box.X+box.R)/2)/(box.R-box.X);
        return leans[path] = lean < -.05 ? -1 : lean > .05 ? 1 : 0;

        void To((double X,double Y) next)
        {
            if (pen.Y != next.Y && (pen.Y-middle)*(next.Y-middle) <= 0)
            {
                double x = pen.X+(next.X-pen.X)*(middle-pen.Y)/(next.Y-pen.Y);
                (first,last) = (Math.Min(first,x),Math.Max(last,x));
            }
            pen = next;
        }
    }

    /// <summary>Whether a box is one again on the page.</summary>
    internal static bool Upright(Matrix m) => Math.Abs(m.B)+Math.Abs(m.C) < 1e-6*(Math.Abs(m.A)+Math.Abs(m.D)) || Math.Abs(m.A)+Math.Abs(m.D) < 1e-6*(Math.Abs(m.B)+Math.Abs(m.C));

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

    /// <summary>The same for forms that are drawn above the page, for example the looks of fields, each with the way to its place.</summary>
    internal void TraceLooks(params IReadOnlyList<(Matrix Place,Dict Look)> more)
    {
        if (more.Count == 0) return;
        var (calls,looks) = (new StringBuilder(),new Dict());
        foreach (var (place,look) in more)
        {
            string name = "L"+looks.Count;
            looks[name] = look;
            calls.Append("q ").Append(PageOverlay.Numbers(place)).Append(" cm /").Append(name).Append(" Do Q\n");
        }
        Execute(Encoding.ASCII.GetBytes(calls.ToString()),new State(page.Transform,[]) { ClipBox = (-1e6,-1e6,1e6,1e6) },new Dict { ["XObject"] = looks });
    }

    void TracePath(State s,Dict resources,bool fill,bool stroke,bool evenOdd,bool? clip,StringBuilder path)
    {
        var box = Trace!.TakeBox();
        if (box.R < box.X)
        {
            s.ClipExact &= clip == null;
            return;
        }
        var mark = new ContentTrace.PathMark(Trace.At,s.Ctm,fill,stroke,evenOdd,clip,box)
        {
            Width = s.Width, Miter = s.Miter, Cap = s.Cap, Join = s.Join, Dash = s.Dash, Phase = s.Offset, Cut = s.Cuts, Fills = s.FillPaint, Strokes = s.StrokePaint,
            Path = Trace.Paths ? path.ToString() : null, FillAlpha = s.FillAlpha*s.Fade, StrokeAlpha = s.StrokeAlpha*s.Fade
        };
        Trace.Add(mark);
        bool exact = false;
        var shape = ContentTrace.Mapped(s.Ctm,box);
        if (Trace.Looks)
        {
            // A plain box tells at once what the page shows from now on.
            var surfaces = clip != null || fill && Opaque(s) ? PathCutting.Surfaces(path,s.Ctm,clip ?? evenOdd) : null;
            var look = Look(s);
            int lines = 0;
            for (int i = 0; i < path.Length; i++)
                if (path[i] == 'M') mark.Figures++;
                else if (path[i] == 'L') lines++;
                else mark.Corners |= path[i] is 'C' or 'h' or 'Z' or 'z';
            mark.Corners |= lines > mark.Figures;
            (bool filled,bool drawn) = (fill && Paints(s,false),stroke && Paints(s,true));
            look.Blank = !filled && !drawn;
            look.Color = Only(s,filled,drawn);
            if (fill && surfaces != null && s.ClipExact && Opaque(s) && Trace.Layer == null) look.Covers = Within(surfaces,s.ClipBox);
            // One that is only a clip path draws nothing.
            if (fill || stroke) mark.Look = look;
            if (Trace.Forms && (filled || drawn)) mark.Form = ContentTrace.Form.Of(path.ToString(),s.Ctm);
            if ((filled || drawn) && Trace.Rules != null && patternDepth == 0 && maskDepth == 0) Trace.Rule(mark,path);
            if (clip != null)
            {
                exact = surfaces is [{ Upright:true } only] && only.Box is var own && Math.Abs(own.X-shape.X)+Math.Abs(own.Y-shape.Y)+Math.Abs(own.R-shape.R)+Math.Abs(own.T-shape.T) < .01;
                s.ClipExact &= exact;
            }
        }
        if (fill) TracePattern(s,s.Pattern,s.FillSetter,ContentTrace.Common(shape,s.ClipBox),resources);
        if (stroke) TracePattern(s,s.StrokePattern,s.StrokeSetter,ContentTrace.Common(shape,s.ClipBox),resources);
        if (clip == null) return;
        s.ClipBox = ContentTrace.Common(s.ClipBox,shape);
        s.Cuts = new(Trace.Current!,Trace.At,shape,exact,s.Cuts) { Shape = Trace.Paths ? mark : null };
    }

    // 9.3.6. The letters of a text that are a clip path once it ends.
    void TraceLetters(State s,int begin)
    {
        var shape = ContentTrace.Nothing;
        var marks = new List<ContentTrace.TextMark>();
        var all = Trace!.Current!.Marks;
        for (int i = all.Count-1; i >= 0; i--)
        {
            // The marks of patterns are placed where these were chosen.
            if (all[i] is ContentTrace.ShadingMark { Pattern:not null }) continue;
            if (all[i].At < begin) break;
            if (all[i] is not ContentTrace.TextMark { Mode:>=4,Font.Type3:null } mark) continue;
            marks.Add(mark);
            foreach (var letter in mark.Letters)
                if (letter.Ink is { } ink) shape = ContentTrace.Union(shape,ContentTrace.Mapped(letter.Place,ink));
        }
        if (shape.R <= shape.X) return;
        s.Cuts = new(Trace.Current,Trace.At,shape,false,s.Cuts);
        foreach (var mark in marks) mark.Shape = s.Cuts;
    }

    void TraceImage(State s,Dict image,Dict resources)
    {
        var mark = new ContentTrace.ImageMark(Trace!.At,s.Ctm,image)
        {
            Width = (int)file.Num(image.Get("Width")), Height = (int)file.Num(image.Get("Height")), Cut = s.Cuts, Fills = s.FillPaint, Alpha = s.FillAlpha*s.Fade
        };
        Trace.Add(mark);
        if (Trace.Looks)
        {
            var outer = Trace.Layer;
            if (file.Dictionary(image.Get("OC")) is { } layer) Trace.Layer = new(layer,outer);
            mark.Hidden = Trace.Hidden;
            mark.Look = Look(s);
            mark.Look.Blank = s.FillAlpha == 0 || s.Fade == 0;
            // 11.6.5.2. It lets something through if anything says so.
            if (Trace.Layer == null && s.ClipExact && Opaque(s with { Pattern = null,Fill = 0xff000000 }) && file.Resolve(image.Get("ImageMask")) is not true && image.Get("SMask") == null &&
                image.Get("Mask") == null && file.Num(image.Get("SMaskInData")) == 0 && ConvexArea.Around(ContentTrace.Corners((0,0,1,1)).Select(s.Ctm.Map)) is { } whole)
                mark.Look.Covers = Within([whole],s.ClipBox);
            Trace.Layer = outer;
        }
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
            (Trace.Current,Trace.At) = key;
            var place = cell.Then(Matrix.Translate(first*dx,low*dy)).Then(matrix.Invert());
            Form((s.PatternParent ?? s) with { Ctm = place,Pattern = null,StrokePattern = null },pattern,resources,kind:"Pattern");
        }
        finally
        {
            patternDepth--;
            (Trace.Current,Trace.At) = before;
        }
        if (Trace.Runs.Count > number) Trace.Cells[key] = (Trace.Runs[number],(int)first,(int)low);
    }

    // A string whose font is not there still says something. It is known where it begins.
    void TraceLost(State s,byte[] bytes) => Trace!.Add(new ContentTrace.TextMark(Trace.At,s.Ctm,Trace.Item,bytes) { Size = s.Size, Text = s.Text, Line = s.Line });

    ContentTrace.TextMark TraceText(State s,byte[] bytes)
    {
        var mark = new ContentTrace.TextMark(Trace!.At,s.Ctm,Trace.Item,bytes)
        {
            Object = Trace.Objects, Font = s.Font, Size = s.Size, CharSpace = s.CharSpace, WordSpace = s.WordSpace, Scale = s.Scale, Rise = s.Rise, Mode = s.Mode, Text = s.Text,
            Line = s.Line, Setter = s.FontSetter, Pen = s.Width, Cut = s.Cuts, Fills = s.FillPaint, Strokes = s.StrokePaint
        };
        Trace.Add(mark);
        if (!Trace.Looks) return mark;
        bool shapes = s.Font!.Type3 != null, filled = (shapes || (s.Mode & 3) is 0 or 2) && Paints(s,false), drawn = !shapes && (s.Mode & 3) is 1 or 2 && Paints(s,true);
        mark.Look = Look(s);
        mark.Look.Blank = s.Mode == 3 || s.Size == 0 || !filled && !drawn;
        mark.Look.Color = shapes ? null : Only(s,filled,drawn);
        // 9.3.6. Letters can be a clip path as well.
        if (s.Mode >= 4 && !shapes) s.ClipExact = false;
        return mark;
    }

    ContentTrace.Look Look(State s) => new(Trace!.Next(),Trace.Layer,s.ClipBox,s.ClipExact);

    // Whether filling, or drawing a line, leaves anything on the page.
    static bool Paints(State s,bool stroke) => s.Fade != 0 && (stroke ? s.StrokeAlpha : s.FillAlpha) != 0 && ((stroke ? s.StrokePattern : s.Pattern) != null || (stroke ? s.Stroke : s.Fill) >> 24 != 0);

    uint? Only(State s,bool filled,bool drawn)
    {
        if (s.Blend != "normal" || filled && s.Pattern != null || drawn && s.StrokePattern != null) return null;
        // 8.6.6.4. White ink can be there for a paper that is not white.
        if (filled && SpaceName(s.FillSpace) is "Separation" or "DeviceN" || drawn && SpaceName(s.StrokeSpace) is "Separation" or "DeviceN") return null;
        return filled && drawn && s.Fill != s.Stroke ? null : filled ? s.Fill : drawn ? s.Stroke : null;
    }

    static bool Opaque(State s) => s is { FillAlpha:1,Mask:null,Blend:"normal",Pattern:null,FillOverprint:false,Veiled:false } && s.Fill >> 24 == 255;

    static List<ConvexArea> Within(IEnumerable<ConvexArea> surfaces,(double X,double Y,double R,double T) clip)
    {
        var result = new List<ConvexArea>();
        ConvexArea? frame = null;
        foreach (var surface in surfaces)
        {
            var (x,y,r,t) = surface.Box;
            if (x >= clip.X && y >= clip.Y && r <= clip.R && t <= clip.T) result.Add(surface);
            else if (clip.R > clip.X && clip.T > clip.Y && (frame ??= ConvexArea.Around(ContentTrace.Corners(clip))!).Common(surface) is { } part) result.Add(part);
        }
        // What is thinner covers no letter.
        result.RemoveAll(a => a.Box is var b && (b.R-b.X < 1 || b.T-b.Y < 1));
        return result;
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
        mark.Letters.Add(new(at,length,g.Text,s.Size == 0 ? 0 : -1000*(advance+spacing/s.Size),s.Ctm.Then(local),g.Width,ink)
        {
            Glyph = g.Id, Shape = Trace.Paths && font.Type3 == null && g.Path.Length != 0 ? new(g.Path,s.Ctm.Then(local).Then(g.InkTransform(1))) : null,
            Leans = font.Type3 == null && g.Path.Length != 0 && g.Text.Length == 1 && FreeSlate.Text.Bidi.Mirror(g.Text[0]) is var other && other != g.Text[0] ? Trace.Lean(g.Path)*(g.Text[0] < other ? -1 : 1) : 0
        });
    }

    // 9.6.5. The glyph says what it covers, or it is found out by carrying it out.
    (double X,double Y,double R,double T)? ProcedureInk(PdfType3 font,PdfType3.Program program)
    {
        if (Trace!.Procedures.TryGetValue(program.Stream,out var known)) return known;
        Trace.Lettering[program.Stream] = font.Resources;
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
