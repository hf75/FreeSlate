using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Odf;

namespace FreeSlate.Pdf;

/// <summary>ISO/IEC 29500-1, 20. What the figures of a page become in a document of Office: shapes with their paths, colors and lines, and pictures. Word and PowerPoint only
/// put them into elements of their own.</summary>
abstract class FigureWriter
{
    protected static readonly XNamespace A = Ns.A, R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    protected readonly OfficeParts parts;
    protected readonly FlowDocument flow;
    protected readonly CancellationToken token;
    protected readonly FlowSketch sketches;
    /// <summary>The part that is being written, for its links and pictures.</summary>
    protected string part;
    /// <summary>The number of the last drawing.</summary>
    protected int drawings;

    protected FigureWriter(FlowDocument flow,string folder,string part,CancellationToken token) => (this.flow,parts,this.part,this.token,sketches) = (flow,new(folder),part,token,new(flow,token));

    protected static string Emu(double points) => ((long)Math.Round(points*12700)).ToString(CultureInfo.InvariantCulture);
    protected static string Number(double value) => Math.Round(value).ToString("0",CultureInfo.InvariantCulture);
    protected static string Hex(uint color) => (color & 0xffffff).ToString("X6",CultureInfo.InvariantCulture);
    protected static XAttribute Own(string name,object value) => new(name,value);

    /// <summary>A shape.</summary>
    /// <param name="look">Its place, its form, what fills it and its line.</param>
    protected abstract XElement Shaped(int id,XElement[] look);

    /// <summary>A picture.</summary>
    /// <param name="fill">The picture itself and which part of it is seen.</param>
    /// <param name="look">Its place and its form.</param>
    protected abstract XElement Pictured(int id,XElement[] fill,XElement[] look);

    /// <summary>Puts text into a shape.</summary>
    protected abstract void Hold(XElement shape,FlowTable body);

    /// <summary>Texts below each other in a box that nobody sees.</summary>
    protected abstract IEnumerable<XElement> TextBoxes(FlowFigure figure,FlowTable body);

    /// <summary>A text with a place of its own in a figure that begins at a place of the page.</summary>
    protected abstract XElement Box(FlowText text,double x,double y);

    /// <summary>The same for a text whose parts can stand in places of their own.</summary>
    protected virtual IEnumerable<XElement> Boxes(FlowText text,double x,double y) => [Box(text,x,y)];

    // The parts of a figure in the order in which they lie above each other.
    protected IEnumerable<XElement> Parts(FlowFigure figure)
    {
        var (x,y,_,_) = figure.Box;
        List<(FlowMark Own,List<PathData.Piece> Pieces)> open = [];
        for (int i = 0; i < figure.Marks.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var mark = figure.Marks[i];
            if (Many(figure.Marks,i) is var many && many > 0)
            {
                if (open.Count != 0 && Shape(open,x,y) is { } shape) yield return shape;
                open = [];
                var run = figure.Marks.GetRange(i,many);
                if (Sketch(run,run.Select(m => m.Box).Aggregate(ContentTrace.Union),x,y) is { } sketch) yield return sketch;
                i += many-1;
                continue;
            }
            if (mark.Mark is ContentTrace.PathMark path)
            {
                if (path.Path == null || FlowSketch.Pieces(path) is not { Count:>1 } pieces) continue;
                // Many programs draw the ground of a shape first and its border on its own.
                if (path is { Fill:true, Stroke:false } && i+1 < figure.Marks.Count && figure.Marks[i+1].Mark is ContentTrace.PathMark { Fill:false, Stroke:true, Path:not null } border && FlowSketch.Pieces(border) is { } around && Same(pieces,around))
                {
                    if (open.Count != 0 && Shape(open,x,y) is { } above) yield return above;
                    open = [];
                    i++;
                    if (Shape([(mark,pieces)],x,y,border) is not { } both) continue;
                    if (i == figure.Marks.Count-1 && figure.Body is { } body) Hold(both,body);
                    yield return both;
                    continue;
                }
                // Paths with the same colors are one shape.
                if (open.Count != 0 && !Alike((ContentTrace.PathMark)open[^1].Own.Mark,path))
                {
                    if (Shape(open,x,y) is { } shape) yield return shape;
                    open = [];
                }
                open.Add((mark,pieces));
                continue;
            }
            if (open.Count != 0 && Shape(open,x,y) is { } before) yield return before;
            open = [];
            if (mark.Mark is ContentTrace.ImageMark image && Picture(mark,image,x,y) is { } picture) yield return picture;
            // What a gradient fills is what the clip path leaves of it.
            if (mark.Mark is ContentTrace.ShadingMark && Shape([(mark,Outline(mark) ?? Around(mark.Box))],x,y) is { } shaded) yield return shaded;
        }
        if (open.Count != 0 && Shape(open,x,y) is { } last)
        {
            if (figure.Body is { } body) Hold(last,body);
            yield return last;
        }
        foreach (var text in figure.Texts)
            foreach (var box in Boxes(text,x,y)) yield return box;
        // Texts below each other in a box that nobody sees.
        if (figure is { Marks.Count:0, Body: { } held })
            foreach (var box in TextBoxes(figure,held)) yield return box;

        static bool Same(List<PathData.Piece> a,List<PathData.Piece> b) => a.Count == b.Count && a.Zip(b).All(p => p.First.Kind == p.Second.Kind &&
            Near(p.First.First,p.Second.First) && Near(p.First.Second,p.Second.Second) && Near(p.First.End,p.Second.End));

        static bool Near((double X,double Y) a,(double X,double Y) b) => Math.Abs(a.X-b.X) < .02 && Math.Abs(a.Y-b.Y) < .02;
    }

    // Nobody can work with a drawing of a thousand shapes, for example a plan or a map, and Office can hardly show it. So many paths become one picture,
    // which consists of lines and areas as well.
    static int Many(List<FlowMark> marks,int from)
    {
        const int most = 500;
        if (marks.Count-from < most || from != 0 && marks[from-1].Mark is ContentTrace.PathMark) return 0;
        int end = from, shapes = 0;
        for (; end < marks.Count && marks[end].Mark is ContentTrace.PathMark path; end++)
            if (end == from || !Alike((ContentTrace.PathMark)marks[end-1].Mark,path)) shapes++;
        return shapes >= most ? end-from : 0;
    }

    protected XElement? Sketch(List<FlowMark> marks,(double X,double Y,double R,double T) box,double x,double y)
    {
        double wide = box.R-box.X, high = box.T-box.Y;
        if (sketches.Draw(marks,box) is not { } drawn || parts.Picture(part,drawn) is not { } id) return null;
        int number = ++drawings;
        return Pictured(number,[new(A+"blip",new XAttribute(R+"embed",id)),new(A+"stretch",new XElement(A+"fillRect"))],
            [new(A+"xfrm",new XElement(A+"off",Own("x",Emu(box.X-x)),Own("y",Emu(box.Y-y))),new XElement(A+"ext",Own("cx",Emu(wide)),Own("cy",Emu(high)))),new(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst"))]);
    }

    protected static bool Alike(ContentTrace.PathMark a,ContentTrace.PathMark b) => a.Fill == b.Fill && a.Stroke == b.Stroke && (!a.Fill || a.Fills?.Pattern == null && b.Fills?.Pattern == null && a.Fills?.Color == b.Fills?.Color && a.FillAlpha == b.FillAlpha) &&
        (!a.Stroke || a.Strokes?.Color == b.Strokes?.Color && a.StrokeAlpha == b.StrokeAlpha && a.Width == b.Width && a.Cap == b.Cap && a.Join == b.Join && a.Dash.AsSpan().SequenceEqual(b.Dash));

    static List<PathData.Piece> Around((double X,double Y,double R,double T) box) => [new('M',(box.X,box.Y)),new('L',(box.R,box.Y)),new('L',(box.R,box.T)),new('L',(box.X,box.T)),new('Z',default)];

    // 8.5.4. The clip path of a mark, unless it is a box.
    static List<PathData.Piece>? Outline(FlowMark mark)
    {
        for (var cut = mark.Mark.Cut; cut != null; cut = cut.Outer)
            if (!cut.Exact && cut.Shape is { Path:not null } shape) return FlowSketch.Pieces(shape) is { Count:>2 and <4000 } pieces ? pieces : null;
        return null;
    }

    // 20.1.9.8. A shape of one or more paths.
    protected XElement? Shape(List<(FlowMark Own,List<PathData.Piece> Pieces)> paths,double x,double y,ContentTrace.PathMark? border = null)
    {
        var box = ContentTrace.Nothing;
        foreach (var (_,pieces) in paths) box = ContentTrace.Union(box,FlowSketch.Box(pieces));
        if (box.R < box.X || !double.IsFinite(box.X+box.Y+box.R+box.T) || Math.Max(Math.Abs(box.X)+Math.Abs(box.R),Math.Abs(box.Y)+Math.Abs(box.T)) > 40_000) return null;
        double wide = box.R-box.X, high = box.T-box.Y;
        XElement form;
        bool flip = false;
        var mark = paths[0].Own.Mark as ContentTrace.PathMark;
        if (paths is [var (_,only)] && Rectangle(only,box)) form = Preset("rect");
        else if (paths is [var (_,line)] && mark is { Fill:false } && line is [{ Kind:'M' } a,{ Kind:'L' } b])
        {
            form = Preset("line");
            flip = (b.First.X-a.First.X)*(b.First.Y-a.First.Y) < 0;
        }
        // Each path is filled by itself.
        else form = Form(paths.Select(p => p.Pieces),box);
        return Shaped(++drawings,
            [new(A+"xfrm",flip ? Own("flipV",1) : null,new XElement(A+"off",Own("x",Emu(box.X-x)),Own("y",Emu(box.Y-y))),new XElement(A+"ext",Own("cx",Emu(wide)),Own("cy",Emu(high)))),form,
            Filled(paths[0].Own,box),mark == null ? new(A+"ln",new XElement(A+"noFill")) : Lined(border ?? mark)]);

        static XElement Preset(string name) => new(A+"prstGeom",Own("prst",name),new XElement(A+"avLst"));
    }

    static XElement Form(IEnumerable<List<PathData.Piece>> paths,(double X,double Y,double R,double T) box)
    {
        return new(A+"custGeom",new XElement(A+"avLst"),new XElement(A+"gdLst"),new XElement(A+"ahLst"),new XElement(A+"cxnLst"),new XElement(A+"rect",Own("l",0),Own("t",0),Own("r","r"),Own("b","b")),
            new XElement(A+"pathLst",paths.Select(p => new XElement(A+"path",Own("w",Emu(box.R-box.X)),Own("h",Emu(box.T-box.Y)),p.Select(Step)))));

        XElement Step(PathData.Piece piece) => piece.Kind switch
        {
            'M' => new(A+"moveTo",Point(piece.First)),
            'L' => new(A+"lnTo",Point(piece.First)),
            'C' => new(A+"cubicBezTo",Point(piece.First),Point(piece.Second),Point(piece.End)),
            _ => new(A+"close")
        };

        XElement Point((double X,double Y) at) => new(A+"pt",Own("x",Emu(at.X-box.X)),Own("y",Emu(at.Y-box.Y)));
    }

    protected static bool Rectangle(List<PathData.Piece> pieces,(double X,double Y,double R,double T) box)
    {
        var points = new List<(double X,double Y)>();
        foreach (var piece in pieces)
            if (piece.Kind is 'M' && points.Count != 0 || piece.Kind == 'C') return false;
            else if (piece.Kind != 'Z') points.Add(piece.First);
        if (points.Count == 5 && Math.Abs(points[0].X-points[4].X)+Math.Abs(points[0].Y-points[4].Y) < .02) points.RemoveAt(4);
        if (points.Count != 4 || pieces[^1].Kind != 'Z' && pieces.Count != 5) return false;
        return points.TrueForAll(p => (Math.Abs(p.X-box.X) < .02 || Math.Abs(p.X-box.R) < .02) && (Math.Abs(p.Y-box.Y) < .02 || Math.Abs(p.Y-box.T) < .02)) &&
            Math.Abs(points[0].X-points[2].X) > .02 == box.R-box.X > .02 && Math.Abs(points[1].X-points[3].X) > .02 == box.R-box.X > .02;
    }

    XElement Filled(FlowMark own,(double X,double Y,double R,double T) box)
    {
        var mark = own.Mark as ContentTrace.PathMark;
        if (mark is { Fill:false } or { FillAlpha:<=0 }) return new(A+"noFill");
        // 8.6.8. Black, unless the program says something else.
        if (mark is { Fills: null or { Pattern:null } }) return Colored(mark.Fills?.Color ?? 0,mark.FillAlpha);
        // What a pattern shows that does not repeat itself is there as a mark of its own.
        if (mark is { Fills.Pattern: { Stream:not null } pattern } && !own.Tiles.Contains(pattern)) return new(A+"noFill");
        return flow.Document.Gradient(own,token) is { } gradient ? Graded(gradient,box,mark?.FillAlpha ?? 1) : Colored(0xd9d9d9,mark?.FillAlpha ?? 1);
    }

    // 20.1.8.33. The first and the last color stand where the box ends.
    static XElement Graded(FlowGradient gradient,(double X,double Y,double R,double T) box,double alpha)
    {
        double dx = gradient.To.X-gradient.From.X, dy = gradient.To.Y-gradient.From.Y, way = double.Hypot(dx,dy);
        if (way < 1e-6) return Colored(gradient.At(1),alpha);
        var corners = ContentTrace.Corners(box);
        double from = 0, to;
        if (gradient.Round) to = corners.Max(c => double.Hypot(c.X-gradient.From.X,c.Y-gradient.From.Y))/way;
        else
        {
            var places = corners.Select(c => ((c.X-gradient.From.X)*dx+(c.Y-gradient.From.Y)*dy)/(way*way)).ToArray();
            (from,to) = (places.Min(),places.Max());
        }
        if (to-from < 1e-6) return Colored(gradient.At(from),alpha);
        var stops = new List<(double At,uint Color)> { (0,gradient.At(from)) };
        stops.AddRange(gradient.Stops.Where(s => s.At > from && s.At < to).Select(s => ((s.At-from)/(to-from),s.Color)));
        stops.Add((1,gradient.At(to)));
        var said = new XElement(A+"gradFill",Own("rotWithShape",1),new XElement(A+"gsLst",stops.Select(s => new XElement(A+"gs",Own("pos",Number(s.At*100_000)),Colored(s.Color,alpha).Elements()))));
        if (gradient.Round)
        {
            double Share(double value) => Math.Clamp(value,0,1)*100_000;
            string left = Number(Share((gradient.From.X-box.X)/(box.R-box.X))), top = Number(Share((gradient.From.Y-box.Y)/(box.T-box.Y)));
            said.Add(new XElement(A+"path",Own("path","circle"),new XElement(A+"fillToRect",Own("l",left),Own("t",top),Own("r",Number(100_000-double.Parse(left,CultureInfo.InvariantCulture))),
                Own("b",Number(100_000-double.Parse(top,CultureInfo.InvariantCulture))))));
        }
        else said.Add(new XElement(A+"lin",Own("ang",Number((Math.Atan2(dy,dx)*180/Math.PI+360)%360*60_000)),Own("scaled",0)));
        return said;
    }

    protected static XElement Colored(uint color,double alpha) => new(A+"solidFill",new XElement(A+"srgbClr",Own("val",Hex(FlowSheet.Plain(color))),alpha < .999 ? new XElement(A+"alpha",Own("val",Number(alpha*100_000))) : null));

    // 20.1.2.2.24.
    static XElement Lined(ContentTrace.PathMark mark)
    {
        if (!mark.Stroke || mark.StrokeAlpha <= 0) return new(A+"ln",new XElement(A+"noFill"));
        double scale = Math.Sqrt(Math.Abs(mark.Ctm.A*mark.Ctm.D-mark.Ctm.B*mark.Ctm.C)), width = Math.Max(mark.Width*scale,.12);
        var said = new XElement(A+"ln",Own("w",Emu(width)),Own("cap",mark.Cap switch { 1 => "rnd", 2 => "sq", _ => "flat" }),Colored(mark.Strokes is { Pattern:not null } ? 0x808080 : mark.Strokes?.Color ?? 0,mark.StrokeAlpha));
        var dash = mark.Dash.Length%2 == 0 ? mark.Dash : [.. mark.Dash,.. mark.Dash];
        if (dash.Any(d => d > 0) && dash.Length <= 16)
            said.Add(new XElement(A+"custDash",dash.Chunk(2).Select(d => new XElement(A+"ds",Own("d",Number(Math.Max(d[0]*scale/width,.01)*100_000)),Own("sp",Number(Math.Max(d[1]*scale/width,0)*100_000))))));
        said.Add(mark.Join switch { 1 => new XElement(A+"round"), 2 => new XElement(A+"bevel"), _ => new XElement(A+"miter",Own("lim",Number(Math.Clamp(mark.Miter,1,100)*100_000))) });
        return said;
    }

    // 20.2.
    XElement? Picture(FlowMark own,ContentTrace.ImageMark image,double x,double y)
    {
        var (bytes,share) = sketches.Bytes(own,image);
        if (bytes.Length == 0 || parts.Picture(part,bytes) is not { } id) return null;
        // From the unit square, whose upper side is the picture's, to the page.
        var m = image.Ctm.Then(new Matrix(share.R-share.X,0,0,share.T-share.Y,share.X,1-share.T));
        double wide = double.Hypot(m.A,m.B), high = double.Hypot(m.C,m.D);
        if (wide < .01 || high < .01) return null;
        var (middleX,middleY) = m.Map((.5,.5));
        double angle = Math.Atan2(m.B,m.A)*180/Math.PI;
        bool flip = m.A*-m.D-m.B*-m.C < 0, upright = Math.Abs(m.B) < .001*wide && Math.Abs(m.C) < .001*high;
        var crop = new double[4];
        if (upright)
        {
            // Mirrored at the middle instead of turned upside down.
            var (left,top,right,bottom) = (middleX-wide/2,middleY-high/2,middleX+wide/2,middleY+high/2);
            var seen = ContentTrace.Common(own.Box,(left,top,right,bottom));
            if (seen.R > seen.X && seen.T > seen.Y && (seen.X > left+.3 || seen.Y > top+.3 || seen.R < right-.3 || seen.T < bottom-.3))
            {
                crop = [(seen.X-left)/wide,(seen.Y-top)/high,(right-seen.R)/wide,(bottom-seen.T)/high];
                if (m.A < 0) (crop[0],crop[2]) = (crop[2],crop[0]);
                if (m.D > 0) (crop[1],crop[3]) = (crop[3],crop[1]);
                (wide,high,middleX,middleY) = (seen.R-seen.X,seen.T-seen.Y,(seen.X+seen.R)/2,(seen.Y+seen.T)/2);
            }
        }
        var place = new XElement(A+"xfrm",new XElement(A+"off",Own("x",Emu(middleX-wide/2-x)),Own("y",Emu(middleY-high/2-y))),new XElement(A+"ext",Own("cx",Emu(wide)),Own("cy",Emu(high))));
        if (upright)
        {
            if (m.D > 0) place.Add(Own("flipV",1));
            if (m.A < 0) place.Add(Own("flipH",1));
        }
        else
        {
            if (flip) place.Add(Own("flipV",1));
            place.Add(Own("rot",Number((angle%360+360)%360*60_000)));
        }
        // A clip path that is no box gives the picture its form.
        var form = upright && Outline(own) is { } outline ? Form([outline],(middleX-wide/2,middleY-high/2,middleX+wide/2,middleY+high/2)) : new XElement(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst"));
        return Pictured(++drawings,[new(A+"blip",new XAttribute(R+"embed",id),image.Alpha < .999 ? new XElement(A+"alphaModFix",Own("amt",Number(image.Alpha*100_000))) : null),
            .. crop.Any(c => c > 0) ? new[] { new XElement(A+"srcRect",Own("l",Number(crop[0]*100_000)),Own("t",Number(crop[1]*100_000)),Own("r",Number(crop[2]*100_000)),Own("b",Number(crop[3]*100_000))) } : [],
            new(A+"stretch",new XElement(A+"fillRect"))],[place,form]);
    }
}
