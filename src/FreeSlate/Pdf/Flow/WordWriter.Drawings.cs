using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Metafiles;
using FreeSlate.Odf;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

/// <summary>ISO/IEC 29500-1, 20. Pictures and drawings.</summary>
sealed partial class WordWriter
{
    static readonly XNamespace A = Ns.A, Wp = Drawings.Wp, Pic = Drawings.Pic, Wps = Drawings.Wps, Wpg = Drawings.Wpg;

    readonly Dictionary<(Dict,uint),(byte[] Data,(double X,double Y,double R,double T) Part)> pictures = [];
    int drawings;

    /// <summary>Whether what is written belongs to a box or to a note. Word refuses shapes there, and a box in another one lets it crash. Pictures may stand there.</summary>
    bool boxed;

    static string Emu(double points) => ((long)Math.Round(points*12700)).ToString(CultureInfo.InvariantCulture);
    static XAttribute Own(string name,object value) => new(name,value);

    // 20.4.2.8. A drawing in the line.
    XElement InLine(FlowFigure figure) => Drawing(figure,(g,box) => new XElement(Wp+"inline",Own("distT",0),Own("distB",0),Own("distL",0),Own("distR",0),Extent(box,figure.Box),Named(figure),
        new XElement(Wp+"cNvGraphicFramePr"),g));

    // 20.4.2.3. A drawing with a place of its own.
    XElement Anchored(FlowFigure figure,FlowItem home)
    {
        bool beside = figure.Place == FlowPlace.Beside;
        // It moves with its paragraph if this begins on the same page.
        bool moves = !figure.Fixed && home.Sheet == figure.Sheet && home is not FlowTable && !home.Opens;
        string gap = Emu(figure.Gap);
        return Drawing(figure,(g,box) => new XElement(Wp+"anchor",Own("distT",0),Own("distB",0),Own("distL",gap),Own("distR",gap),Own("simplePos",0),Own("relativeHeight",++drawings*1024),
            Own("behindDoc",figure.Place == FlowPlace.Behind ? 1 : 0),Own("locked",0),Own("layoutInCell",1),Own("allowOverlap",1),new XElement(Wp+"simplePos",Own("x",0),Own("y",0)),
            moves ? Position("positionH","column",box.X-home.Room.Left) : Position("positionH","page",box.X),
            moves ? Position("positionV","paragraph",box.Y-home.Origin) : Position("positionV","page",box.Y),Extent(box,figure.Box),beside ? new XElement(Wp+"wrapSquare",Own("wrapText",figure.Side < 0 ? "left" : figure.Side > 0 ? "right" : "bothSides")) : new XElement(Wp+"wrapNone"),Named(figure),new XElement(Wp+"cNvGraphicFramePr"),g));

        static XElement Position(string name,string from,double offset) => new(Wp+name,Own("relativeFrom",from),new XElement(Wp+"posOffset",Emu(offset)));
    }

    // 17.3.2.24. A formula stands in the line like a letter. A drawing stands on the line, so what reaches below it has to be lowered.
    XElement Formula(PageReading.Inset inset,FlowLook look,FlowLook style)
    {
        var (x,y,r,t) = inset.Box;
        List<FlowMark> marks = [.. Drawn(inset.Letters),.. inset.Marks.Where(m => m.Path != null).Select(m => new FlowMark(null!,m,new PdfDrawingItem(default),inset.Box,new HashSet<Dict>()))];
        var paths = new List<(FlowMark Own,List<PathData.Piece> Pieces)>();
        if (!boxed)
            foreach (var mark in marks)
                if (Pieces((ContentTrace.PathMark)mark.Mark) is { Count:>1 } pieces) paths.Add((mark,pieces));
        var shapes = new List<XElement>();
        for (int i = 0,next; i < paths.Count; i = next)
        {
            for (next = i+1; next < paths.Count && Alike((ContentTrace.PathMark)paths[i].Own.Mark,(ContentTrace.PathMark)paths[next].Own.Mark);) next++;
            if (Shape(paths.GetRange(i,next-i),x,y) is { } shape) shapes.Add(shape);
        }
        int id = ++drawings;
        XAttribute[] size = [Own("cx",Emu(r-x)),Own("cy",Emu(t-y))];
        var group = boxed ? Sketch(marks,inset.Box,x,y) : new XElement(Wpg+"wgp",new XElement(Wpg+"cNvGrpSpPr"),new XElement(Wpg+"grpSpPr",new XElement(A+"xfrm",new XElement(A+"off",Own("x",0),Own("y",0)),new XElement(A+"ext",size),
            new XElement(A+"chOff",Own("x",0),Own("y",0)),new XElement(A+"chExt",size.Select(s => new XAttribute(s))))),shapes);
        var drawing = new XElement(W+"drawing",new XElement(Wp+"inline",Own("distT",0),Own("distB",0),Own("distL",0),Own("distR",0),Extent(inset.Box,inset.Box),
            new XElement(Wp+"docPr",Own("id",id),Own("name",$"Formula {id}"),inset.Text.Length != 0 ? Own("descr",inset.Text) : null),new XElement(Wp+"cNvGraphicFramePr"),
            Graphic(boxed ? Pic.NamespaceName : Wpg.NamespaceName,group)));
        double under = Math.Round((t-inset.Level)*2);
        var letters = Letters(look,style);
        if (under > 0)
        {
            letters ??= new(W+"rPr");
            // 17.3.2: it stands before the size.
            var said = Said("position",Number(-under));
            if (letters.Elements().FirstOrDefault(e => e.Name.LocalName is "sz" or "szCs" or "highlight" or "u" or "effect" or "bdr" or "shd" or "fitText" or "vertAlign" or "rtl" or "cs" or "em" or "lang" || e.Name.Namespace != W) is { } behind) behind.AddBeforeSelf(said);
            else letters.Add(said);
        }
        return new(W+"r",letters,group == null ? new XElement(W+"t",inset.Text) : boxed ? drawing : new XElement(Mc+"AlternateContent",new XElement(Mc+"Choice",Own("Requires","wpg"),drawing)));
    }

    // The outlines of letters.
    IEnumerable<FlowMark> Drawn(IEnumerable<PageReading.Letter> letters)
    {
        var item = new PdfDrawingItem(default);
        foreach (var letter in letters)
        {
            token.ThrowIfCancellationRequested();
            if (letter.Blank || letter.Traced.Shape is not { } outline) continue;
            var mark = new ContentTrace.PathMark(0,outline.Place,true,false,false,null,default) { Path = outline.Path, Fills = (letter.Mark.Mode & 3) == 1 ? letter.Mark.Strokes : letter.Mark.Fills };
            if (Pieces(mark) is { Count:>1 } pieces) yield return new(null!,mark,item,Box(pieces),new HashSet<Dict>());
        }
    }

    static XElement Graphic(string uri,XElement? content) => new(A+"graphic",new XElement(A+"graphicData",Own("uri",uri),content));

    // What stands in a box or a note.
    void Fill(XElement to,List<FlowItem> items)
    {
        bool before = boxed;
        boxed = true;
        Add(to,items);
        boxed = before;
    }

    // 20.4.2.38.
    XElement Content(FlowTable body)
    {
        var content = new XElement(W+"txbxContent");
        Fill(content,body.Cells[0].Items);
        if (content.Elements().LastOrDefault()?.Name != W+"p") content.Add(Thin());
        return content;
    }

    // A box in another one is a table of one cell.
    static FlowTable Framed(FlowFigure figure)
    {
        var (body,cell) = (figure.Body!,figure.Body!.Cells[0]);
        body.Room = figure.Room;
        foreach (var mark in figure.Marks.Select(m => m.Mark).OfType<ContentTrace.PathMark>())
        {
            if (mark is { Fill:true, Fills.Pattern:null, FillAlpha:>0 }) cell.Ground = FlowSheet.Plain(mark.Fills.Color);
            double scale = Math.Sqrt(Math.Abs(mark.Ctm.A*mark.Ctm.D-mark.Ctm.B*mark.Ctm.C));
            if (mark is { Stroke:true, StrokeAlpha:>0 }) cell.Left = cell.Top = cell.Right = cell.Bottom = new(Math.Max(mark.Width*scale,.12),FlowSheet.Plain(mark.Strokes?.Color ?? 0),FlowStroke.Solid);
        }
        // The edges of a cell are in the middle of its lines.
        if (cell.Left is { Width: var line })
        {
            (body.Columns[0],body.Columns[^1]) = (body.Columns[0]+line/2,body.Columns[^1]-line/2);
            (body.PadLeft,body.PadRight) = (body.PadLeft+line/2,body.PadRight+line/2);
        }
        return body;
    }

    // The letters of a figure, which are drawn as well where it has to be a picture.
    static IEnumerable<FlowText> Texts(FlowFigure figure) => figure.Body == null ? figure.Texts : figure.Texts.Concat(FlowDocument.Within(figure.Body.Cells[0].Items).SelectMany(p => p.Pieces).Select(p => p.Text));

    // 20.4.2.6, 20.4.2.7. The size of a drawing, and what its lines need around it.
    static XElement[] Extent((double X,double Y,double R,double T) box,(double X,double Y,double R,double T) around) => [new(Wp+"extent",Own("cx",Emu(Math.Max(box.R-box.X,0))),Own("cy",Emu(Math.Max(box.T-box.Y,0)))),
        new(Wp+"effectExtent",Own("l",Emu(Math.Max(box.X-around.X,0))),Own("t",Emu(Math.Max(box.Y-around.Y,0))),Own("r",Emu(Math.Max(around.R-box.R,0))),Own("b",Emu(Math.Max(around.T-box.T,0))))];

    XElement Named(FlowFigure figure)
    {
        int id = ++drawings;
        var said = figure.Marks.Select(m => m.Item).OfType<PdfPictureItem>().Select(p => p.Description).FirstOrDefault(d => !string.IsNullOrWhiteSpace(d));
        if (said == null)
        {
            // Letters that are drawings.
            var words = new StringBuilder();
            FlowMark? before = null;
            foreach (var mark in figure.Marks)
            {
                if (mark.Says == null) continue;
                if (before != null && (mark.Box.X-before.Box.R > .12*(mark.Box.T-mark.Box.Y) || mark.Box.X < before.Box.X)) words.Append(' ');
                words.Append(mark.Says);
                before = mark;
            }
            if (boxed)
                foreach (var text in Texts(figure)) words.Append(words.Length == 0 ? "" : "\n").Append(text.Text);
            if (words.Length != 0) said = words.ToString();
        }
        string? address = figure.Target switch { null => null, PdfPageTarget inside => flow.Goal(inside) is { } goal ? "#"+goal : null, var outside => Address(outside) };
        return new(Wp+"docPr",Own("id",id),Own("name",$"{(figure.Marks.Count == 1 && figure.Marks[0].Mark is ContentTrace.ImageMark ? "Picture" : figure.Marks.Count == 0 ? "Text Box" : "Drawing")} {id}"),
            said != null ? Own("descr",said) : null,address != null ? new XElement(Ns.A+"hlinkClick",new XAttribute(R+"id",parts.Relate(part,"hyperlink",address,external:true))) : null);
    }

    XElement? Drawing(FlowFigure figure,Func<XElement,(double X,double Y,double R,double T),XElement> placed)
    {
        var box = figure.Box;
        var (x,y,r,t) = box;
        List<XElement> parts;
        if (!boxed || figure is { Texts.Count:0, Body:null, Marks: [{ Mark:ContentTrace.ImageMark }] }) parts = [.. Parts(figure)];
        else if (Sketch([.. figure.Marks,.. Texts(figure).SelectMany(t => t.Source.Lines).SelectMany(l => Drawn(l.Letters))],box,x,y) is { } sketch) parts = [sketch];
        else return null;
        XElement graphic;
        string? needs = null;
        if (parts is [{ } only] && (only.Name == Pic+"pic" || only.Name == Wps+"wsp") && only.Descendants(A+"xfrm").First() is var place && place.Attribute("rot") == null)
        {
            if (only.Name == Wps+"wsp")
            {
                needs = "wps";
                only.Element(Wps+"cNvPr")?.Remove();
            }
            // The drawing as a whole has the place of its only part.
            double Said(string name,string of) => double.Parse(place.Element(A+name)!.Attribute(of)!.Value,CultureInfo.InvariantCulture)/12700;
            box = (x+Said("off","x"),y+Said("off","y"),x+Said("off","x")+Said("ext","cx"),y+Said("off","y")+Said("ext","cy"));
            place.Element(A+"off")!.ReplaceWith(new XElement(A+"off",Own("x",0),Own("y",0)));
            graphic = Graphic(only.Name == Pic+"pic" ? Pic.NamespaceName : Wps.NamespaceName,only);
        }
        else
        {
            needs = "wpg";
            XAttribute[] size = [Own("cx",Emu(Math.Max(r-x,0))),Own("cy",Emu(Math.Max(t-y,0)))];
            graphic = Graphic(Wpg.NamespaceName,new XElement(Wpg+"wgp",new XElement(Wpg+"cNvGrpSpPr"),new XElement(Wpg+"grpSpPr",new XElement(A+"xfrm",new XElement(A+"off",Own("x",0),Own("y",0)),new XElement(A+"ext",size),
                new XElement(A+"chOff",Own("x",0),Own("y",0)),new XElement(A+"chExt",size.Select(s => new XAttribute(s))))),parts));
        }
        var drawing = new XElement(W+"drawing",placed(graphic,box));
        return needs == null ? drawing : new(Mc+"AlternateContent",new XElement(Mc+"Choice",Own("Requires",needs),drawing));
    }

    // The parts of a figure in the order in which they lie above each other.
    IEnumerable<XElement> Parts(FlowFigure figure)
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
                if (path.Path == null || Pieces(path) is not { Count:>1 } pieces) continue;
                // Many programs draw the ground of a shape first and its border on its own.
                if (path is { Fill:true, Stroke:false } && i+1 < figure.Marks.Count && figure.Marks[i+1].Mark is ContentTrace.PathMark { Fill:false, Stroke:true, Path:not null } border && Same(pieces,Pieces(border)))
                {
                    if (open.Count != 0 && Shape(open,x,y) is { } above) yield return above;
                    open = [];
                    i++;
                    if (Shape([(mark,pieces)],x,y,border) is not { } both) continue;
                    if (i == figure.Marks.Count-1) Hold(both);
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
            Hold(last);
            yield return last;
        }
        foreach (var text in figure.Texts) yield return Box(text,x,y);
        // Texts below each other in a box that nobody sees.
        if (figure is { Marks.Count:0, Body: { } held })
        {
            int id = ++drawings;
            yield return new(Wps+"wsp",new XElement(Wps+"cNvPr",Own("id",id),Own("name",$"Text Box {id}")),new XElement(Wps+"cNvSpPr",Own("txBox",1)),new XElement(Wps+"spPr",
                new XElement(A+"xfrm",new XElement(A+"off",Own("x",0),Own("y",0)),new XElement(A+"ext",Own("cx",Emu(figure.Box.R-x)),Own("cy",Emu(figure.Box.T-y)))),
                new XElement(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst")),new XElement(A+"noFill")),new XElement(Wps+"txbx",Content(held)),
                new XElement(Wps+"bodyPr",Own("wrap","square"),Own("lIns",Emu(held.PadLeft)),Own("tIns",0),Own("rIns",Emu(held.PadRight)),Own("bIns",0),Own("anchor","t"),new XElement(A+"spAutoFit")));
        }

        static bool Same(List<PathData.Piece> a,List<PathData.Piece> b) => a.Count == b.Count && a.Zip(b).All(p => p.First.Kind == p.Second.Kind &&
            Near(p.First.First,p.Second.First) && Near(p.First.Second,p.Second.Second) && Near(p.First.End,p.Second.End));

        static bool Near((double X,double Y) a,(double X,double Y) b) => Math.Abs(a.X-b.X) < .02 && Math.Abs(a.Y-b.Y) < .02;

        // A box around text.
        void Hold(XElement shape)
        {
            if (figure.Body is { } body)
                shape.Element(Wps+"bodyPr")!.ReplaceWith(new XElement(Wps+"txbx",Content(body)),new XElement(Wps+"bodyPr",Own("wrap","square"),Own("lIns",Emu(body.PadLeft)),Own("tIns",0),Own("rIns",Emu(body.PadRight)),Own("bIns",0),
                    Own("anchor",body.Cells[0].Stands switch { 1 => "ctr", 2 => "b", _ => "t" }),new XElement(A+"noAutofit")));
        }
    }

    // Nobody can work with a drawing of a thousand shapes, for example a plan or a map, and Word can hardly show it. So many paths become one picture,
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

    XElement? Sketch(List<FlowMark> marks,(double X,double Y,double R,double T) box,double x,double y)
    {
        double wide = box.R-box.X, high = box.T-box.Y;
        if (!(wide*high > .01)) return null;
        var items = new List<SceneItem>();
        foreach (var own in marks)
        {
            token.ThrowIfCancellationRequested();
            if (own.Mark is ContentTrace.ImageMark image)
            {
                // From the unit square, whose upper side is the picture's.
                var (bytes,share) = Bytes(own,image);
                if (bytes.Length == 0) continue;
                var place = new Matrix(share.R-share.X,0,0,share.Y-share.T,share.X,1-share.Y);
                items.Add(new TransformItem(Pixels(image.Ctm.Then(place)),[new ImageItem(Pictures.Keep(this,OfficeParts.Kind(bytes).Type,bytes),0,0,96/72d,96/72d)]));
                continue;
            }
            if (own.Mark is not ContentTrace.PathMark mark || mark.Path == null || own.Box.R <= own.Box.X && own.Box.T <= own.Box.Y) continue;
            RgbColor? fill = !mark.Fill || mark.FillAlpha <= 0 || mark is { Fills.Pattern: { Stream:not null } pattern } && !own.Tiles.Contains(pattern) ? null : Shown(mark.Fills,0xd9d9d9,mark.FillAlpha);
            RgbColor? stroke = !mark.Stroke || mark.StrokeAlpha <= 0 ? null : Shown(mark.Strokes,0x808080,mark.StrokeAlpha);
            if (fill == null && stroke == null) continue;
            SceneItem item = new TransformItem(Pixels(mark.Ctm),[new PathsItem([new(mark.Path,fill,stroke,mark.Width) { EvenOdd = mark.EvenOdd, Round = mark is { Cap:1, Join:1 }, Dashes = mark.Dash.Any(d => d > 0) && mark.Dash.Length%2 == 0 ? mark.Dash : [] }])]);
            var whole = ContentTrace.Nothing;
            foreach (var (px,py) in ContentTrace.Covered(mark)) whole = ContentTrace.Around(whole,px,py);
            if ((own.Box.X > whole.X+.3 || own.Box.Y > whole.Y+.3 || own.Box.R < whole.R-.3 || own.Box.T < whole.T-.3))
                item = new ClipItem(own.Box.X,own.Box.Y,own.Box.R-own.Box.X,own.Box.T-own.Box.Y,[item]);
            items.Add(item);
        }
        if (items.Count == 0 || parts.Picture(part,MetafileWriter.Write([new TransformItem(Pixels(Matrix.Translate(-box.X,-box.Y)),items)],wide,high,word:true)) is not { } id) return null;
        int number = ++drawings;
        return new(Pic+"pic",new XElement(Pic+"nvPicPr",new XElement(Pic+"cNvPr",Own("id",number),Own("name",$"Picture {number}")),new XElement(Pic+"cNvPicPr")),
            new XElement(Pic+"blipFill",new XElement(A+"blip",new XAttribute(R+"embed",id)),new XElement(A+"stretch",new XElement(A+"fillRect"))),
            new XElement(Pic+"spPr",new XElement(A+"xfrm",new XElement(A+"off",Own("x",Emu(box.X-x)),Own("y",Emu(box.Y-y))),new XElement(A+"ext",Own("cx",Emu(wide)),Own("cy",Emu(high)))),
                new XElement(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst"))));

        // The ways of a transformation count in pixels, everything else in points.
        static Matrix Pixels(Matrix m) => m with { E = m.E*96/72, F = m.F*96/72 };

        static RgbColor? Shown(ContentTrace.Paint? paint,uint otherwise,double alpha)
        {
            uint color = FlowSheet.Plain(paint is { Pattern:not null } ? otherwise : paint?.Color ?? 0);
            return new((color >> 16 & 255)/255d,(color >> 8 & 255)/255d,(color & 255)/255d,Math.Min(alpha,1));
        }
    }

    static bool Alike(ContentTrace.PathMark a,ContentTrace.PathMark b) => a.Fill == b.Fill && a.Stroke == b.Stroke && (!a.Fill || a.Fills?.Pattern == null && b.Fills?.Pattern == null && a.Fills?.Color == b.Fills?.Color && a.FillAlpha == b.FillAlpha) &&
        (!a.Stroke || a.Strokes?.Color == b.Strokes?.Color && a.StrokeAlpha == b.StrokeAlpha && a.Width == b.Width && a.Cap == b.Cap && a.Join == b.Join && a.Dash.AsSpan().SequenceEqual(b.Dash));

    static List<PathData.Piece> Around((double X,double Y,double R,double T) box) => [new('M',(box.X,box.Y)),new('L',(box.R,box.Y)),new('L',(box.R,box.T)),new('L',(box.X,box.T)),new('Z',default)];

    // 8.5.4. The clip path of a mark, unless it is a box.
    static List<PathData.Piece>? Outline(FlowMark mark)
    {
        for (var cut = mark.Mark.Cut; cut != null; cut = cut.Outer)
            if (!cut.Exact && cut.Shape is { Path:not null } shape) return Pieces(shape) is { Count:>2 and <4000 } pieces ? pieces : null;
        return null;
    }

    static List<PathData.Piece>? Pieces(ContentTrace.PathMark mark)
    {
        try
        {
            return PathData.Read(mark.Path!,mark.Ctm);
        }
        catch (FormatException) { return null; }
    }

    // 20.1.9.8. A shape of one or more paths.
    XElement? Shape(List<(FlowMark Own,List<PathData.Piece> Pieces)> paths,double x,double y,ContentTrace.PathMark? border = null)
    {
        var box = ContentTrace.Nothing;
        foreach (var (_,pieces) in paths) box = ContentTrace.Union(box,Box(pieces));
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
        int id = ++drawings;
        return new(Wps+"wsp",new XElement(Wps+"cNvPr",Own("id",id),Own("name",$"Shape {id}")),new XElement(Wps+"cNvSpPr"),new XElement(Wps+"spPr",
            new XElement(A+"xfrm",flip ? Own("flipV",1) : null,new XElement(A+"off",Own("x",Emu(box.X-x)),Own("y",Emu(box.Y-y))),new XElement(A+"ext",Own("cx",Emu(wide)),Own("cy",Emu(high)))),form,
            Filled(paths[0].Own,box),mark == null ? new XElement(A+"ln",new XElement(A+"noFill")) : Lined(border ?? mark)),new XElement(Wps+"bodyPr"));

        static XElement Preset(string name) => new(A+"prstGeom",Own("prst",name),new XElement(A+"avLst"));
    }

    static (double X,double Y,double R,double T) Box(List<PathData.Piece> pieces)
    {
        var box = ContentTrace.Nothing;
        foreach (var piece in pieces)
        {
            if (piece.Kind == 'Z') continue;
            box = ContentTrace.Around(box,piece.First.X,piece.First.Y);
            if (piece.Kind == 'C') box = ContentTrace.Around(ContentTrace.Around(box,piece.Second.X,piece.Second.Y),piece.End.X,piece.End.Y);
        }
        return box;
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

    static bool Rectangle(List<PathData.Piece> pieces,(double X,double Y,double R,double T) box)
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

    static XElement Colored(uint color,double alpha) => new(A+"solidFill",new XElement(A+"srgbClr",Own("val",Hex(FlowSheet.Plain(color))),alpha < .999 ? new XElement(A+"alpha",Own("val",Number(alpha*100_000))) : null));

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

    // The file of a picture, and which part of it is left if its edges are not seen.
    (byte[] Data,(double X,double Y,double R,double T) Part) Bytes(FlowMark own,ContentTrace.ImageMark image)
    {
        uint tint = image.Fills is { Pattern:null } paint ? paint.Color : 0xff000000;
        if (!pictures.TryGetValue((image.Image,tint),out var known))
        {
            try
            {
                known = flow.Document.Exported(own,tint,token);
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException) { known = ([],default); }
            pictures[(image.Image,tint)] = known;
        }
        return known;
    }

    // 20.2.
    XElement? Picture(FlowMark own,ContentTrace.ImageMark image,double x,double y)
    {
        var (bytes,share) = Bytes(own,image);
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
        int number = ++drawings;
        return new(Pic+"pic",new XElement(Pic+"nvPicPr",new XElement(Pic+"cNvPr",Own("id",number),Own("name",$"Picture {number}")),new XElement(Pic+"cNvPicPr")),
            new XElement(Pic+"blipFill",new XElement(A+"blip",new XAttribute(R+"embed",id),image.Alpha < .999 ? new XElement(A+"alphaModFix",Own("amt",Number(image.Alpha*100_000))) : null),
                crop.Any(c => c > 0) ? new XElement(A+"srcRect",Own("l",Number(crop[0]*100_000)),Own("t",Number(crop[1]*100_000)),Own("r",Number(crop[2]*100_000)),Own("b",Number(crop[3]*100_000))) : null,
                new XElement(A+"stretch",new XElement(A+"fillRect"))),
            new XElement(Pic+"spPr",place,form));
    }

    // 20.4.2.37. A text with a place of its own.
    XElement Box(FlowText text,double x,double y)
    {
        var lines = text.Source.Lines;
        // Along the lines and across them.
        double from = lines.Min(l => l.From), to = lines.Max(l => l.To), size = lines[0].Size, step = lines.Count > 1 ? (lines[0].Level-lines[^1].Level)/(lines.Count-1) : 1.2*size;
        var alignment = text.Source.Alignment;
        double spare = text.Rows > 1 && text.Reach() is var (least,most) && most > least ? Math.Min((most-least)/2,.5*size) : .15*(to-from)+size;
        if (alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify || text.Rows == 1 && alignment != PdfTextAlignment.Center) (to,alignment) = (to+spare,text.Rows == 1 ? PdfTextAlignment.Left : alignment);
        else if (alignment == PdfTextAlignment.Center) (from,to) = (from-spare/2,to+spare/2);
        else from -= spare;
        double top = lines[0].Level+.8*step, wide = to-from, high = step*lines.Count;
        var (middleX,middleY) = lines[0].At((from+to)/2,top-high/2);
        double angle = Math.Atan2(lines[0].Y,lines[0].X)*180/Math.PI;
        var passage = new FlowPassage(text) { Style = flow.Normal, Alignment = alignment, Exact = step, Room = (from,to), Top = top };
        passage.Stops.Clear();
        int id = ++drawings;
        var content = new XElement(W+"txbxContent");
        Fill(content,[passage]);
        return new(Wps+"wsp",new XElement(Wps+"cNvPr",Own("id",id),Own("name",$"Text Box {id}")),new XElement(Wps+"cNvSpPr",Own("txBox",1)),new XElement(Wps+"spPr",
            new XElement(A+"xfrm",Math.Abs(angle) < .05 ? null : Own("rot",Number((angle%360+360)%360*60_000)),new XElement(A+"off",Own("x",Emu(middleX-wide/2-x)),Own("y",Emu(middleY-high/2-y))),
                new XElement(A+"ext",Own("cx",Emu(wide)),Own("cy",Emu(high)))),new XElement(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst")),new XElement(A+"noFill")),
            new XElement(Wps+"txbx",content),
            new XElement(Wps+"bodyPr",Own("wrap","square"),Own("lIns",0),Own("tIns",0),Own("rIns",0),Own("bIns",0),Own("anchor","t"),new XElement(A+"noAutofit")));
    }
}
