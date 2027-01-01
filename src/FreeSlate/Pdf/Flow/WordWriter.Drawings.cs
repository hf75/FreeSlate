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
    static readonly XNamespace Wp = Drawings.Wp, Pic = Drawings.Pic, Wps = Drawings.Wps, Wpg = Drawings.Wpg;

    /// <summary>Whether what is written belongs to a box or to a note. Word refuses shapes there, and a box in another one lets it crash. Pictures may stand there.</summary>
    bool boxed;

    // 20.4.2.8. A drawing in the line.
    XElement? InLine(FlowFigure figure) => Drawing(figure,(g,box) => new XElement(Wp+"inline",Own("distT",0),Own("distB",0),Own("distL",0),Own("distR",0),Extent(box,figure.Box),Named(figure),
        new XElement(Wp+"cNvGraphicFramePr"),g));

    // 20.4.2.3. A drawing with a place of its own.
    XElement? Anchored(FlowFigure figure,FlowItem home)
    {
        bool beside = figure.Place == FlowPlace.Beside;
        // It moves with its paragraph if this begins on the same page. In a cell Word counts a place on the page from the cell, and the paragraph above a table begins where the
        // space above that does.
        bool moves = !figure.Fixed && home.Sheet == figure.Sheet && (home is not FlowTable || figure.Celled) && !home.Opens;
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
        List<FlowMark> marks = [.. sketches.Drawn(inset.Letters),.. inset.Marks.Where(m => m.Path != null).Select(m => new FlowMark(null!,m,new PdfDrawingItem(default),inset.Box,new HashSet<Dict>()))];
        var paths = new List<(FlowMark Own,List<PathData.Piece> Pieces)>();
        if (!boxed)
            foreach (var mark in marks)
                if (FlowSketch.Pieces((ContentTrace.PathMark)mark.Mark) is { Count:>1 } pieces) paths.Add((mark,pieces));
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
            new XElement(Wp+"docPr",Own("id",id),Own("name",$"Formula {id}"),inset.Text.Length != 0 ? Own("descr",FlowRemark.Clean(inset.Text)) : null),new XElement(Wp+"cNvGraphicFramePr"),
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
        else if (Sketch([.. figure.Marks,.. Texts(figure).SelectMany(t => t.Source.Lines).SelectMany(l => sketches.Drawn(l.Letters))],box,x,y) is { } sketch) parts = [sketch];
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

    protected override XElement Shaped(int id,XElement[] look) =>
        new(Wps+"wsp",new XElement(Wps+"cNvPr",Own("id",id),Own("name",$"Shape {id}")),new XElement(Wps+"cNvSpPr"),new XElement(Wps+"spPr",look),new XElement(Wps+"bodyPr"));

    protected override XElement Pictured(int id,XElement[] fill,XElement[] look) =>
        new(Pic+"pic",new XElement(Pic+"nvPicPr",new XElement(Pic+"cNvPr",Own("id",id),Own("name",$"Picture {id}")),new XElement(Pic+"cNvPicPr")),new XElement(Pic+"blipFill",fill),new XElement(Pic+"spPr",look));

    protected override void Hold(XElement shape,FlowTable body) =>
        shape.Element(Wps+"bodyPr")!.ReplaceWith(new XElement(Wps+"txbx",Content(body)),new XElement(Wps+"bodyPr",Own("wrap","square"),Own("lIns",Emu(body.PadLeft)),Own("tIns",0),Own("rIns",Emu(body.PadRight)),Own("bIns",0),
            Own("anchor",body.Cells[0].Stands switch { 1 => "ctr", 2 => "b", _ => "t" }),new XElement(A+"noAutofit")));

    protected override IEnumerable<XElement> TextBoxes(FlowFigure figure,FlowTable body)
    {
        int id = ++drawings;
        yield return new(Wps+"wsp",new XElement(Wps+"cNvPr",Own("id",id),Own("name",$"Text Box {id}")),new XElement(Wps+"cNvSpPr",Own("txBox",1)),new XElement(Wps+"spPr",
            new XElement(A+"xfrm",new XElement(A+"off",Own("x",0),Own("y",0)),new XElement(A+"ext",Own("cx",Emu(figure.Box.R-figure.Box.X)),Own("cy",Emu(figure.Box.T-figure.Box.Y)))),
            new XElement(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst")),new XElement(A+"noFill")),new XElement(Wps+"txbx",Content(body)),
            new XElement(Wps+"bodyPr",Own("wrap","square"),Own("lIns",Emu(body.PadLeft)),Own("tIns",0),Own("rIns",Emu(body.PadRight)),Own("bIns",0),Own("anchor","t"),new XElement(A+"spAutoFit")));
    }

    // 20.4.2.37.
    protected override XElement Box(FlowText text,double x,double y)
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
