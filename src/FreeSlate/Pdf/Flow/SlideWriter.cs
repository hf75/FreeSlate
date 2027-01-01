using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Pptx;

namespace FreeSlate.Pdf;

/// <summary>ISO/IEC 29500-1, 19. Writes the pages of a document as the slides of a presentation: texts that can be edited, tables, pictures and shapes, each where it
/// stands on its page.</summary>
sealed partial class SlideWriter : FigureWriter
{
    static readonly XNamespace P = Ns.P;
    const string Main = "/ppt/presentation.xml", Master = "/ppt/slideMasters/slideMaster1.xml", Titled = "/ppt/slideLayouts/slideLayout1.xml", Blank = "/ppt/slideLayouts/slideLayout2.xml",
        Kind = "application/vnd.openxmlformats-officedocument.presentationml.", Relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

    /// <summary>The size of the slides in points.</summary>
    readonly double wide, high;
    /// <summary>The number of the first slide.</summary>
    readonly int first;
    /// <summary>The name of a slide, as far as its page has one, and the number that the page shows if it is that of the slide.</summary>
    FlowPassage? title;
    string? shown;
    /// <summary>Where the figure begins that is being written.</summary>
    (double X,double Y) origin;
    /// <summary>What stands above the figure that is being written, because it cannot be a part of it. Its places are those of the figure.</summary>
    List<XElement> above = [];

    SlideWriter(FlowDocument flow,CancellationToken token) : base(flow,"/ppt",Main,token)
    {
        // Most of the pages have the size of the slides. PowerPoint opens slides from one to fifty-six inches alone.
        var usual = flow.Sheets.GroupBy(s => (Math.Round(s.Width,1),Math.Round(s.Height,1))).MaxBy(g => g.Count())?.First();
        (wide,high) = (Math.Clamp(usual?.Width ?? 960,72,4032),Math.Clamp(usual?.Height ?? 540,72,4032));
        // The numbers that the pages show, if all of them count like the slides.
        var said = flow.Sheets.Select((s,i) => Shown(s) is { } own ? own-i : (int?)null).OfType<int>().Distinct().ToArray();
        first = said is [>= 0 and <= 9999 and var one] ? one : 1;
    }

    static int? Shown(FlowSheet sheet)
    {
        foreach (var text in sheet.Texts)
            if (text.Known.Running)
                foreach (var (from,to,kind) in text.Numbers)
                    if (kind == FlowNumber.Page && int.TryParse(text.Text.AsSpan(from,to-from),NumberStyles.None,CultureInfo.InvariantCulture,out int number)) return number;
        return null;
    }

    internal static byte[] Write(FlowDocument flow,DocumentProperties about,bool comments,CancellationToken token)
    {
        var writer = new SlideWriter(flow,token);
        writer.Add(about,comments);
        return writer.parts.ToArray();
    }

    static XElement Root(string name,params object?[] content) => new(P+name,new XAttribute(XNamespace.Xmlns+"a",A.NamespaceName),new XAttribute(XNamespace.Xmlns+"r",R.NamespaceName),new XAttribute(XNamespace.Xmlns+"p",P.NamespaceName),content);

    static string Slide(int number) => $"/ppt/slides/slide{number.ToString(CultureInfo.InvariantCulture)}.xml";

    void Add(DocumentProperties about,bool comments)
    {
        parts.Relate("/","officeDocument",Main);
        string master = parts.Relate(Main,"slideMaster",Master);
        var slides = new XElement(P+"sldIdLst");
        for (int i = 0; i < flow.Sheets.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            slides.Add(new XElement(P+"sldId",Own("id",256+i),new XAttribute(R+"id",parts.Relate(Main,"slide",Slide(i+1)))));
            Add(flow.Sheets[i],i);
        }
        if (comments) AddComments();
        AddMaster();
        parts.Add(Main,Kind+"presentation.main+xml",Root("presentation",first != 1 ? Own("firstSlideNum",first) : null,Own("saveSubsetFonts",1),
            new XElement(P+"sldMasterIdLst",new XElement(P+"sldMasterId",Own("id",2147483648),new XAttribute(R+"id",master))),slides.HasElements ? slides : null,
            new XElement(P+"sldSz",Own("cx",Emu(wide)),Own("cy",Emu(high))),new XElement(P+"notesSz",Own("cx",6858000),Own("cy",9144000)),
            new XElement(P+"defaultTextStyle",Levels("+mn",flow.Normal.Look.Size,false))));
        parts.Relate(Main,"presProps","/ppt/presProps.xml");
        parts.Add("/ppt/presProps.xml",Kind+"presProps+xml",Root("presentationPr"));
        parts.Relate(Main,"theme","/ppt/theme/theme1.xml");
        parts.Relate(Main,"tableStyles","/ppt/tableStyles.xml");
        parts.Add("/ppt/tableStyles.xml",Kind+"tableStyles+xml",new XElement(A+"tblStyleLst",new XAttribute(XNamespace.Xmlns+"a",A.NamespaceName),Own("def","{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")));
        AddProperties(about);
    }

    // 19.3.1.38. A page.
    void Add(FlowSheet sheet,int index)
    {
        (part,drawings,title) = (Slide(index+1),1,Title(sheet));
        shown = Shown(sheet) == first+index ? (first+index).ToString(CultureInfo.InvariantCulture) : null;
        XElement? ground = null;
        var shapes = new List<XElement>();
        foreach (var figure in flow.Placed(sheet))
        {
            if (shapes.Count == 0 && ground == null && figure.Place == FlowPlace.Behind) ground = Ground(figure,sheet);
            shapes.AddRange(Drawn(figure));
        }
        // A page of another size stands in the middle, and is made smaller if it is larger.
        double share = Math.Min(1,Math.Min(wide/sheet.Width,high/sheet.Height)), right = (wide-sheet.Width*share)/2, down = (high-sheet.Height*share)/2;
        if (share > .9995) share = 1;
        foreach (var shape in shapes)
        {
            if (share != 1) Scale(shape,share);
            Moved(shape,right,down);
        }
        parts.Relate(part,"slideLayout",title == null ? Blank : Titled);
        parts.Add(part,Kind+"slide+xml",Root("sld",new XElement(P+"cSld",ground,Tree(shapes)),new XElement(P+"clrMapOvr",new XElement(A+"masterClrMapping"))));
    }

    static XElement Tree(IEnumerable<XElement> shapes) => new(P+"spTree",new XElement(P+"nvGrpSpPr",new XElement(P+"cNvPr",Own("id",1),Own("name","")),new XElement(P+"cNvGrpSpPr"),new XElement(P+"nvPr")),
        new XElement(P+"grpSpPr",new XElement(A+"xfrm",new XElement(A+"off",Own("x",0),Own("y",0)),new XElement(A+"ext",Own("cx",0),Own("cy",0)),new XElement(A+"chOff",Own("x",0),Own("y",0)),new XElement(A+"chExt",Own("cx",0),Own("cy",0)))),shapes);

    // 19.3.1.1. What covers a whole page below everything else is the ground of the slide.
    XElement? Ground(FlowFigure figure,FlowSheet sheet)
    {
        XElement? result = null;
        while (figure.Marks.Count != 0)
        {
            var mark = figure.Marks[0];
            if (mark.Box.X > .6 || mark.Box.Y > .6 || mark.Box.R < sheet.Width-.6 || mark.Box.T < sheet.Height-.6) break;
            XElement? fill = null;
            if (mark.Mark is ContentTrace.PathMark { Fill:true, Stroke:false, FillAlpha:>=1, Fills: null or { Pattern:null } } path && path.Path != null && FlowSketch.Pieces(path) is { } pieces && Rectangle(pieces,FlowSketch.Box(pieces)))
                fill = Colored(path.Fills?.Color ?? 0,1);
            else if (mark.Mark is ContentTrace.ImageMark { Alpha:>=.999 } && Math.Abs(sheet.Width-wide)+Math.Abs(sheet.Height-high) < 1 && figure.Target == null)
            {
                int before = drawings;
                var picture = Parts(new(sheet) { Marks = { mark }, Box = (0,0,sheet.Width,sheet.Height) }).FirstOrDefault();
                drawings = before;
                // Only one that is not cut or turned, and fills the page exactly.
                if (picture?.Element(P+"blipFill") is not { } own || picture.Descendants(A+"xfrm").First().HasAttributes || own.Element(A+"srcRect") != null || picture.Element(P+"spPr")!.Element(A+"custGeom") != null ||
                    mark.Box.X < -2 || mark.Box.Y < -2 || mark.Box.R > sheet.Width+2 || mark.Box.T > sheet.Height+2) break;
                fill = new XElement(A+"blipFill",Own("dpi",0),Own("rotWithShape",1),own.Elements());
            }
            if (fill == null) break;
            result = new XElement(P+"bg",new XElement(P+"bgPr",fill,new XElement(A+"effectLst")));
            figure.Marks.RemoveAt(0);
        }
        return result;
    }

    /// <summary>What a figure becomes, with its place on the page.</summary>
    IEnumerable<XElement> Drawn(FlowFigure figure)
    {
        if (figure.Empty) yield break;
        var (x,y,r,t) = figure.Box;
        var (before,outer) = (above,origin);
        (above,origin) = ([],(x,y));
        List<XElement> made = [.. Parts(figure)], later = above;
        (above,origin) = (before,outer);
        bool texts = figure.Marks.Count == 0;
        if (made.Count > 1 && !texts)
        {
            // 19.3.1.22. Parts that belong together.
            int id = ++drawings;
            XAttribute[] size = [Own("cx",Emu(Math.Max(r-x,.1))),Own("cy",Emu(Math.Max(t-y,.1)))];
            made = [new(P+"grpSp",new XElement(P+"nvGrpSpPr",new XElement(P+"cNvPr",Own("id",id),Own("name",$"Group {id}")),new XElement(P+"cNvGrpSpPr"),new XElement(P+"nvPr")),new XElement(P+"grpSpPr",
                new XElement(A+"xfrm",new XElement(A+"off",Own("x",0),Own("y",0)),new XElement(A+"ext",size),new XElement(A+"chOff",Own("x",0),Own("y",0)),new XElement(A+"chExt",size.Select(s => new XAttribute(s))))),made)];
        }
        if (made.Count != 0 && !texts && made[0].Descendants(P+"cNvPr").First() is var named)
        {
            if (figure.Marks.Select(m => m.Item).OfType<PdfPictureItem>().Select(p => p.Description).FirstOrDefault(d => !string.IsNullOrWhiteSpace(d)) is { } words) named.Add(Own("descr",FlowRemark.Clean(words)));
            if (figure.Target is { } target && Link(target,false) is { } link) named.Add(link);
        }
        foreach (var shape in made.Concat(later)) yield return Moved(shape,x,y);
    }

    // Puts a shape somewhere else. What it consists of keeps its place in it.
    static XElement Moved(XElement shape,double right,double down)
    {
        if (right == 0 && down == 0) return shape;
        var place = shape.Descendants(A+"off").First();
        foreach (var (name,by) in new[] { ("x",right),("y",down) })
            place.SetAttributeValue(name,long.Parse(place.Attribute(name)!.Value,CultureInfo.InvariantCulture)+(long)Math.Round(by*12700));
        return shape;
    }

    // Makes a shape smaller together with its letters and lines.
    static void Scale(XElement shape,double share)
    {
        foreach (var element in shape.DescendantsAndSelf())
        {
            // The points of a path have their own measure.
            if (element.Name == A+"pt" || element.Name == A+"path" || element.Name == A+"rect") continue;
            foreach (var attribute in element.Attributes())
                if (attribute.Name.LocalName is "x" or "y" or "cx" or "cy" or "w" or "h" or "marL" or "marR" or "marT" or "marB" or "indent" or "pos" or "lIns" or "tIns" or "rIns" or "bIns" or "sz" or "spc" or "kern" && element.Name != A+"gs" &&
                    long.TryParse(attribute.Value,NumberStyles.AllowLeadingSign,CultureInfo.InvariantCulture,out long value)) attribute.Value = ((long)Math.Round(value*share)).ToString(CultureInfo.InvariantCulture);
        }
    }

    protected override XElement Shaped(int id,XElement[] look) =>
        new(P+"sp",new XElement(P+"nvSpPr",new XElement(P+"cNvPr",Own("id",id),Own("name",$"Shape {id}")),new XElement(P+"cNvSpPr"),new XElement(P+"nvPr")),new XElement(P+"spPr",look));

    protected override XElement Pictured(int id,XElement[] fill,XElement[] look) =>
        new(P+"pic",new XElement(P+"nvPicPr",new XElement(P+"cNvPr",Own("id",id),Own("name",$"Picture {id}")),new XElement(P+"cNvPicPr",new XElement(A+"picLocks",Own("noChangeAspect",1))),new XElement(P+"nvPr")),new XElement(P+"blipFill",fill),new XElement(P+"spPr",look));

    // Texts between drawings are often several ones in a line, or far below each other, as at the axis of a chart. Each of them keeps its own place.
    protected override IEnumerable<XElement> Boxes(FlowText text,double x,double y)
    {
        var places = text.Insets.Count != 0 ? [] : text.Places.FindAll(p => !p.Letter.Blank);
        int from = 0;
        for (int i = 1; i < places.Count; i++)
        {
            var (a,b) = (places[i-1],places[i]);
            double size = Math.Max(a.Letter.Size,b.Letter.Size);
            if (a.Letter.Line == b.Letter.Line ? b.Start <= a.End || b.Letter.From-a.Letter.To < 1.3*size && text.Text.IndexOf('\t',a.End,b.Start-a.End) < 0 : Math.Abs(a.Letter.Line.Level-b.Letter.Line.Level) < 1.9*size) continue;
            yield return Box(text,from,a.End,x,y);
            from = b.Start;
        }
        yield return Box(text,from,text.Text.Length,x,y);
    }

    protected override XElement Box(FlowText text,double x,double y) => Box(text,0,text.Text.Length,x,y);

    // 20.1.7.6. A part of a text in a box that is turned as its lines are.
    XElement Box(FlowText text,int start,int end,double x,double y)
    {
        int id = ++drawings;
        var passage = new FlowPassage(text) { Style = flow.Normal };
        passage.Pieces[0] = passage.Pieces[0] with { Start = start, End = end };
        passage.Stops.Clear();
        var lines = Lines(passage);
        passage.Alignment = lines.Count == 1 ? PdfTextAlignment.Left : text.Source.Alignment;
        if (lines.Count > 1) passage.Step = (lines[0].Line.Level-lines[^1].Line.Level)/(lines.Count-1);
        var set = Measured(passage);
        // Along the lines and across them.
        double from = lines.Min(l => l.From), to = lines.Max(l => l.To), spare = Reach(passage) is var (least,most) && most < 1e6 ? Math.Min(set.Size,(most-least)/(passage.Alignment == PdfTextAlignment.Center ? 4 : 2)) : set.Size;
        double first = passage.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Justify && lines.Count > 1 ? lines[0].From-lines.Skip(1).Min(l => l.From) : 0;
        if (passage.Alignment is PdfTextAlignment.Left or PdfTextAlignment.Center) to += spare;
        if (passage.Alignment is PdfTextAlignment.Right or PdfTextAlignment.Center) from -= spare;
        passage.Room = (from,to);
        var (top,bottom) = (lines[0].Line,lines[^1].Line);
        double width = Math.Max(1,to-from), above = set.Above, height = Math.Max(1,above+top.Level-bottom.Level+set.Below);
        var (middleX,middleY) = top.At((from+to)/2,top.Level+above-height/2);
        double angle = Math.Atan2(top.Y,top.X)*180/Math.PI;
        var paragraph = new XElement(A+"p",new XElement(A+"pPr",first < -.3 ? Own("marL",Emu(-first)) : null,Math.Abs(first) > .3 ? Own("indent",Emu(first)) : null,
            passage.Alignment switch { PdfTextAlignment.Center => Own("algn","ctr"), PdfTextAlignment.Right => Own("algn","r"), PdfTextAlignment.Justify => Own("algn","just"), _ => null },
            Math.Abs(set.Share-1) > .004 ? new XElement(A+"lnSpc",new XElement(A+"spcPct",Own("val",Number(set.Share*100_000)))) : null));
        Say(paragraph,passage,false,from,to);
        return new(P+"sp",new XElement(P+"nvSpPr",new XElement(P+"cNvPr",Own("id",id),Own("name",$"TextBox {id}")),new XElement(P+"cNvSpPr",Own("txBox",1)),new XElement(P+"nvPr")),
            new XElement(P+"spPr",new XElement(A+"xfrm",Math.Abs(angle) < .05 ? null : Own("rot",Number((angle%360+360)%360*60_000)),new XElement(A+"off",Own("x",Emu(middleX-width/2-x)),Own("y",Emu(middleY-height/2-y))),
                new XElement(A+"ext",Own("cx",Emu(width)),Own("cy",Emu(height)))),new XElement(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst")),new XElement(A+"noFill")),
            new XElement(P+"txBody",new XElement(A+"bodyPr",Own("wrap","square"),Own("lIns",0),Own("tIns",0),Own("rIns",0),Own("bIns",0),Own("anchor","t"),new XElement(A+"spAutoFit")),new XElement(A+"lstStyle"),paragraph));
    }

    // A formula is the drawing that it is on the page. Its place counts from the figure in whose text it stands.
    IEnumerable<XElement> Formula(PageReading.Inset inset)
    {
        List<FlowMark> marks = [.. sketches.Drawn(inset.Letters),.. inset.Marks.Where(m => m.Path != null).Select(m => new FlowMark(null!,m,new PdfDrawingItem(default),inset.Box,new HashSet<Dict>()))];
        var figure = new FlowFigure(flow.Sheets[0]) { Box = inset.Box };
        figure.Marks.AddRange(marks);
        foreach (var shape in Drawn(figure))
        {
            if (inset.Text.Length != 0 && shape.Descendants(P+"cNvPr").First() is var named && named.Attribute("descr") == null) named.Add(Own("descr",FlowRemark.Clean(inset.Text)));
            yield return Moved(shape,-origin.X,-origin.Y);
        }
    }

    // 21.1.2.3.5. None for what a program could do.
    XElement? Link(PdfTarget target,bool text)
    {
        if (target is PdfPageTarget inside)
        {
            int number = flow.Sheets.FindIndex(s => s.Number == inside.Page);
            // A slide cannot name itself among its relations without this being one to itself, which PowerPoint takes as well.
            return number < 0 ? null : new(A+"hlinkClick",new XAttribute(R+"id",parts.Relate(part,"slide",Slide(number+1))),Own("action","ppaction://hlinksldjump"),text ? Colors() : null);
        }
        return WordWriter.Address(target) is { } address ? new(A+"hlinkClick",new XAttribute(R+"id",parts.Relate(part,"hyperlink",address,external:true)),text ? Colors() : null) : null;

        // The letters keep their own color.
        static XElement Colors()
        {
            XNamespace own = "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor";
            return new(A+"extLst",new XElement(A+"ext",Own("uri","{A12FA001-AC4F-418D-AE19-62706E023703}"),new XElement(own+"hlinkClr",new XAttribute(XNamespace.Xmlns+"ahyp",own.NamespaceName),Own("val","tx"))));
        }
    }

    // The name of a slide is what its tag says, or the largest text in the upper part of the page if it is clearly larger than the others.
    FlowPassage? Title(FlowSheet sheet)
    {
        var all = new List<(FlowPassage Passage,bool Free)>();
        foreach (var figure in flow.Placed(sheet))
            if (figure.Body != null)
                foreach (var passage in FlowDocument.Within(figure.Body.Cells[0].Items)) all.Add((passage,figure.Marks.Count == 0 && figure.Body.Cells[0].Items.Contains(passage)));
        var free = all.Where(a => a.Free && a.Passage.First is { Flat:true, Known.Running:false } && a.Passage.Text.Length is > 0 and < 300 && a.Passage.Main.Rows <= 4 && a.Passage.Text.Any(char.IsLetterOrDigit)).Select(a => a.Passage).ToArray();
        if (free.FirstOrDefault(p => p.First.Role is "Title" or "H1") is { } tagged) return tagged;
        // Half of all the letters are not larger than this.
        var sizes = all.OrderBy(a => a.Passage.Look.Size).ToArray();
        int letters = sizes.Sum(s => s.Passage.Text.Length), met = 0;
        double usual = sizes.FirstOrDefault(s => (met += s.Passage.Text.Length)*2 >= letters).Passage?.Look.Size ?? 0;
        var best = free.Where(p => p.First.Box.Y < .45*sheet.Height).OrderByDescending(p => p.Look.Size).ThenBy(p => p.First.Box.Y).FirstOrDefault();
        return best != null && (best.Look.Size >= 1.15*usual || sizes.Length == 1 && best.Main.Rows <= 2) ? best : null;
    }

    // 19.3.1.42, 19.3.1.39. A master on which there is nothing but a place for a title and one for a text, for slides that somebody adds.
    void AddMaster()
    {
        const string theme = "/ppt/theme/theme1.xml";
        string font = flow.Normal.Look.Font;
        parts.Relate(Master,"theme",theme);
        parts.Add(theme,"application/vnd.openxmlformats-officedocument.theme+xml",Theme.Part("Office",font,font));
        double side = .06*wide;
        var titled = Holder(2,"title","Title 1",(side,.05*high,wide-side,.2*high));
        var layouts = new XElement(P+"sldLayoutIdLst",new[] { Titled,Blank }.Select((l,i) => new XElement(P+"sldLayoutId",Own("id",2147483649+i),new XAttribute(R+"id",parts.Relate(Master,"slideLayout",l)))));
        parts.Add(Master,Kind+"slideMaster+xml",Root("sldMaster",new XElement(P+"cSld",new XElement(P+"bg",new XElement(P+"bgPr",new XElement(A+"solidFill",new XElement(A+"schemeClr",Own("val","bg1"))),new XElement(A+"effectLst"))),
            Tree([titled,Holder(3,"body","Text 2",(side,.26*high,wide-side,.9*high))])),
            new XElement(P+"clrMap",new[] { "bg1=lt1","tx1=dk1","bg2=lt2","tx2=dk2","accent1=accent1","accent2=accent2","accent3=accent3","accent4=accent4","accent5=accent5","accent6=accent6","hlink=hlink","folHlink=folHlink" }.Select(m => Own(m.Split('=')[0],m.Split('=')[1]))),
            layouts,new XElement(P+"txStyles",new XElement(P+"titleStyle",Levels("+mj",Math.Round(.065*Math.Min(high,wide)),false).Take(1)),new XElement(P+"bodyStyle",Levels("+mn",Math.Round(.042*Math.Min(high,wide)),true)),
                new XElement(P+"otherStyle",Levels("+mn",flow.Normal.Look.Size,false)))));
        foreach (var (name,kind,path) in new[] { ("Title Only","titleOnly",Titled),("Blank","blank",Blank) })
        {
            parts.Relate(path,"slideMaster",Master);
            parts.Add(path,Kind+"slideLayout+xml",Root("sldLayout",Own("type",kind),Own("preserve",1),new XElement(P+"cSld",Own("name",name),Tree(path == Titled ? [Holder(2,"title","Title 1",null)] : [])),new XElement(P+"clrMapOvr",new XElement(A+"masterClrMapping"))));
        }

        static XElement Holder(int id,string kind,string name,(double X,double Y,double R,double T)? place) => new(P+"sp",new XElement(P+"nvSpPr",new XElement(P+"cNvPr",Own("id",id),Own("name",name)),new XElement(P+"cNvSpPr",new XElement(A+"spLocks",Own("noGrp",1))),
                new XElement(P+"nvPr",new XElement(P+"ph",Own("type",kind),kind == "body" ? Own("idx",1) : null))),
            new XElement(P+"spPr",place is var (x,y,r,t) ? new[] { new XElement(A+"xfrm",new XElement(A+"off",Own("x",Emu(x)),Own("y",Emu(y))),new XElement(A+"ext",Own("cx",Emu(r-x)),Own("cy",Emu(t-y)))),new XElement(A+"prstGeom",Own("prst","rect"),new XElement(A+"avLst")) } : []),
            new XElement(P+"txBody",new XElement(A+"bodyPr",place != null && kind == "title" ? Own("anchor","b") : null,place != null ? new XElement(A+"normAutofit") : null),new XElement(A+"lstStyle"),new XElement(A+"p")));
    }

    static IEnumerable<XElement> Levels(string font,double size,bool bullets) => Enumerable.Range(1,9).Select(i => new XElement(A+$"lvl{i}pPr",Own("marL",Emu(bullets ? 36*i-18 : 36*(i-1))),Own("indent",Emu(bullets ? -18 : 0)),Own("algn","l"),Own("defTabSz",914400),
        Own("rtl",0),Own("eaLnBrk",1),Own("latinLnBrk",0),Own("hangingPunct",1),new XElement(A+"lnSpc",new XElement(A+"spcPct",Own("val",100_000))),new XElement(A+"spcBef",new XElement(A+"spcPts",Own("val",bullets ? 600 : 0))),
        bullets ? new object[] { new XElement(A+"buFont",Own("typeface","Arial")),new XElement(A+"buChar",Own("char","•")) } : new XElement(A+"buNone"),
        new XElement(A+"defRPr",Own("sz",Number(Math.Clamp(bullets ? size*(i == 1 ? 1 : i == 2 ? .87 : .75) : size,1,4000)*100)),Own("kern",1200),new XElement(A+"solidFill",new XElement(A+"schemeClr",Own("val","tx1"))),
            new XElement(A+"latin",Own("typeface",font+"-lt")),new XElement(A+"ea",Own("typeface",font+"-ea")),new XElement(A+"cs",Own("typeface",font+"-cs")))));

    // 19.4. The comments, and which of them answers another one.
    void AddComments()
    {
        const string people = "/ppt/commentAuthors.xml";
        XNamespace p15 = "http://schemas.microsoft.com/office/powerpoint/2012/main";
        var authors = new List<(string Name,int Last)>();
        for (int i = 0; i < flow.Sheets.Count; i++)
        {
            var sheet = flow.Sheets[i];
            var all = new List<XElement>();
            double share = Math.Min(1,Math.Min(wide/sheet.Width,high/sheet.Height)), right = (wide-sheet.Width*share)/2, down = (high-sheet.Height*share)/2;
            foreach (var remark in sheet.Remarks.Where(r => r.Speaks))
            {
                var (who,number) = Write(remark.Comment,null);
                foreach (var answer in remark.Answers) Write(answer,(who,number));

                (int Who,int Number) Write(PdfComment comment,(int Who,int Number)? to)
                {
                    string name = FlowRemark.Clean(comment.Author).Trim();
                    int own = authors.FindIndex(a => a.Name == name);
                    if (own < 0) (own,authors) = (authors.Count,[.. authors,(name,0)]);
                    authors[own] = (name,authors[own].Last+1);
                    var place = comment.Bounds;
                    // PowerPoint counts the place of a comment in 576ths of an inch.
                    all.Add(new(P+"cm",Own("authorId",own),(comment.Created ?? comment.Modified) is { } date ? Own("dt",date.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss.fff",CultureInfo.InvariantCulture)) : null,Own("idx",authors[own].Last),
                        new XElement(P+"pos",Own("x",Number((place.Left*share+right)*8)),Own("y",Number((place.Top*share+down)*8))),new XElement(P+"text",FlowRemark.Clean(comment.Text)),
                        to is var (above,before) ? new XElement(P+"extLst",new XElement(P+"ext",Own("uri","{C676402C-5697-4E1C-873F-D02D1690AC5C}"),new XElement(p15+"threadingInfo",new XAttribute(XNamespace.Xmlns+"p15",p15.NamespaceName),Own("timeZoneBias",0),
                            new XElement(p15+"parentCm",Own("authorId",above),Own("idx",before))))) : null));
                    return (own,authors[own].Last);
                }
            }
            if (all.Count == 0) continue;
            string path = $"/ppt/comments/comment{(i+1).ToString(CultureInfo.InvariantCulture)}.xml";
            parts.Relate(Slide(i+1),"comments",path);
            parts.Add(path,Kind+"comments+xml",Root("cmLst",all));
        }
        if (authors.Count == 0) return;
        parts.Relate(Main,"commentAuthors",people);
        parts.Add(people,Kind+"commentAuthors+xml",Root("cmAuthorLst",authors.Select((a,i) => new XElement(P+"cmAuthor",Own("id",i),Own("name",a.Name),
            Own("initials",string.Concat(a.Name.Split([' ','.','-'],StringSplitOptions.RemoveEmptyEntries).Select(w => char.ToUpperInvariant(w[0])).Take(4))),Own("lastIdx",a.Last),Own("clrIdx",i)))));
    }

    // ISO/IEC 29500-2, 11.
    void AddProperties(DocumentProperties about)
    {
        XNamespace core = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties", dc = "http://purl.org/dc/elements/1.1/", terms = "http://purl.org/dc/terms/", xsi = "http://www.w3.org/2001/XMLSchema-instance",
            app = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
        var said = new XElement(core+"coreProperties",new XAttribute(XNamespace.Xmlns+"cp",core.NamespaceName),new XAttribute(XNamespace.Xmlns+"dc",dc.NamespaceName),new XAttribute(XNamespace.Xmlns+"dcterms",terms.NamespaceName),new XAttribute(XNamespace.Xmlns+"xsi",xsi.NamespaceName));
        foreach (var (name,value) in new[] { (dc+"title",about.Title),(dc+"subject",about.Subject),(dc+"creator",about.Author),(core+"keywords",about.Keywords) })
            if (value != null) said.Add(new XElement(name,FlowRemark.Clean(value)));
        if (about.Created is { } made) said.Add(new XElement(terms+"created",new XAttribute(xsi+"type","dcterms:W3CDTF"),made.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'",CultureInfo.InvariantCulture)));
        parts.Relate("/","http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties","/docProps/core.xml");
        parts.Add("/docProps/core.xml","application/vnd.openxmlformats-package.core-properties+xml",said);
        parts.Relate("/","extended-properties","/docProps/app.xml");
        parts.Add("/docProps/app.xml","application/vnd.openxmlformats-officedocument.extended-properties+xml",new XElement(app+"Properties",new XElement(app+"Slides",flow.Sheets.Count)));
    }
}
