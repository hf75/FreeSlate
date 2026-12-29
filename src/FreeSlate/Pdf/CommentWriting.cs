using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

/// <summary>12.5. Makes annotations of the comments of one page: what they say in the terms of the file, and what they
/// look like. The places of a comment are the ones a person sees, those of an annotation are in the space of the page.</summary>
sealed partial class AnnotationWriter
{
    // What says where an annotation is. These entries belong together: where one is replaced, the others are as well.
    static readonly string[] Geometry = ["Rect","RD","QuadPoints","InkList","L","Vertices","CL"];
    // 12.5.6.2. What the members of a group have in common stands in the first of them.
    internal static readonly HashSet<string> Shared = ["Contents","RC","DS","M","C","T","Popup","CreationDate","Subj","Open"];

    readonly PdfFile file;
    readonly ObjectPlan plan;
    readonly PdfFile.PlannedObjects objects;
    readonly Interpreter drawing;
    readonly Typesetter setter;
    readonly PdfPage page;
    readonly Matrix back;
    readonly double unit;
    readonly int digits;
    readonly byte[] stamp;
    readonly bool signed;
    readonly CancellationToken token;

    internal AnnotationWriter(PdfFile.PlannedObjects objects,Interpreter drawing,Typesetter setter,PdfPage page,byte[] stamp,bool signed,CancellationToken token)
    {
        (this.objects,this.drawing,this.setter,this.page,this.stamp,this.signed,this.token) = (objects,drawing,setter,page,stamp,signed,token);
        (file,plan) = (objects.File,objects.Plan);
        back = page.Transform.Invert();
        unit = Interpreter.UnitOf(page.Transform);
        // A ten-thousandth of a point is never seen, whatever the unit of the page.
        digits = Math.Clamp(4+(int)Math.Ceiling(Math.Log10(Math.Max(unit,1))),4,10);
    }

    double Fine(double value) => Math.Round(value,digits) is var n && n == 0 ? 0 : n;
    double Length(double points) => Fine(points/unit);

    PdfPoint User(PdfPoint place)
    {
        var (x,y) = back.Map((place.X,place.Y));
        return new(Fine(x),Fine(y));
    }

    object[] Flat(IEnumerable<PdfPoint> places) => places.Select(User).SelectMany(p => new object[] { p.X,p.Y }).ToArray();

    double[] Box(PdfViewBox box)
    {
        PdfPoint a = User(new(box.Left,box.Top)), b = User(new(box.Left+box.Width,box.Top+box.Height));
        return [Math.Min(a.X,b.X),Math.Min(a.Y,b.Y),Math.Max(a.X,b.X),Math.Max(a.Y,b.Y)];
    }

    static object[] Boxed(IEnumerable<double> values) => values.Cast<object>().ToArray();

    static PdfViewBox Around(IEnumerable<PdfPoint> places,double margin = 0)
    {
        double left = double.PositiveInfinity, top = left, right = double.NegativeInfinity, bottom = right;
        foreach (var p in places)
            (left,top,right,bottom) = (Math.Min(left,p.X),Math.Min(top,p.Y),Math.Max(right,p.X),Math.Max(bottom,p.Y));
        return new(left-margin,top-margin,right-left+2*margin,bottom-top+2*margin);
    }

    static PdfViewBox Grown(PdfViewBox box,double by) => new(box.Left-by,box.Top-by,box.Width+2*by,box.Height+2*by);

    static IEnumerable<PdfPoint> Corners(PdfQuad q) => [q.TopLeft,q.TopRight,q.BottomLeft,q.BottomRight];
    static IEnumerable<PdfPoint> Corners(PdfViewBox b) => Corners(PdfQuad.Of(b));

    static object[] Rgb(uint color) => Boxed([Math.Round((color>>16 & 255)/255d,4),Math.Round((color>>8 & 255)/255d,4),Math.Round((color & 255)/255d,4)]);
    static string Paint(uint color) => PageOverlay.Numbers(Math.Round((color>>16 & 255)/255d,4),Math.Round((color>>8 & 255)/255d,4),Math.Round((color & 255)/255d,4));

    // 7.3.5. A name that is shown to a person is UTF-8.
    internal static string NameOf(string text) => Encoding.Latin1.GetString(Encoding.UTF8.GetBytes(text));

    static readonly UTF8Encoding Strict = new(false,true);

    // Older programs have written names in other encodings.
    internal static string TextOf(string name)
    {
        if (name.All(c => c < 128)) return name;
        try { return Strict.GetString(Encoding.Latin1.GetBytes(name)); }
        catch (ArgumentException) { return name; }
    }

    byte[] Said(string text) => PdfTextString.EncodeCore(text.ReplaceLineEndings("\n"),PdfTextEncoding.Automatic,file.Version,null,true);

    // 12.5.4
    Dict Style(double width,IReadOnlyList<double>? dashes)
    {
        var style = new Dict { ["W"] = Length(width),["S"] = dashes is { Count:>0 } ? "D" : "S" };
        if (dashes is { Count:>0 }) style["D"] = Boxed(dashes.Select(Length));
        return style;
    }

    /// <summary>The oldest version of the format that knows a comment with all it says.</summary>
    internal static string Edition(PdfComment comment) => comment switch
    {
        PdfRedactionMark => "1.7", PdfTextBox or PdfLine or PdfPolygon => "1.6", _ => "1.5"
    };

    internal static bool HasPlace(PdfComment comment) => comment is PdfNote or PdfFileComment;

    // ---- What a comment says in the terms of the file ----

    /// <summary>The entries that express a comment. Two comments differ in the file by what these entries differ in.</summary>
    internal Dict Stored(PdfComment comment)
    {
        var d = new Dict { ["Subtype"] = Kind(comment) };
        if (comment.Author.Length != 0) d["T"] = Said(comment.Author);
        if (comment.Text.Length != 0) d["Contents"] = Said(comment.Text);
        if (comment.Subject.Length != 0) d["Subj"] = Said(comment.Subject);
        if (comment.Color is uint color && comment is not PdfTextBox) d["C"] = Rgb(color);
        if (comment.Opacity != 1) d["CA"] = Math.Round(comment.Opacity,4);
        switch (comment)
        {
            case PdfTextMark mark:
                d["QuadPoints"] = Areas(mark.Areas);
                d["Rect"] = Boxed(Box(Around(mark.Areas.SelectMany(Corners))));
                break;
            case PdfNote note:
                d["Rect"] = Pin(note.Place);
                d["Name"] = NameOf(note.Icon);
                if (note.Open) d["Open"] = true;
                break;
            case PdfTextBox box: TextBox(box,d); break;
            case PdfInk ink:
                d["InkList"] = ink.Strokes.Select(s => (object)Flat(s)).ToArray();
                d["Rect"] = Boxed(Box(Around(ink.Strokes.SelectMany(s => s),ink.Width/2)));
                d["BS"] = Style(ink.Width,null);
                break;
            case PdfLine line:
                d["L"] = Flat([line.From,line.To]);
                d["Rect"] = Boxed(Box(Extent(line)));
                d["LE"] = new object[] { Interpreter.EndingName(line.Start),Interpreter.EndingName(line.End) };
                d["BS"] = Style(line.Width,line.Dashes);
                if (line.Fill is uint inside) d["IC"] = Rgb(inside);
                if (line.Caption) d["Cap"] = true;
                break;
            case PdfShape shape:
                Outline(d,shape.Area,shape.Cloud == 0 ? shape.Area : Grown(shape.Area,Bows(shape.Cloud)));
                Surface(d,shape.Width,shape.Dashes,shape.Fill,shape.Cloud);
                break;
            case PdfPolygon shape:
                d["Vertices"] = Flat(shape.Points);
                d["Rect"] = Boxed(Box(Extent(shape)));
                Surface(d,shape.Width,shape.Dashes,shape.Fill,shape.Closed ? shape.Cloud : 0);
                if (!shape.Closed) d["LE"] = new object[] { Interpreter.EndingName(shape.Start),Interpreter.EndingName(shape.End) };
                break;
            case PdfStamp sign:
                d["Rect"] = Boxed(Box(sign.Area));
                if (sign.Label.Length != 0) d["Name"] = NameOf(sign.Label.ReplaceLineEndings("\n"));
                break;
            case PdfCaret caret:
                d["Rect"] = Boxed(Box(caret.Area));
                if (caret.Paragraph) d["Sy"] = "P";
                break;
            case PdfRedactionMark mark:
                d["QuadPoints"] = Areas(mark.Areas);
                d["Rect"] = Boxed(Box(Around(mark.Areas.SelectMany(Corners),unit/2)));
                if (mark.Fill is uint cover) d["IC"] = Rgb(cover);
                if (mark.Overlay.Length != 0)
                {
                    d["OverlayText"] = Said(mark.Overlay);
                    d["DA"] = DefaultFonts.Appearance(Closest(mark.Format).Resource,mark.Format.Size/unit,mark.Format.Color);
                    if (mark.Repeat) d["Repeat"] = true;
                    if (Alignment(mark.Format) is not 0 and var side) d["Q"] = side;
                }
                break;
            case PdfFileComment attached:
                d["Rect"] = Pin(attached.Place);
                d["Name"] = NameOf(attached.Icon);
                break;
            case PdfOtherComment other: d["Rect"] = Boxed(Box(other.Area)); break;
        }
        return d;
    }

    static string Kind(PdfComment comment) => comment switch
    {
        PdfTextMark mark => mark.Kind.ToString(), PdfNote => "Text", PdfTextBox => "FreeText", PdfInk => "Ink", PdfLine => "Line",
        PdfShape shape => shape.Kind == PdfShapeKind.Ellipse ? "Circle" : "Square", PdfPolygon line => line.Closed ? "Polygon" : "PolyLine",
        PdfStamp => "Stamp", PdfCaret => "Caret", PdfRedactionMark => "Redact", PdfFileComment => "FileAttachment",
        PdfOtherComment other => other.Type, _ => throw new ArgumentException("Unknown kind of a comment.",nameof(comment))
    };

    // 12.5.6.10. Every program expects this order, whatever the standard says.
    object[] Areas(IReadOnlyList<PdfQuad> areas) => Flat(areas.SelectMany(Corners));

    // The icon of a note hangs on its upper left corner and has the same size on every page.
    object[] Pin(PdfPoint place)
    {
        var p = User(place);
        double size = Length(20);
        return Boxed([p.X,Fine(p.Y-size),Fine(p.X+size),p.Y]);
    }

    void Outline(Dict d,PdfViewBox inner,PdfViewBox outer)
    {
        double[] all = Box(outer), own = Box(inner);
        d["Rect"] = Boxed(all);
        if (inner != outer)
            d["RD"] = Boxed([Fine(own[0]-all[0]),Fine(all[3]-own[3]),Fine(all[2]-own[2]),Fine(own[1]-all[1])]);
    }

    void Surface(Dict d,double width,IReadOnlyList<double>? dashes,uint? fill,double cloud)
    {
        d["BS"] = Style(width,dashes);
        if (fill is uint inside) d["IC"] = Rgb(inside);
        if (cloud != 0) d["BE"] = new Dict { ["S"] = "C",["I"] = cloud };
    }

    // How far the bows of a cloud reach out.
    double Bows(double cloud) => .65*(3+5*cloud)*unit;

    static double Alignment(PdfTextFormat format) => format.Alignment switch { PdfTextAlignment.Center => 1, PdfTextAlignment.Right => 2, _ => 0 };

    (string Resource,string Font) Closest(PdfTextFormat format)
    {
        var face = setter.Face(format);
        return DefaultFonts.Closest(format,face.Serif,face.FixedPitch);
    }

    void TextBox(PdfTextBox box,Dict d)
    {
        Outline(d,box.Area,Extent(box));
        if (box.Callout is { Count:>0 } line)
        {
            d["CL"] = Flat(line);
            d["IT"] = "FreeTextCallout";
            d["LE"] = Interpreter.EndingName(box.Ending);
        }
        d["BS"] = Style(box.Width,null);
        if (box.Fill is uint fill) d["C"] = Rgb(fill);
        // The color of the default appearance is the one of the frame. The style says the one of the text.
        d["DA"] = DefaultFonts.Appearance(Closest(box.Format).Resource,box.Format.Size/unit,box.Color ?? 0);
        d["DS"] = PdfFile.TextBytes(Style(box.Format));
        d["Q"] = Alignment(box.Format);
        if (page.Rotation != 0) d["Rotate"] = (double)page.Rotation;
    }

    string Style(PdfTextFormat format)
    {
        char quote = format.Font.Contains('\'') ? '"' : '\'';
        var css = new StringBuilder("font-family:").Append(quote).Append(format.Font.Replace("\\","").Replace(quote.ToString(),"")).Append(quote)
            .Append("; font-size:").Append(PageOverlay.Number(Length(format.Size))).Append("pt");
        if (format.Bold) css.Append("; font-weight:bold");
        if (format.Italic) css.Append("; font-style:italic");
        css.Append("; color:#").Append(format.Color.ToString("X6",CultureInfo.InvariantCulture))
            .Append("; text-align:").Append(format.Alignment.ToString().ToLowerInvariant());
        if (format.Underline || format.StrikeOut)
            css.Append("; text-decoration:").Append(format.Underline ? format.StrikeOut ? "underline line-through" : "underline" : "line-through");
        if (format.LineSpacing != 1) css.Append("; line-height:").Append(PageOverlay.Number(format.LineSpacing));
        if (format.LetterSpacing != 0) css.Append("; letter-spacing:").Append(PageOverlay.Number(Length(format.LetterSpacing))).Append("pt");
        return css.ToString();
    }

    // ---- How far it reaches ----

    // The corners of what a line ends with, as the interpreter draws it.
    IEnumerable<PdfPoint> Ending(PdfLineEnding style,PdfPoint tip,PdfPoint next,double width)
    {
        double x = next.X-tip.X, y = next.Y-tip.Y, length = Math.Sqrt(x*x+y*y);
        if (style == PdfLineEnding.None || length == 0) return [];
        double size = Math.Max(3*unit,3*width)/length;
        (x,y) = (x*size,y*size);
        PdfPoint At(double along,double across) => new(tip.X+along*x-across*y,tip.Y+along*y+across*x);
        return style switch
        {
            PdfLineEnding.OpenArrow or PdfLineEnding.ClosedArrow => [tip,At(2,1),At(2,-1)],
            PdfLineEnding.ReversedOpenArrow or PdfLineEnding.ReversedClosedArrow => [tip,At(-2,1),At(-2,-1)],
            PdfLineEnding.Butt => [At(0,1),At(0,-1)], PdfLineEnding.Slash => [At(.58,-1),At(-.58,1)],
            PdfLineEnding.Diamond => [At(1,0),At(-1,0),At(0,1),At(0,-1)],
            PdfLineEnding.Square => [At(1,1),At(1,-1),At(-1,1),At(-1,-1)],
            _ => [new(tip.X-size*length,tip.Y-size*length),new(tip.X+size*length,tip.Y+size*length)]
        };
    }

    // Where the lines of two sides meet in a point, it stands out further than the line is wide (8.4.3.5).
    static IEnumerable<PdfPoint> Tips(IReadOnlyList<PdfPoint> points,bool closed,double width)
    {
        for (int i = closed ? 0 : 1; i < points.Count-(closed ? 0 : 1); i++)
        {
            PdfPoint a = points[(i+points.Count-1)%points.Count], p = points[i], b = points[(i+1)%points.Count];
            double ax = p.X-a.X, ay = p.Y-a.Y, bx = p.X-b.X, by = p.Y-b.Y;
            double al = Math.Sqrt(ax*ax+ay*ay), bl = Math.Sqrt(bx*bx+by*by);
            if (al == 0 || bl == 0) continue;
            double x = ax/al+bx/bl, y = ay/al+by/bl, half = Math.Sqrt(x*x+y*y)/2;
            // Half the angle between the sides has this cosine. Beyond a miter limit of ten the point is cut off.
            double sine = Math.Sqrt(Math.Max(0,1-half*half));
            if (half < 1e-6 || sine < .1) continue;
            double reach = width/2/sine/(2*half);
            yield return new(p.X+x*reach,p.Y+y*reach);
        }
    }

    PdfViewBox Extent(PdfLine line)
    {
        var places = new List<PdfPoint> { line.From,line.To };
        places.AddRange(Ending(line.Start,line.From,line.To,line.Width));
        places.AddRange(Ending(line.End,line.To,line.From,line.Width));
        double margin = line.Start == PdfLineEnding.None && line.End == PdfLineEnding.None ? line.Width/2 : 1.2*line.Width;
        // The text stands in the middle of the line and is as high as twelve units.
        return Around(places,line.Caption ? Math.Max(margin,7*unit) : margin);
    }

    PdfViewBox Extent(PdfPolygon shape)
    {
        if (shape.Closed && shape.Cloud != 0) return Around(shape.Points,Bows(shape.Cloud)+shape.Width/2);
        var places = new List<PdfPoint>(shape.Points);
        bool ends = !shape.Closed && (shape.Start != PdfLineEnding.None || shape.End != PdfLineEnding.None);
        if (ends)
        {
            int next = 1, before = shape.Points.Count-2;
            while (next < shape.Points.Count-1 && shape.Points[next] == shape.Points[0]) next++;
            while (before > 0 && shape.Points[before] == shape.Points[^1]) before--;
            places.AddRange(Ending(shape.Start,shape.Points[0],shape.Points[next],shape.Width));
            places.AddRange(Ending(shape.End,shape.Points[^1],shape.Points[before],shape.Width));
        }
        var box = Around(places,ends ? 1.2*shape.Width : shape.Width/2);
        return Around(Corners(box).Concat(Tips(shape.Points,shape.Closed,shape.Width)));
    }

    PdfViewBox Extent(PdfTextBox box)
    {
        if (box.Callout is not { Count:>0 } line) return box.Area;
        var places = new List<PdfPoint>(line);
        if (line.Count > 1) places.AddRange(Ending(box.Ending,line[0],line[1],box.Width));
        return Around(Corners(Around(places.Concat(Tips(line,false,box.Width)),1.2*box.Width)).Concat(Corners(box.Area)));
    }

    // ---- What is not said by the caller ----

    /// <summary>The comment with everything it leaves open: sizes that follow from its content, and for a new one, which
    /// has an author, its color.</summary>
    internal PdfComment Settled(PdfComment comment,string? author)
    {
        if (comment.Author.Length == 0 && author is { Length:>0 }) comment = comment with { Author = author };
        if (author != null && comment.Color == null && comment is not PdfOtherComment)
            comment = comment with { Color = comment switch
            {
                PdfTextMark { Kind:PdfTextMarkKind.Highlight } => 0xffff00u, PdfNote or PdfFileComment => 0xffd100u, PdfTextBox => 0u, _ => 0xe02020u
            } };
        return comment switch
        {
            PdfTextBox box => Settled(box),
            PdfStamp sign when (sign.Area.Width == 0 || sign.Area.Height == 0) && (sign.Picture != null || sign.Label.Length != 0) =>
                sign with { Area = sign.Picture is { } data ? PictureArea(sign.Area,data) : LabelArea(sign) },
            _ => comment
        };
    }

    const double Air = 2;

    PdfTextBox Settled(PdfTextBox box)
    {
        var area = box.Area;
        double inset = 2*(box.Width+Air);
        if (area.Width == 0)
            area = area with { Width = Typesetter.Width(setter.Layout(box.Text,box.Format,1e6,false))+inset+.01 };
        if (area.Height == 0)
            area = area with { Height = Math.Max(1,setter.Layout(box.Text,box.Format,Math.Max(1,area.Width-inset),true).Height)+inset };
        if (area != box.Area) box = box with { Area = area };
        if (box.Callout is not { Count:1 } line) return box;
        // The line goes to the middle of the side that is nearest, with a bend before it.
        var p = line[0];
        double middle = area.Left+area.Width/2, level = area.Top+area.Height/2, bend = Math.Max(10,3*box.Width);
        double sideways = Math.Max(area.Left-p.X,p.X-area.Left-area.Width), upright = Math.Max(area.Top-p.Y,p.Y-area.Top-area.Height);
        PdfPoint end, knee;
        if (sideways >= upright)
        {
            bool left = p.X < middle;
            end = new(left ? area.Left : area.Left+area.Width,level);
            knee = new(end.X+(left ? -1 : 1)*Math.Min(bend,Math.Max(0,sideways/2)),level);
        }
        else
        {
            bool above = p.Y < level;
            end = new(middle,above ? area.Top : area.Top+area.Height);
            knee = new(middle,end.Y+(above ? -1 : 1)*Math.Min(bend,Math.Max(0,upright/2)));
        }
        return box with { Callout = knee == end || knee == p ? [p,end] : [p,knee,end] };
    }

    // ---- What it looks like ----

    /// <summary>Draw a comment.</summary>
    /// <param name="note">All entries of its annotation.</param>
    /// <returns>Null for a comment that keeps the look it has.</returns>
    internal Reference? Draw(PdfComment comment,Dict note) => comment switch
    {
        // Text that somebody has formatted in parts is drawn as it says itself.
        PdfTextBox when note.Get("RC") != null => drawing.SaveMarkupAppearance(plan,note,"FreeText"),
        PdfTextBox box => Drawn(box), PdfStamp sign => Drawn(sign), PdfCaret => Upright(note), PdfOtherComment => null,
        _ => drawing.SaveMarkupAppearance(plan,note,Kind(comment))
    };

    const string Veil = "q /GS gs /Fm Do Q\n";

    // 11.6.6. What lies above another part of the same drawing covers it: it is seen through as a whole.
    static Dict Veiled(Reference drawing,double opacity) => new()
    {
        ["ExtGState"] = new Dict { ["GS"] = new Dict { ["CA"] = opacity,["ca"] = opacity } },["XObject"] = new Dict { ["Fm"] = drawing }
    };

    // 12.5.6.2. A stamp says itself how much of the page is seen through it, whoever has drawn it.
    void Fade(Reference own,double before,double after)
    {
        var looks = objects.Dictionary(objects.Dictionary(own)!.Get("AP"));
        if (looks?.Get("N") is not { } normal || objects.Dictionary(normal) is not { Stream:not null } look) return;
        static Dict Copied(Dict form)
        {
            var copy = ObjectPlan.Copy(form);
            (copy.Stream,copy.ExplicitCryptFilter) = (form.Stream,form.ExplicitCryptFilter);
            return copy;
        }
        var veiled = Copied(look);
        var parts = objects.Dictionary(look.Get("Resources"));
        if (objects.Dictionary(parts?.Get("XObject")) is { Count:1 } drawings && drawings.Get("Fm") is Reference whole &&
            file.Decode(look).AsSpan().SequenceEqual(Encoding.ASCII.GetBytes(Veil))) veiled["Resources"] = Veiled(whole,after);
        else
        {
            if (after > before) throw new NotSupportedException("What the stamp looks like has its opacity in it. It can only be made less.");
            var inner = Copied(look);
            if (!inner.ContainsKey("Group")) inner["Group"] = new Dict { ["S"] = "Transparency" };
            // The box of the drawing as it is seen after its own transformation.
            double[] box = file.Rectangle(objects.Resolve(look.Get("BBox")));
            var turn = file.Numbers(objects.Resolve(look.Get("Matrix"))) is [var a,var b,var c,var d,var e,var f] ? new Matrix(a,b,c,d,e,f) : Matrix.Identity;
            var corners = new[] { (box[0],box[1]),(box[2],box[1]),(box[0],box[3]),(box[2],box[3]) }.Select(turn.Map).ToArray();
            veiled = PageOverlay.Stream(Encoding.ASCII.GetBytes(Veil),new()
            {
                ["Type"] = "XObject", ["Subtype"] = "Form", ["BBox"] = Boxed([corners.Min(p => p.X),corners.Min(p => p.Y),corners.Max(p => p.X),corners.Max(p => p.Y)]),
                ["Resources"] = Veiled(plan.Add(inner),Math.Round(before > 0 ? after/before : 0,4))
            });
        }
        objects.Set(own,"AP",new Dict { ["N"] = plan.Add(veiled) });
    }

    // 12.5.5. The form is as large as the area on the page as it is shown. The viewer turns it with the page.
    Reference Form(double width,double height,string program,Dict resources,double opacity)
    {
        var form = Part();
        form["Resources"] = resources;
        Matrix? turn = page.Rotation switch
        {
            90 => new(0,1,-1,0,0,0), 180 => new(-1,0,0,-1,0,0), 270 => new(0,-1,1,0,0,0), _ => null
        };
        if (opacity != 1)
        {
            form["Group"] = new Dict { ["S"] = "Transparency" };
            var inner = plan.Add(PageOverlay.Stream(Encoding.Latin1.GetBytes(program),form));
            (program,form) = (Veil,Part());
            form["Resources"] = Veiled(inner,opacity);
        }
        if (turn is { } m) form["Matrix"] = Boxed([m.A,m.B,m.C,m.D,m.E,m.F]);
        return plan.Add(PageOverlay.Stream(Encoding.Latin1.GetBytes(program),form));

        Dict Part() => new()
        {
            ["Type"] = "XObject", ["Subtype"] = "Form", ["BBox"] = Boxed([0,0,Math.Round(width,4),Math.Round(height,4)])
        };
    }

    // The fonts a program names, under short names.
    static Func<Reference,string> Names(Dict resources) => id =>
    {
        var fonts = resources.Get("Font") as Dict;
        if (fonts == null) resources["Font"] = fonts = new Dict();
        string? known = fonts.FirstOrDefault(f => Equals(f.Value,id)).Key;
        if (known == null) fonts[known = "F"+fonts.Count.ToString(CultureInfo.InvariantCulture)] = id;
        return "/"+known;
    };

    Reference Drawn(PdfTextBox box)
    {
        var all = Extent(box);
        var resources = new Dict();
        var program = new StringBuilder();
        // From a place on the page to one in the form, whose upper side is at its height.
        var place = new Matrix(1,0,0,-1,-all.Left,all.Top+all.Height);
        string frame = Paint(box.Color ?? 0);
        string Area(double inset) => PageOverlay.Numbers(box.Area.Left-all.Left+inset,all.Top+all.Height-box.Area.Top-box.Area.Height+inset,
            Math.Max(0,box.Area.Width-2*inset),Math.Max(0,box.Area.Height-2*inset))+" re ";
        if (box.Callout is { Count:>1 } line && box.Width > 0)
            program.Append("q\n").Append(drawing.LineProgram(line.Select(p => { var (x,y) = place.Map((p.X,p.Y)); return new PdfPoint(x,y); }).ToArray(),
                box.Ending,box.Width,box.Color ?? 0,box.Fill,unit)).Append("Q\n");
        if (box.Fill is uint fill) program.Append(Paint(fill)).Append(" rg ").Append(Area(box.Width/2)).Append("f\n");
        if (box.Width > 0) program.Append(frame).Append(" RG ").Append(PageOverlay.Number(box.Width)).Append(" w ").Append(Area(box.Width/2)).Append("S\n");
        double inset = box.Width+Air;
        if (box.Text.Length != 0 && box.Area.Width > 2*inset && box.Area.Height > 2*box.Width)
        {
            var text = setter.Layout(box.Text,box.Format,box.Area.Width-2*inset,true);
            program.Append("q ").Append(Area(box.Width)).Append("W n\n");
            setter.Show(program,text,box.Format,place.Then(Matrix.Translate(box.Area.Left+inset,box.Area.Top+inset)),Names(resources));
            program.Append("Q\n");
        }
        return Form(all.Width,all.Height,program.ToString(),resources,box.Opacity);
    }

    static PdfTextFormat LabelFormat(double size,uint color,bool first) => new() { Bold = first,Size = size,Color = color,Alignment = PdfTextAlignment.Center };

    static string[] LabelLines(PdfStamp sign)
    {
        // 12.5.6.12. The names that programs know stand for words.
        var lines = sign.Label.ReplaceLineEndings("\n").Split('\n');
        if (lines.Length == 1 && lines[0] is "Approved" or "NotApproved" or "AsIs" or "Confidential" or "Departmental" or "Draft" or "Experimental" or
            "Expired" or "Final" or "ForComment" or "ForPublicRelease" or "NotForPublicRelease" or "Sold" or "TopSecret") lines[0] = Interpreter.StampLabel(lines[0]);
        return lines;
    }

    // The widths of the lines and their heights, for a first line whose font has a size of one. The others are half as large.
    (double Width,double Height) LabelSize(string[] lines)
    {
        double width = 0, height = 0;
        for (int i = 0; i < lines.Length; i++)
        {
            var line = setter.Layout(lines[i],LabelFormat(i == 0 ? 100 : 50,0,i == 0),1e6,false);
            (width,height) = (Math.Max(width,Typesetter.Width(line)/100),height+line.Height/100);
        }
        return (Math.Max(width,.1),height);
    }

    // What is left free above and below the text, and at its sides, for a height of one.
    const double Above = .14, Beside = .3;

    PdfViewBox LabelArea(PdfStamp sign)
    {
        var (width,height) = LabelSize(LabelLines(sign));
        var area = sign.Area;
        double ratio = width*(1-2*Above)/height+2*Beside;
        if (area is { Width:0,Height:0 }) area = area with { Height = 36 };
        return area.Width == 0 ? area with { Width = Math.Round(area.Height*ratio,2) } : area with { Height = Math.Round(area.Width/ratio,2) };
    }

    static PdfViewBox PictureArea(PdfViewBox area,byte[] data)
    {
        var (width,height,_) = WrittenPicture.Measure(data);
        if (area is { Width:0,Height:0 }) return area with { Width = Math.Round(width,2),Height = Math.Round(height,2) };
        return area.Width == 0 ? area with { Width = Math.Round(area.Height*width/height,2) } : area with { Height = Math.Round(area.Width*height/width,2) };
    }

    Reference? Drawn(PdfStamp sign)
    {
        double w = sign.Area.Width, h = sign.Area.Height;
        var resources = new Dict();
        var program = new StringBuilder();
        if (sign.Picture is { } data)
        {
            var picture = WrittenPicture.Add(objects,data,1,sign.Opacity == 1,token);
            resources["XObject"] = new Dict { ["Im"] = picture.Image };
            program.Append("q ").Append(PageOverlay.Numbers(Matrix.Scale(w,h).Then(picture.Upright))).Append(" cm /Im Do Q\n");
            return Form(w,h,program.ToString(),resources,sign.Opacity);
        }
        if (sign.Label.Length == 0) return null;
        uint color = sign.Color ?? 0xe02020;
        double line = Math.Clamp(Math.Min(w,h)/18,.5,4), round = Math.Min(w,h)/5, k = round*.4477, x = line/2, y = line/2, r = w-line/2, t = h-line/2;
        // The surface is a light shade of the same color.
        uint Light(int shift) => (uint)Math.Round(255-(255-(color>>shift & 255))*.1)<<shift;
        program.Append(Paint(Light(16)|Light(8)|Light(0))).Append(" rg ").Append(Paint(color)).Append(" RG ").Append(PageOverlay.Number(line)).Append(" w\n")
            .Append(PageOverlay.Numbers(x+round,y)).Append(" m ").Append(PageOverlay.Numbers(r-round,y)).Append(" l ")
            .Append(PageOverlay.Numbers(r-k,y,r,y+k,r,y+round)).Append(" c ").Append(PageOverlay.Numbers(r,t-round)).Append(" l ")
            .Append(PageOverlay.Numbers(r,t-k,r-k,t,r-round,t)).Append(" c ").Append(PageOverlay.Numbers(x+round,t)).Append(" l ")
            .Append(PageOverlay.Numbers(x+k,t,x,t-k,x,t-round)).Append(" c ").Append(PageOverlay.Numbers(x,y+round)).Append(" l ")
            .Append(PageOverlay.Numbers(x,y+k,x+k,y,x+round,y)).Append(" c b\n");
        var lines = LabelLines(sign);
        var (width,height) = LabelSize(lines);
        double free = Math.Max(line+1,Math.Min(Beside*h,w/6)), size = Math.Min(h*(1-2*Above)/height,Math.Max(1,w-2*free)/width);
        double top = (h-height*size)/2;
        for (int i = 0; i < lines.Length; i++)
        {
            var format = LabelFormat(Math.Max(.1,size*(i == 0 ? 1 : .5)),color,i == 0);
            var text = setter.Layout(lines[i],format,w,false);
            setter.Show(program,text,format,new(1,0,0,-1,0,h-top),Names(resources));
            top += text.Height;
        }
        return Form(w,h,program.ToString(),resources,sign.Opacity);
    }

    // The sign points upwards on the page as it is shown.
    Reference Upright(Dict note)
    {
        var rect = file.Rectangle(note.Get("Rect"));
        double w = rect[2]-rect[0], h = rect[3]-rect[1];
        var upright = ObjectPlan.Copy(note);
        var inner = file.Numbers(note.Get("RD"));
        int turn = page.Rotation;
        upright["Rect"] = Boxed(turn is 90 or 270 ? [0,0,h,w] : [0,0,w,h]);
        if (inner is [var l,var t,var r,var b]) upright["RD"] = Boxed(turn switch { 90 => [b,l,t,r], 180 => [r,b,l,t], 270 => [t,r,b,l], _ => inner });
        var id = drawing.SaveMarkupAppearance(plan,upright,"Caret");
        if (turn != 0) ((Dict)plan.Added[id.Id-plan.First]!)["Matrix"] = Boxed(turn switch { 90 => [0,1,-1,0,0,0], 180 => [-1,0,0,-1,0,0], _ => [0,-1,1,0,0,0] });
        return id;
    }

    // ---- Adding and changing ----

    static int Flags(PdfComment comment) => (HasPlace(comment) ? 8|16 : 0)|(comment.Printed ? 4 : 0)|(comment.Hidden ? 2 : 0)|(comment.Locked ? 128|512 : 0);

    // The names of the fonts in default appearances have to be known in the document. The form of a signed one stays as it
    // is, so one of its fonts has to do. The look of the text is told by its style as well.
    byte[] Appearance(PdfTextFormat format,uint color)
    {
        var (resource,font) = Closest(format);
        var catalog = file.ReferenceTo(file.Catalog);
        resource = signed ? DefaultFonts.Known(objects,catalog,resource,font) : DefaultFonts.Ensure(objects,catalog,resource,font);
        return DefaultFonts.Appearance(resource,format.Size/unit,color);
    }

    void Complete(PdfComment comment,Dict entries)
    {
        if (entries.Get("DA") == null) return;
        entries["DA"] = comment switch
        {
            PdfTextBox box => Appearance(box.Format,box.Color ?? 0), PdfRedactionMark mark => Appearance(mark.Format,mark.Format.Color), _ => entries["DA"]
        };
    }

    /// <summary>Make the annotation of a new comment.</summary>
    internal (Reference Id,string Name) Add(PdfComment comment,ISet<string> names)
    {
        Check(comment,true);
        string name;
        do name = Guid.NewGuid().ToString("D"); while (!names.Add(name));
        var d = new Dict { ["Type"] = "Annot" };
        foreach (var (key,value) in Stored(comment)) d[key] = value;
        Complete(comment,d);
        d["P"] = file.ReferenceTo(page.Page);
        d["NM"] = PdfFile.TextBytes(name);
        d["CreationDate"] = stamp;
        d["M"] = stamp;
        d["F"] = (double)Flags(comment);
        if (comment is PdfFileComment { Data:{ } data } attached) d["FS"] = AddFile(plan,attached.FileName,data,attached.MediaType,stamp);
        if (comment is PdfStamp { Picture:not null } && file.Version == "2.0") d["IT"] = "StampImage";
        d["AP"] = new Dict { ["N"] = Draw(comment,d) };
        return (plan.Add(d),name);
    }

    /// <summary>7.11.4. A file inside of the document, and what refers to it.</summary>
    internal static Reference AddFile(ObjectPlan plan,string name,byte[] data,string media,byte[] date,string? description = null)
    {
        if (name.Length is 0 or > 65535 || name.Contains('\0')) throw new ArgumentException("Expected the name of a file.");
        if (!PdfFile.EmbeddedType(media,true)) throw new ArgumentException("Expected a media type like text/plain.");
        var content = plan.Add(PageOverlay.Stream(data,new()
        {
            ["Type"] = "EmbeddedFile",["Subtype"] = media,
            ["Params"] = new Dict { ["Size"] = data.Length,["ModDate"] = date,["CheckSum"] = MD5.HashData(data) }
        }));
        var spec = new Dict
        {
            ["Type"] = "Filespec", ["F"] = Encoding.ASCII.GetBytes(PdfCollectionSession.Companions.Fallback(name)), ["UF"] = PdfFile.TextBytes(name),
            ["EF"] = new Dict { ["F"] = content,["UF"] = content }
        };
        if (description is { Length:>0 }) spec["Desc"] = PdfFile.TextBytes(description);
        return plan.Add(spec);
    }

    bool Same(object? a,object? b) => objects.Alike(a,objects,b);

    /// <summary>Change the entries in which a comment differs from the one it was.</summary>
    /// <param name="own">The annotation.</param>
    /// <param name="first">The one that holds what its group has in common, usually the same.</param>
    /// <returns>Whether other members of the group look different now.</returns>
    internal bool Change(Reference own,Reference first,PdfComment before,PdfComment after)
    {
        Dict old = Stored(before), now = Stored(after), note = objects.Dictionary(own)!;
        var patch = new Dict();
        bool placed = Geometry.Any(key => !Same(old.Get(key),now.Get(key)));
        // Nothing but its place is another one: it stays as it is, with all that other programs have said about it.
        var shift = placed ? Shift(before,after) : null;
        if (placed && shift == null)
        {
            if (after is PdfOtherComment) patch["Rect"] = now["Rect"];
            else foreach (string key in Geometry.Append("Path"))
                if (now.ContainsKey(key) || note.ContainsKey(key)) patch[key] = now.Get(key);
            // 12.5.6.7. The lines that lead to what is measured reach out as well.
            double leader = after is PdfLine ? new[] { "LL","LLE","LLO" }.Sum(k => Math.Abs(objects.Number(note.Get(k)) ?? 0)) : 0;
            if (leader > 0) patch["Rect"] = Boxed(((object[])patch["Rect"]!).Cast<double>().Select((v,i) => Fine(i < 2 ? v-leader : v+leader)));
        }
        foreach (string key in old.Keys.Union(now.Keys).Except(Geometry))
            if (!Same(old.Get(key),now.Get(key))) patch[key] = now.Get(key);
        // Words and formats that somebody has given to parts of the text do not fit another one.
        bool worded = patch.ContainsKey("Contents") || patch.ContainsKey("DS");
        if (patch.ContainsKey("BS") && note.ContainsKey("Border")) patch["Border"] = null;
        if (patch.ContainsKey("CA") && note.ContainsKey("ca")) patch["ca"] = null;
        var attached = after as PdfFileComment;
        bool file = attached != null && (attached.Data != null || attached.FileName != ((PdfFileComment)before).FileName || attached.MediaType != ((PdfFileComment)before).MediaType);
        bool picture = after is PdfStamp { Picture:not null };
        int flags = Changed(before,after,(int)(objects.Number(note.Get("F")) ?? 0));
        bool flagged = flags != (int)(objects.Number(note.Get("F")) ?? 0);
        if (patch.Count == 0 && shift == null && !flagged && !file && !picture) return false;

        bool visible = picture || patch.Keys.Any(k => k is not ("T" or "Subj" or "Open" or "Contents" or "OverlayText" or "Repeat" or "IT")) ||
            patch.ContainsKey("Contents") && after is PdfTextBox or PdfLine { Caption:true };
        if (visible || placed) Check(after,placed);
        else CheckWords(after);
        Complete(after,patch);
        if (worded && objects.Dictionary(first)!.ContainsKey("RC")) objects.Set(first,"RC",null);
        if (file) Attach(own,note,attached!);
        if (picture)
        {
            if (note.ContainsKey("Name")) patch["Name"] = null;
            if (this.file.Version == "2.0") patch["IT"] = "StampImage";
        }
        else if (after is PdfStamp && patch.Get("Name") != null && note.ContainsKey("IT")) patch["IT"] = null;
        foreach (var (key,value) in patch) objects.Set(Shared.Contains(key) ? first : own,key,value);
        if (shift is var (dx,dy)) Move(own,dx,dy);
        if (flagged) objects.Set(own,"F",(double)flags);
        objects.Set(first,"M",stamp);
        // A stamp is a picture that can have any size. Another program can have drawn it better than its name says.
        if (after is not PdfStamp || picture || patch.Get("Name") != null || patch.ContainsKey("C") && ((PdfStamp)after).Label.Length != 0)
        {
            if (visible) Redraw(own,first,after);
        }
        else if (patch.ContainsKey("CA")) Fade(own,before.Opacity,after.Opacity);
        return patch.ContainsKey("C");
    }

    /// <summary>Draw a comment anew from what its annotation says now.</summary>
    internal void Redraw(Reference own,Reference first,PdfComment comment)
    {
        if (comment is PdfStamp { Label.Length:0,Picture:null }) return;
        var note = ObjectPlan.Copy(objects.Dictionary(own));
        if (own != first)
            foreach (string key in Shared)
                if (objects.Dictionary(first)!.TryGetValue(key,out var value)) note[key] = value;
                else note.Remove(key);
        if (Draw(comment,note) is { } look) objects.Set(own,"AP",new Dict { ["N"] = look });
    }

    // How far all places of a comment have been moved, if it is the same for all of them.
    static (double X,double Y)? Shift(PdfComment before,PdfComment after)
    {
        PdfPoint[] a = Places(before).ToArray(), b = Places(after).ToArray();
        if (a.Length != b.Length || a.Length == 0 || before is PdfInk own && after is PdfInk other && !own.Strokes.Select(s => s.Count).SequenceEqual(other.Strokes.Select(s => s.Count)))
            return null;
        double x = b[0].X-a[0].X, y = b[0].Y-a[0].Y;
        return a.Zip(b).All(p => Math.Abs(p.Second.X-p.First.X-x) < 1e-3 && Math.Abs(p.Second.Y-p.First.Y-y) < 1e-3) ? (x,y) : null;
    }

    static IEnumerable<PdfPoint> Places(PdfComment comment) => comment switch
    {
        PdfTextMark mark => mark.Areas.SelectMany(Corners), PdfRedactionMark mark => mark.Areas.SelectMany(Corners),
        PdfNote note => [note.Place], PdfFileComment attached => [attached.Place],
        PdfTextBox box => Corners(box.Area).Concat(box.Callout ?? []), PdfInk ink => ink.Strokes.SelectMany(s => s), PdfLine line => [line.From,line.To],
        PdfShape shape => Corners(shape.Area), PdfPolygon shape => shape.Points, PdfStamp sign => Corners(sign.Area), PdfCaret caret => Corners(caret.Area),
        PdfOtherComment other => Corners(other.Area), _ => []
    };

    // Table 167. The bits a comment says nothing about stay as they are.
    static int Changed(PdfComment before,PdfComment after,int flags)
    {
        if (before.Printed != after.Printed) flags = after.Printed ? flags|4 : flags&~4;
        if (before.Hidden != after.Hidden) flags = after.Hidden ? flags|2 : flags&~2;
        if (before.Locked != after.Locked) flags = after.Locked ? flags|128|512 : flags&~(64|128|512);
        return flags;
    }

    void Attach(Reference own,Dict note,PdfFileComment comment)
    {
        if (comment.Data is { } data)
        {
            objects.Set(own,"FS",AddFile(plan,comment.FileName,data,comment.MediaType,stamp));
            return;
        }
        // The same content under another name. Something else can refer to the old one.
        var spec = ObjectPlan.Copy(objects.Dictionary(note.Get("FS")));
        if (spec.Count == 0 || comment.FileName.Length is 0 or > 65535 || comment.FileName.Contains('\0') || !PdfFile.EmbeddedType(comment.MediaType,true))
            throw new ArgumentException("Expected the name of a file and a media type like text/plain.",nameof(comment));
        spec["F"] = Encoding.ASCII.GetBytes(PdfCollectionSession.Companions.Fallback(comment.FileName));
        spec["UF"] = PdfFile.TextBytes(comment.FileName);
        foreach (string old in new[] { "DOS","Mac","Unix" }) spec.Remove(old);
        if (objects.Dictionary(spec.Get("EF")) is { } embedded && (embedded.Get("UF") ?? embedded.Get("F")) is Reference content &&
            objects.Name(objects.Dictionary(content)?.Get("Subtype")) != comment.MediaType) objects.Set(content,"Subtype",comment.MediaType);
        objects.Set(own,"FS",plan.Add(spec));
    }

    /// <summary>Move an annotation as it is, with everything that says where it is.</summary>
    internal void Move(Reference own,double dx,double dy)
    {
        var note = objects.Dictionary(own)!;
        double x = back.A*dx+back.C*dy, y = back.B*dx+back.D*dy;
        object? Shifted(object? raw)
        {
            if (objects.Resolve(raw) is not object?[] values) return raw;
            if (values.All(v => objects.Resolve(v) is object?[])) return values.Select(Shifted).ToArray();
            return values.Select((v,i) => objects.Number(v) is { } n ? Fine(n+(i%2 == 0 ? x : y)) : v).ToArray();
        }
        foreach (string key in Geometry.Append("Path"))
            if (key != "RD" && note.ContainsKey(key)) objects.Set(own,key,Shifted(note.Get(key)));
    }

    // ---- What can be written ----

    static bool Reachable(double value) => Math.Abs(value) <= 1e6;
    static bool Reachable(PdfPoint p) => Reachable(p.X) && Reachable(p.Y);
    static bool Reachable(PdfViewBox b) => Reachable(b.Left) && Reachable(b.Top) && b.Width is > 0 and <= 1e6 && b.Height is > 0 and <= 1e6;

    static bool Extended(PdfQuad q) => Corners(q).All(Reachable) && Math.Abs(
        (q.TopRight.X-q.BottomLeft.X)*(q.BottomRight.Y-q.TopLeft.Y)-(q.TopRight.Y-q.BottomLeft.Y)*(q.BottomRight.X-q.TopLeft.X)) > 1e-6;

    static void CheckWords(PdfComment comment)
    {
        static bool Fits(string? text,bool lines) => text != null && text.Length <= 1_000_000 && !text.Any(c => char.IsControl(c) && !(lines && c is '\n' or '\r' or '\t'));
        if (!Fits(comment.Author,false) || !Fits(comment.Subject,false) || !Fits(comment.Text,true) || comment is PdfRedactionMark mark && !Fits(mark.Overlay,true))
            throw new ArgumentException("A comment has text that cannot be written.",nameof(comment));
    }

    static void Check(PdfComment comment,bool place)
    {
        CheckWords(comment);
        Need(comment.Opacity is >= 0 and <= 1,"Expected an opacity from 0 to 1.");
        Need(Color(comment.Color),"Expected colors as 0xRRGGBB.");
        switch (comment)
        {
            case PdfTextMark mark:
                Need(Enum.IsDefined(mark.Kind),"Unknown kind of a mark.");
                Place(mark.Areas is { Count:>0 and <= 100_000 } && mark.Areas.All(Extended));
                break;
            case PdfNote note:
                Place(Reachable(note.Place));
                Icon(note.Icon);
                break;
            case PdfTextBox box:
                Place(Reachable(box.Area) && (box.Callout == null || box.Callout.Count is 0 or 2 or 3 && box.Callout.All(Reachable)));
                Need(Color(box.Fill),"Expected colors as 0xRRGGBB.");
                Need(box.Width is >= 0 and <= 1000 && Enum.IsDefined(box.Ending),"Invalid frame of a text box.");
                Format(box.Format);
                break;
            case PdfInk ink:
                Place(ink.Strokes is { Count:>0 and <= 100_000 } && ink.Strokes.All(s => s is { Count:>0 }) &&
                    ink.Strokes.Sum(s => (long)s.Count) <= 1_000_000 && ink.Strokes.All(s => s.All(Reachable)));
                Need(ink.Width is > 0 and <= 1000,"Expected a line with a width.");
                break;
            case PdfLine line:
                Place(Reachable(line.From) && Reachable(line.To) && line.From != line.To);
                Need(line.Width is > 0 and <= 1000,"Expected a line with a width.");
                Lines(line.Dashes,line.Fill,0);
                Need(Enum.IsDefined(line.Start) && Enum.IsDefined(line.End),"Unknown ending of a line.");
                break;
            case PdfShape shape:
                Need(Enum.IsDefined(shape.Kind),"Unknown kind of a shape.");
                Place(Reachable(shape.Area));
                Need(shape.Width is >= 0 and <= 1000,"Invalid width of a line.");
                Lines(shape.Dashes,shape.Fill,shape.Cloud);
                break;
            case PdfPolygon shape:
                Place(shape.Points != null && shape.Points.Count >= (shape.Closed ? 3 : 2) && shape.Points.Count <= 65536 && shape.Points.All(Reachable) &&
                    shape.Points.Any(p => p != shape.Points[0]));
                Need(shape.Width is >= 0 and <= 1000 && (shape.Closed || shape.Width > 0),"Invalid width of a line.");
                Lines(shape.Dashes,shape.Fill,shape.Cloud);
                Need(Enum.IsDefined(shape.Start) && Enum.IsDefined(shape.End),"Unknown ending of a line.");
                break;
            case PdfStamp sign:
                Place(Reachable(sign.Area));
                Need(sign.Label is { } label && (label.Length != 0 || sign.Picture != null || sign.Index >= 0) && !label.Contains('\0') &&
                    Encoding.UTF8.GetByteCount(label) <= 127,"Expected a picture or a label of at most 127 bytes for a stamp.");
                break;
            case PdfCaret caret: Place(Reachable(caret.Area)); break;
            case PdfRedactionMark mark:
                Place(mark.Areas is { Count:>0 and <= 100_000 } && mark.Areas.All(Extended));
                Need(Color(mark.Fill),"Expected colors as 0xRRGGBB.");
                Need(mark.Format != null,"Expected a text format.");
                if (mark.Overlay.Length != 0) Format(mark.Format! with { Size = mark.Format.Size == 0 ? 10 : mark.Format.Size });
                break;
            case PdfFileComment attached:
                Place(Reachable(attached.Place));
                Icon(attached.Icon);
                Need(attached.Data != null || attached.Index >= 0,"Expected the content of the file.");
                break;
            case PdfOtherComment other: Place(Reachable(other.Area)); break;
        }

        void Place(bool good) => Need(!place || good,"Expected a place on the page that a comment of this kind can have.");
        static bool Color(uint? color) => color is null or <= 0xffffff;
        static void Icon(string name) => Need(name is { Length:>0 } && !name.Contains('\0') && Encoding.UTF8.GetByteCount(name) <= 127,"Expected the name of an icon.");
        static void Need(bool good,string message) { if (!good) throw new ArgumentException(message,nameof(comment)); }
        static void Lines(IReadOnlyList<double>? dashes,uint? fill,double cloud)
        {
            Need(dashes == null || dashes.Count <= 64 && dashes.All(d => d is >= 0 and <= 10_000) && (dashes.Count == 0 || dashes.Any(d => d > 0)),"Invalid dashes of a line.");
            Need(Color(fill),"Expected colors as 0xRRGGBB.");
            Need(cloud is >= 0 and <= 2,"Expected bows from 0 to 2.");
        }
        static void Format(PdfTextFormat? format)
        {
            Need(format is { Size:>0 },"Expected a text format with a size.");
            format!.Check(nameof(comment));
        }
    }
}

sealed partial class Interpreter
{
    /// <summary>The operators that draw a line and what it has at its first point.</summary>
    internal string LineProgram(IReadOnlyList<PdfPoint> points,PdfLineEnding ending,double width,uint color,uint? inside,double unit)
    {
        var marks = new List<VectorMark>();
        var values = points.SelectMany(p => new[] { p.X/unit,p.Y/unit }).ToArray();
        AnnotationLine(new State(Matrix.Scale(unit,unit),marks),new Dict { ["LE"] = EndingName(ending) },values,
            new(color|0xff000000,width/unit,0,0,10,[],0),inside|0xff000000,false);
        var body = new StringBuilder();
        PaintSaved(marks,body,new WidgetFonts(file,file.CreatePlan(),new()),new SavedPaint(file,new()));
        return body.ToString();
    }
}
