using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

// Steps of an editing session that put something new on a page, and those that change a picture.
public sealed partial class PdfDocument
{
    /// <summary>From an area with the size 1 x 1 whose origin is its upper left corner to the page.</summary>
    /// <param name="width">What a side without a length counts as, in relation to the other one.</param>
    static Matrix Across(PdfQuad area,double width = 1,double height = 1)
    {
        var (right,down) = ((X:area.TopRight.X-area.TopLeft.X,Y:area.TopRight.Y-area.TopLeft.Y),(X:area.BottomLeft.X-area.TopLeft.X,Y:area.BottomLeft.Y-area.TopLeft.Y));
        double w = double.Hypot(right.X,right.Y), h = double.Hypot(down.X,down.Y);
        if (w < 1e-6 && h < 1e-6) (right,down) = ((width,0),(0,height));
        else if (h < 1e-6) down = (-right.Y*height/width,right.X*height/width);
        else if (w < 1e-6) right = (down.Y*width/height,-down.X*width/height);
        return new(right.X,right.Y,down.X,down.Y,area.TopLeft.X,area.TopLeft.Y);
    }

    /// <summary>What takes one area to another one. None if there is nothing left of it then. A line has no height that could
    /// change, so it keeps its thickness.</summary>
    internal static Matrix? Change(PdfQuad from,PdfQuad to)
    {
        var (a,b) = (Across(from),Across(to));
        double wide = double.Hypot(from.TopRight.X-from.TopLeft.X,from.TopRight.Y-from.TopLeft.Y), high = double.Hypot(from.BottomLeft.X-from.TopLeft.X,from.BottomLeft.Y-from.TopLeft.Y);
        double width = double.Hypot(to.TopRight.X-to.TopLeft.X,to.TopRight.Y-to.TopLeft.Y), height = double.Hypot(to.BottomLeft.X-to.TopLeft.X,to.BottomLeft.Y-to.TopLeft.Y);
        if (wide >= 1e-6 && width < 1e-6 || high >= 1e-6 && height < 1e-6) return null;
        if (high < 1e-6 && wide >= 1e-6) (a,b) = (Across(from,wide,wide),Across(to with { BottomLeft = to.TopLeft,BottomRight = to.TopRight },width,width));
        else if (wide < 1e-6 && high >= 1e-6) (a,b) = (Across(from,high,high),Across(to with { TopRight = to.TopLeft,BottomRight = to.BottomLeft },height,height));
        return Math.Abs(a.A*a.D-a.B*a.C) < 1e-12 || Math.Abs(b.A*b.D-b.B*b.C) < 1e-12 ? null : b.Then(a.Invert());
    }

    /// <param name="wide">Whether it needs a width.</param>
    /// <param name="high">Whether it needs a height.</param>
    internal static void CheckArea(PdfQuad area,string argument,bool wide,bool high)
    {
        var corners = new[] { area.TopLeft,area.TopRight,area.BottomLeft,area.BottomRight };
        if (corners.Any(p => !(Math.Abs(p.X) <= 1e6 && Math.Abs(p.Y) <= 1e6))) throw new ArgumentException("Expected an area on the page.",argument);
        double size = corners.Max(p => Math.Max(Math.Abs(p.X-area.TopLeft.X),Math.Abs(p.Y-area.TopLeft.Y)));
        if (double.Hypot(area.TopRight.X+area.BottomLeft.X-area.TopLeft.X-area.BottomRight.X,area.TopRight.Y+area.BottomLeft.Y-area.TopLeft.Y-area.BottomRight.Y) > .001*size+1e-6)
            throw new ArgumentException("Expected an area whose opposite sides are parallel.",argument);
        if (wide && double.Hypot(area.TopRight.X-area.TopLeft.X,area.TopRight.Y-area.TopLeft.Y) < 1e-6) throw new ArgumentException("Expected an area with a width.",argument);
        if (high && double.Hypot(area.BottomLeft.X-area.TopLeft.X,area.BottomLeft.Y-area.TopLeft.Y) < 1e-6) throw new ArgumentException("Expected an area with a height.",argument);
        var across = Across(area);
        if (size > 1e-6 && Math.Abs(across.A*across.D-across.B*across.C) < 1e-9*size*size) throw new ArgumentException("Expected an area whose sides lead to different directions.",argument);
    }

    static PdfQuad Filled(Matrix across) => Mapped(across,new(new(0,0),new(1,0),new(0,1),new(1,1)));

    /// <summary>Draw something on a page in addition to its content.</summary>
    /// <param name="role">What it is for whoever has the document read aloud. Without one it is an ornament.</param>
    /// <param name="area">The place it takes on the page.</param>
    void Draw(PdfFile.PlannedObjects objects,int number,bool behind,string? role,string? description,PdfQuad area,Action<PdfPage,PageOverlay,StringBuilder> draw,CancellationToken token)
    {
        using var part = file.Part();
        var page = Page(number);
        var id = file.ReferenceTo(page.Page);
        var overlay = new PageOverlay(objects,id,page.Resources);
        var program = behind ? overlay.Under : overlay.Over;
        var reader = Reader(page,token);
        var content = reader.PageProgram().Program;
        var tags = IsTagged ? PdfFile.StructureEditor.Open(objects,file.ReferenceTo(file.Catalog)) : null;
        bool marked = true;
        if (tags != null && role != null)
        {
            int next = Tag(tags,reader,number,role,description,area,token);
            tags.Write();
            program.Append(PdfFile.PdfName(role)).Append(" <</MCID ").Append(next).Append(">> BDC\n");
        }
        else if (tags != null) program.Append("/Artifact BMC\n");
        // 14.9.3. Without tags the program says it itself.
        else if (description != null) program.Append("/Span <</Alt ").Append(ProgramEdit.Written(PdfFile.TextBytes(description))).Append(">> BDC\n");
        else marked = false;
        draw(page,overlay,program);
        if (marked) program.Append("EMC\n");
        overlay.Write(!behind && content != null ? reader.Isolation(content,page.Resources,token) : null);
        Outdated(objects,page);
    }

    // Something new behind the content of a page in the tags. The number is the one of its marked content.
    int Tag(PdfFile.StructureEditor tags,Interpreter reader,int number,string role,string? description,PdfQuad area,CancellationToken token)
    {
        var page = Page(number);
        int next = Math.Max(reader.NextContent(reader.PageProgram().Program,page.Resources,token),tags.Contents(file.ReferenceTo(page.Page)));
        Dict? layout = null;
        if (role == "Figure")
        {
            // 14.8.5.4.3. In the space of the page.
            var bounds = area.Bounds;
            var (x,y,r,t) = ContentTrace.Mapped(page.Transform.Invert(),(bounds.Left,bounds.Top,bounds.Left+bounds.Width,bounds.Top+bounds.Height));
            layout = new() { ["O"] = "Layout",["BBox"] = new[] { x,y,r,t }.Select(v => (object?)Math.Round(v,3)).ToArray() };
        }
        tags.AddContent(pages.Select(p => file.ReferenceTo(p.Page)).ToArray(),number-1,role,next,description == null ? null : PdfFile.TextBytes(description),layout);
        return next;
    }

    /// <summary>Write something new on a page.</summary>
    /// <param name="wrap">Whether the lines end where the area does. Otherwise they are as long as they are.</param>
    /// <returns>The area the text takes.</returns>
    internal PdfQuad BuildNewText(ObjectPlan plan,int number,string text,PdfQuad area,PdfTextFormat format,bool wrap,CancellationToken token)
    {
        RequireContentChange();
        var setter = new Typesetter(plan);
        var across = Across(area);
        double width = double.Hypot(across.A,across.B), height = double.Hypot(across.C,across.D);
        if (format.Size == 0) format = format with { Size = Math.Max(1,setter.Fitting(text,format,width,height)) };
        // What stands at the right or in the middle needs a width it refers to.
        if (!wrap) width = Typesetter.Width(setter.Layout(text,format,1e6,wrap:false));
        var layout = setter.Layout(text,format,width,wrap);
        if (!(Typesetter.Width(layout) > 0)) throw new ArgumentException("Expected a text that can be seen.",nameof(text));
        var place = new Matrix(across.A,across.B,across.C,across.D,across.E,across.F).Then(Matrix.Scale(1/double.Hypot(across.A,across.B),1/double.Hypot(across.C,across.D)));
        var taken = Filled(place.Then(Matrix.Scale(width,layout.Height)));
        Draw(new(file,plan),number,false,"P",null,taken,(page,overlay,program) =>
            setter.Show(program,layout,format,page.Transform.Invert().Then(place),font => overlay.Use("Font",font,"F")),token);
        setter.Finish();
        return taken;
    }

    /// <summary>How a picture gets into an area: from its own unit square, with the origin at the lower left corner, to that of the area.</summary>
    static Matrix Fitted(double width,double height,double wide,double high,bool stretch)
    {
        if (stretch) return Matrix.Identity;
        double scale = Math.Min(wide/width,high/height), x = scale*width/wide, y = scale*height/high;
        // What is only off by the rounding of its size fills it.
        if (x > .995 && y > .995) return Matrix.Identity;
        return new(x,0,0,y,(1-x)/2,(1-y)/2);
    }

    /// <summary>Put a picture on a page.</summary>
    /// <param name="area">Its place. A side without a length follows from the other one, and without both the picture has its own size.</param>
    /// <returns>The area the picture takes.</returns>
    internal PdfQuad BuildNewPicture(ObjectPlan plan,int number,byte[] data,PdfQuad area,PdfPictureOptions options,CancellationToken token)
    {
        RequireContentChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var picture = WrittenPicture.Add(objects,data,options.PicturePage,options.Opacity == 1,token);
        var across = Across(area,picture.Width,picture.Height);
        var square = new Matrix(1,0,0,-1,0,1);
        var fit = Fitted(picture.Width,picture.Height,double.Hypot(across.A,across.B),double.Hypot(across.C,across.D),options.Stretch);
        var taken = Filled(across.Then(square).Then(fit).Then(square));
        var state = options.Opacity == 1 ? (Reference?)null : objects.Add(new Dict { ["Type"] = "ExtGState",["CA"] = options.Opacity,["ca"] = options.Opacity });
        Draw(objects,number,options.Behind,string.IsNullOrWhiteSpace(options.Description) ? null : "Figure",string.IsNullOrWhiteSpace(options.Description) ? null : options.Description,taken,(page,overlay,program) =>
        {
            program.Append("q\n");
            if (state is { } opacity) program.Append(overlay.Use("ExtGState",opacity,"GS")).Append(" gs\n");
            program.Append(PageOverlay.Numbers(page.Transform.Invert().Then(across).Then(square).Then(fit).Then(picture.Upright))).Append(" cm\n")
                .Append(overlay.Use("XObject",picture.Image,"Im")).Append(" Do\nQ\n");
        },token);
        return taken;
    }

    /// <summary>Change a single picture that a page draws.</summary>
    void BuildPictureChange(ObjectPlan plan,PdfPictureItem item,Func<ContentEditor,ProgramEdit,int,ContentTrace.ImageMark,bool> change,CancellationToken token)
    {
        Known(item);
        BuildContent(plan,[item.Page],(number,editor) =>
        {
            var entry = Found(ReadItems(number,editor.View,editor.Reader,ReadLines(editor.Reader,editor.View,token),token),item);
            var edit = editor.Of(entry.Run!);
            return change(editor,edit,edit.IndexOf(entry.Mark!.At),(ContentTrace.ImageMark)entry.Mark);
        },token);
    }

    /// <param name="everywhere">Whether everything that shows the picture shows the new one.</param>
    internal void BuildPictureReplacement(ObjectPlan plan,PdfPictureItem item,byte[] data,PdfPictureOptions options,bool everywhere,CancellationToken token)
    {
        BuildPictureChange(plan,item,(editor,edit,index,mark) =>
        {
            var objects = editor.Objects;
            var picture = WrittenPicture.Add(objects,data,options.PicturePage,false,token);
            var fit = Fitted(picture.Width,picture.Height,double.Hypot(mark.Ctm.A,mark.Ctm.B),double.Hypot(mark.Ctm.C,mark.Ctm.D),options.Stretch).Then(picture.Upright);
            if (everywhere && mark.Image.Number != null)
            {
                var known = file.ReferenceTo(mark.Image);
                // 8.10. A picture with other proportions is drawn by a form with the size of the old one.
                if (fit.IsIdentity && objects.Name(objects.Dictionary(picture.Image)!.Get("Subtype")) == "Image")
                {
                    objects.Become(known,objects.Dictionary(picture.Image));
                    objects.Become(picture.Image,null);
                }
                else objects.Become(known,PageOverlay.Stream(Encoding.Latin1.GetBytes("q "+PageOverlay.Numbers(fit)+" cm /Im Do Q"),new()
                {
                    ["Type"] = "XObject",["Subtype"] = "Form",["BBox"] = new object?[] { 0d,0d,1d,1d },["Resources"] = new Dict { ["XObject"] = new Dict { ["Im"] = picture.Image } }
                }));
                foreach (var page in pages)
                    if (page != editor.View && Names(page,mark.Image)) Outdated(objects,page);
                // The program itself stays as it is, only its page looks different.
                return true;
            }
            edit.Replace(index,"q "+PageOverlay.Numbers(fit)+" cm "+edit.Names.Use("XObject",picture.Image,"Im")+" Do Q");
            editor.Trace.Gone.Add(mark);
            return true;
        },token);

        bool Names(PdfPage page,Dict image) => file.Dictionary(page.Resources.Get("XObject")) is { } list && list.Values.Any(v => file.Dictionary(v) == image);
    }

    /// <summary>8.5.4. Draw only a part of a picture. All of it stays in the file.</summary>
    /// <param name="cut">How much goes at the left, at the top, at the right and at the bottom, as shares of the picture.</param>
    internal void BuildPictureCrop(ObjectPlan plan,PdfPictureItem item,(double Left,double Top,double Right,double Bottom) cut,CancellationToken token) =>
        BuildPictureChange(plan,item,(_,edit,index,_) =>
        {
            edit.Wrap(index,index,"q "+PageOverlay.Numbers(cut.Left,cut.Bottom,1-cut.Left-cut.Right,1-cut.Top-cut.Bottom)+" re W n","Q");
            return true;
        },token);

    /// <summary>14.9.3. Say what a picture shows.</summary>
    internal void BuildPictureDescription(ObjectPlan plan,PdfPictureItem item,string? description,CancellationToken token)
    {
        var said = string.IsNullOrWhiteSpace(description) ? null : PdfFile.TextBytes(description);
        bool tagged = false;
        int? figure = null;
        if (IsTagged)
        {
            Known(item);
            var page = Page(item.Page);
            var reader = ContentReader(page,token);
            reader.TracePage();
            var entry = Found(ReadItems(item.Page,page,reader,ReadLines(reader,page,token),token),item);
            var mark = entry.Mark!;
            var objects = new PdfFile.PlannedObjects(file,plan);
            if (PdfFile.StructureEditor.Open(objects,file.ReferenceTo(file.Catalog)) is { } tags)
            {
                for (var part = mark.Within; part != null && !tagged; part = part.Outer)
                {
                    var owner = part.Run.Caller == null ? page.Page : part.Run.Owner!;
                    if (part.Content is int content && file.Resolve(owner.Get("StructParents")) is double key) tagged = tags.Describe((int)key,content,said);
                }
                if (tagged) tags.Write();
                // What was only an ornament becomes a part of the document.
                else if (said != null && entry.Run!.Caller == null && Outer(mark).All(p => p.Content == null))
                {
                    figure = Tag(tags,reader,item.Page,"Figure",description,item.Area,token);
                    tags.Write();
                }
            }
        }
        BuildPictureChange(plan,item,(editor,edit,index,mark) =>
        {
            bool any = false;
            for (var part = mark.Within; part != null; part = part.Outer)
            {
                if (part.Properties?.ContainsKey("Alt") != true) continue;
                var program = editor.Of(part.Run);
                int at = program.IndexOf(part.At);
                var list = ObjectPlan.Copy(part.Properties,said == null || tagged || any ? ["Alt"] : []);
                if (said != null && !tagged && !any) list["Alt"] = said;
                program.Replace(at,PdfFile.PdfName(part.Tag)+" "+(ContentEditor.Direct(list) && list.Count <= 8 ? ProgramEdit.Written(list) : program.Names.Use("Properties",editor.Objects.Add(list),"MC"))+" BDC");
                any = true;
            }
            if (figure is int content)
            {
                // 14.6. A section with nothing but the picture becomes that of the figure. Others end before it and go on behind it.
                var around = Outer(mark).ToArray();
                int own = around.TakeWhile(p => editor.Trace.Runs.SelectMany(r => r.Marks).All(m => m == mark || m is ContentTrace.PathMark { Unpainted:true } || !Outer(m).Contains(p))).Count();
                var (first,last,opening) = (index,index,"/Figure <</MCID "+content+">> BDC");
                for (int i = 0; i < own; i++)
                    if (edit.IndexOf(around[i].At) is var begin && Closing(edit.Operations,begin) is int end)
                    {
                        edit.Remove(begin);
                        edit.Remove(end);
                        (first,last) = (begin,end);
                    }
                edit.Wrap(first,last,string.Concat(around.Skip(own).Select(_ => "EMC\n"))+opening,"EMC"+string.Concat(around.Skip(own).Reverse().Select(p => "\n"+edit.Text(edit.IndexOf(p.At)).Trim())));
                return true;
            }
            if (any || tagged || said == null) return any;
            edit.Wrap(index,index,"/Span <</Alt "+ProgramEdit.Written(said)+">> BDC","EMC");
            return true;
        },token);

        static IEnumerable<ContentTrace.Part> Outer(ContentTrace.Mark mark)
        {
            for (var part = mark.Within; part != null; part = part.Outer) yield return part;
        }
    }
}
