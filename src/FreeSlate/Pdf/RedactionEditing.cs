using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

// Steps of an editing session that take content out of pages for good.
public sealed partial class PdfDocument
{
    /// <summary>What is blacked out on a page: the areas of a mark, how they look afterwards, and what another program has drawn
    /// for that.</summary>
    internal sealed record Blackout(int Page,PdfRedactionMark Mark,Reference? Overlay = null,(double X,double Y) At = default)
    {
        internal IEnumerable<ConvexArea> Areas => Mark.Areas.Select(Shape).OfType<ConvexArea>();
    }

    static ConvexArea? Shape(PdfQuad quad) => ConvexArea.Around(new[] { quad.TopLeft,quad.TopRight,quad.BottomRight,quad.BottomLeft }.Select(p => (p.X,p.Y)));

    internal void RequireContentChange()
    {
        RequireDocumentChange();
        if (HasXfa) throw new NotSupportedException("The pages of an XFA form come from its template and cannot be changed.");
    }

    Interpreter Reader(PdfPage page,CancellationToken token,ContentTrace? trace = null) =>
        new(file,fonts,new LayerVisibility { IgnoreAll = true },page,_ => null) { Trace = trace,TraceToken = token };

    /// <summary>The marks of pages that say what is to be blacked out, also those of other programs.</summary>
    internal IReadOnlyList<Blackout> PendingBlackouts(IEnumerable<int> numbers)
    {
        var result = new List<Blackout>();
        foreach (int number in numbers)
            foreach (var mark in ReadComments(number).OfType<PdfRedactionMark>())
            {
                var note = file.Dictionary(file.Array(Page(number).Page.Get("Annots"))[mark.Index])!;
                var look = file.Dictionary(note.Get("RO")) is { Stream:not null } form && file.ValidAppearanceForm(form) && form.Number != null ? file.ReferenceTo(form) : (Reference?)null;
                result.Add(new(number,mark,look,file.Rectangle(note.Get("Rect")) is [var x,var y,_,_] ? (x,y) : default));
            }
        return result;
    }

    // How far something can reach into an area that belongs beside it, like the box of the next line.
    static ConvexArea Core(ConvexArea area)
    {
        double narrow = double.MaxValue;
        for (int i = 0; i < area.Corners.Length; i++)
        {
            var (x,y,outX,outY) = area.Side(i);
            narrow = Math.Min(narrow,area.Corners.Max(c => (x-c.X)*outX+(y-c.Y)*outY));
        }
        return area.Without(Math.Min(2,.15*narrow)) ?? area;
    }

    /// <summary>12.5. The annotations that reach into areas, or fields only.</summary>
    /// <param name="marks">Whether the marks that say what is to be blacked out have their own turn. Otherwise those go that lie in the areas.</param>
    Dictionary<int,List<int>> Reached(IReadOnlyList<Blackout> places,bool fields,bool marks)
    {
        var result = new Dictionary<int,List<int>>();
        foreach (var group in places.GroupBy(p => p.Page))
        {
            var areas = group.SelectMany(p => p.Areas).ToArray();
            var cores = areas.Select(Core).ToArray();
            var page = Page(group.Key);
            var items = file.Array(page.Page.Get("Annots"));
            var found = new List<int>();
            for (int i = 0; i < items.Length; i++)
            {
                if (file.Dictionary(items[i]) is not { Stream:null } note) continue;
                string kind = file.Name(note.Get("Subtype"));
                // A window goes with its comment.
                if (kind == "Popup" || kind == "Widget" != fields) continue;
                var shapes = Shapes(note).Select(s => ConvexArea.Around(s.Select(page.Transform.Map))).OfType<ConvexArea>().ToArray();
                if (kind == "Redact" ? !marks && shapes.All(s => areas.Any(a => s.Corners.All(c => a.Outside(c) <= .5))) : cores.Any(a => shapes.Any(s => a.Shared(s) > 0))) found.Add(i);
            }
            if (found.Count != 0) result[group.Key] = found;
        }
        return result;

        IEnumerable<(double X,double Y)[]> Shapes(Dict note)
        {
            var quads = file.Numbers(note.Get("QuadPoints"));
            if (quads.Length >= 8 && quads.Length%8 == 0)
                foreach (var q in quads.Chunk(8)) yield return [(q[0],q[1]),(q[2],q[3]),(q[4],q[5]),(q[6],q[7])];
            else if (file.Rectangle(note.Get("Rect")) is [var x,var y,var r,var t]) yield return [(x-.01,y-.01),(r+.01,y-.01),(r+.01,t+.01),(x-.01,t+.01)];
        }
    }

    internal void BuildReachedFields(ObjectPlan plan,IReadOnlyList<Blackout> places,CancellationToken token)
    {
        var found = Reached(places,fields:true,marks:false);
        if (found.Count == 0) return;
        RequireFormChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var gone = found.SelectMany(f => f.Value.Select(i => objects.Final((Reference)file.Array(Page(f.Key).Page.Get("Annots"))[i]!))).ToHashSet();
        new AnnotationStep(this,plan,token).DeleteControls(gone);
    }

    internal void BuildReachedAnnotations(ObjectPlan plan,IReadOnlyList<Blackout> places,bool marks,CancellationToken token)
    {
        var found = Reached(places,fields:false,marks);
        if (found.Count == 0) return;
        var step = new AnnotationStep(this,plan,token);
        foreach (var (number,indices) in found) step.Delete(number,indices,locked:true);
        step.Finish();
    }

    /// <summary>Take what lies in the areas out of the programs of the pages.</summary>
    internal void BuildBlackout(ObjectPlan plan,IReadOnlyList<Blackout> places,CancellationToken token)
    {
        RequireContentChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var drawn = new DrawnObjects(file,pages,p => Reader(p,token),token);
        var elements = new List<(int,int?)>();
        foreach (var group in places.GroupBy(p => p.Page).OrderBy(g => g.Key))
        {
            using var part = file.Part();
            var page = Page(group.Key);
            var id = file.ReferenceTo(page.Page);
            var reader = Reader(page,token,new ContentTrace(token));
            var editor = new ContentEditor(objects,id,page,group.Key,reader,drawn,token);
            var removal = new AreaRemoval(editor,group.SelectMany(p => p.Areas).ToArray(),token);
            removal.Run();
            editor.Write();
            elements.AddRange(removal.Elements);
            // 14.5 and 12.3.4. A small picture of the page, and what the program that made it has kept for itself, show what was there.
            foreach (string key in new[] { "Thumb","PieceInfo" })
                if (page.Page.ContainsKey(key)) objects.Set(id,key,null);
            if (page.Page.ContainsKey("LastModified")) objects.Set(id,"LastModified",InfoStamp(DateTime.UtcNow));
        }
        drawn.Clear(objects);
        if (elements.Count != 0 && PdfFile.StructureEditor.Open(objects,file.ReferenceTo(file.Catalog)) is { } tags) tags.Forget(elements);
    }

    /// <summary>Draw what the areas look like once they are empty.</summary>
    /// <param name="marks">Whether all marks of these pages are done with this and go.</param>
    internal void BuildCovers(ObjectPlan plan,IReadOnlyList<Blackout> places,bool marks,CancellationToken token)
    {
        RequireContentChange();
        // They are read again: the objects of the document have got other numbers.
        if (marks) places = PendingBlackouts(places.Select(p => p.Page).Distinct());
        var objects = new PdfFile.PlannedObjects(file,plan);
        var setter = new Typesetter(plan);
        foreach (var group in places.GroupBy(p => p.Page).OrderBy(g => g.Key))
        {
            token.ThrowIfCancellationRequested();
            var page = Page(group.Key);
            var overlay = new PageOverlay(objects,file.ReferenceTo(page.Page),page.Resources);
            foreach (var place in group) Cover(overlay,place,page,setter);
            var reader = Reader(page,token);
            overlay.Write(reader.PageProgram().Program is { } program ? reader.Isolation(program,page.Resources,token) : null);
        }
        setter.Finish();
        if (!marks) return;
        var step = new AnnotationStep(this,plan,token);
        foreach (var group in places.GroupBy(p => p.Page)) step.Delete(group.Key,group.Select(p => p.Mark.Index),locked:true);
        step.Finish();
    }

    // 12.5.6.23.
    void Cover(PageOverlay overlay,Blackout place,PdfPage page,Typesetter setter)
    {
        var back = page.Transform.Invert();
        var program = new StringBuilder();
        string Corner(PdfPoint p,string name) => PageOverlay.Numbers(back.Map((p.X,p.Y)).X,back.Map((p.X,p.Y)).Y)+name;
        string Outline(PdfQuad quad) => Corner(quad.TopLeft," m ")+Corner(quad.TopRight," l ")+Corner(quad.BottomRight," l ")+Corner(quad.BottomLeft," l h\n");
        if (place.Overlay is { } form)
        {
            foreach (var quad in place.Mark.Areas) program.Append(Outline(quad));
            program.Append("W n\n1 0 0 1 ").Append(PageOverlay.Numbers(place.At.X,place.At.Y)).Append(" cm\n").Append(overlay.Use("XObject",form,"Fm")).Append(" Do\n");
        }
        else
        {
            if (place.Mark.Fill is uint fill)
            {
                program.Append(PageOverlay.Numbers((fill >> 16 & 255)/255d,(fill >> 8 & 255)/255d,(fill & 255)/255d)).Append(" rg\n");
                foreach (var quad in place.Mark.Areas) program.Append(Outline(quad)).Append("f\n");
            }
            if (!string.IsNullOrWhiteSpace(place.Mark.Overlay))
                foreach (var quad in place.Mark.Areas) Label(quad);
        }
        if (program.Length == 0) return;
        // 14.8.2.2. It is no content that anybody would read.
        overlay.Over.Append(IsTagged ? "/Artifact BMC\nq\n" : "q\n").Append(program).Append(IsTagged ? "Q\nEMC\n" : "Q\n");

        void Label(PdfQuad quad)
        {
            double Far(PdfPoint a,PdfPoint b) => Math.Sqrt((b.X-a.X)*(b.X-a.X)+(b.Y-a.Y)*(b.Y-a.Y));
            double width = Far(quad.TopLeft,quad.TopRight), height = Far(quad.TopLeft,quad.BottomLeft);
            if (width < 1 || height < 1) return;
            var format = place.Mark.Format;
            string text = place.Mark.Overlay;
            if (format.Size == 0) format = format with { Size = Math.Max(1,Fitting(text,format,width,height)) };
            var layout = setter.Layout(text,format,width,wrap:true);
            if (place.Mark.Repeat && layout.Height > 0 && Typesetter.Width(layout) > 0)
            {
                // As often as the area can take it, in one text that goes on from line to line.
                double space = Math.Max(1,setter.Layout(text+" "+text,format,1e6,wrap:false) is var twice ? Typesetter.Width(twice)-Typesetter.Width(setter.Layout(text,format,1e6,wrap:false)) : width);
                int often = (int)Math.Min(20_000/Math.Max(1,text.Length),Math.Ceiling(width/space+1)*Math.Ceiling(height/Math.Max(1,layout.Height)+1)*layout.Lines.Count);
                layout = setter.Layout(string.Join(' ',Enumerable.Repeat(text,Math.Max(1,often))),format,width,wrap:true);
                layout.Lines.RemoveAll(l => l.Baseline-format.Size > height);
            }
            double top = Math.Max(0,(height-layout.Height)/2);
            var turned = new Matrix((quad.TopRight.X-quad.TopLeft.X)/width,(quad.TopRight.Y-quad.TopLeft.Y)/width,(quad.BottomLeft.X-quad.TopLeft.X)/height,
                (quad.BottomLeft.Y-quad.TopLeft.Y)/height,quad.TopLeft.X,quad.TopLeft.Y);
            program.Append("q\n").Append(Outline(quad)).Append("W n\n");
            setter.Show(program,layout,format,back.Then(turned).Then(Matrix.Translate(0,top)),font => overlay.Use("Font",font,"F"));
            program.Append("Q\n");
        }

        // The largest letters with which a text fits into a box.
        double Fitting(string text,PdfTextFormat format,double width,double height)
        {
            double low = 1, high = Math.Min(height,144);
            for (int i = 0; i < 12; i++)
            {
                double middle = (low+high)/2;
                var layout = setter.Layout(text,format with { Size = middle },width,wrap:true);
                if (layout.Height <= height && Typesetter.Width(layout) <= width+.01) low = middle;
                else high = middle;
            }
            return low;
        }
    }

    /// <summary>Look at the pages once more: nothing may be left in the areas that could be read or seen.</summary>
    internal void CheckBlackout(IReadOnlyList<Blackout> places,CancellationToken token)
    {
        foreach (var group in places.GroupBy(p => p.Page))
        {
            var trace = new ContentTrace(token);
            Reader(Page(group.Key),token,trace).TracePage();
            if (AreaRemoval.Left(trace,group.SelectMany(p => p.Areas).ToArray(),Reader(Page(group.Key),token),token) != null)
                throw new InvalidDataException("The content of an area could not be removed from page "+group.Key.ToString(System.Globalization.CultureInfo.InvariantCulture)+".");
        }
    }
}
