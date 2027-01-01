using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    PageItems ReadItems(int number,PdfPage page,Interpreter reader,PageReading reading,CancellationToken token)
    {
        var readable = new Dictionary<Dict,bool>(ReferenceEqualityComparer.Instance);
        return new(file,page,number,reader.Trace!,reading,image =>
            readable.TryGetValue(image,out bool known) ? known : readable[image] = Reader(page,token).Readable(image,page.Resources),token);
    }

    void Known(PdfPageItem item)
    {
        ArgumentNullException.ThrowIfNull(item);
        if (item.Page < 1) throw new ArgumentException("Expected an item that was read from the document.",nameof(item));
        if (item.Page > PageCount) throw new InvalidOperationException("The document does not have this page any more.");
    }

    /// <summary>What an item is on its page now.</summary>
    static PageItems.Entry Found(PageItems items,PdfPageItem item)
    {
        var entry = item.Index >= 0 ? items.Entries.ElementAtOrDefault(item.Index) : null;
        if (entry == null || entry.Item.GetType() != item.GetType() || entry.Item.Area != item.Area || item is PdfTextItem text && text.Text != ((PdfTextItem)entry.Item).Text)
            throw new InvalidOperationException("The page does not have this item any more.");
        return entry;
    }

    /// <summary>What a page draws, one after the other: paragraphs, pictures and drawings. Comments, fields and links are not among
    /// them. What nobody can see is there too, and says so (<see cref="PdfPageItem.Hidden"/>).</summary>
    public IReadOnlyList<PdfPageItem> PageItems(int page)
    {
        CheckExtraction();
        using var part = file.Part();
        var sheet = Page(page);
        var reader = ContentReader(sheet,default);
        reader.TracePage();
        return ReadItems(page,sheet,reader,ReadLines(reader,sheet,default),default).Entries.ConvertAll(e => e.Item).AsReadOnly();
    }

    /// <summary>Take some of what can be seen on pages to another place, or away.</summary>
    /// <param name="change">Where a place of the page goes. Null takes them away.</param>
    internal void BuildItemChange(ObjectPlan plan,IReadOnlyList<PdfPageItem> wanted,Matrix? change,CancellationToken token) => BuildItemChange(plan,wanted,_ => change,token);

    /// <param name="changes">The same for each page by its number.</param>
    void BuildItemChange(ObjectPlan plan,IReadOnlyList<PdfPageItem> wanted,Func<int,Matrix?> changes,CancellationToken token)
    {
        foreach (var item in wanted) Known(item);
        var setter = Setter(plan);
        var links = new List<(PdfLink Before,PdfLink? After)>();
        var marks = new List<PdfComment>();
        var contents = new List<(int Page,ContentTrace.Part Part,Reference Owner,int Key)>();
        CodeNames? names = null;
        BuildContent(plan,wanted.Select(i => i.Page).Distinct().Order(),(number,editor) =>
        {
            var change = changes(number);
            var reading = ReadLines(editor.Reader,editor.View,token);
            var items = ReadItems(number,editor.View,editor.Reader,reading,token);
            var entries = wanted.Where(i => i.Page == number).Distinct().Select(i => Found(items,i)).ToArray();
            var areas = entries.Where(e => e.Mark != null).Select(e => Shape(e.Item.Area)).OfType<ConvexArea>().ToArray();
            var (letters,chosen) = Belonging(editor.Trace,reading,entries);
            var rewriting = new TextRewriting(editor,reading,setter,names ??= new(editor.Objects),token);
            var placing = new ItemPlacing(editor,chosen,rewriting.Clips);
            placing.Run(change);
            rewriting.Place(letters,change,placing.Done);
            rewriting.Write();

            foreach (var link in Links(number))
            {
                var now = link.Areas.Select(a => Goes(a) ? change is { } way ? Mapped(way,a) : (PdfQuad?)null : a).OfType<PdfQuad>().ToArray();
                if (now.Length == 0) links.Add((link,null));
                else if (!now.SequenceEqual(link.Areas)) links.Add((link,link with { Areas = now }));
            }
            if (change is { } to)
                foreach (var comment in Comments(number))
                    if (!comment.Locked && comment is PdfTextMark { Areas:var marked } text && marked.Any(Goes)) marks.Add(text with { Areas = marked.Select(a => Goes(a) ? Mapped(to,a) : a).ToArray() });
                    else if (!comment.Locked && comment is PdfRedactionMark pending && pending.Areas.Any(Goes)) marks.Add(pending with { Areas = pending.Areas.Select(a => Goes(a) ? Mapped(to,a) : a).ToArray() });
            Contents(editor,number,m => placing.Done.Contains(m) || chosen.Contains(m),change == null,contents);
            return true;

            // Whether everything goes that something covers, like a link does.
            bool Goes(PdfQuad area)
            {
                if (Shape(area) is not { } shape) return false;
                var covered = reading.Letters.Where(l => !l.Blank && l.Mark.Look?.Blank == false && shape.Outside(Middle(l)) < 0).ToArray();
                return covered.Length != 0 ? covered.All(letters.Contains) : areas.Sum(a => a.Shared(shape)) >= .8*shape.Size;
            }
        },token);
        setter.Finish();
        if (contents.Count != 0)
        {
            var objects = new PdfFile.PlannedObjects(file,plan);
            if (PdfFile.StructureEditor.Open(objects,file.ReferenceTo(file.Catalog)) is { } tags)
            {
                foreach (var group in contents.GroupBy(c => c.Page))
                    if (changes(group.Key) is { } way)
                    {
                        var transform = Page(group.Key).Transform;
                        tags.Shift(group.Select(c => (c.Key,c.Part.Content!.Value)),transform.Invert().Then(way).Then(transform));
                    }
                tags.RemoveContents(contents.Where(c => changes(c.Page) == null).GroupBy(c => (c.Owner,c.Key)).Select(g => (g.Key.Owner,g.Key.Key,(IReadOnlySet<int>?)g.Select(c => c.Part.Content!.Value).ToHashSet())));
                tags.Write();
            }
        }
        if (links.Count+marks.Count == 0) return;
        var step = new AnnotationStep(this,plan,token);
        foreach (var (before,after) in links)
            if (after != null) step.ChangeLink(before,after);
        foreach (var mark in marks) step.Change(mark);
        foreach (var group in links.Where(l => l.After == null).GroupBy(l => l.Before.Page)) step.Take(group.Key,group.Select(l => l.Before.Index).ToHashSet());
        step.Finish();
    }

    static (double X,double Y) Middle(PageReading.Letter letter) => letter.Line.At((letter.From+letter.To)/2,letter.Line.Level+.3*letter.Line.Size);

    /// <summary>What belongs to items: their letters, and everything that is drawn for them. A text counts as drawn by them if all of its letters are theirs.</summary>
    static (HashSet<PageReading.Letter> Letters,HashSet<ContentTrace.Mark> Marks) Belonging(ContentTrace trace,PageReading reading,IReadOnlyList<PageItems.Entry> entries)
    {
        var letters = entries.Where(e => e.Paragraph != null).SelectMany(e => e.Paragraph!.Lines).SelectMany(l => l.Letters).ToHashSet();
        // What has been recognized on a picture belongs to it.
        var pictures = entries.Where(e => e.Mark is ContentTrace.ImageMark).Select(e => Shape(e.Item.Area)).OfType<ConvexArea>().ToArray();
        if (pictures.Length != 0)
            letters.UnionWith(reading.Letters.Where(l => l.Mark.Look?.Blank == true && !l.Mark.Hidden && pictures.Any(p => p.Outside(Middle(l)) < 0)));
        var chosen = entries.Select(e => e.Mark).OfType<ContentTrace.Mark>().ToHashSet<ContentTrace.Mark>(ReferenceEqualityComparer.Instance);
        var shown = new HashSet<(ContentTrace.TextMark,int)>();
        foreach (var letter in letters)
        {
            shown.Add((letter.Mark,letter.Index));
            foreach (var twin in letter.Twins ?? []) shown.Add(twin);
        }
        foreach (var text in shown.Select(s => s.Item1).Distinct().ToArray())
            if (text.Font != null && Enumerable.Range(0,text.Letters.Count).All(i => text.Letters[i].Ink == null || shown.Contains((text,i)))) chosen.Add(text);
        // 9.3.6. What is drawn through letters belongs to them.
        var shapes = trace.Runs.SelectMany(r => r.Marks).OfType<ContentTrace.TextMark>().Where(t => t.Shape != null).GroupBy(t => t.Shape!,ReferenceEqualityComparer.Instance)
            .Where(g => g.All(chosen.Contains)).Select(g => g.Key!).ToHashSet(ReferenceEqualityComparer.Instance);
        if (shapes.Count != 0)
            foreach (var mark in trace.Runs.SelectMany(r => r.Marks))
                for (var cut = mark.Cut; cut != null && mark.Look is { Blank:false }; cut = cut.Outer)
                    if (shapes.Contains(cut)) chosen.Add(mark);
        var lines = letters.Select(l => l.Line).Distinct().ToArray();
        if (lines.Length != 0)
            foreach (var group in reading.Drawings.GroupBy(d => d.Mark))
            {
                if (group.Any(d => d.Pieces != null))
                    foreach (var rule in group.Where(d => d.Pieces != null && Drawn(d)))
                        chosen.UnionWith(rule.Pieces!.GroupBy(p => p.Mark).Where(p => p.Key.Clip == null && p.Count() == p.Key.Figures).Select(p => p.Key));
                else if (group.Key.Clip == null && Drawn(new(group.Key,ContentTrace.Mapped(group.Key.Ctm,group.Key.Box),false))) chosen.Add(group.Key);
            }
        return (letters,chosen);

        // Whether something is drawn for nothing but these letters.
        bool Drawn(PageReading.Rule rule) => Array.Exists(lines,l => PageReading.Underlines(rule,l) && l.Letters.All(c => c.Blank || letters.Contains(c) || !Above(c,rule.Box)));

        static bool Above(PageReading.Letter letter,(double X,double Y,double R,double T) box)
        {
            double from = letter.Line.Along(box.X,box.Y), to = letter.Line.Along(box.R,box.T), middle = (letter.From+letter.To)/2;
            return middle > Math.Min(from,to) && middle < Math.Max(from,to);
        }
    }

    static PdfQuad Mapped(Matrix m,PdfQuad a)
    {
        return new(Place(a.TopLeft),Place(a.TopRight),Place(a.BottomLeft),Place(a.BottomRight));

        PdfPoint Place(PdfPoint p) => m.Map((p.X,p.Y)) is var (x,y) ? new(x,y) : default;
    }

    /// <summary>14.7.4. The marked content of a page that has changed as a whole.</summary>
    /// <param name="gone">Whether it is not there any more. Then nothing says so in the program either.</param>
    void Contents(ContentEditor editor,int number,Func<ContentTrace.Mark,bool> changed,bool gone,List<(int Page,ContentTrace.Part Part,Reference Owner,int Key)> result)
    {
        var parts = new Dictionary<ContentTrace.Part,bool>(ReferenceEqualityComparer.Instance);
        foreach (var run in editor.Trace.Runs)
        {
            if (PageSight.Apart(run)) continue;
            foreach (var mark in run.Marks)
            {
                if (mark is ContentTrace.TextMark text && text.Font != null && text.Letters.TrueForAll(l => l.Ink == null) || mark is ContentTrace.PathMark { Unpainted:true } or ContentTrace.ShadingMark { Pattern:not null }) continue;
                bool own = changed(mark);
                for (var part = mark.Within; part != null; part = part.Outer)
                    if (part.Content != null) parts[part] = own && parts.GetValueOrDefault(part,true);
            }
        }
        foreach (var (part,all) in parts)
        {
            if (!all) continue;
            var owner = part.Run.Caller == null ? editor.View.Page : part.Run.Owner!;
            if (owner.Number == null || part.Run.Caller != null && !editor.Alone(owner) || file.Resolve(owner.Get("StructParents")) is not double key) continue;
            result.Add((number,part,file.ReferenceTo(owner),(int)key));
            if (!gone || editor.Trace.IsLeft(part.Run)) continue;
            var edit = editor.Of(part.Run);
            int begin = edit.IndexOf(part.At);
            if (Closing(edit.Operations,begin) is not int end) continue;
            // What is left between them is nothing but spaces.
            if (Enumerable.Range(begin,end-begin).Any(i => edit.Operations[i].Name is "Tj" or "TJ" or "'" or "\"" && !edit.IsReplaced(i)) && !Inside(part)) edit.Replace(begin,"/Artifact BMC");
            else
            {
                edit.Remove(begin);
                edit.Remove(end);
            }
        }

        bool Inside(ContentTrace.Part part)
        {
            for (var outer = part.Outer; outer != null; outer = outer.Outer)
                if (outer.Tag == "Artifact" || outer.Content != null && !parts.GetValueOrDefault(outer)) return true;
            return false;
        }
    }

    /// <summary>Change a paragraph.</summary>
    internal void BuildTextChange(ObjectPlan plan,PdfTextItem item,IReadOnlyList<TextEdit> edits,bool wrap,CancellationToken token)
    {
        Known(item);
        BuildTextChanges(plan,[item.Page],(_,reading) =>
        {
            if (reading.Paragraphs.ElementAtOrDefault(item.Order) is not { } paragraph || reading.Say(paragraph).Text != item.Text ||
                paragraph.Lines.Count != item.Lines.Count || paragraph.Lines[0].Area(paragraph.Lines[0].From,paragraph.Lines[0].To) != item.Lines[0]) throw new InvalidOperationException("The page does not have this item any more.");
            return edits.Count == 0 ? [] : [(paragraph,edits)];
        },wrap,token);
    }

    /// <summary>What changes in some paragraphs of a page.</summary>
    internal delegate IReadOnlyList<(PageReading.Paragraph Paragraph,IReadOnlyList<TextEdit> Edits)> TextChanges(int page,PageReading reading);

    /// <summary>Change text on some pages.</summary>
    /// <param name="wrap">Whether lines are broken anew where it is necessary.</param>
    internal void BuildTextChanges(ObjectPlan plan,IEnumerable<int> numbers,TextChanges changes,bool wrap,CancellationToken token)
    {
        var setter = Setter(plan);
        var links = new List<(PdfLink Before,PdfLink After)>();
        var marks = new List<PdfComment>();
        CodeNames? names = null;
        BuildContent(plan,numbers,(number,editor) =>
        {
            names ??= new(editor.Objects);
            var reading = ReadLines(editor.Reader,editor.View,token);
            reading.Fixed.AddRange(file.Array(editor.View.Page.Get("Annots")).Select(file.Dictionary).Where(d => file.Name(d?.Get("Subtype")) == "Widget")
                .Select(d => file.Rectangle(d!.Get("Rect"))).OfType<double[]>().Select(r => ContentTrace.Mapped(editor.View.Transform,(r[0],r[1],r[2],r[3]))));
            var wanted = changes(number,reading);
            if (wanted.Count == 0) return false;
            var rewriting = new TextRewriting(editor,reading,setter,names,token);
            rewriting.Change(wanted,wrap);
            rewriting.Write();
            foreach (var link in Links(number))
                if (rewriting.Follow(link.Areas) is { } areas) links.Add((link,link with { Areas = areas }));
            foreach (var comment in Comments(number))
                if (!comment.Locked && comment is PdfTextMark { Areas:var marked } && rewriting.Follow(marked) is { } now) marks.Add((PdfTextMark)comment with { Areas = now });
                else if (!comment.Locked && comment is PdfRedactionMark pending && rewriting.Follow(pending.Areas) is { } then) marks.Add(pending with { Areas = then });
            return true;
        },token);
        setter.Finish();
        names?.Write();
        if (links.Count+marks.Count == 0) return;
        var step = new AnnotationStep(this,plan,token);
        foreach (var (before,after) in links) step.ChangeLink(before,after);
        foreach (var mark in marks) step.Change(mark);
        step.Finish();
    }

    /// <summary>Change the programs of some pages.</summary>
    /// <param name="change">Makes the changes of a page and tells whether there are any.</param>
    /// <param name="seen">The page with another program than it has, or null if nothing changes on it.</param>
    void BuildContent(ObjectPlan plan,IEnumerable<int> numbers,Func<int,ContentEditor,bool> change,CancellationToken token,Func<int,PdfPage,PdfPage?>? seen = null)
    {
        RequireContentChange();
        var objects = new PdfFile.PlannedObjects(file,plan);
        var drawn = new DrawnObjects(file,pages,p => Reader(p,token),token);
        var elements = new List<(int,int?)>();
        foreach (int number in numbers)
        {
            token.ThrowIfCancellationRequested();
            using var part = file.Part();
            var page = Page(number);
            var id = file.ReferenceTo(page.Page);
            if (seen != null)
                if (seen(number,page) is { } other) page = other;
                else continue;
            var editor = new ContentEditor(objects,id,page,number,ContentReader(page,token),drawn,token);
            if (!change(number,editor)) continue;
            editor.Forget();
            editor.Write();
            elements.AddRange(editor.Elements);
            // 12.3.4 and 14.5. A small picture of the page shows how it was. What other programs have kept for it can tell by the date that it is outdated.
            if (page.Page.ContainsKey("Thumb")) objects.Set(id,"Thumb",null);
            if (page.Page.ContainsKey("LastModified") || page.Page.ContainsKey("PieceInfo")) objects.Set(id,"LastModified",InfoStamp(DateTime.UtcNow));
        }
        drawn.Clear(objects);
        if (elements.Count != 0 && PdfFile.StructureEditor.Open(objects,file.ReferenceTo(file.Catalog)) is { } tags) tags.Forget(elements);
    }
}
