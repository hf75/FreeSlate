using FreeSlate.Pdf;

namespace FreeSlate;

// Steps of an editing session that add comments, change them and take them away.
public sealed partial class PdfDocument
{
    // 12.8.2.2. Comments are the one thing a signature can leave open to everybody.
    void RequireComments(string kind)
    {
        CheckNotePermission(kind,ProtectedHistory ? Version : "1.7");
        if (pages.Any(p => p.Xfa != null)) throw new NotSupportedException("The pages of a dynamic form have no comments.");
    }

    // 7.7.2. The version of the file grows with what is written into it. A signed document keeps its own.
    void RequireVersion(PdfFile.PlannedObjects objects,string version)
    {
        if (ProtectedHistory || string.CompareOrdinal(Version,version) >= 0) return;
        var catalog = file.ReferenceTo(file.Catalog);
        if (objects.Name(objects.Dictionary(catalog)!.Get("Version")) is var known && string.CompareOrdinal(known,version) >= 0) return;
        objects.Set(catalog,"Version",version);
    }

    // What one step does with the comments of some pages.
    sealed partial class AnnotationStep
    {
        readonly PdfDocument document;
        readonly ObjectPlan plan;
        readonly PdfFile.PlannedObjects objects;
        readonly Typesetter setter;
        readonly CancellationToken token;
        readonly Dictionary<Dict,object?[]> lists = [];
        readonly HashSet<Reference> removed = [];
        readonly List<(int Page,Reference Note,Reference? Beside)> created = [];
        readonly HashSet<int> touched = [];
        internal readonly byte[] Stamp = InfoStamp(DateTime.UtcNow);

        internal AnnotationStep(PdfDocument document,ObjectPlan plan,CancellationToken token)
        {
            (this.document,this.plan,this.token) = (document,plan,token);
            objects = new(document.file,plan);
            setter = document.Setter(plan);
        }

        internal AnnotationWriter Writer(int number)
        {
            token.ThrowIfCancellationRequested();
            var page = document.Page(number);
            touched.Add(number);
            return new(objects,new Interpreter(document.file,document.fonts,document.hidden,page,_ => null),setter,page,Stamp,document.ProtectedHistory,token);
        }

        // 7.7.3.3. The annotations of a page as they are before the step.
        internal object?[] Items(int number)
        {
            var page = document.Page(number).Page;
            if (page.Stream != null || page.Get("Type") is not "Page") throw new InvalidDataException("Invalid page for a comment.");
            var items = document.file.Resolve(page.Get("Annots")) switch
            {
                object?[] list => list, null => [], _ => throw new InvalidDataException("Invalid page annotation list.")
            };
            foreach (var item in items)
            {
                if (item is not Reference) throw new NotSupportedException("Every annotation of the page has to be an object of its own.");
                if (document.file.Name(document.file.Dictionary(item)?.Get("Subtype")) == "TrapNet")
                    throw new NotSupportedException("Changing this annotation array would invalidate a trap network.");
            }
            return items;
        }

        internal IReadOnlyList<string> Add(IReadOnlyList<(int Page,PdfComment Comment)> comments,string author)
        {
            var result = new string[comments.Count];
            foreach (var group in comments.Select((c,i) => (c.Page,c.Comment,At:i)).GroupBy(c => c.Page))
            {
                var writer = Writer(group.Key);
                var items = new List<object?>(Items(group.Key));
                if (document.Version != "2.0" && items.Count+group.Count() > 8191) throw new InvalidDataException("PDF page annotation limit.");
                var names = Names(items);
                foreach (var (_,comment,at) in group)
                {
                    token.ThrowIfCancellationRequested();
                    document.RequireVersion(objects,AnnotationWriter.Edition(comment));
                    var (id,name) = writer.Add(writer.Settled(comment,author),names);
                    items.Add(id);
                    created.Add((group.Key,id,null));
                    result[at] = name;
                }
                lists[document.Page(group.Key).Page] = items.ToArray();
            }
            return result;
        }

        HashSet<string> Names(IEnumerable<object?> items) => items.Select(i => document.file.Text(document.file.Dictionary(i)?.Get("NM"))).ToHashSet(StringComparer.Ordinal);

        /// <summary>12.5.6.2. Bind the comments that were added last: what the first one says holds for all of them.</summary>
        internal void Join(int count,Func<int,string?> intent)
        {
            document.RequireVersion(objects,"1.6");
            var parts = created.Skip(created.Count-count).Select(c => c.Note).ToArray();
            for (int i = 0; i < parts.Length; i++)
            {
                if (intent(i) is { } purpose) objects.Set(parts[i],"IT",purpose);
                if (i == 0) continue;
                objects.Set(parts[i],"IRT",parts[0]);
                objects.Set(parts[i],"RT","Group");
            }
        }

        internal void Change(PdfComment comment)
        {
            var (now,index) = document.Current(comment);
            var writer = Writer(comment.Page);
            var items = Items(comment.Page);
            var layout = document.file.Threads(document.Page(comment.Page).Page);
            int root = layout.Group(index) ? layout.Root(index) : index;
            if (now.Locked && comment.Locked) throw new UnauthorizedAccessException("The comment is locked.");
            document.RequireVersion(objects,AnnotationWriter.Edition(comment));
            var settled = writer.Settled(comment with { Color = comment.Color ?? now.Color },null);
            if (!writer.Change((Reference)items[index]!,(Reference)items[root]!,now,settled)) return;
            // The members of a group share their color.
            var others = document.ReadComments(comment.Page);
            foreach (int member in layout.Members(root).Append(root))
                if (member != index && others.FirstOrDefault(c => c.Index == member) is { } other)
                    writer.Redraw((Reference)items[member]!,(Reference)items[root]!,other with { Color = settled.Color });
        }

        internal void Move(PdfComment comment,double dx,double dy)
        {
            var (now,index) = document.Current(comment);
            if (!(Math.Abs(dx) <= 1e6 && Math.Abs(dy) <= 1e6)) throw new ArgumentOutOfRangeException(nameof(dx));
            if (dx == 0 && dy == 0) return;
            var writer = Writer(comment.Page);
            var items = Items(comment.Page);
            var layout = document.file.Threads(document.Page(comment.Page).Page);
            int root = layout.Group(index) ? layout.Root(index) : index;
            foreach (int member in layout.Members(root).Append(root))
            {
                CheckLock(items[member]);
                writer.Move((Reference)items[member]!,dx,dy);
            }
            objects.Set((Reference)items[root]!,"M",Stamp);
        }

        void CheckLock(object? item)
        {
            if (((int)document.file.Num(document.file.Dictionary(item)?.Get("F")) & (64|128)) != 0) throw new UnauthorizedAccessException("The comment is locked.");
        }

        /// <summary>Take comments out with everything that belongs to them: the answers, what has been decided about them, the
        /// others of their group and their windows.</summary>
        internal void Delete(IReadOnlyList<PdfComment> comments)
        {
            foreach (var group in comments.GroupBy(c => c.Page)) Delete(group.Key,group.Select(c => document.Current(c).Index),locked:false);
        }

        /// <param name="indices">Where the annotations stand in the list of the page.</param>
        /// <param name="locked">Whether those go as well that are protected against changes.</param>
        internal void Delete(int number,IEnumerable<int> indices,bool locked) => Take(number,Related(number,indices,locked));

        /// <summary>Annotations with those that go with them.</summary>
        internal HashSet<int> Related(int number,IEnumerable<int> indices,bool locked)
        {
            var page = document.Page(number).Page;
            var items = document.file.Array(page.Get("Annots"));
            var layout = document.file.Threads(page);
            var gone = new HashSet<int>();
            var todo = new Stack<int>(indices);
            var windows = new Dictionary<Dict,List<int>>();
            var answers = new Dictionary<int,List<int>>();
            for (int i = 0; i < items.Length; i++)
            {
                if (layout.Parent(i) is int parent)
                {
                    if (!answers.TryGetValue(parent,out var list)) answers[parent] = list = [];
                    list.Add(i);
                }
                if (document.file.Dictionary(items[i]) is { } d && d.Get("Subtype") is "Popup" && document.file.Dictionary(d.Get("Parent")) is { } owner)
                {
                    if (!windows.TryGetValue(owner,out var list)) windows[owner] = list = [];
                    list.Add(i);
                }
            }
            while (todo.TryPop(out int index))
            {
                if (!gone.Add(index)) continue;
                if (!locked) CheckLock(items[index]);
                if (layout.Group(index)) todo.Push(layout.Root(index));
                foreach (int other in answers.GetValueOrDefault(index) ?? []) todo.Push(other);
                var own = document.file.Dictionary(items[index])!;
                foreach (int window in windows.GetValueOrDefault(own) ?? []) todo.Push(window);
                if (own.Get("Popup") is Reference popup && Array.IndexOf(items,popup) is >= 0 and var at) todo.Push(at);
            }
            return gone;
        }

        /// <param name="boxes">Those of the annotations that go which are boxes of fields.</param>
        internal void Finish(IReadOnlySet<Reference>? boxes = null)
        {
            setter.Finish();
            document.TagAnnotations(plan,created,removed);
            // They have no tags any more, and they are still there.
            var removal = document.ProtectedHistory || removed.Count == 0 && boxes == null ? null : new PageRemoval(document,objects,[],token);
            if (boxes != null) removal?.TakeFields(boxes);
            if (document.ProtectedHistory) document.file.SaveNoteLists(plan,lists,removed,token);
            else
            {
                foreach (var (page,items) in lists) objects.Set(document.file.ReferenceTo(page),"Annots",items.Length == 0 ? null : items);
                // An annotation that is also on another page, where it does not belong, stays there.
                var kept = removed.Count == 0 ? [] : document.pages.Where(p => !lists.ContainsKey(p.Page)).SelectMany(p => document.file.Array(p.Page.Get("Annots"))).OfType<Reference>().ToHashSet();
                foreach (var id in removed)
                    if (!kept.Contains(id)) objects.Erase(id);
            }
            foreach (int number in touched)
            {
                var page = document.Page(number).Page;
                if (page.Get("LastModified") == null && page.Get("PieceInfo") == null) continue;
                if (document.ProtectedHistory) throw new NotSupportedException("A page timestamp would change the signed page.");
                plan.Patch(page)["LastModified"] = Stamp;
            }
            removal?.Forget(removed);
        }
    }

    /// <summary>The comment as it stands now, for one that was read before.</summary>
    (PdfComment Comment,int Index) Current(PdfComment comment)
    {
        ArgumentNullException.ThrowIfNull(comment);
        if (comment.Page < 1 || comment.Index < 0) throw new ArgumentException("Expected a comment that was read from the document.",nameof(comment));
        if (comment.Page <= PageCount)
        {
            var all = ReadComments(comment.Page);
            var found = comment.Name.Length != 0
                ? all.FirstOrDefault(c => c.Index == comment.Index && c.Name == comment.Name) ?? all.FirstOrDefault(c => c.Name == comment.Name)
                : all.FirstOrDefault(c => c.Index == comment.Index && c.Name.Length == 0 && c.Bounds == comment.Bounds);
            if (found != null && found.GetType() != comment.GetType()) throw new ArgumentException("A comment stays one of its kind.",nameof(comment));
            if (found != null) return (found,found.Index);
        }
        throw new InvalidOperationException("The document does not have this comment any more.");
    }

    internal IReadOnlyList<string> BuildComments(ObjectPlan plan,IReadOnlyList<(int Page,PdfComment Comment)> comments,string author,CancellationToken token,
        Func<int,string?>? joined = null)
    {
        RequireComments("Annots.Create");
        if (comments.Count > 100_000) throw new InvalidDataException("PDF annotation count limit.");
        var step = new AnnotationStep(this,plan,token);
        var names = step.Add(comments,author);
        if (joined != null) step.Join(comments.Count,joined);
        step.Finish();
        return names;
    }

    internal void BuildCommentChange(ObjectPlan plan,PdfComment comment,CancellationToken token)
    {
        RequireComments("Annots.Modify");
        var step = new AnnotationStep(this,plan,token);
        step.Change(comment);
        if (!plan.Empty) step.Finish();
    }

    internal void BuildCommentMove(ObjectPlan plan,PdfComment comment,double dx,double dy,CancellationToken token)
    {
        RequireComments("Annots.Modify");
        var step = new AnnotationStep(this,plan,token);
        step.Move(comment,dx,dy);
        if (!plan.Empty) step.Finish();
    }

    internal void BuildCommentDeletion(ObjectPlan plan,IReadOnlyList<PdfComment> comments,CancellationToken token)
    {
        RequireComments("Annots.Delete");
        var step = new AnnotationStep(this,plan,token);
        step.Delete(comments);
        step.Finish();
    }

    // An answer, or what somebody has decided. Neither of them has a look of its own on the page.
    internal void BuildReply(ObjectPlan plan,PdfComment comment,string author,string text,string? state,CancellationToken token)
    {
        RequireComments("Annots.Create");
        if (author.Length == 0) throw new InvalidOperationException("An answer to a comment needs the name of its author.");
        var (now,index) = Current(comment);
        double size = 20/Interpreter.UnitOf(Page(comment.Page).Transform);
        var (x,y) = Page(comment.Page).Transform.Invert().Map((now.Bounds.Left,now.Bounds.Top));
        string version = ProtectedHistory || string.CompareOrdinal(Version,"1.6") >= 0 ? Version : "1.6";
        BuildNoteRevision(plan,[new(comment.Page,new(x,y-size,x+size,y),author,text) { ReplyTo = index,State = state }],[],DateTime.UtcNow,token,version);
        foreach (var note in plan.Added.OfType<Dict>().Concat(plan.Reused.Values))
            if (note.Get("IRT") != null) note["F"] = 30d;
        RequireVersion(new(file,plan),version);
    }
}
