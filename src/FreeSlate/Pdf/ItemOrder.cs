using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>How things on a page come to lie above or below others.</summary>
    enum ItemMove { Front, Back, Forward, Backward }

    public sealed partial class PdfDocument
    {
        /// <summary>Let some of what pages draw come before or after the rest.</summary>
        internal void BuildItemOrder(ObjectPlan plan,IReadOnlyList<PdfPageItem> wanted,ItemMove move,CancellationToken token)
        {
            foreach (var item in wanted) Known(item);
            var setter = Setter(plan);
            var names = new CodeNames(new(file,plan));
            var catalog = file.ReferenceTo(file.Catalog);
            var known = PdfFile.StructureEditor.Open(new(file,plan),catalog);
            var orders = new Dictionary<int,ItemOrder>();
            BuildContent(plan,wanted.Select(i => i.Page).Distinct().Order(),(number,editor) =>
            {
                orders[number].Run(editor,reading => new(editor,reading,setter,names,token),token);
                return true;
            },token,(number,page) =>
            {
                var reader = ContentReader(page,token);
                reader.TracePage();
                if (reader.PageProgram().Program is not { } program) return null;
                var reading = ReadLines(reader,page,token);
                var items = ReadItems(number,page,reader,reading,token);
                var entries = wanted.Where(i => i.Page == number).Distinct().Select(i => Found(items,i)).ToArray();
                var order = ItemOrder.Of(items.Entries,entries,move);
                if (order == null) return null;
                orders[number] = order;
                var (letters,marks) = Belonging(reader.Trace!,reading,entries.Where(order.Moves).ToArray());
                order.Read(page,reader,program,reading,letters,marks,known?.Contents(file.ReferenceTo(page.Page)) ?? 0,token);
                return order.View;
            });
            setter.Finish();
            if (known == null || orders.Count == 0) return;
            var objects = new PdfFile.PlannedObjects(file,plan);
            var tags = PdfFile.StructureEditor.Open(objects,catalog)!;
            foreach (var order in orders.Values) order.Tags(objects,tags);
            tags.Write();
        }
    }
}

namespace FreeSlate.Pdf
{
    /// <summary>Another order for what a page draws. Its program is carried out several times one after the other, each time for a part of
    /// what it draws: everything has its colors, its place and its clip paths that way, wherever they are set. What a copy does not need
    /// for its part is not written.</summary>
    sealed class ItemOrder
    {
        // How many there are, from below to above, and which of them has the things that move.
        readonly int copies, moving;
        readonly Func<PageItems.Entry,bool> moves;
        // What the others are parted by, and the last one that stands in the first of their copies.
        readonly PageItems.Entry? border;
        readonly bool inclusive;
        int last = int.MaxValue;

        readonly HashSet<(ContentTrace.TextMark Mark,int Index)> shown = [];
        IReadOnlySet<ContentTrace.Mark> marks = null!;
        ContentTrace trace = null!;
        PageReading reading = null!;
        int length, lead, next;

        /// <summary>The page with a program that draws everything several times.</summary>
        internal PdfPage View { get; private set; } = null!;

        ItemOrder(int copies,int moving,Func<PageItems.Entry,bool> moves,PageItems.Entry? border = null,bool inclusive = false) =>
            (this.copies,this.moving,this.moves,this.border,this.inclusive) = (copies,moving,moves,border,inclusive);

        internal bool Moves(PageItems.Entry entry) => moves(entry);

        /// <summary>What has to be done for some items to change their place. Null if they have it already.</summary>
        internal static ItemOrder? Of(List<PageItems.Entry> all,PageItems.Entry[] chosen,ItemMove move)
        {
            var some = chosen.ToHashSet<PageItems.Entry>(ReferenceEqualityComparer.Instance);
            int first = chosen.Min(c => c.Item.Index), last = chosen.Max(c => c.Item.Index);
            switch (move)
            {
                case ItemMove.Front: return all.Skip(first).All(some.Contains) ? null : new(2,1,some.Contains);
                case ItemMove.Back: return all.Take(last+1).All(some.Contains) ? null : new(2,0,some.Contains);
                case ItemMove.Forward:
                    var above = all.Skip(first).FirstOrDefault(e => !some.Contains(e) && Matters(e) && chosen.Any(c => c.Item.Index < e.Item.Index && Meet(c.Item,e.Item)));
                    return above == null ? null : new(3,1,e => some.Contains(e) && e.Item.Index < above.Item.Index,above,true);
                default:
                    var below = all.Take(last).LastOrDefault(e => !some.Contains(e) && Matters(e) && chosen.Any(c => c.Item.Index > e.Item.Index && Meet(c.Item,e.Item)));
                    return below == null ? null : new(3,1,e => some.Contains(e) && e.Item.Index > below.Item.Index,below);
            }

            // Nobody sees a difference to what nobody sees, wherever it lies.
            static bool Matters(PageItems.Entry e) => Drawn(e).Any(m => m is { Hidden:false,Look.Blank:false });
        }

        static IEnumerable<ContentTrace.Mark> Drawn(PageItems.Entry e) => e.Mark != null ? [e.Mark] : e.Paragraph!.Lines.SelectMany(l => l.Letters).Where(l => !l.Blank).Select(l => (ContentTrace.Mark)l.Mark);

        // Whether two things share some of the page. A line has no height, so that a little around it counts.
        static bool Meet(PdfPageItem a,PdfPageItem b)
        {
            const double Around = .2;
            var (p,q) = (a.Visible,b.Visible);
            if (p.Left > q.Left+q.Width+Around || q.Left > p.Left+p.Width+Around || p.Top > q.Top+q.Height+Around || q.Top > p.Top+p.Height+Around) return false;
            return Shape(a.Area) is not { } one || Shape(b.Area) is not { } other || one.Shared(other) > 0;

            static ConvexArea? Shape(PdfQuad a) => ConvexArea.Around([(a.TopLeft.X,a.TopLeft.Y),(a.TopRight.X,a.TopRight.Y),(a.BottomRight.X,a.BottomRight.Y),(a.BottomLeft.X,a.BottomLeft.Y)]);
        }

        /// <summary>Take note of how the page is now.</summary>
        /// <param name="letters">What moves, and <paramref name="marks"/>.</param>
        /// <param name="numbers">How many places the tags have for the content of the page.</param>
        internal void Read(PdfPage page,Interpreter reader,byte[] program,PageReading reading,HashSet<PageReading.Letter> letters,HashSet<ContentTrace.Mark> marks,int numbers,CancellationToken token)
        {
            (trace,this.reading,this.marks) = (reader.Trace!,reading,marks);
            // 9.3.6. What is drawn through letters goes with them, and they with it.
            var all = trace.Runs.Where(r => !PageSight.Apart(r)).SelectMany(r => r.Marks).ToArray();
            var cuts = all.OfType<ContentTrace.TextMark>().Where(t => t.Shape != null).Select(t => t.Shape!).ToHashSet<ContentTrace.Cut>(ReferenceEqualityComparer.Instance);
            if (cuts.Count != 0)
            {
                cuts.IntersectWith(marks.SelectMany(Cuts).ToHashSet<ContentTrace.Cut>(ReferenceEqualityComparer.Instance));
                marks.UnionWith(all.Where(m => m is ContentTrace.TextMark { Shape: { } shape } && cuts.Contains(shape) || Cuts(m).Any(cuts.Contains)));
            }
            foreach (var letter in letters)
            {
                shown.Add((letter.Mark,letter.Index));
                foreach (var twin in letter.Twins ?? []) shown.Add(twin);
            }
            if (border != null)
            {
                var drawn = Drawn(border).Where(m => m.Look != null).Select(m => m.Look!.Order).DefaultIfEmpty(0).ToArray();
                last = inclusive ? drawn.Max() : drawn.Min()-1;
            }

            var operations = reader.Operations(program,page.Resources,out _,token);
            int open = 0;
            bool text = false;
            foreach (var operation in operations)
                switch (operation.Name)
                {
                    case "BT": text = true; break;
                    case "ET": text = false; break;
                    case "BMC" or "BDC": open++; break;
                    case "EMC": open = Math.Max(0,open-1); break;
                }
            var (save,restore) = reader.Isolation(program,page.Resources,token) ?? default;
            length = operations.Count == 0 ? 0 : operations[^1].End;
            var before = Encoding.ASCII.GetBytes(string.Concat(Enumerable.Repeat("q\n",save)));
            var behind = Encoding.ASCII.GetBytes("\n"+(text ? "ET\n" : "")+string.Concat(Enumerable.Repeat("EMC\n",open))+string.Concat(Enumerable.Repeat("Q\n",restore)));
            lead = before.Length;
            var several = new MemoryStream();
            for (int i = 0; i < copies; i++)
            {
                several.Write(before);
                several.Write(program,0,length);
                several.Write(behind);
            }
            length += before.Length+behind.Length;
            next = Math.Max(numbers,reader.NextContent(program,page.Resources,token));
            var now = ObjectPlan.Copy(page.Page);
            now.Number = page.Page.Number;
            now["Contents"] = new Dict { Stream = several.ToArray() };
            View = page with { Page = now };
        }

        static IEnumerable<ContentTrace.Cut> Cuts(ContentTrace.Mark mark)
        {
            for (var cut = mark.Cut; cut != null; cut = cut.Outer) yield return cut;
        }

        // Which copy draws something, by what it has been.
        int Copy(ContentTrace.Mark mark,int order)
        {
            if (marks.Contains(mark)) return moving;
            return copies == 2 ? 1-moving : (mark.Look?.Order ?? order) <= last ? 0 : 2;
        }

        // What everything in the longer program has been in the one that it repeats.
        readonly Dictionary<ContentTrace.Run,(int Copy,ContentTrace.Run Was)> origins = [];

        (int Copy,int At) Before(ContentTrace.Run run,int at) => run.Caller == null ? (at/length,at%length-lead) : (origins[run].Copy,at);

        readonly Dictionary<(ContentTrace.Run Was,int At),SortedSet<int>> alive = [];
        readonly List<(int Was,int Now)> parted = [];
        readonly List<(ContentTrace.Run Run,int Key,int[] Contents)> inner = [];
        ContentEditor editor = null!;

        /// <summary>Leave every copy its part.</summary>
        internal void Run(ContentEditor editor,Func<PageReading,TextRewriting> texts,CancellationToken token)
        {
            this.editor = editor;
            editor.Rearranged = true;
            var now = editor.Trace;
            origins[now.Runs[0]] = (0,trace.Runs[0]);
            var called = trace.Runs.Where(r => r.Caller != null).ToLookup(r => (r.Caller!,r.At));
            var counted = new Dictionary<(ContentTrace.Run,int),int>();
            var gone = new HashSet<ContentTrace.Mark>(ReferenceEqualityComparer.Instance);
            var single = new List<(ContentTrace.TextMark,int)>();
            var places = new Dictionary<ContentTrace.Part,SortedSet<int>>(ReferenceEqualityComparer.Instance);
            int order = 0;
            foreach (var run in now.Runs)
            {
                token.ThrowIfCancellationRequested();
                if (PageSight.Apart(run)) continue;
                if (run.Caller != null)
                {
                    var (copy,at) = Before(run.Caller,run.At);
                    int ordinal = counted[(run.Caller,run.At)] = counted.GetValueOrDefault((run.Caller,run.At),-1)+1;
                    origins[run] = (copy,called[(origins[run.Caller].Was,at)].ElementAtOrDefault(ordinal) ?? throw Different());
                }
                var was = origins[run].Was.Marks.ToLookup(m => m.At);
                int before = -1, number = 0;
                foreach (var mark in run.Marks)
                {
                    number = mark.At == before ? number+1 : 0;
                    before = mark.At;
                    var (copy,at) = Before(run,mark.At);
                    var old = was[at].ElementAtOrDefault(number) ?? throw Different();
                    if (old.GetType() != mark.GetType()) throw Different();
                    // What is nothing but a clip path or a pattern belongs to what is drawn with it.
                    if (old is ContentTrace.PathMark { Unpainted:true } or ContentTrace.ShadingMark { Pattern:not null }) continue;
                    order = old.Look?.Order ?? order;
                    bool left;
                    if (old is ContentTrace.TextMark { Font:not null } text && !marks.Contains(old) && Enumerable.Range(0,text.Letters.Count).Any(i => shown.Contains((text,i))))
                    {
                        // Some of its letters move, and others do not.
                        int rest = Copy(old,order);
                        var mine = Enumerable.Range(0,text.Letters.Count).Where(i => (shown.Contains((text,i)) ? moving : rest) == copy).ToHashSet();
                        left = mine.Count != 0;
                        if (left) single.AddRange(Enumerable.Range(0,text.Letters.Count).Where(i => !mine.Contains(i)).Select(i => ((ContentTrace.TextMark)mark,i)));
                    }
                    else left = Copy(old,order) == copy;
                    if (!left) gone.Add(mark);
                    else
                        for (var part = mark.Within; part != null; part = part.Outer)
                        {
                            if (!places.TryGetValue(part,out var several))
                            {
                                var edit = editor.Of(part.Run);
                                var key = (origins[part.Run].Was,Before(part.Run,edit.Operations[edit.IndexOf(part.At)].Start).At);
                                if (!alive.TryGetValue(key,out several)) alive[key] = several = [];
                                places[part] = several;
                            }
                            several.Add(copy);
                        }
                }
            }
            var rewriting = texts(reading);
            var placing = new ItemPlacing(editor,gone,rewriting.Clips);
            placing.Run(null);
            foreach (var text in gone.OfType<ContentTrace.TextMark>())
                if (!placing.Done.Contains(text)) single.AddRange(Enumerable.Range(0,text.Letters.Count).Select(i => (text,i)));
            rewriting.Take(single);
            rewriting.Write();
            foreach (var run in now.Runs)
                if (!PageSight.Apart(run) && !now.IsLeft(run)) Parts(run);

            static Exception Different() => new InvalidDataException("The content of the page cannot be put into another order.");
        }

        // 14.6. Marked content is in the copies that draw some of it.
        void Parts(ContentTrace.Run run)
        {
            var (own,was) = origins[run];
            var edit = editor.Of(run);
            var open = new Stack<(int Index,bool Removed)>();
            int? key = editor.Objects.Natural((run.Caller == null ? editor.View.Page : run.Owner!).Get("StructParents"));
            var contents = new SortedSet<int>();
            for (int i = 0; i < edit.Operations.Count; i++)
            {
                var operation = edit.Operations[i];
                if (operation.Name == "EMC" && open.TryPop(out var begin))
                {
                    if (begin.Removed) edit.Remove(i);
                    continue;
                }
                if (operation.Name is not ("BDC" or "BMC")) continue;
                var (copy,at) = Before(run,operation.Start);
                var some = alive.GetValueOrDefault((was,at));
                var list = operation.Operands is [string,{ } raw] ? editor.Objects.Dictionary(raw is string name ? edit.Names.Get("Properties",name) : raw) : null;
                int? content = editor.Objects.Natural(list?.Get("MCID"));
                // What has nothing in it stays with the rest.
                bool stays = some == null ? copy == (copies == 2 ? 1-moving : 0) : some.Contains(copy);
                open.Push((i,!stays));
                if (!stays)
                {
                    edit.Remove(i);
                    continue;
                }
                if (content is int there) contents.Add(there);
                if (list == null || some is not { Count:>1 }) continue;
                // 14.9. What it says in place of its content is true for all of it only, and a number stands for one piece.
                bool another = run.Caller == null && content != null && key != null && copy != some.Min;
                if (!another && !ContentEditor.Said.Any(list.ContainsKey)) continue;
                var other = ObjectPlan.Copy(list,ContentEditor.Said);
                if (another)
                {
                    parted.Add((content!.Value,next));
                    other["MCID"] = (double)next++;
                }
                edit.Replace(i,PdfFile.PdfName((string)operation.Operands[0]!)+" "+(other.Count > 8 || !ContentEditor.Direct(other) ? edit.Names.Use("Properties",editor.Objects.Add(other),"MC") : ProgramEdit.Written(other))+" BDC");
            }
            if (run.Caller != null && key is int number && contents.Count != 0) inner.Add((run,number,contents.ToArray()));
        }

        /// <summary>14.7.4. What has a number of its own now belongs to the same elements.</summary>
        internal void Tags(PdfFile.PlannedObjects objects,PdfFile.StructureEditor tags)
        {
            var file = objects.File;
            var page = file.ReferenceTo(editor.View.Page);
            if (parted.Count != 0) tags.Part(page,parted);
            foreach (var (run,key,contents) in inner)
                if (editor.Written.TryGetValue(run,out var copy) && copy != file.ReferenceTo(run.Owner!)) tags.Copy(file.ReferenceTo(run.Owner!),copy,page,key,contents);
            // Forms that are not drawn any more do not hold anything.
            tags.RemoveContents(inner.Where(i => objects.Dictionary(file.ReferenceTo(i.Run.Owner!)) == null).Select(i => (Owner:file.ReferenceTo(i.Run.Owner!),i.Key)).Distinct()
                .Select(i => (i.Owner,i.Key,(IReadOnlySet<int>?)null)));
        }
    }
}
