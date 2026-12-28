namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    /// <summary>7.7.3. The page tree while pages are taken out, moved and added. Pages that keep their order stay
    /// where they are, so that a change writes only the nodes it concerns, however large the document is. A page
    /// that gets other ancestors takes along what it had from its old ones.</summary>
    internal sealed class PageArrangement
    {
        const int Fanout = 32;
        // Table 31. The entries a page has from its ancestors where it has none of its own.
        static readonly string[] Inherited = ["Resources","MediaBox","CropBox","Rotate"];

        sealed class Node(Reference id,Node? parent,List<Node>? kids)
        {
            internal readonly Reference Id = id;
            internal Node? Parent = parent;
            // Null for a page.
            internal List<Node>? Kids = kids;
            // Which node supplies each inherited entry to the pages below this one.
            internal Node?[] Given = [];
            internal int Count, Old = -1;
            internal bool Out, Changed;
        }

        readonly PlannedObjects objects;
        readonly Reference catalog;
        readonly List<Node> pages = [], branches = [];
        Node root;
        int remaining = 20_000_000;

        internal PageArrangement(PlannedObjects objects,Reference catalog)
        {
            (this.objects,this.catalog) = (objects,catalog);
            if (objects.Dictionary(catalog)!.Get("Pages") is not Reference top) throw new InvalidDataException("Missing PDF page tree.");
            root = Load(objects.Final(top));
        }

        internal IReadOnlyList<Reference> Pages => pages.ConvertAll(p => p.Id);

        void Charge(int units = 1)
        {
            if ((remaining -= units) < 0) throw new InvalidDataException("PDF page tree limit.");
        }

        Node Load(Reference top)
        {
            var seen = new HashSet<Reference>();
            var path = new Stack<(Node Node,object?[] Kids,int Next)>();
            Node Enter(Reference id,Node? parent)
            {
                var d = objects.Dictionary(id);
                if (d == null || !seen.Add(id)) throw new InvalidDataException(d == null ? "Missing page tree node." : "Cycle or duplicate in PDF page tree.");
                var kids = objects.Resolve(d.Get("Kids"));
                bool page = kids == null && objects.Name(d.Get("Type")) != "Pages";
                var node = new Node(id,parent,page ? null : []);
                if (page)
                {
                    node.Old = pages.Count;
                    pages.Add(node);
                    return node;
                }
                node.Given = parent?.Given ?? new Node?[Inherited.Length];
                for (int i = 0; i < Inherited.Length; i++)
                {
                    if (!Valid(Inherited[i],d.Get(Inherited[i]))) continue;
                    if (ReferenceEquals(node.Given,parent?.Given)) node.Given = [..node.Given];
                    node.Given[i] = node;
                }
                branches.Add(node);
                path.Push((node,kids as object?[] ?? [],0));
                return node;
            }
            var result = Enter(top,null);
            while (path.TryPop(out var branch))
            {
                Charge();
                if (branch.Next == branch.Kids.Length) continue;
                path.Push(branch with { Next = branch.Next+1 });
                if (branch.Kids[branch.Next] is not Reference r) throw new InvalidDataException("Expected an indirect page tree node.");
                branch.Node.Kids!.Add(Enter(objects.Final(r),branch.Node));
            }
            if (result.Kids != null) return result;
            // The only page of a damaged file can stand in the place of the tree.
            var above = new Node(objects.Add(new Dict { ["Type"] = "Pages" }),null,[result]) { Given = new Node?[Inherited.Length],Changed = true };
            branches.Add(above);
            result.Parent = above;
            objects.Set(result.Id,"Parent",above.Id);
            objects.Set(catalog,"Pages",above.Id);
            return above;
        }

        bool Valid(string key,object? raw) => objects.Resolve(raw) switch
        {
            Dict { Stream:null } => key == "Resources",
            object?[] box => key is "MediaBox" or "CropBox" && box.Length == 4 && box.All(v => objects.Number(v) != null),
            double or int => key == "Rotate",
            _ => false
        };

        /// <summary>The value of an entry that a page can have from its ancestors, as it is stored.</summary>
        internal object? Effective(Reference page,string key)
        {
            int at = System.Array.IndexOf(Inherited,key);
            var node = pages.Find(p => p.Id == page) ?? throw new ArgumentException("Expected a page of the document.");
            var own = objects.Dictionary(page)!.Get(key);
            return Valid(key,own) ? own : node.Parent!.Given[at] is { } owner ? objects.Dictionary(owner.Id)!.Get(key) : null;
        }

        /// <summary>Give the document these pages in this order. Pages that are not in the tree yet are added with
        /// the entries they have themselves, pages that are not in the list leave the tree. Returns the pages that
        /// did not have to move for it.</summary>
        internal IReadOnlySet<Reference> Arrange(IReadOnlyList<Reference> order)
        {
            if (order.Count == 0) throw new InvalidOperationException("A PDF document needs a page.");
            Charge(order.Count);
            var known = pages.ToDictionary(p => p.Id);
            var next = new List<Node>(order.Count);
            var used = new HashSet<Reference>();
            foreach (var r in order)
            {
                if (!used.Add(r)) throw new ArgumentException("A page can stand in a document only once.");
                next.Add(known.TryGetValue(r,out var page) ? page : new(r,null,null));
            }
            var stay = Staying(next);
            var touched = new HashSet<Node>();
            foreach (var page in pages)
                if (!stay.Contains(page))
                {
                    page.Out = true;
                    touched.Add(page.Parent!);
                }

            // What is added stands beside the page before it, at the beginning beside the one behind it.
            var behind = new Dictionary<Node,List<Node>>();
            var before = new Dictionary<Node,List<Node>>();
            List<Node>? all = null;
            for (int i = 0; i < next.Count;)
            {
                if (stay.Contains(next[i]))
                {
                    i++;
                    continue;
                }
                int start = i;
                while (i < next.Count && !stay.Contains(next[i])) i++;
                var beside = start > 0 ? next[start-1] : i < next.Count ? next[i] : null;
                var parent = beside?.Parent ?? root;
                var run = Adopt(next.GetRange(start,i-start),parent);
                touched.Add(parent);
                if (beside == null) all = run;
                else (start > 0 ? behind : before).Add(beside,run);
            }

            // Every page leaves its old place before any is added, as it can come back to the same branch.
            foreach (var node in touched) Clear(node);
            foreach (var page in next) page.Out = false;
            foreach (var node in touched)
            {
                Charge(node.Kids!.Count+1);
                var kids = new List<Node>(node.Kids.Count);
                foreach (var kid in node.Kids)
                {
                    if (before.TryGetValue(kid,out var ahead)) kids.AddRange(ahead);
                    kids.Add(kid);
                    if (behind.TryGetValue(kid,out var after)) kids.AddRange(after);
                }
                if (node == root && all != null) kids.AddRange(all);
                node.Kids = kids;
            }
            // A branch without pages leaves the tree as well, and then maybe the one above it.
            while (touched.Count > 0)
            {
                var above = new HashSet<Node>();
                foreach (var node in touched)
                    if (node.Kids!.Count == 0 && node.Parent is { } parent)
                    {
                        node.Out = true;
                        above.Add(parent);
                    }
                foreach (var node in above) Clear(node);
                touched = above;
            }
            pages.Clear();
            pages.AddRange(next);
            for (int i = 0; i < pages.Count; i++) pages[i].Old = i;
            Write();
            return stay.Select(p => p.Id).ToHashSet();
        }

        void Clear(Node branch)
        {
            Charge(branch.Kids!.Count+1);
            branch.Kids.RemoveAll(k => k.Out);
            branch.Changed = true;
        }

        // The longest run of pages that keep their order among each other.
        static HashSet<Node> Staying(List<Node> order)
        {
            var ends = new List<int>();
            var previous = new int[order.Count];
            for (int i = 0; i < order.Count; i++)
            {
                if (order[i].Old < 0) continue;
                int low = 0, high = ends.Count;
                while (low < high)
                {
                    int middle = (low+high)/2;
                    if (order[ends[middle]].Old < order[i].Old) low = middle+1;
                    else high = middle;
                }
                previous[i] = low == 0 ? -1 : ends[low-1];
                if (low == ends.Count) ends.Add(i);
                else ends[low] = i;
            }
            var stay = new HashSet<Node>();
            for (int i = ends.Count == 0 ? -1 : ends[^1]; i >= 0; i = previous[i]) stay.Add(order[i]);
            return stay;
        }

        List<Node> Adopt(List<Node> run,Node parent)
        {
            foreach (var page in run) Keep(page,parent);
            // Many new pages get branches of their own, so that the tree stays balanced.
            while (run.Count > Fanout)
            {
                var level = new List<Node>();
                foreach (var part in run.Chunk(Fanout))
                {
                    var branch = new Node(objects.Add(new Dict { ["Type"] = "Pages" }),null,[..part]) { Given = parent.Given,Changed = true };
                    foreach (var kid in part) SetParent(kid,branch);
                    branches.Add(branch);
                    level.Add(branch);
                }
                run = level;
            }
            foreach (var node in run) SetParent(node,parent);
            return run;
        }

        void SetParent(Node node,Node parent)
        {
            node.Parent = parent;
            if (objects.Dictionary(node.Id)!.Get("Parent") is not Reference r || objects.Final(r) != parent.Id) objects.Set(node.Id,"Parent",parent.Id);
        }

        // 7.7.3.4. What a page had from its old ancestors it gets itself, unless the new ones give it the same.
        void Keep(Node page,Node parent)
        {
            Charge(8);
            var d = objects.Dictionary(page.Id)!;
            for (int i = 0; i < Inherited.Length; i++)
            {
                string key = Inherited[i];
                if (Valid(key,d.Get(key))) continue;
                Node? old = page.Parent?.Given[i], now = parent.Given[i];
                if (old == now) continue;
                if (old != null)
                {
                    // Resources stored inside the ancestor are shared from now on.
                    if (key == "Resources" && objects.Own(old.Id,key) is { } shared) objects.Set(page.Id,key,shared);
                    else objects.Set(page.Id,key,objects.Dictionary(old.Id)!.Get(key));
                }
                else if (key == "Rotate") objects.Set(page.Id,key,0);
                else if (key == "Resources") objects.Set(page.Id,key,new Dict());
                else if (key == "CropBox") objects.Set(page.Id,key,MediaBox(page));
                else throw new InvalidDataException("Missing MediaBox.");
            }
        }

        object? MediaBox(Node page)
        {
            var own = objects.Dictionary(page.Id)!.Get("MediaBox");
            return Valid("MediaBox",own) ? own : page.Parent?.Given[1] is { } owner ? objects.Dictionary(owner.Id)!.Get("MediaBox") :
                throw new InvalidDataException("Missing MediaBox.");
        }

        void Write()
        {
            branches.RemoveAll(b => b.Out);
            // A branch stands behind the one above it, except for new ones, which are complete already.
            var order = new List<Node> { root };
            for (int i = 0; i < order.Count; i++) order.AddRange(order[i].Kids!.Where(k => k.Kids != null));
            for (int i = order.Count-1; i >= 0; i--)
            {
                var node = order[i];
                Charge(node.Kids!.Count+1);
                node.Count = node.Kids.Sum(k => k.Kids == null ? 1 : k.Count);
                if (objects.Number(objects.Dictionary(node.Id)!.Get("Count")) != node.Count) objects.Set(node.Id,"Count",node.Count);
                if (!node.Changed) continue;
                objects.Set(node.Id,"Kids",node.Kids.Select(k => (object?)k.Id).ToArray());
                node.Changed = false;
            }
        }
    }
}
