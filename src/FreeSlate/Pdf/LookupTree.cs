namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    /// <summary>7.9.6 and 7.9.7. A name tree or number tree that is changed where it stands. Only the leaves with
    /// changed keys are written again, and the limits above them. A tree whose keys are not in order gets a new
    /// one with the same keys, of which the first counts where one occurs twice.</summary>
    internal sealed class LookupTree<T> where T : notnull
    {
        const int Fanout = 64, Most = 192;

        sealed class Node(Reference? id,Node? parent)
        {
            internal Reference? Id = id;
            internal readonly Node? Parent = parent;
            internal readonly List<Node> Kids = [];
            internal readonly List<(T Key,object? Value)> Pairs = [];
            // Where the leaf began, which still says what belongs into it when it has lost its keys.
            internal T Low = default!;
            internal bool Changed;
        }

        readonly PlannedObjects objects;
        readonly Reference owner;
        readonly string entry, field;
        readonly Func<object?,(bool Valid,T Key)> read;
        readonly Comparison<T> compare;
        readonly List<Node> leaves = [];
        readonly Node root;
        bool rebuild;

        LookupTree(PlannedObjects objects,Reference owner,string entry,string field,
            Func<object?,(bool,T)> read,Comparison<T> compare)
        {
            (this.objects,this.owner,this.entry,this.field,this.read,this.compare) = (objects,owner,entry,field,read,compare);
            var raw = objects.Dictionary(owner)?.Get(entry);
            root = new(raw is Reference r ? objects.Final(r) : null,null);
            Load(raw);
        }

        internal static LookupTree<int> Numbers(PlannedObjects objects,Reference owner,string entry) =>
            new(objects,owner,entry,"Nums",v => objects.Natural(v) is int n ? (true,n) : (false,0),(a,b) => a.CompareTo(b));

        internal static LookupTree<byte[]> Names(PlannedObjects objects,Reference owner,string entry) =>
            new(objects,owner,entry,"Names",v => objects.Resolve(v) is byte[] name ? (true,name) : (false,[]),
                (a,b) => a.AsSpan().SequenceCompareTo(b));

        void Load(object? raw)
        {
            if (objects.Dictionary(raw) is not { Stream:null } top)
            {
                leaves.Add(root);
                return;
            }
            var seen = new HashSet<Reference>();
            var path = new Stack<(Node Node,object?[] Kids,int Next)>();
            int remaining = 2_000_000;
            void Enter(Node node,Dict d)
            {
                if (seen.Count > 250_000) throw new InvalidDataException("PDF lookup tree limit.");
                var pairs = objects.Array(d.Get(field));
                var kids = objects.Array(d.Get("Kids"));
                if ((remaining -= pairs.Length+kids.Length) < 0) throw new InvalidDataException("PDF lookup tree limit.");
                for (int i = 0; i+1 < pairs.Length; i += 2)
                    if (read(pairs[i]) is (true,var key)) node.Pairs.Add((key,pairs[i+1]));
                    else rebuild = true;
                if (node.Pairs.Count != 0)
                {
                    node.Low = node.Pairs[0].Key;
                    leaves.Add(node);
                    rebuild |= kids.Length != 0;
                }
                path.Push((node,kids,0));
            }
            Enter(root,top);
            while (path.TryPop(out var branch))
            {
                if (branch.Next == branch.Kids.Length) continue;
                path.Push(branch with { Next = branch.Next+1 });
                if (branch.Kids[branch.Next] is Reference r && objects.Dictionary(r) is { Stream:null } d && seen.Add(objects.Final(r)))
                {
                    var node = new Node(objects.Final(r),branch.Node);
                    branch.Node.Kids.Add(node);
                    Enter(node,d);
                }
                else
                {
                    rebuild = true;
                    if (branch.Kids[branch.Next] is Dict { Stream:null } direct && path.Count < 64) Enter(new(null,branch.Node),direct);
                }
            }
            bool any = false;
            T last = default!;
            foreach (var (key,_) in leaves.SelectMany(l => l.Pairs))
            {
                if (any && compare(last,key) >= 0) rebuild = true;
                (any,last) = (true,key);
            }
            if (!rebuild && leaves.Count != 0) return;
            rebuild |= root.Kids.Count != 0;
            // One leaf with all keys in order. Writing it makes a balanced tree.
            var pairs = leaves.SelectMany(l => l.Pairs).Select((p,i) => (p.Key,p.Value,Index:i)).ToArray();
            System.Array.Sort(pairs,(a,b) => compare(a.Key,b.Key) is not 0 and var order ? order : a.Index.CompareTo(b.Index));
            root.Kids.Clear();
            root.Pairs.Clear();
            foreach (var p in pairs)
                if (root.Pairs.Count == 0 || compare(root.Pairs[^1].Key,p.Key) != 0) root.Pairs.Add((p.Key,p.Value));
            leaves.Clear();
            leaves.Add(root);
        }

        internal IEnumerable<(T Key,object? Value)> Pairs => leaves.SelectMany(l => l.Pairs);
        internal T? Last => leaves.LastOrDefault(l => l.Pairs.Count != 0) is { } leaf ? leaf.Pairs[^1].Key : default;
        internal bool Empty => leaves.All(l => l.Pairs.Count == 0);

        // The leaf that has the key or would have it, and where in it.
        (Node Leaf,int At,bool Found) Locate(T key)
        {
            int leaf = 0, low = 1, high = leaves.Count-1;
            while (low <= high)
            {
                int middle = (low+high)/2;
                if (compare(leaves[middle].Low,key) <= 0) (leaf,low) = (middle,middle+1);
                else high = middle-1;
            }
            var pairs = leaves[leaf].Pairs;
            (low,high) = (0,pairs.Count-1);
            while (low <= high)
            {
                int middle = (low+high)/2, order = compare(pairs[middle].Key,key);
                if (order == 0) return (leaves[leaf],middle,true);
                if (order < 0) low = middle+1;
                else high = middle-1;
            }
            return (leaves[leaf],low,false);
        }

        internal object? Find(T key) => Locate(key) is (var leaf,var at,true) ? leaf.Pairs[at].Value : null;

        // Null takes the key away.
        internal void Set(T key,object? value)
        {
            var (leaf,at,found) = Locate(key);
            if (value == null && !found) return;
            if (value == null) leaf.Pairs.RemoveAt(at);
            else if (found) leaf.Pairs[at] = (key,value);
            else leaf.Pairs.Insert(at,(key,value));
            leaf.Changed = true;
        }

        // A tree that lost its last key goes away, unless its owner needs one.
        internal void Write(bool keep = false)
        {
            if (!leaves.Any(l => l.Changed)) return;
            if (Empty && !keep)
            {
                objects.Set(owner,entry,null);
                return;
            }
            if (rebuild) root.Id = objects.Add(ObjectPlan.Copy(objects.Dictionary(objects.Dictionary(owner)!.Get(entry))));
            if (rebuild) objects.Set(owner,entry,root.Id);
            root.Id ??= objects.Own(owner,entry,create:true);
            if (root.Kids.Count == 0)
            {
                var next = MakeTree(objects.Plan,Pairs.Select(p => (p.Key,p.Value ?? throw new InvalidDataException("Empty PDF lookup tree value."))),
                    field,compare,null);
                foreach (var key in new[] { field,"Kids","Limits" }) objects.Set(root.Id!.Value,key,next.Get(key));
                return;
            }
            foreach (var leaf in leaves.Where(l => l.Changed).ToArray()) WriteLeaf(leaf);
            // A node above can have lost all below it. The limits of the rest follow from their first and last kids.
            foreach (var node in Below(root).Where(n => n.Kids.Count != 0 && n.Changed)) WriteBranch(node);
        }

        void WriteLeaf(Node leaf)
        {
            for (var above = leaf.Parent; above != null; above = above.Parent) above.Changed = true;
            var parent = leaf.Parent!;
            if (leaf.Pairs.Count == 0)
            {
                for (var gone = leaf; gone.Parent is { } above; gone = above)
                {
                    above.Kids.Remove(gone);
                    if (above.Kids.Count != 0) break;
                }
                return;
            }
            if (leaf.Pairs.Count > Most)
            {
                int at = parent.Kids.IndexOf(leaf);
                parent.Kids.RemoveAt(at);
                foreach (var part in leaf.Pairs.Chunk(Fanout))
                {
                    var node = new Node(objects.Add(new Dict { [field] = Values(part),["Limits"] = Limits(part[0].Key,part[^1].Key) }),parent);
                    node.Pairs.AddRange(part);
                    parent.Kids.Insert(at++,node);
                }
                return;
            }
            objects.Set(leaf.Id!.Value,field,Values(leaf.Pairs));
            objects.Set(leaf.Id!.Value,"Limits",Limits(leaf.Pairs[0].Key,leaf.Pairs[^1].Key));
        }

        // The nodes from the bottom up.
        static IEnumerable<Node> Below(Node top)
        {
            var order = new List<Node> { top };
            for (int i = 0; i < order.Count; i++) order.AddRange(order[i].Kids);
            order.Reverse();
            return order;
        }

        void WriteBranch(Node node)
        {
            objects.Set(node.Id!.Value,"Kids",node.Kids.Select(k => (object?)k.Id).ToArray());
            if (node.Parent != null) objects.Set(node.Id!.Value,"Limits",Limits(First(node),Final(node)));

            static T First(Node n)
            {
                while (n.Kids.Count != 0) n = n.Kids[0];
                return n.Pairs[0].Key;
            }
            static T Final(Node n)
            {
                while (n.Kids.Count != 0) n = n.Kids[^1];
                return n.Pairs[^1].Key;
            }
        }

        static object?[] Values(IReadOnlyList<(T Key,object? Value)> pairs) => pairs.SelectMany(p => new object?[] { p.Key,p.Value }).ToArray();
        static object?[] Limits(T first,T last) => [first,last];
    }
}
