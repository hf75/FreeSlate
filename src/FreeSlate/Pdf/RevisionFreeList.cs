namespace FreeSlate.Pdf;

// 7.5.4 and Annex H.7. Reuse an existing free slot only at its recorded
// generation. Never recycle objects deleted in this same save or allow an
// unresolved reference in the original document to acquire a new target.
sealed partial class PdfFile
{
    List<Reference> FreeChain(CancellationToken token)
    {
        if (!index.TryGetValue(0,out var row) || row.Offset>=0 || row.Generation!=65535)
            throw new InvalidDataException("A verified free-list head is required.");
        var chain=new List<Reference>();
        HashSet<int> seen=[];
        while (row.NextFree!=0)
        {
            token.ThrowIfCancellationRequested();
            int id=row.NextFree;
            if (!seen.Add(id) || !index.TryGetValue(id,out row) || row.Offset>=0 || row.Generation is <0 or >65535)
                throw new InvalidDataException("Invalid free-list link in PDF update.");
            chain.Add(new(id,row.Generation));
        }
        foreach (var (id,location) in index)
            if (id!=0 && location.Offset<0 && (location.Generation<65535 || location.NextFree!=0) && !seen.Contains(id))
                throw new InvalidDataException("Detached entry in PDF free list.");
        return chain;
    }

    void ScanReferenceEdges(Action<Reference?,Reference> visit,CancellationToken token)
    {
        int budget=8000000;
        void Edges(Reference? owner,object? raw)
        {
            foreach (var child in StoredReferences(raw))
            {
                if (--budget<0) throw new InvalidDataException("Annotation reference limit.");
                visit(owner,child);
            }
        }
        Edges(null,trailer);
        foreach (var owner in IndexedReferences())
        {
            token.ThrowIfCancellationRequested();
            Edges(owner,StoredValue(owner.Id,Resolve(owner)));
        }
    }

    internal Queue<Reference> ReusableNoteNumbers(int count,CancellationToken token)
    {
        if (!index.TryGetValue(0,out var zero) || zero.NextFree==0) return new();
        var chain=FreeChain(token);
        var allowed=chain.Where(r=>r.Generation is >0 and <65535).ToHashSet();
        if (allowed.Count==0) return new();
        ScanReferenceEdges((_,child)=>allowed.Remove(child),token);
        return new(chain.Where(allowed.Contains).Take(count));
    }

    internal void SaveNoteLists(ObjectPlan plan,Dictionary<Dict,object?[]> lists,HashSet<Reference> removed,
        CancellationToken token)
    {
        var arrays=new Dictionary<Reference,int>();
        var owners=new HashSet<Reference>();
        var remaining=new HashSet<Reference>();
        foreach (var page in lists.Keys)
        {
            owners.Add(ReferenceTo(page));
            if (page.Get("Annots") is Reference list) arrays.TryAdd(list,0);
        }
        if (removed.Count!=0)
        {
            // Only a private array can be patched directly. A retained
            // reference elsewhere (including an old unlinked array) keeps
            // the target in use even when the page no longer shows it.
            ScanReferenceEdges((owner,child)=>
            {
                if (arrays.TryGetValue(child,out int count)) arrays[child]=count+1;
                if (!removed.Contains(child) || owner is Reference id && removed.Contains(id)) return;
                if (owner==null || !owners.Contains(owner.Value) && !arrays.ContainsKey(owner.Value))
                    remaining.Add(child);
            },token);
            foreach (var page in lists.Keys)
                foreach (var pair in page)
                    if (pair.Key!="Annots")
                        foreach (var r in StoredReferences(pair.Value))
                            if (removed.Contains(r)) remaining.Add(r);
        }

        foreach (var (page,items) in lists)
        {
            token.ThrowIfCancellationRequested();
            if (page.Get("Annots") is Reference old && arrays[old]==1)
                plan.Arrays.Add(old,items);
            else
            {
                if (page.Get("Annots") is Reference shared && removed.Count!=0)
                    foreach (var r in StoredReferences(Resolve(shared)))
                        if (removed.Contains(r)) remaining.Add(r);
                plan.Patch(page)["Annots"]=plan.Add(items);
            }
        }
        // Keep the entire dependency closure of retained notes (for
        // example a two-way Popup/Parent pair).
        var todo=new Stack<Reference>(remaining);
        while (todo.TryPop(out var parent))
        {
            token.ThrowIfCancellationRequested();
            foreach (var r in StoredReferences(Resolve(parent)))
                if (removed.Contains(r) && remaining.Add(r)) todo.Push(r);
        }
        plan.Released.UnionWith(removed.Except(remaining));
    }

    Dictionary<int,(int Next,int Generation)> FreeUpdates(ObjectPlan plan,CancellationToken token)
    {
        var patches=new Dictionary<int,(int,int)>();
        if (plan.Released.Count==0 && plan.Reused.Count==0) return patches;
        var original=FreeChain(token);
        if (plan.Reused.Keys.Except(original).Any() || plan.Reused.Keys.Any(r=>r.Generation>=65535))
            throw new InvalidDataException("Invalid PDF number reuse.");
        int last=0;
        void Link(int next)
        {
            var address=index[last];
            if (address.Offset>=0 || address.NextFree!=next)
                patches.Add(last,(next,address.Generation+(address.Offset>=0 ? 1 : 0)));
            last=next;
        }
        foreach (var r in plan.Released.OrderBy(r=>r.Id))
        {
            if (!index.TryGetValue(r.Id,out var prior) || prior.Offset<0 ||
                prior.Generation!=r.Generation || r.Generation is <0 or >=65535)
                throw new InvalidDataException("Invalid annotation generation on deletion.");
            if (r.Generation==65534) patches.Add(r.Id,(0,65535));
            else Link(r.Id);
        }
        foreach (var r in original)
            if (!plan.Reused.ContainsKey(r)) Link(r.Id);
        Link(0);
        return patches;
    }
}
