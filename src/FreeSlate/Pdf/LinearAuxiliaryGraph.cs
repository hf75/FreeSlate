namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // F.3.10, F.4 and Tables F.7 and F.12. The tables identify intervals.
    // Use the stored object graph to determine actual ownership. A resolved
    // alias still has an incoming edge and compressed values are fetched
    // from their enclosing object stream.
    sealed class LinearAuxiliaryGraph(PdfFile file,PdfLinearizationHints hints)
    {
        int work=8_000_000;
        void Step()
        {
            if (--work<0) throw new NotSupportedException("Linearized auxiliary reference limit.");
            if ((work & 4095)==0) file.diagnostics!.Cancellation.ThrowIfCancellationRequested();
        }

        static bool Contains(PdfHintGroup group,int number) =>
            number>=group.FirstObject && number-group.FirstObject<group.ObjectCount;

        int Location(Reference r)
        {
            Step();
            if (!file.index.TryGetValue(r.Id,out var record) || record.Offset<0 ||
                record.Generation!=r.Generation) return -1;
            return record.Container==0 ? r.Id : record.Container;
        }

        IEnumerable<Reference> Edges(int id) =>
            file.cache.TryGetValue(id,out var value) ? StoredReferences(file.StoredValue(id,value)) : [];

        void CheckMembership(PdfHintGroup group,HashSet<int> physical,string clause,string code,string message)
        {
            if (group.ObjectCount>file.index.Count) return; // physical extent already diagnosed
            for (int i=0;i<group.ObjectCount;i++)
            {
                Step();
                int id=group.FirstObject+i;
                if (physical.Contains(id)) continue;
                file.LinearIssue(clause,code,message,id);
                break;
            }
        }

        internal void Thumbnails(Dict[] pages,int afterShared,int dataEnd,string clause)
        {
            if (!hints.DocumentGroups.TryGetValue("T",out var common)) return;
            if (common.Offset<afterShared || common.Offset+common.Length>dataEnd ||
                hints.Thumbnails.Any(t=>common.Offset<t.Group.Offset+t.Group.Length &&
                    t.Group.Offset<common.Offset+common.Length))
                file.LinearIssue("F.3.10","LinearThumbnailSection",
                    "Keep common thumbnail objects in a separate interval of the other-objects section.",common.FirstObject);

            var reached=new HashSet<int>();
            var covered=new HashSet<int>();
            var queue=new Queue<int>();
            var roots=new Dictionary<int,int>();
            foreach (var thumb in hints.Thumbnails)
            {
                Step();
                var owner=pages[thumb.Page-1];
                if (owner.Get("Thumb") is not Reference root) continue;
                if (owner.Number is int number) roots[number]=root.Id;
                void Visit(Reference r)
                {
                    int physical=Location(r);
                    if (Contains(common,physical)) covered.Add(physical);
                    else if (!Contains(thumb.Group,physical)) return;
                    if (reached.Add(r.Id)) queue.Enqueue(r.Id);
                }
                Visit(root);
                while (queue.TryDequeue(out int id))
                    foreach (var next in Edges(id)) Visit(next);
            }
            CheckMembership(common,covered,clause,"LinearThumbnailUnused",
                "The common thumbnail section contains an object outside the thumbnail dependency graph.");

            // Neither the page hint nor the thumbnail table lists incoming
            // references from other owners. Inspect the active objects once.
            foreach (int id in file.index.Keys)
            {
                Step();
                if (reached.Contains(id)) continue;
                foreach (var target in Edges(id))
                {
                    if (!Contains(common,Location(target)) || roots.GetValueOrDefault(id)==target.Id) continue;
                    file.LinearIssue("F.3.10","LinearThumbnailReference",
                        "Only thumbnails may refer to common thumbnail resources.",id);
                    break;
                }
            }
        }

        internal void Embedded(PdfEmbeddedFileHint entry,Dict stream,string clause)
        {
            // Table F.12 permits either one local group or a list of shared
            // identifiers. Do not expand each shared group into all of its
            // object numbers for every stream which points to that group.
            var shared=entry.SharedIds.Distinct().Select(i=>hints.SharedGroups[i])
                .OrderBy(g=>g.FirstObject).ToArray();
            bool Covers(int number)
            {
                if (entry.Group is { } local) return Contains(local,number);
                int lo=0, hi=shared.Length;
                while (lo<hi)
                {
                    int mid=lo+(hi-lo)/2;
                    if (shared[mid].FirstObject<=number) lo=mid+1; else hi=mid;
                }
                return lo!=0 && Contains(shared[lo-1],number);
            }

            var covered=new HashSet<int> { entry.StreamObject };
            var required=new HashSet<int>();
            var optional=new HashSet<int>();
            var queue=new Queue<(int Id,bool Needed)>();
            bool reported=false;
            void Visit(Reference r,bool needed)
            {
                int location=Location(r);
                if (location<0) return;
                if (!Covers(location))
                {
                    if (needed && !reported)
                    {
                        reported=true;
                        file.LinearIssue(clause,"LinearEmbeddedDependency",
                            "The embedded-file intervals omit an indirect stream length, filter or decode parameter.",r.Id);
                    }
                    return;
                }
                covered.Add(location);
                if ((needed ? required : optional).Add(r.Id)) queue.Enqueue((r.Id,needed));
            }
            foreach (var (key,raw) in stream)
            {
                bool needed=key is "Length" or "Filter" or "DecodeParms" or "FFilter" or "FDecodeParms";
                // Optional metadata may be elsewhere. A local group can
                // include it when it is actually referenced by this stream.
                if (needed || entry.Group!=null)
                    foreach (var dependency in StoredReferences(raw)) Visit(dependency,needed);
            }
            while (queue.TryDequeue(out var item))
                foreach (var next in Edges(item.Id)) Visit(next,item.Needed);
            if (entry.Group is { } group)
                CheckMembership(group,covered,clause,"LinearEmbeddedUnrelated",
                    "The local file-stream interval includes an object outside its reference graph.");
        }
    }
}
