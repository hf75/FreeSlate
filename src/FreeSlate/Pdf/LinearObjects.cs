namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // F.3.7 to F.3.10. Only the newly generated static copy can enter here.
    // Keep references and stream data separate. Never replace apparent object
    // numbers in content operators, strings or encoded image bytes.
    sealed partial class LinearExport(PdfFile source, int openingPage, CancellationToken token)
    {
        sealed class PagePart(int page, int id, int contents)
        {
            public readonly int Page = page, Id = id, Contents = contents;
            public readonly List<int> Dependencies = [], Objects = [], Shares = [], Numerators = [];
            public readonly Dictionary<int,int> FirstUse = [];
            public int LastContents = contents, ProgramLength;
        }

        readonly List<PagePart> pages = [];
        readonly List<int> shared = [];
        readonly Dictionary<int,int> uses = [], numbers = [];
        readonly Dictionary<int,object> objects = [];
        readonly List<(int Id,int Count)> groups = [];
        int tree, metadata, parameters, catalog, hint, firstGroups;
        int remaining = 1_000_000;

        void Charge()
        {
            if (--remaining < 0) throw new InvalidDataException("Linearized PDF dependency limit.");
            if ((remaining & 255) == 0) token.ThrowIfCancellationRequested();
        }

        object Get(Reference r)
        {
            if (r.Generation != 0 || !source.index.TryGetValue(r.Id,out var address) ||
                address.Container != 0 || address.Generation != 0 || address.Offset < 0)
                throw new InvalidDataException("Unexpected static export reference.");
            if (objects.TryGetValue(r.Id,out var existing)) return existing;
            if (source.Resolve(r) is not { } value ||
                value is Dict d && (d.Get("Type") is "ObjStm" or "XRef" or "Pages" or "Catalog" ||
                    d.Stream != null && (d.Get("F") != null || d.ExplicitCryptFilter != null)))
                throw new InvalidDataException("Unexpected static export resource.");
            objects.Add(r.Id,value);
            return value;
        }

        void ReadPages()
        {
            source.WalkPageTree(source.Catalog.Get("Pages"),0,(raw,page,_,kids,_) =>
            {
                token.ThrowIfCancellationRequested();
                if (kids != null) return 0;
                if (raw is not Reference r || page.Get("Contents") is not Reference contents ||
                    Get(contents) is not Dict { Stream:not null } ||
                    page.Get("Resources") == null || page.Get("MediaBox") == null ||
                    page.Get("Annots") != null)
                    throw new InvalidDataException("Unexpected static export page.");
                var part = new PagePart(pages.Count+1,r.Id,contents.Id);
                pages.Add(part);
                var body = ObjectPlan.Copy(page,"Parent");
                objects.Add(r.Id,body);
                var seen = new HashSet<int>();
                var pending = new Queue<Reference>();
                void Enqueue(object? value)
                {
                    foreach (var link in StoredReferences(value))
                    {
                        Charge();
                        if (seen.Add(link.Id)) pending.Enqueue(link);
                    }
                }
                Enqueue(body);
                while (pending.TryDequeue(out var link))
                {
                    var value = Get(link);
                    if (value is Dict child && child.Get("Type") is "Page")
                        throw new InvalidDataException("Unexpected page link in static export.");
                    part.Dependencies.Add(link.Id);
                    uses[link.Id] = uses.GetValueOrDefault(link.Id)+1;
                    Enqueue(value);
                }
                return 0;
            });
            if (openingPage < 1 || openingPage > pages.Count)
                throw new ArgumentOutOfRangeException(nameof(openingPage));
            var opening = pages[openingPage-1];
            pages.RemoveAt(openingPage-1);
            pages.Insert(0,opening);
            if ((source.Version == "2.0" ? source.Catalog.Get("Metadata") : source.trailer.Get("Info")) is not Reference meta ||
                Get(meta) is not Dict properties || StoredReferences(properties).Any() || source.Warnings.Count != 0)
                throw new InvalidDataException("Unexpected static export metadata.");
            propertiesId = meta.Id;
        }

        int propertiesId;
        void Organise()
        {
            // The first page carries even those resources which a later page
            // also uses. Objects shared only among later pages go in part 8.
            extraObject=source.index.Keys.Max();
            var allocated = new HashSet<int>();
            foreach (var page in pages)
            {
                token.ThrowIfCancellationRequested();
                page.Objects.Add(page.Id);
                var local = new List<int>();
                var images = new List<int>();
                foreach (int id in page.Dependencies)
                {
                    if (id == page.Contents)
                    {
                        if (uses[id]!=1) throw new InvalidDataException("Unexpected shared page contents.");
                        continue;
                    }
                    if (!allocated.Add(id)) continue;
                    if (page != pages[0] && uses[id] > 1) shared.Add(id);
                    else if (objects[id] is Dict d && d.Get("Subtype") is "Image") images.Add(id);
                    else local.Add(id);
                }
                Schedule(page,local,images);
            }

            // The two number ranges are consecutive, with a single free
            // entry zero. The primary hint has the highest number even though
            // the actual stream will precede the page it describes.
            int next = 1;
            void Assign(List<int> list)
            {
                foreach (int old in list) numbers.Add(old,next++);
            }
            for (int i=1;i<pages.Count;i++) Assign(pages[i].Objects);
            Assign(shared);
            tree = next++;
            metadata = next++;
            parameters = next++;
            catalog = next++;
            Assign(pages[0].Objects);
            hint = next;
            if (hint >= 250_000) throw new InvalidDataException("Linearized PDF object limit.");

            // First-page groups include the initial private run. Give each
            // reusable object its own group and coalesce the private runs
            // between them. References in the page table are group indices.
            var indices = new Dictionary<int,int>();
            var first = pages[0].Objects;
            for (int i=0;i<first.Count;)
            {
                int start = i++, id = first[start];
                if (uses.GetValueOrDefault(id) > 1) indices.Add(id,groups.Count);
                else while (i<first.Count && uses[first[i]] == 1) i++;
                groups.Add((numbers[id],i-start));
            }
            firstGroups = groups.Count;
            foreach (int id in shared)
            {
                indices.Add(id,groups.Count);
                groups.Add((numbers[id],1));
            }
            for (int i=1;i<pages.Count;i++)
                foreach (int id in pages[i].Dependencies)
                    if (indices.TryGetValue(id,out int index))
                    {
                        var page=pages[i];
                        page.Shares.Add(index);
                        page.Numerators.Add(page.ProgramLength==0 ? 0 :
                            (int)(page.FirstUse.GetValueOrDefault(id)*(long)fractionScale/page.ProgramLength));
                    }
        }

        object? Remap(object? value,int depth=0)
        {
            if (depth > 64) throw new InvalidDataException("Linearized PDF nesting limit.");
            if (value is Reference r)
                return numbers.TryGetValue(r.Id,out int n) ? new Reference(n,0) :
                    throw new InvalidDataException("Unmapped static export reference.");
            if (value is object?[] items) return items.Select(i=>Remap(i,depth+1)).ToArray();
            if (value is not Dict sourceDict) return value;
            var copy = new Dict { Stream = sourceDict.Stream };
            foreach (var (key,child) in sourceDict)
                if (key != "Length" || copy.Stream == null) copy[key] = Remap(child,depth+1);
            return copy;
        }
    }
}
