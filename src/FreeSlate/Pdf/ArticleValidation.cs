namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class NavigationChecks
    {
        readonly Dictionary<Dict,List<Dict>> articles = [];
        readonly Dictionary<string,Dict> threadNames = new(StringComparer.Ordinal);
        readonly Dictionary<Dict,Dict> membership = [];
        object?[] threads = [];

        void Articles(Dict catalog,List<Dict> ordered)
        {
            if (Value(catalog,"Threads") is { } source)
            {
                if (file.Version != "2.0" && catalog.Get("Threads") is not Reference || source is not object?[])
                    Error("7.7.2","ThreadArray","Catalog Threads must be an array, indirect before PDF 2.0.");
                threads = source as object?[] ?? [];
            }
            // Index the backlinks independently. A bead can belong to
            // exactly one page and occur only once in the reading chain.
            var backlinks = new Dictionary<Dict,Dict>();
            var positions = new Dictionary<Dict,int>();
            foreach (var page in ordered)
            {
                report.ObjectNumber = page.Number;
                if (Value(page,"B") is not { } links) continue;
                if (links is not object?[] refs)
                {
                    Error("12.4.3","PageBeads","Page B must be an array of bead references.");
                    continue;
                }
                foreach (var raw in refs)
                {
                    Charge();
                    if (raw is not Reference || file.Dictionary(raw) is not { Stream:null } bead ||
                        !backlinks.TryAdd(bead,page))
                        Error("12.4.3","PageBeads","Expected unique indirect references to article beads.");
                    else positions[bead] = positions.Count;
                }
            }
            bool Ref(Dict d,string key,Dict expected) => d.Get(key) is Reference && Value(d,key) == expected;
            foreach (var raw in threads)
            {
                Charge();
                report.ObjectNumber = catalog.Number;
                if (raw is not Reference || file.Dictionary(raw) is not { Stream:null } thread ||
                    !articles.TryAdd(thread,[]))
                {
                    Error("12.4.3","ArticleThread","Expected a distinct indirect article thread dictionary.");
                    continue;
                }
                report.ObjectNumber = thread.Number;
                if (Value(thread,"Type") is not (null or "Thread") ||
                    Value(thread,"I") is not (null or Dict { Stream:null }) ||
                    file.Version == "2.0" && Value(thread,"Metadata") != null &&
                        (thread.Get("Metadata") is not Reference || Value(thread,"Metadata") is not Dict { Stream:not null }))
                    Error("12.4.3","ArticleThread","Invalid thread type, information dictionary or metadata stream.");
                if (Value(thread,"I") is Dict { Stream:null } info)
                {
                    report.ObjectNumber = info.Number ?? thread.Number;
                    file.CheckInformationValues(info,report,token,thread:true,step:()=>Charge());
                    if (Value(info,"Title") is byte[] title) threadNames.TryAdd(file.Text(title),thread);
                    report.ObjectNumber = thread.Number;
                }
                if (thread.Get("F") is not Reference || Value(thread,"F") is not Dict { Stream:null } first)
                {
                    Error("12.4.3","ThreadFirst","Thread F must refer indirectly to the first bead.");
                    continue;
                }
                var lastPosition = new Dictionary<Dict,int>();
                Dict? previous = null;
                var current = first;
                for (;;)
                {
                    Charge();
                    report.ObjectNumber = current.Number;
                    if (!membership.TryAdd(current,thread))
                    {
                        Error("12.4.3","BeadChain","Shared bead or cycle excluding the first bead.");
                        break;
                    }
                    articles[thread].Add(current);
                    if (Value(current,"Type") is not (null or "Bead") ||
                        (current == first || Value(current,"T") != null) && !Ref(current,"T",thread) ||
                        file.Version == "1.1" && current != first && Value(current,"T") != null)
                        Error("12.4.3","BeadThread","Incorrect bead type or owning thread reference.");
                    if (current.Get("P") is not Reference || Value(current,"P") is not Dict page ||
                        !pages.Contains(page) || !backlinks.Remove(current,out var owner) || owner != page)
                        Error("12.4.3","BeadPage","The bead and page references must agree in both directions.");
                    else if (file.Version == "2.0")
                    {
                        // EC3 #320 replaces drawing order with reading order.
                        if (lastPosition.TryGetValue(page,out int at) && positions[current] <= at)
                            Error("12.4.3","BeadOrder","Page B is inconsistent with article reading order.");
                        lastPosition[page] = positions[current];
                    }
                    if (Value(current,"R") is not object?[] { Length:4 } rectangle ||
                        rectangle.Any(item=>file.Resolve(item) is not double))
                        Error("12.4.3","BeadBox","Expected four numbers for the bead rectangle.");
                    if (previous != null && !Ref(current,"V",previous))
                        Error("12.4.3","BeadChain","Bead V must refer back to its predecessor.");
                    if (current.Get("N") is not Reference || Value(current,"N") is not Dict { Stream:null } next)
                    {
                        Error("12.4.3","BeadChain","Bead N must be an indirect reference to a bead.");
                        break;
                    }
                    if (next == first)
                    {
                        if (!Ref(first,"V",current))
                            Error("12.4.3","BeadChain","The first bead must refer back to the last bead.");
                        break;
                    }
                    previous = current;
                    current = next;
                }
            }
            foreach (var (bead,page) in backlinks)
            {
                report.ObjectNumber = bead.Number ?? page.Number;
                Error("12.4.3","BeadUnlinked","A bead listed by a page is absent from the article chains.");
            }
        }

        void ThreadTarget(Dict d)
        {
            var destination=Value(d,"D");
            var thread = destination switch
            {
                double n when file.IntegerValue(destination) && n < threads.Length => file.Dictionary(threads[(int)n]),
                byte[] title => threadNames.GetValueOrDefault(file.CheckedText(title)),
                Dict t => t,
                _ => null
            };
            if (thread == null || !articles.TryGetValue(thread,out var beads))
            {
                Error(ActionClause("Thread"),"ThreadTarget","Thread destination is unavailable in this document.");
                return;
            }
            var target=Value(d,"B");
            bool present = target switch
            {
                null => beads.Count > 0,
                double index => file.IntegerValue(target) && index < beads.Count,
                Dict bead => membership.GetValueOrDefault(bead) == thread,
                _ => false
            };
            if (!present) Error(ActionClause("Thread"),"ThreadBead","Bead is not part of the selected article.");
        }
    }
}
