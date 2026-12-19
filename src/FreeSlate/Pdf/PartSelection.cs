using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // One inclusive page interval per nonempty subtree. The validated
    // depth-first partition guarantees no gaps or duplicate page owners.
    sealed class PartIndex
    {
        public readonly Dictionary<int,PdfDocumentPart> ByNumber=[];
        public readonly Dictionary<int,(int First,int Last)> Ranges=[];

        public PartIndex(PartTree tree)
        {
            if (!tree.Valid) throw new InvalidDataException("Invalid document part hierarchy.");
            for (int i=tree.Nodes.Count-1;i>=0;i--)
            {
                var node=tree.Nodes[i];
                ByNumber.Add(node.ObjectNumber,node);
                if (node.Start is int first && node.End is int last)
                    Ranges[node.ObjectNumber]=(first,last);
                if (node.ParentNumber is not int parent || !Ranges.TryGetValue(node.ObjectNumber,out var span))
                    continue;
                if (Ranges.TryGetValue(parent,out var siblings))
                    span=(Math.Min(span.First,siblings.First),Math.Max(span.Last,siblings.Last));
                Ranges[parent]=span;
            }
        }
    }

    PartIndex? partIndex;
    PartIndex PartSelection=>partIndex ??= new(Parts);

    /// <summary>The document parts from the root through the unique page
    /// owner, preserving the metadata and file scope at each node. A page
    /// outside a document part hierarchy returns an empty path.</summary>
    public IReadOnlyList<PdfDocumentPart> DocumentPartPath(int number)
    {
        CheckExtraction();
        var page=Page(number).Page;
        if (file.Version!="2.0" || file.Resolve(file.Catalog.Get("DPartRoot"))==null) return [];
        var index=PartSelection;
        if (page.Get("DPart") is not Reference leaf || !index.ByNumber.TryGetValue(leaf.Id,out var current) ||
            current.Start==null || current.Start>number || current.End<number)
            throw new InvalidDataException("Missing page owner in the document part hierarchy.");
        var chain=new List<PdfDocumentPart>();
        while (true)
        {
            chain.Add(current);
            if (current.ParentNumber is not int id) break;
            current=index.ByNumber[id];
        }
        chain.Reverse();
        return chain.AsReadOnly();
    }

    /// <summary>Expand document part object numbers into one-based page
    /// numbers in the caller's production order. A non-leaf represents all
    /// of its descendants. Repeated selections make additional copies.</summary>
    public IReadOnlyList<int> PagesForDocumentParts(IEnumerable<int> objectNumbers,
        CancellationToken cancellationToken=default)
    {
        CheckExtraction();
        ArgumentNullException.ThrowIfNull(objectNumbers);
        cancellationToken.ThrowIfCancellationRequested();
        var index=PartSelection;
        var pages=new List<int>();
        int remaining=1_000_000;
        foreach (int number in objectNumbers)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (--remaining<0) throw new InvalidDataException("Document part selection limit.");
            if (!index.ByNumber.ContainsKey(number))
                throw new ArgumentOutOfRangeException(nameof(objectNumbers),"Unknown document part.");
            if (!index.Ranges.TryGetValue(number,out var range)) continue;
            if (pages.Count+range.Last-range.First>=1_000_000)
                throw new InvalidDataException("Document part page count limit.");
            for (int n=range.First;n<=range.Last;n++) pages.Add(n);
        }
        return pages.AsReadOnly();
    }
}
