namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Traverse in the name tree's stored (byte string) order. Do not select
    // using the platform's string culture. Reject ambiguous lookups before
    // dispatching any entries from a malformed name tree.
    internal IReadOnlyList<(byte[] Key,object? Value)> NamedEntries(string category, int limit = 65536)
    {
        if (Dictionary(Catalog.Get("Names"))?.Get(category) is not { } raw) return [];
        var result = new List<(byte[] Key,object? Value)>();
        byte[]? last = null;
        int remaining = 16_777_216;
        foreach (var step in LookupNodes(raw,static (_,_)=>throw new InvalidDataException("Invalid PDF name tree."),indirect:true))
        {
            var children = Resolve(step.Node.Get("Kids"));
            var pairs = Resolve(step.Node.Get("Names"));
            if (children is object?[] { Length:>0 } && pairs == null) continue;
            if (children != null || pairs is not object?[] items || (items.Length & 1) != 0)
                throw new InvalidDataException("Invalid PDF name tree node.");
            for (int i = 0; i < items.Length; i += 2)
            {
                if (result.Count >= limit || Resolve(items[i]) is not byte[] key || (remaining -= key.Length+1) < 0 ||
                    last != null && last.AsSpan().SequenceCompareTo(key) >= 0)
                    throw new InvalidDataException("Invalid or excessive PDF name tree entries.");
                result.Add((key,items[i+1]));
                last = key;
            }
        }
        return result;
    }
}
