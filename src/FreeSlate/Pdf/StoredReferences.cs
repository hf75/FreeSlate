namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    static IEnumerable<Reference> StoredReferences(object? node)
    {
        if (node is Reference r) yield return r;
        else if (node is object?[] items)
        {
            foreach (var item in items)
                foreach (var child in StoredReferences(item)) yield return child;
        }
        else if (node is Dict dict)
        {
            foreach (var item in dict.Values)
                foreach (var child in StoredReferences(item)) yield return child;
        }
    }
}
