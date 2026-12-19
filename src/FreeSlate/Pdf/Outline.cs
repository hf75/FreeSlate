using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A document outline entry in preorder. Level zero denotes
/// a top-level entry. A heading may lack its own navigation target.</summary>
public sealed record PdfBookmark(string Title, int? Page, int Level)
{
    public PdfDestination? Destination { get; init; }
    /// <summary>Zero-based index in the unfiltered preorder bookmark list.</summary>
    public int? ParentIndex { get; init; }
    public bool HasChildren { get; init; }
    public bool InitiallyOpen { get; init; }
    public bool InitiallyVisible { get; init; } = true;
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    /// <summary>Optional 0xRRGGBB display colour.</summary>
    public uint? Color { get; init; }
}

public sealed partial class PdfDocument
{
    void LoadOutline(HashSet<Dict> seen)
    {
        if (file.Dictionary(file.Catalog.Get("Outlines")) is not { } root) return;
        var entries = file.OutlineNodes(root,seen:seen);
        long remaining = 32 * 1024 * 1024;
        for (int i = 1; i < entries.Count; i++)
        {
            var node = entries[i];
            var d = node.Source;
            var target = LinkDestination(d);
            int flags = (int)file.Num(d.Get("F"));
            var color = file.Array(d.Get("C"));
            uint? rgb = color.Length == 3 && color.All(c => file.Resolve(c) is >= 0d and <= 1d)
                ? color.Aggregate(0u,(v,c) => (v << 8) | (uint)Math.Round(file.Num(c)*255)) : null;
            string title = file.Text(d.Get("Title"));
            if ((remaining -= title.Length) < 0) throw new NotSupportedException("PDF outline title limit.");
            bookmarks.Add(new(title,target?.Page,node.Level)
            {
                Destination=target, ParentIndex=node.Parent > 0 ? node.Parent-1 : null, InitiallyVisible=node.Visible,
                Bold=(flags&2) != 0, Italic=(flags&1) != 0, Color=rgb,
                HasChildren=node.First != 0, InitiallyOpen=node.First != 0 && node.Open
            });
        }
    }
}
