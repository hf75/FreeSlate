namespace FreeSlate;

/// <summary>The effective M text of an annotation, including inherited popup and group values. Index is zero-based in the stored Annots array.</summary>
public sealed record PdfAnnotationModification(int Index,string Subtype,string Modified);

public sealed partial class PdfDocument
{
    /// <summary>12.5.2. M is a date or arbitrary text. Retain the supplied spelling
    /// even when the value is not a date. Includes non-markup and hidden annotations.</summary>
    public IReadOnlyList<PdfAnnotationModification> AnnotationModifications(int page)
    {
        CheckExtraction();
        var rows = new List<PdfAnnotationModification>();
        int budget = 4*1024*1024;
        var owner = Page(page).Page;
        var entries = file.Array(owner.Get("Annots"));
        for (int i=0;i<entries.Length;i++)
        {
            if (file.Dictionary(entries[i]) is not { Stream:null } item) continue;
            // M belongs to the primary annotation of a markup group.
            if (file.Resolve(item.Get("RT")) is "Group")
                item = file.Threads(owner).GroupAttributes(i,item);
            var kind = file.Name(item.Get("Subtype"));
            // Table 186. Parent overrides the popup's own date.
            if (kind=="Popup" && file.Dictionary(item.Get("Parent")) is { Stream:null } parent)
                item = parent;
            if (file.Resolve(item.Get("M")) is not byte[] bytes) continue;
            if ((budget -= bytes.Length+kind.Length+16) < 0 || rows.Count >= 100_000)
                throw new InvalidDataException("PDF annotation modification text limit.");
            rows.Add(new(i,PdfNameText.Display(kind),file.Text(bytes)));
        }
        return rows.AsReadOnly();
    }
}
