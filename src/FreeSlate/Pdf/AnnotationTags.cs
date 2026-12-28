using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // 14.8.4.4.3. In a tagged document a new annotation gets an element in the
    // structure tree, a reply the one behind the comment it answers, and a
    // deleted one loses its element. The structure of a signed document stays
    // as it is: its permissions allow annotations, not changes to the text.
    void TagAnnotations(ObjectPlan plan,IReadOnlyCollection<(int Page,Reference Annotation,Reference? Beside)> added,
        IReadOnlyCollection<Reference> removed)
    {
        if (ProtectedHistory || (added.Count == 0 || !IsTagged) && removed.Count == 0) return;
        var objects = new PdfFile.PlannedObjects(file,plan);
        if (PdfFile.StructureEditor.Open(objects,file.ReferenceTo(file.Catalog)) is not { } tags) return;
        tags.RemoveAnnotations(removed);
        if (IsTagged && added.Count != 0)
        {
            var order = pages.Select(p => file.ReferenceTo(p.Page)).ToArray();
            tags.AddAnnotations(added.GroupBy(a => (a.Page,a.Beside)).Select(g => ((IReadOnlyList<Reference>)g.Select(a => a.Annotation).ToArray(),g.Key.Page-1,g.Key.Beside)),order);
        }
        tags.Write();
    }
}
