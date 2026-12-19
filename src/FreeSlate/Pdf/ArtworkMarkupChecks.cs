using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // Reject edits which would silently change an unrelated 3D annotation
    // through a shared measurement or view. Page annotations are addressed by
    // their original page and array position, never by similar-looking views.
    HashSet<string> CheckArtworkDependencies(MarkupContext context, PdfArtworkMarkup edit, CancellationToken token)
    {
        var ids = new HashSet<string>(StringComparer.Ordinal);
        var addresses = new HashSet<Reference>();
        int budget = 2_000_000, text = 16_777_216;
        int selected = Media[edit.MediaIndex].AnnotationIndex;
        bool projection = edit.Kind == PdfArtworkMarkupKind.Projection;
        string? sourceName = file.Resolve(context.Owner.Get("NM")) is byte[] id && id.Length <= 65536
            ? file.Text(id) : null;
        bool Named(object? raw)
        {
            if (sourceName == null || file.Resolve(raw) is not byte[] name) return false;
            if ((text -= name.Length + 1) < 0) throw new InvalidDataException("Excessive 3D annotation names.");
            return file.Text(name) == sourceName;
        }
        void Charge()
        {
            token.ThrowIfCancellationRequested();
            if (--budget < 0) throw new InvalidDataException("3D markup reference limit.");
        }
        void VisitView(object? raw, bool owner)
        {
            Charge();
            if (file.Dictionary(raw) is not { Stream: null } view) return;
            if (view == context.View)
            {
                if (!owner) throw new InvalidOperationException("The selected view is shared by multiple annotations.");
                return;
            }
            if (edit.Measurement == null) return;
            foreach (var item in file.Array(view.Get("MA")))
            {
                Charge();
                if (file.Dictionary(item) == edit.Measurement)
                    throw new InvalidOperationException("The selected measurement is shared by multiple views.");
            }
        }
        for (int p = 0; p < pages.Count; p++)
        {
            Charge();
            var items = file.Array(pages[p].Page.Get("Annots"));
            for (int i = 0; i < items.Length; i++)
            {
                Charge();
                bool here = p + 1 == context.PageNumber;
                if (file.Dictionary(items[i]) is not { Stream: null } item)
                {
                    if (here) throw new InvalidDataException("Malformed annotation list.");
                    continue;
                }
                string kind = file.Name(item.Get("Subtype"));
                if (here)
                {
                    if (items[i] is not Reference address || !addresses.Add(address) ||
                        file.Resolve(item.Get("P")) is { } parent && parent != context.Page)
                        throw new InvalidDataException("Expected unambiguous indirect annotations on the page.");
                    if (kind == "TrapNet")
                        throw new NotSupportedException("A markup change would invalidate the page's trap network.");
                    if (file.Resolve(item.Get("NM")) is byte[] key)
                    {
                        if ((text -= key.Length + 1) < 0 || !ids.Add(file.Text(key)))
                            throw new InvalidDataException("Duplicate or excessive annotation identifiers.");
                    }
                }
                bool source = here && i == selected;
                if (item == context.Owner && !source ||
                    item == edit.Annotation && (!here || i != edit.AnnotationIndex))
                    throw new InvalidDataException("The annotation appears at more than one position.");
                if (edit.Annotation != null &&
                    (file.Dictionary(item.Get("IRT")) == edit.Annotation &&
                        (edit.Delete || file.Name(item.Get("RT")) == "Group") ||
                     edit.Delete && file.Dictionary(item.Get("Parent")) == edit.Annotation))
                    throw new InvalidOperationException("A reply or popup still depends on the selected annotation.");
                if (!projection) continue;
                if (kind == "3D")
                {
                    VisitView(item.Get("3DV"), source);
                    var stream = file.Dictionary(item.Get("3DD"));
                    if (stream is { Stream: null }) stream = file.Dictionary(stream.Get("3DD"));
                    VisitView(stream?.Get("DV"), source);
                    foreach (var preset in file.Array(stream?.Get("VA"))) VisitView(preset, source);
                }
                else if (kind == "RichMedia")
                {
                    var content = file.Dictionary(item.Get("RichMediaContent"));
                    foreach (var preset in file.Array(content?.Get("Views"))) VisitView(preset, false);
                }
                else if (file.Dictionary(item.Get("ExData")) is { } data)
                {
                    if (kind == "Projection" && item != edit.Annotation && edit.Measurement != null &&
                        file.Dictionary(data.Get("M3DREF")) == edit.Measurement)
                        throw new InvalidDataException("Another projection targets the selected measurement.");
                    if (file.Name(data.Get("Subtype")) == "Markup3D")
                        VisitView(data.Get("3DV"), file.Dictionary(data.Get("3DA")) == context.Owner ||
                            here && Named(data.Get("3DA")));
                }
            }
        }
        return ids;
    }
}
