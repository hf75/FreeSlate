using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    void BuildArtworkMarkup(ObjectPlan plan, PdfArtworkMarkup edit, DateTime utc, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (Version is not ("1.7" or "2.0") || edit.Kind == PdfArtworkMarkupKind.Projection && Version != "2.0")
            throw new NotSupportedException("3D markup requires PDF 1.7 and projection notes require PDF 2.0.");
        if (!RequirementAssessment.CanPresent) throw new NotSupportedException("Document presentation restrictions.");
        if (!Enum.IsDefined(edit.Kind) || edit.Delete && edit.Annotation == null)
            throw new ArgumentException("Expected an existing 3D annotation for deletion or a supported markup type.");
        ArgumentNullException.ThrowIfNull(edit.View);
        if (edit.Selection is { } selected && (!selected.AtPreset || selected.Current?.Source != edit.View.Source ||
            selected.Artwork.MediaIndex != edit.MediaIndex))
            throw new InvalidOperationException("The selected 3D view has changed.");
        CheckNotePermission(edit.Delete ? "Annots.Delete" :
            edit.Annotation == null ? "Annots.Create" : "Annots.Modify", Version);
        var context = MarkupView(edit.MediaIndex, edit.View);
        var original = edit.Annotation;
        bool projection = edit.Kind == PdfArtworkMarkupKind.Projection;
        if (projection || original == null && context.View.Number == null)
        {
            RequireDocumentChange();
            if (file.Resolve(context.Owner.Get("F")) is { } ownerFlags &&
                (!file.IntegerValue(ownerFlags) || ((int)(double)ownerFlags & (64 | 128 | 512)) != 0))
                throw new UnauthorizedAccessException("The selected 3D annotation is locked.");
        }
        if (original != null)
        {
            var stored = ArtworkMarkups(edit.MediaIndex, edit.View, token)
                .FirstOrDefault(existing => existing.AnnotationIndex == edit.AnnotationIndex);
            if (stored == null || stored.Kind != edit.Kind || stored.Annotation != original ||
                stored.Measurement != edit.Measurement || stored.Name != edit.Name)
                throw new InvalidOperationException("This 3D markup does not belong to the selected view.");
            if (file.Resolve(original.Get("F")) is { } flags &&
                (!file.IntegerValue(flags) || ((int)(double)flags & (64 | 128 | (edit.Delete ? 0 : 512))) != 0))
                throw new UnauthorizedAccessException("The annotation flags prohibit this change.");
            if (original.Get("IRT") != null || original.Get("RT") != null || original.Get("State") != null ||
                original.Get("StateModel") != null || edit.Delete && original.Get("Popup") != null)
                throw new NotSupportedException("A linked discussion or review state requires a coordinated edit.");
            if (!edit.Delete && (original.Get("RC") != null || original.Get("IT") != null ||
                original.Get("LE") != null || original.Get("BE") != null || original.Get("IC") != null ||
                original.Get("AS") != null || original.Get("RD") != null || original.Get("LL") != null ||
                original.Get("LLE") != null || original.Get("LLO") != null || original.Get("Cap") != null ||
                original.Get("CO") != null || original.Get("CP") != null || original.Get("BM") != null ||
                file.Num(original.Get("CA"), 1) != 1 || file.Num(original.Get("ca"), 1) != 1 ||
                file.Dictionary(original.Get("BS")) is { } style && file.Name(style.Get("S"), "S") != "S" ||
                file.Array(original.Get("Border")).Length > 3))
                throw new NotSupportedException("Cannot replace a specialized markup appearance.");
        }
        if (!edit.Delete) CheckMarkupGeometry(edit);
        var page = context.Page;
        bool arrayChange = edit.Delete || original == null;
        if (original == null && context.Entries.Length >= (Version == "2.0" ? 500000 : 8191))
            throw new InvalidDataException("PDF annotation count limit.");

        var ids = CheckArtworkDependencies(context, edit, token);
        var stamp = InfoStamp(utc);
        var entries = context.Entries.ToList();
        var removed = new HashSet<Reference>();
        Reference address;
        Dict? note = null;
        if (edit.Delete)
        {
            address = file.ReferenceTo(original!);
            removed.Add(address);
            entries.RemoveAt(edit.AnnotationIndex!.Value);
        }
        else
        {
            if (original == null)
            {
                string name;
                do name = Guid.NewGuid().ToString("D"); while (!ids.Add(name));
                note = new Dict
                {
                    ["Type"] = "Annot", ["Subtype"] = edit.Kind.ToString(), ["NM"] = PdfFile.TextBytes(name),
                    ["P"] = file.ReferenceTo(page), ["CreationDate"] = stamp,
                    ["F"] = edit.Kind == PdfArtworkMarkupKind.Text ? 28 : 4
                };
                address = plan.Add(note);
                entries.Add(address);
                if (!projection)
                {
                    var (view, _) = AddressArtworkView(plan, context);
                    var stream = context.Artwork.Stream!;
                    CheckMediaGrant(stream);
                    // 13.6.6 uses this checksum only to warn about changed models.
                    // An edit preserves the original digest even after a change.
                    var checksum = System.Security.Cryptography.MD5.HashData(DecodeMedia(stream));
                    token.ThrowIfCancellationRequested();
                    note["ExData"] = new Dict
                    {
                        ["Type"] = "ExData", ["Subtype"] = "Markup3D",
                        ["3DA"] = file.ReferenceTo(context.Owner), ["3DV"] = view, ["MD5"] = checksum
                    };
                }
            }
            else
            {
                address = file.ReferenceTo(original);
                note = plan.Patch(original);
            }
            note["Contents"] = MarkupString(edit.Contents, Version, true);
            note["T"] = MarkupString(edit.Author, Version);
            note["M"] = stamp;
            SetMarkupAppearance(plan, edit, note);
        }
        if (projection) SetProjectionComment(plan, context, edit, address, note, removed);
        if (arrayChange)
        {
            TagAnnotations(plan, edit.Delete ? [] : [(numbers[page], address, null)], removed);
            file.SaveNoteLists(plan, new() { [page] = entries.ToArray() }, removed, token);
        }
        if (page.Get("LastModified") != null || page.Get("PieceInfo") != null)
        {
            if (ProtectedHistory) throw new NotSupportedException("A timestamp would change a signed page.");
            plan.Patch(page)["LastModified"] = stamp;
        }
    }

    // Only promote the exact dictionary used by the selected view. A clone
    // left unconnected to the source would never become the active preset.
    (Reference Address, Dict? Added) AddressArtworkView(ObjectPlan plan, MarkupContext context)
    {
        var view = context.View;
        if (view.Number.HasValue) return (file.ReferenceTo(view), null);
        var copy = ObjectPlan.Copy(view);
        var address = plan.Add(copy);
        if (context.Owner.Get("3DV") == view)
        {
            plan.Patch(context.Owner)["3DV"] = address;
            return (address, copy);
        }
        var stream = context.Artwork.Stream!;
        if (file.ExternalData(stream) || stream.Stream == null)
            throw new NotSupportedException("A local 3D stream is required to promote an inline preset.");
        CheckMediaGrant(stream);
        var patch = plan.Patch(stream);
        // Keep the original encoded payload and its filter parameters.
        patch.Stream = stream.Stream;
        if (stream.Get("DV") == view) patch["DV"] = address;
        else
        {
            var views = file.Array(stream.Get("VA"));
            if (views.Length > 500000 || !views.Contains(view))
                throw new NotSupportedException("The inline 3D view is not a stored preset.");
            patch["VA"] = views.Select(item => item == view ? address : item).ToArray();
        }
        return (address, copy);
    }

    void SetProjectionComment(ObjectPlan plan, MarkupContext context, PdfArtworkMarkup edit,
        Reference annotation, Dict? note, HashSet<Reference> removed)
    {
        var view = context.View;
        var list = file.Resolve(view.Get("MA")) switch
        {
            null => new List<object?>(),
            object?[] array when array.Length <= 500000 => array.ToList(),
            _ => throw new InvalidDataException("Invalid 3D measurement array.")
        };
        var existing = edit.Measurement;
        if (existing != null && list.Count(item => file.Dictionary(item) == existing) != 1)
            throw new InvalidDataException("Ambiguous measurement reference.");
        if (edit.Delete)
        {
            list.RemoveAll(item => file.Dictionary(item) == existing);
            removed.Add(file.ReferenceTo(existing!));
        }
        else
        {
            var anchor = edit.Anchor!;
            var measurement = existing == null ? new Dict() : plan.Patch(existing);
            var address = existing == null ? plan.Add(measurement) : file.ReferenceTo(existing);
            if (existing == null) list.Add(address);
            measurement["Type"] = "3DMeasure";
            measurement["Subtype"] = "3DC";
            measurement["S"] = annotation;
            measurement["A1"] = MarkupVector(anchor.Position);
            measurement["TP"] = MarkupVector(anchor.TextPosition);
            measurement["TS"] = anchor.TextSize;
            measurement["C"] = MarkupVector(edit.Color);
            measurement["UT"] = note!.Get("Contents");
            if (anchor.Title != null || existing == null)
                measurement["TRL"] = MarkupString(anchor.Title ?? $"3D Comment {address.Id}", Version);
            if (anchor.Node != null) measurement["N1"] = MarkupString(anchor.Node, Version);
            else if (existing != null) measurement["N1"] = null;
            if (anchor.Columns is int width && anchor.Rows is int height)
                measurement["TB"] = new object[] { width, height };
            else if (existing != null) measurement["TB"] = null;
            note["ExData"] = new Dict { ["Type"] = "ExData", ["Subtype"] = "3DM", ["M3DREF"] = address };
        }
        if (existing != null && !edit.Delete) return;
        var (_, added) = AddressArtworkView(plan, context);
        var patch = added ?? plan.Patch(view);
        if (list.Count != 0) patch["MA"] = list.ToArray();
        else if (added != null) added.Remove("MA");
        else patch["MA"] = null;
    }
}
