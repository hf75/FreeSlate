using System.Security.Cryptography;

namespace FreeSlate.Viewer;

public partial class MainWindow
{
    string XfaTitle => pdfInput?.Doc.HasXfa == true ? " · XFA-Formular" : "";

    internal Task SaveFormAsync(string target)
    {
        if (view == null || !IsPdf(view.Path)) throw new InvalidOperationException("Kein PDF geöffnet.");
        return SaveFormAsync(view,target);
    }

    static Task SaveFormAsync(View shown,string target) =>
        SaveRevisionAsync(shown,target,new PdfRevisionEdit { SaveFormValues = true });

    internal Task SaveRevisionAsync(string target, PdfRevisionEdit edit)
    {
        if (view == null || !IsPdf(view.Path)) throw new InvalidOperationException("Kein PDF geöffnet.");
        return SaveRevisionAsync(view,target,edit);
    }

    // Reopen the exact original with the same credentials. Check the
    // resulting copy and the signature policy before creating a new file.
    static Task SaveRevisionAsync(View shown,string target,PdfRevisionEdit edit) => Task.Run(() =>
    {
        using var pdf = OpenPdfForOutput(shown);
        shown.Changes?.Apply(pdf);
        using var buffer = new MemoryStream();
        pdf.WriteIncrementalCopy(buffer,edit);
        buffer.Position = 0;
        using var copy = PdfDocument.Open(buffer,shown.Password);
        if (copy.PageCount != pdf.PageCount || copy.Revisions.Count < pdf.Revisions.Count ||
            copy.Revisions.Count > pdf.Revisions.Count+1 || copy.Signatures.Any(s => s.Integrity != "Match"))
            throw new InvalidDataException("Die gespeicherte Fassung konnte nicht bestätigt werden.");
        // The extracted prefix can include an extra line ending that
        // separated an original EOF marker from the appended objects.
        int length = copy.Revisions.Count == pdf.Revisions.Count ? checked((int)buffer.Length) :
            pdf.Revisions.LastOrDefault()?.ByteLength ?? -1;
        if (length < 0 || buffer.Length < length ||
            Convert.ToHexString(SHA256.HashData(buffer.GetBuffer().AsSpan(0,length))) != pdf.SourceSha256)
            throw new InvalidDataException("Die bisherige Fassung ist nicht unverändert enthalten.");
        if (copy.Signatures.Count > 0 && copy.CheckSignatureChanges(shown.Password).Status is "Forbidden" or "NotVerified")
            throw new InvalidDataException("Die Signaturvorgaben erlauben diese Fassung nicht.");
        if (edit.Metadata?.Titles?.TryGetValue("x-default",out var title) == true && copy.Title != title)
            throw new InvalidDataException("Der Dokumenttitel wurde nicht wie eingegeben gespeichert.");
        if (edit.SaveLayerChanges)
        {
            var before = pdf.CaptureLayerState();
            copy.ConfigureLayers(before.Configuration);
            var after = copy.CaptureLayerState();
            if (before.Items.Length != after.Items.Length ||
                before.Items.Where((entry,i) => entry.Object != after.Items[i].Object ||
                    entry.Manual is bool visible && after.Items[i].Off == visible).Any())
                throw new InvalidDataException("Die manuelle Ebenenwahl wurde nicht übernommen.");
        }
        if (edit.Notes is { Count:>0 } && copy.AccessRights.CanCopy)
        {
            foreach (var group in edit.Notes.GroupBy(n => n.Page))
            {
                var added = copy.CommentThreads(group.Key).SelectMany(t => t.Messages)
                    .OrderBy(x => x.Index).TakeLast(group.Count()).ToArray();
                if (added.Length != group.Count() || group.Where((n,i) => added[i].Type != "Text" ||
                    added[i].Author != n.Author || added[i].Content != n.Contents.ReplaceLineEndings("\r") ||
                    added[i].State != (n.State ?? "") || n.State == null && added[i].ReplyTo != n.ReplyTo).Any())
                    throw new InvalidDataException("Der gespeicherte Kommentar stimmt nicht mit der Eingabe überein.");
            }
        }
        if (edit.SaveFormValues)
        {
            var edited = pdf.CaptureFormEdits();
            var expected = pdf.DisplayFields.Where(f => edited.ContainsKey(f.Name)).ToArray();
            var actual = copy.DisplayFields.Where(f => edited.ContainsKey(f.Name)).ToDictionary(f => f.Name,StringComparer.Ordinal);
            if (actual.Count != expected.Length || expected.Any(field => !actual.TryGetValue(field.Name,out var stored) ||
                !stored.Values.SequenceEqual(field.Values) || !stored.SelectedIndices.SequenceEqual(field.SelectedIndices)))
                throw new InvalidDataException("Die gespeicherten Formularwerte stimmen nicht mit der Eingabe überein.");
        }
        foreach (var change in edit.Pages ?? [])
        {
            var page = copy.PageInfo(change.Page);
            static bool Same(PdfPageRectangle? expected,IReadOnlyList<double> actual) =>
                expected is not { } r || actual.SequenceEqual([r.Left,r.Bottom,r.Right,r.Top]);
            if (change.Rotation is int angle && page.Rotation != (angle%360+360)%360 ||
                change.UserUnit is double unit && page.UserUnit != unit ||
                !Same(change.MediaBox,page.MediaBox) || !Same(change.CropBox,page.CropBox) ||
                !Same(change.BleedBox,page.BleedBox) || !Same(change.TrimBox,page.TrimBox) || !Same(change.ArtBox,page.ArtBox))
                throw new InvalidDataException("Die gespeicherte Seiteneinrichtung stimmt nicht mit der Eingabe überein.");
        }
        SavePdfCopy(target,false,buffer.WriteTo);
    });
}
