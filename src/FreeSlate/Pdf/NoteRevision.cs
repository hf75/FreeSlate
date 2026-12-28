using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Add a text annotation to a one-based page in default user space. ReplyTo is
/// the zero-based Annots index in the original revision. For state changes, specify
/// the original target each time. The writer chains changes by author and model.</summary>
public sealed record PdfNoteEdit(int Page,PdfPageRectangle Rectangle,string Author,string Contents)
{
    /// <summary>Encoding of Contents, before any file encryption.</summary>
    public PdfTextEncoding ContentEncoding { get; init; }
    /// <summary>UTF-16 offsets in Contents before line break normalization.</summary>
    public IReadOnlyList<PdfTextLanguageRange>? ContentLanguages { get; init; }
    public string? Subject { get; init; }
    public int? ReplyTo { get; init; }
    /// <summary>Marked, Unmarked, Accepted, Rejected, Cancelled, Completed or None.</summary>
    public string? State { get; init; }
}

public sealed partial class PdfDocument
{
    // One closed note icon for the save, without fonts, external resources
    // or dependencies on the surrounding page's graphics state.
    static Reference AddNoteAppearance(ObjectPlan plan) => plan.Add(new Dict
    {
        ["Type"] = "XObject", ["Subtype"] = "Form",
        ["BBox"] = new object[] { 0,0,20,20 }, ["Resources"] = new Dict(),
        Stream = "q 1 .89 .32 rg .27 .2 .06 RG 1 w 1 1 m 19 1 l 19 14 l 14 19 l 1 19 l h B\n1 .98 .8 rg 14 19 m 14 14 l 19 14 l h B\n4 13 m 11 13 l 4 9 m 16 9 l 4 5 m 13 5 l S Q\n"u8.ToArray()
    });

    void CheckNotePermission(string kind,string edition)
    {
        if (!AccessRights.CanAnnotate)
            throw new UnauthorizedAccessException("PDF permissions prohibit editing annotations.");
        if (HasXfa || string.CompareOrdinal(edition,"1.5") < 0)
            throw new NotSupportedException("Editing notes requires a fixed page in PDF 1.5 or later.");
        _ = DisplayFields;
        if (!ProtectedHistory)
        {
            if (((int)file.Num(file.Dictionary(file.Catalog.Get("AcroForm"))?.Get("SigFlags")) & 1) != 0)
                throw new UnauthorizedAccessException("Cannot verify the declared signatures.");
            return;
        }
        var policy = SignatureRestrictions;
        if (policy.EffectivePermission is < 3 || policy.Findings.Count > 0 ||
            checkedChanges?.Status is "Forbidden" or "NotVerified" ||
            Signatures.Count == 0 || Signatures.Any(s => s.Integrity != "Match") ||
            policy.Transforms.Any(t => !TransformAllows(t,kind,null,Version == "2.0") ||
                t.Method == "UR" && t.RestrictUsageChanges && !t.UsageRights.Contains(kind)))
            throw new UnauthorizedAccessException("Signature policy prohibits this annotation change.");
    }

    void AddNotes(ObjectPlan plan,IReadOnlyList<PdfNoteEdit> edits,DateTime utc,CancellationToken token,string edition,
        Dictionary<Dict,object?[]> lists,Queue<Reference> reusable,List<(int Page,Reference Note,Reference? Beside)> created)
    {
        if (edits.Count > 100_000) throw new InvalidDataException("PDF annotation count limit.");
        bool signed = ProtectedHistory;
        int budget = 32_000_000;
        int remaining = 500_000;
        byte[] stamp = InfoStamp(utc);
        var icon = AddNoteAppearance(plan);
        var targets = new HashSet<Reference>();
        byte[] Label(string value,PdfNoteEdit? note=null)
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value.Length > budget || value.Any(c => char.IsControl(c) && c is not ('\t' or '\r' or '\n')))
                throw new ArgumentException("Invalid note text.",nameof(edits));
            var encoded = PdfTextString.EncodeCore(value,note?.ContentEncoding ?? PdfTextEncoding.Automatic,
                edition,note?.ContentLanguages,true);
            if ((budget -= encoded.Length) < 0 || edition != "2.0" && encoded.Length > 32767)
                throw new InvalidDataException("PDF note text limit.");
            return encoded;
        }

        string ExistingLabel(object? raw)
        {
            if (file.Resolve(raw) is not byte[] data || (budget -= data.Length) < 0)
                throw new InvalidDataException("Invalid note label or size limit.");
            return file.Text(data);
        }

        foreach (var group in edits.GroupBy(e => e?.Page ?? throw new ArgumentException("Missing PDF note.",nameof(edits))))
        {
            token.ThrowIfCancellationRequested();
            var page = Page(group.Key).Page;
            if (page.Stream != null || file.Name(page.Get("Type")) != "Page")
                throw new InvalidDataException("Invalid page for a PDF note.");
            var owner = file.ReferenceTo(page);
            var prior = file.Resolve(page.Get("Annots")) switch
            {
                null when page.Get("Annots") == null => Array.Empty<object?>(),
                object?[] a => a,
                _ => throw new InvalidDataException("Invalid page annotation list.")
            };
            if ((remaining -= prior.Length+group.Count()) < 0 || edition != "2.0" && prior.Length+group.Count() > 8191)
                throw new InvalidDataException("PDF page annotation limit.");
            var names = new HashSet<string>(StringComparer.Ordinal);
            var indices = new Dictionary<Reference,int>();
            var changes = new Dictionary<(Reference Parent,string Author,string Model),Reference>();
            var next = new List<object?>(prior);
            bool review = group.Any(n => n.State != null);
            // Assign reply targets their final addresses before constructing
            // replies. Other inline entries are promoted when the list is final.
            Reference Address(int index)
            {
                if (next[index] is Reference existing) return existing;
                if (signed || next[index] is not Dict { Stream:null } inline)
                    throw new InvalidDataException("A reply requires an addressable annotation.");
                var address = plan.Add(inline);
                next[index] = address;
                indices.Add(address,index);
                return address;
            }

            for (int i=0;i<prior.Length;i++)
            {
                token.ThrowIfCancellationRequested();
                if (prior[i] is Reference r && !indices.TryAdd(r,i) ||
                    signed && prior[i] is not Reference ||
                    file.Dictionary(prior[i]) is not { Stream:null } item ||
                    file.Resolve(item.Get("P")) != null && file.Dictionary(item.Get("P")) != page)
                    throw new InvalidDataException("Ambiguous page annotation.");
                if (file.Name(item.Get("Subtype")) == "TrapNet")
                    throw new NotSupportedException("Changing this annotation array would invalidate a trap network.");
                if (file.Resolve(item.Get("NM")) != null) names.Add(ExistingLabel(item.Get("NM")));
                if (review && file.Resolve(item.Get("State")) != null && item.Get("IRT") is Reference parent &&
                    !changes.TryAdd((parent,ExistingLabel(item.Get("T")),ExistingLabel(item.Get("StateModel"))),Address(i)))
                    throw new InvalidDataException("Ambiguous existing review history.");
            }
            var layout = group.Any(n => n.ReplyTo.HasValue) ? file.Threads(page) : null;
            var tails = new Dictionary<(Reference Root,string Author,string Model),Reference>();
            int walks = prior.Length + edits.Count;
            foreach (var note in group)
            {
                token.ThrowIfCancellationRequested();
                if (string.IsNullOrWhiteSpace(note.Author) || note.Author.Any(char.IsControl) ||
                    string.IsNullOrWhiteSpace(note.Contents) && note.State == null)
                    throw new ArgumentException("Expected a note author and contents.",nameof(edits));
                var rect = note.Rectangle;
                double[] box = [rect.Left,rect.Bottom,rect.Right,rect.Top];
                if (!box.All(double.IsFinite) || !(rect.Left < rect.Right && rect.Bottom < rect.Top) ||
                    rect.Right-rect.Left > 1e6 || rect.Top-rect.Bottom > 1e6)
                    throw new ArgumentOutOfRangeException(nameof(edits),"Invalid note rectangle.");
                string id;
                do id = Guid.NewGuid().ToString("D"); while (!names.Add(id));
                var dict = new Dict
                {
                    ["Type"] = "Annot", ["Subtype"] = "Text", ["Rect"] = box.Cast<object>().ToArray(),
                    ["P"] = owner, ["NM"] = PdfFile.TextBytes(id), ["T"] = Label(note.Author),
                    ["Contents"] = Label(note.Contents,note), ["CreationDate"] = stamp, ["M"] = stamp,
                    ["F"] = 24, ["Name"] = "Note", ["AP"] = new Dict { ["N"] = icon }
                };
                if (note.Subject != null) dict["Subj"] = Label(note.Subject);
                Reference added;
                if (reusable.TryDequeue(out var number))
                {
                    added = number;
                    plan.Reused.Add(number,dict);
                }
                else added = plan.Add(dict);
                if (note.ReplyTo is int index)
                {
                    if (layout!.Group(index)) index = layout.Root(index);
                    if ((uint)index >= (uint)prior.Length ||
                        layout.Item(index) is not { } target || !PdfFile.IsMarkup(file.Resolve(target.Get("Subtype"))) ||
                        layout.IsBroken(index))
                        throw new ArgumentException("Expected an existing same-page comment.",nameof(edits));
                    var original = Address(index);
                    if (prior[index] is Reference) targets.Add(original);
                    var parent = original;
                    if (note.State is string state)
                    {
                        if (file.Resolve(target.Get("State")) != null)
                            throw new ArgumentException("Specify the original comment for a state change.",nameof(edits));
                        string model = state switch
                        {
                            "Marked" or "Unmarked" => "Marked",
                            "Accepted" or "Rejected" or "Cancelled" or "Completed" or "None" => "Review",
                            _ => throw new ArgumentException("Invalid note review state.",nameof(edits))
                        };
                        var key = (original,note.Author,model);
                        if (!tails.TryGetValue(key,out parent))
                        {
                            parent = original;
                            while (changes.TryGetValue((parent,note.Author,model),out var later))
                            {
                                if (--walks < 0 || !indices.TryGetValue(later,out int at) || layout.IsBroken(at) ||
                                    file.Name(layout.Item(at)?.Get("Subtype")) != "Text")
                                    throw new InvalidDataException("Invalid review history.");
                                parent = later;
                                if (prior[at] is Reference) targets.Add(later);
                            }
                        }
                        dict["State"] = PdfFile.TextBytes(state);
                        dict["StateModel"] = PdfFile.TextBytes(model);
                        tails[key] = added;
                    }
                    dict["IRT"] = parent;
                    dict["RT"] = "R";
                }
                else if (note.State != null)
                    throw new ArgumentException("A state change requires a reply target.",nameof(edits));
                next.Add(added);
                // A change of state says nothing on the page.
                if (note.State == null) created.Add((note.Page,added,dict.Get("IRT") as Reference?));
            }

            lists.Add(page,next.ToArray());
        }
        if (targets.Count == 0) return;
        // A missing P entry is legal. Check the actual owner even then.
        int visits = 2_000_000;
        var seen = new HashSet<Reference>();
        foreach (var page in pages)
        {
            token.ThrowIfCancellationRequested();
            foreach (var item in file.Array(page.Page.Get("Annots")))
            {
                if (--visits < 0) throw new InvalidDataException("PDF annotation ownership limit.");
                if (item is Reference r && targets.Contains(r) && !seen.Add(r))
                    throw new InvalidDataException("Reply target occurs on more than one page.");
            }
        }
    }
}
