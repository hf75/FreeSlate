using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Change a plain Text annotation in a new revision. Page is one-based.
/// Index identifies the zero-based Annots slot in the original revision.
/// A grouped slot selects its primary Text note. Replacement changes the
/// shared contents. Deletion removes the entire group and attached popups.
/// Specify either replacement Contents or Delete. ExpectedName optionally
/// guards against editing a different NM identifier. Deleted content is
/// recoverable in the original bytes of the incremental copy.</summary>
public sealed record PdfNoteChange(int Page,int Index = -1,string? Contents=null,bool Delete=false,string? ExpectedName=null)
{
    /// <summary>Encoding of Contents, before any file encryption.</summary>
    public PdfTextEncoding ContentEncoding { get; init; }
    /// <summary>UTF-16 offsets in Contents before line break normalization.</summary>
    public IReadOnlyList<PdfTextLanguageRange>? ContentLanguages { get; init; }
}

public sealed partial class PdfDocument
{
    void BuildNoteRevision(ObjectPlan plan,IReadOnlyList<PdfNoteEdit> additions,IReadOnlyList<PdfNoteChange> changes,
        DateTime utc,CancellationToken token,string edition)
    {
        if ((long)additions.Count+changes.Count>100000 || changes.Any(c=>c==null))
            throw new ArgumentException("Expected a bounded list of note edits.",nameof(changes));
        if (additions.Count!=0) CheckNotePermission("Annots.Create",edition);
        if (changes.Any(c=>!c.Delete)) CheckNotePermission("Annots.Modify",edition);
        if (changes.Any(c=>c.Delete)) CheckNotePermission("Annots.Delete",edition);
        var lists = new Dictionary<Dict,object?[]>();
        var removed = new HashSet<Reference>();
        var targets = new HashSet<Reference>();
        byte[] date=InfoStamp(utc);
        int budget=32000000, remaining=500000;
        var created=new List<(int,Reference,Reference?)>();
        if (additions.Count!=0)
            AddNotes(plan,additions,utc,token,edition,lists,ProtectedHistory ? new() : file.ReusableNoteNumbers(additions.Count,token),created);
        foreach (var group in changes.GroupBy(c=>c.Page))
        {
            token.ThrowIfCancellationRequested();
            var owner=Page(group.Key).Page;
            if (owner.Get("Type") is not "Page" || file.Resolve(owner.Get("Annots")) is not object?[] before ||
                (remaining-=before.Length)<0)
                throw new InvalidDataException("Expected a bounded page annotation list.");
            var next=lists.GetValueOrDefault(owner) ?? before.ToArray();
            var indices=new HashSet<int>();
            var deleted=new HashSet<int>();
            var positions=new Dictionary<Reference,int>();
            for (int i=0;i<before.Length;i++)
            {
                if (before[i] is Reference r && !positions.TryAdd(r,i) ||
                    ProtectedHistory && before[i] is not Reference ||
                    file.Dictionary(before[i]) is not { Stream:null } item ||
                    file.Resolve(item.Get("P"))!=null && file.Dictionary(item.Get("P"))!=owner)
                    throw new InvalidDataException("Ambiguous page annotation.");
                if (before[i] is not Reference) lists[owner]=next;
                if (file.Name(item.Get("Subtype"))=="TrapNet")
                    throw new NotSupportedException("Changing this annotation array would invalidate a trap network.");
            }
            var layout=file.Threads(owner);
            foreach (var request in group)
            {
                token.ThrowIfCancellationRequested();
                int slot=request.Index;
                if ((uint)slot>=before.Length || (request.Contents!=null)==request.Delete ||
                    request.Delete && (request.ContentEncoding!=PdfTextEncoding.Automatic || request.ContentLanguages!=null))
                    throw new ArgumentException("Provide one replacement or deletion for an existing annotation slot.",nameof(changes));
                var selected=file.Dictionary(before[slot])!;
                if (request.ExpectedName is string expected && (file.Resolve(selected.Get("NM")) is not byte[] name ||
                    !String.Equals(expected,file.Text(name),StringComparison.Ordinal)))
                    throw new InvalidOperationException("The selected note identifier has changed.");
                if (file.Resolve(selected.Get("RT")) is "Group")
                {
                    if (!layout.Group(slot) || layout.IsBroken(slot))
                        throw new InvalidDataException("A grouped note requires an unambiguous primary annotation.");
                    slot=layout.Root(slot);
                }
                var note=file.Dictionary(before[slot])!;
                if (file.Name(note.Get("Subtype"))!="Text" || file.Resolve(note.Get("State"))!=null ||
                    file.Resolve(note.Get("StateModel"))!=null)
                    throw new NotSupportedException("Expected a text note, not a review-state marker.");
                if (!indices.Add(slot))
                    throw new ArgumentException("Only one change per annotation group is allowed.",nameof(changes));

                // 12.5.6.2. The primary owns Contents and M. Check every
                // affected annotation before saving, even on a member edit.
                Affect(slot,note);
                foreach (int child in layout.Members(slot))
                {
                    token.ThrowIfCancellationRequested();
                    var member=file.Dictionary(before[child])!;
                    if (file.Resolve(member.Get("State"))!=null || file.Resolve(member.Get("StateModel"))!=null)
                        throw new InvalidDataException("A state change cannot be a group member.");
                    Affect(child,member);
                }

                void Affect(int at,Dict item)
                {
                    CheckFlags(item,request.Delete);
                    if (before[at] is Reference address)
                    {
                        if (!targets.Add(address)) throw new InvalidDataException("Repeated note target.");
                    }
                    else if (ProtectedHistory) throw new NotSupportedException("The signed note must be an indirect object.");
                    if (!request.Delete) return;
                    deleted.Add(at);
                    if (file.Resolve(item.Get("Popup"))==null) return;
                    if (item.Get("Popup") is not Reference r || !positions.TryGetValue(r,out int child) ||
                        file.Dictionary(r) is not { } box || file.Name(box.Get("Subtype"))!="Popup" ||
                        file.Resolve(box.Get("Parent")) is { } parent && parent!=item ||
                        !deleted.Add(child) || !targets.Add(r))
                        throw new InvalidDataException("Ambiguous attached popup.");
                    CheckFlags(box,true);
                }
                if (request.Delete) continue;
                string text=request.Contents!;
                if (text.Length>budget || text.Any(c=>char.IsControl(c) && c is not ('\t' or '\r' or '\n')))
                    throw new ArgumentException("Invalid note contents.",nameof(changes));
                byte[] contents=PdfTextString.EncodeCore(text,request.ContentEncoding,edition,request.ContentLanguages,true);
                if ((budget-=contents.Length)<0 || edition!="2.0" && contents.Length>32767)
                    throw new InvalidDataException("PDF note text limit.");
                var patch=before[slot] is Reference ? plan.Patch(note) : ObjectPlan.Copy(note);
                patch["Contents"]=contents;
                patch["M"]=date;
                // Plain text takes the place of any older rich content.
                // Keep NM, author, creation date, icon and all private keys.
                if (note.Get("RC")!=null) patch["RC"]=null;
                if (before[slot] is not Reference)
                {
                    patch.Remove("RC");
                    // A simultaneous reply may already point at the new
                    // object. Preserve that address when changing the body.
                    if (next[slot] is Reference promoted)
                    {
                        int at=promoted.Id-plan.First;
                        if ((uint)at>=plan.Added.Count || !ReferenceEquals(plan.Added[at],note))
                            throw new InvalidDataException("Ambiguous promoted annotation.");
                        plan.Added[at]=patch;
                    }
                    else next[slot]=plan.Add(patch);
                    lists[owner]=next;
                }
            }
            if (deleted.Count==0) continue;
            foreach (int slot in deleted)
                if (next[slot] is Reference id)
                {
                    if (id.Id>=plan.First)
                        throw new InvalidOperationException("A new reply still targets the deleted note.");
                    removed.Add(id);
                }
            lists[owner]=next.Where((_,i)=>!deleted.Contains(i)).ToArray();
        }
        if (targets.Count!=0 || removed.Count!=0)
        {
            var seen=new HashSet<Reference>();
            int visits=2000000;
            foreach (var page in pages)
            {
                token.ThrowIfCancellationRequested();
                foreach (var raw in file.Array(page.Page.Get("Annots")))
                {
                    if (--visits<0) throw new InvalidDataException("PDF note ownership limit.");
                    if (raw is Reference r)
                    {
                        if (targets.Contains(r) && !seen.Add(r)) throw new InvalidDataException("Shared note target.");
                        if (removed.Contains(r)) continue;
                    }
                    if (removed.Count!=0 && file.Dictionary(raw) is { } item) CheckDependents(item);
                }
            }
            foreach (var note in plan.Added.OfType<Dict>().Concat(plan.Reused.Values)) CheckDependents(note);
        }
        // 7.7.3.3 requires an array of references in both editions.
        // Leave unedited pages, shared old arrays and existing targets alone.
        foreach (var entries in lists.Values)
        {
            token.ThrowIfCancellationRequested();
            for (int i=0;i<entries.Length;i++)
                if (entries[i] is Dict { Stream:null } inline) entries[i]=plan.Add(inline);
        }
        TagAnnotations(plan,created,removed);
        file.SaveNoteLists(plan,lists,removed,token);
        foreach (var page in lists.Keys)
        {
            if (page.Get("LastModified")==null && page.Get("PieceInfo")==null) continue;
            if (ProtectedHistory) throw new NotSupportedException("A page timestamp would change the signed page.");
            plan.Patch(page)["LastModified"]=date;
        }

        void CheckFlags(Dict note,bool delete)
        {
            if (file.Resolve(note.Get("F")) is not { } raw) return;
            if (!file.IntegerValue(raw) || ((int)(double)raw & (64|(delete ? 128 : 512)))!=0)
                throw new UnauthorizedAccessException("The annotation flags prohibit this change.");
        }

        void CheckDependents(Dict item)
        {
            if (item.Get("IRT") is Reference parent && removed.Contains(parent) ||
                item.Get("Parent") is Reference popup && removed.Contains(popup))
                throw new InvalidOperationException("A retained reply or popup still targets the deleted note.");
        }
    }
}
