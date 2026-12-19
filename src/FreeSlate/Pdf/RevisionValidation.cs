using System.Security.Cryptography.X509Certificates;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    readonly HashSet<int> revised = [], supplementalIds = [];

    // Retain addresses, never a chain of full readers and decoded streams.
    sealed record PreviousFile(Dictionary<int, Address> Entries, HashSet<string> Keys,
        int Length, byte[]? Permanent, bool IndirectId);

    PreviousFile PreviousState()
    {
        var section = sectionDictionaries[Revisions[^1].CrossReferenceOffset];
        var keys = new HashSet<string>(section.Keys, StringComparer.Ordinal);
        // These describe the representation of one section, not the document.
        keys.ExceptWith(["Size","Root","Prev","Info","ID","Encrypt","XRefStm","AuthCode"]);
        if (section.Stream != null)
            keys.ExceptWith(["Type","Index","W","Length","Filter","DecodeParms","DL"]);
        var ids = Array(trailer.Get("ID"));
        return new(index, keys, data.Length, ids.Length == 2 ? Resolve(ids[0]) as byte[] : null,
            trailer.Get("ID") is Reference || ids.FirstOrDefault() is Reference);
    }

    void CheckTransition(PreviousFile old, PdfRevision save, CancellationToken token)
    {
        if (!sectionDictionaries.TryGetValue(save.CrossReferenceOffset, out var trailerNow)) return;
        var report = diagnostics!;
        if (!old.Keys.IsSubsetOf(trailerNow.Keys))
            report.Add("7.5.6", "RevisionTrailerEntry", "An incremental trailer omitted an entry from the prior trailer.",
                offset:save.CrossReferenceOffset);
        var ids = Array(trailerNow.Get("ID"));
        // Pairs of direct IDs have already been compared in CheckRevision.
        if (old.Permanent != null && ids.Length == 2 &&
            (old.IndirectId || trailerNow.Get("ID") is Reference || ids[0] is Reference) &&
            Resolve(ids[0]) is byte[] id && !old.Permanent.AsSpan().SequenceEqual(id))
            report.Add("14.4","FileIdMismatch","The permanent file identifier changed across revisions.",
                offset:save.CrossReferenceOffset);

        var saved = report.ObjectNumber;
        try
        {
            foreach (int number in revised)
            {
                token.ThrowIfCancellationRequested();
                var current = index[number];
                report.ObjectNumber = number;
                void Error(string code, string issue) =>
                    report.Add("7.5.6", code, issue, offset:save.CrossReferenceOffset);

                bool live = current.Offset >= 0;
                bool existed = old.Entries.TryGetValue(number, out var prior);
                bool compatibility = supplementalIds.Contains(number);
                // Object zero is the free-list head, not an object. A hybrid
                // pointer into a pre-existing stream does not append another
                // definition of the entries already in that compatibility view.
                if (number == 0 || compatibility && save.SupplementalOffset < old.Length &&
                    existed && (prior == current || prior is { Offset: < 0, Generation:65535 } && current.Generation == 0))
                    continue;
                if (live && current.Container == 0 && current.Offset < old.Length && (!existed || current != prior))
                    Error("RevisionObjectLocation", "A replacement or new definition must be in the appended bytes.");
                if (!existed)
                {
                    if (live && current.Generation != 0)
                        Error("RevisionGeneration", "A new object number must begin at generation zero.");
                    continue;
                }
                if (prior.Generation < 0 || current.Generation < 0) continue;
                if (current == prior)
                {
                    // A compressed member can be replaced at the same slot by
                    // replacing the containing object stream in this update.
                    if (current.Container == 0 || !revised.Contains(current.Container) ||
                        index.GetValueOrDefault(current.Container).Offset < old.Length)
                        Error("RevisionUnchanged", "The update repeats an unchanged cross-reference entry.");
                    continue;
                }
                // 7.5.8.4 explicitly permits a compatibility table to hide
                // objects behind retired free placeholders. A supplemental
                // stream can expose those at generation zero.
                if (prior is { Offset: < 0, Generation:65535 } && live && current.Generation == 0 &&
                    compatibility) continue;
                if (prior.Offset < 0 && live && (current.Container != 0 ||
                    Resolve(new Reference(number,current.Generation)) is Dict { Stream:not null } d &&
                    Name(d.Get("Type")) == "ObjStm"))
                    report.Add("7.5.7","ObjectStreamReuse","New object streams and their members cannot take numbers from the free list.",
                        offset:save.CrossReferenceOffset);
                if (prior.Offset < 0 && live && prior.Generation == 65535)
                    Error("RevisionRetired", "An object number retired at generation 65535 cannot be reused.");
                else if (current.Generation != (prior.Offset >= 0 && !live ? prior.Generation + 1 : prior.Generation))
                    Error("RevisionGeneration", "Generation must advance once on deletion and be retained on replacement or reuse.");
            }
        }
        finally { report.ObjectNumber = saved; }
    }

    // Some writers emit a classic fallback first, then a short update
    // pointing back to an already stored supplemental index. Its hidden
    // objects have only free placeholders in the classic fallback. Account
    // for the physical intervals proven by the supplemental reader without
    // making those objects visible to the fallback's catalog or page tree.
    void NoteHybridFallback(PdfFile prefix, PdfRevision following, CancellationToken token)
    {
        if (physical == null || following.SupplementalOffset is not int at || at >= prefix.data.Length ||
            !sectionDictionaries.TryGetValue(at, out var stream) || stream.Stream == null) return;
        foreach (var (begin, item) in physical)
        {
            token.ThrowIfCancellationRequested();
            if (item.Object is not { Generation:0 } reference || item.Unreadable || item.End > prefix.data.Length ||
                !prefix.index.TryGetValue(reference.Id, out var placeholder) ||
                placeholder is not { Offset: < 0, Generation:65535 } ||
                !index.TryGetValue(reference.Id, out var live) || live != new Address(begin,0)) continue;
            prefix.NoteObjectRange(begin,item.End,reference);
        }
    }

    // Re-open each prefix under its own header, catalog and security settings.
    // Validate its index, object syntax and trees, without interpreting old page
    // programs. Limits apply cumulatively, including repeated object streams.
    internal void CheckVersionChain(string? password, X509Certificate2? recipient, CancellationToken token)
    {
        if (Revisions.Count < 2) return;
        long bytes = Limit, objects = 2_000_000, decoded = 512L * 1024 * 1024;
        int available = PdfDiagnostics.IssueCapacity;
        string? highest = null;
        PreviousFile? prior = null;
        var outer = diagnostics!;
        foreach (var save in Revisions)
        {
            token.ThrowIfCancellationRequested();
            string? version = null;
            if (save.Number == Revisions.Count)
            {
                version = Version;
                if (prior != null) CheckTransition(prior, save, token);
            }
            else
            {
                var history = new PdfDiagnostics { Cancellation=token };
                PreviousFile? next = null;
                if (save.ByteLength is not int length || length > bytes || objects <= 0 || decoded <= 0)
                    history.Add("7.5.6","HistoricalCatalog","Missing boundary or insufficient remaining inspection budget.","Limitation");
                else
                {
                    bytes -= length;
                    try
                    {
                        var prefix = new PdfFile(RevisionBytes(save.Number).ToArray(), password, recipient,
                            diagnostics:history, verifyPriorMacs:false);
                        if (prefix.Revisions.Count != save.Number || prefix.Revisions[^1].ByteLength != length)
                            history.Add("7.5.6","HistoricalCatalog","Earlier index does not reproduce this prefix.","Limitation");
                        else
                        {
                            version = prefix.Version;
                            objects -= prefix.index.Count;
                            decoded -= 512L * 1024 * 1024 - prefix.remaining;
                            if (objects < 0 || decoded < 0)
                                history.Add("7.5.6","HistoricalCatalog","Earlier object or decode budget exhausted.","Limitation");
                            else
                            {
                                prefix.remaining = decoded;
                                try
                                {
                                    if (prior != null) prefix.CheckTransition(prior, save, token);
                                    NoteHybridFallback(prefix, Revisions[save.Number], token);
                                    prefix.CheckPageTree();
                                    prefix.CheckIndexedObjects(token);
                                    prefix.CheckLookupTrees(token);
                                    if (prefix.classicRows!=null && prefix.Version!="2.0") prefix.CheckEditions(token);
                                    next = prefix.PreviousState();
                                }
                                finally { decoded = prefix.remaining; }
                            }
                        }
                    }
                    catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
                    {
                        history.Failure(ex);
                        history.Add("7.5.6","HistoricalCatalog","Cannot finish checking this earlier save.","Limitation");
                    }
                }
                prior = next;
                var result = history.Report();
                var issues = result.Issues.Take(available).ToArray();
                var record = new PdfHistoricalFileReport(save.Number, save.ByteLength, result.HeaderVersion,
                    result.EffectiveVersion, result.ObjectsExamined, result.Recovered,
                    result.OmittedIssues + result.Issues.Count - issues.Length, issues);
                outer.History.Add(record);
                available -= issues.Length;
                // Keep historical page, catalog and annotation semantics in the
                // per-prefix report. A later update may legitimately repair them.
                // Trailer syntax includes the developer-key prohibition in E.1.
                if (result.Issues.Any(i=>i.Severity=="Error" && (i.Clause=="7" ||
                    i.Clause.StartsWith("7.2",StringComparison.Ordinal) || i.Clause.StartsWith("7.3",StringComparison.Ordinal) ||
                    i.Clause.StartsWith("7.5",StringComparison.Ordinal) || i.Code is "FileIdMismatch" or "DeveloperTrailerKey")))
                    outer.Add("7.5.6","PriorFileSyntax",$"File structure violation in revision {save.Number}.",
                        offset:save.CrossReferenceOffset);
                if (!record.Completed)
                    outer.Add("7.5.6","HistoricalCatalog",$"Inspection of revision {save.Number} was incomplete.",
                        "Limitation",save.CrossReferenceOffset);
            }
            if (version == null || !IsVersion(version)) continue;
            if (string.CompareOrdinal(version, highest) < 0)
                outer.Add("7.5.6", "RevisionVersion", $"Revision {save.Number} reduced the effective PDF version from {highest} to {version}.", offset: save.CrossReferenceOffset);
            else highest = version;
        }
    }
}
