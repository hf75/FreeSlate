using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One semantic difference in an incremental save. Object number and
/// field name refer to the changed item. Restrictions name the earlier transforms
/// that prohibit this change. A missing restriction does not grant file access.</summary>
public sealed record PdfSignedChange(int Revision, string Kind, int? ObjectNumber, string? Field,
    IReadOnlyList<PdfSignatureTransform> Restrictions)
{
    public bool Permitted => Restrictions.Count == 0;
}

/// <summary>Comparison of consecutive saves under the original signed transforms.
/// Integrity is checked separately from certificate trust and revocation.</summary>
public sealed record PdfSignatureChangeReport(string Status, int RevisionCount,
    IReadOnlyList<PdfSignatureTransform> Transforms, IReadOnlyList<PdfSignedChange> Changes,
    IReadOnlyList<string> Findings);

public sealed partial class PdfDocument
{
    static bool TransformAllows(PdfSignatureTransform rule, string kind, string? name, bool modern, bool renewalOnly = true)
    {
        if (kind == "Signature.Removed") return false;
        if (rule.Method == "UR") return rule.AllowsUsage(kind);
        // A DocMDP always detects changes. Perms additionally requests
        // preventive enforcement when editing the current file.
        if (!rule.Enforced && rule.Method != "DocMDP") return true;
        if (name != null && rule.Locks(name) && kind != "Form.Lock") return false;
        if (rule.PermissionLevel is not int p) return true;
        return kind switch
        {
            "DSS" => modern && renewalOnly,
            "DocumentTimestamp" => modern && (renewalOnly || p >= 2),
            "Form.FillIn" or "Form.SpawnTemplate" or "Signature.Modify" or "Form.Lock" => p >= 2,
            "Annots.Create" or "Annots.Modify" or "Annots.Delete" => p == 3,
            _ => false
        };
    }

    static void CompareStates(SignedState a, SignedState b, Action<string,int?,string?> report)
    {
        bool modified = false, renewalOnly = true;
        void Change(string kind, int? id, string? name)
        {
            modified = true;
            renewalOnly &= kind is "DSS" or "DocumentTimestamp";
            report(kind, id, name);
        }
        if (a.Protected != b.Protected) Change("Document", null, null);
        foreach (var (digest, field) in a.Signatures)
            if (!b.Signatures.ContainsKey(digest)) Change("Signature.Removed", null, field);
        if (a.Dss != b.Dss)
            Change(b.ValidDss && a.Evidence.IsSubsetOf(b.Evidence) ? "DSS" : "DSS.Invalid", null, null);
        foreach (var (id, value) in a.Containers)
            if (b.Containers.GetValueOrDefault(id) != value) Change("PageTree", id, null);

        var old = a.Pages.ToDictionary(p => p.Id);
        var retained = b.Pages.Where(p => old.ContainsKey(p.Id)).Select(p => p.Id);
        bool ordered = retained.SequenceEqual(a.Pages.Select(p => p.Id));
        if (!ordered || a.Containers.Count != b.Containers.Count) Change("PageTree", null, null);
        foreach (var page in b.Pages)
        {
            if (!old.TryGetValue(page.Id, out var previous))
            {
                Change(ordered && a.Templates.Contains(page.Spawn) ? "Form.SpawnTemplate" : "Page.Add", page.Id, null);
                continue;
            }
            if (page.Value != previous.Value) Change("Page", page.Id, null);
            var prior = previous.Annotations.ToHashSet();
            var active = page.Annotations.ToHashSet();
            if (!previous.Annotations.Where(active.Contains).SequenceEqual(page.Annotations.Where(prior.Contains)))
                Change("Annots.Modify", page.Id, null);
        }
        foreach (var (id, item) in b.Annotations)
        {
            if (!a.Annotations.TryGetValue(id, out var prior)) Change("Annots.Create", id, null);
            else if (item != prior) Change("Annots.Modify", id, null);
        }
        foreach (var id in a.Annotations.Keys.Except(b.Annotations.Keys)) Change("Annots.Delete", id, null);

        bool signing = b.Signatures.Keys.Except(a.Signatures.Keys).Any();
        var oldFields = a.FieldRoots.ToHashSet();
        var newFields = b.FieldRoots.ToHashSet();
        if (!a.FieldRoots.Where(newFields.Contains).SequenceEqual(b.FieldRoots.Where(oldFields.Contains)))
            Change("Form.Order", null, null);
        if (a.Form != b.Form || a.SignatureFlags != b.SignatureFlags &&
            (!signing || (b.SignatureFlags & ~3) != 0 || (b.SignatureFlags & a.SignatureFlags) != a.SignatureFlags))
            Change("Form.Structure", null, null);
        foreach (var (name, entry) in b.Fields)
        {
            string sign = entry.IsTimestamp ? "DocumentTimestamp" : "Signature.Modify";
            if (!a.Fields.TryGetValue(name, out var prior))
            {
                Change(entry.SafeAddition ? sign : "Form.Add", entry.Id, name);
                continue;
            }
            if (entry.Structure != prior.Structure || entry.Id != prior.Id ||
                entry.Terminal != prior.Terminal || entry.IsSignature != prior.IsSignature)
                Change("Form.Structure", entry.Id, name);
            if (entry.ReadOnly != prior.ReadOnly)
                Change(entry.ReadOnly && signing ? "Form.Lock" : "Form.Structure", entry.Id, name);
            if (entry.Value != prior.Value)
            {
                string kind = entry.IsSignature
                    ? entry.SafeAddition && !prior.Signed && !prior.ReadOnly ? sign : "Signature.InvalidChange"
                    : prior.CanFill ? "Form.FillIn" : "Form.Structure";
                Change(kind, entry.Id, name);
            }
            else if (entry.Appearance != prior.Appearance)
                Change("Form.Appearance", entry.Id, name);
        }
        foreach (var name in a.Fields.Keys.Except(b.Fields.Keys))
            Change("Form.Delete", a.Fields[name].Id, name);
        foreach (var (key, value) in b.Attachments)
        {
            if (!a.Attachments.TryGetValue(key, out var prior)) Change("EF.Create", null, null);
            else if (value != prior) Change("EF.Modify", null, null);
        }
        foreach (var key in a.Attachments.Keys.Except(b.Attachments.Keys)) Change("EF.Delete", null, null);
        foreach (var (id, digest) in b.Orphans)
            if (a.Orphans.GetValueOrDefault(id) != digest) Change("Unreferenced", id, null);
        // Modification timestamps and appearance regeneration are auxiliary
        // changes only when accompanied by an actual operation.
        if (a.Metadata != b.Metadata && (!modified || renewalOnly)) Change("Metadata", null, null);
    }

    /// <summary>Reopen verified byte prefixes using the supplied credentials.
    /// Rules are read when signed, before examining any newer revision.
    /// Transient changes remain visible even after a later undo.</summary>
    public PdfSignatureChangeReport CheckSignatureChanges(string? password = null, X509Certificate2? recipient = null,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        cancellationToken.ThrowIfCancellationRequested();
        if (checkedChanges != null) return checkedChanges;
        List<PdfSignedChange> changes = [];
        List<PdfSignatureTransform> rules = [];
        List<(PdfSignatureTransform Rule, bool Modern)> active = [];
        HashSet<string> findings = [];
        int total = Revisions.Count;
        bool signed = false, forbidden = false;
        int checks = 1_000_000;
        var budget = new SnapshotBudget(cancellationToken);
        PdfSignatureChangeReport Report(string status) => new(status, total, rules.AsReadOnly(), changes.AsReadOnly(),
            findings.Order(StringComparer.Ordinal).ToList().AsReadOnly());
        if (total is 0 or > 128 || Revisions.Any(r => !r.ByteLength.HasValue) ||
            Revisions[^1].ByteLength != file.Source.Length || Revisions.Sum(r => (long)r.ByteLength!.Value) > 512L << 20)
        {
            findings.Add("UnverifiedOrExcessiveHistory");
            return Report("NotVerified");
        }
        try
        {
            SignedState? previous = null;
            HashSet<(int,string)> originals = [];
            for (int revision = 1; revision <= total; revision++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                using var prefix = revision == total ? null :
                    new PdfDocument(new PdfFile(file.RevisionBytes(revision).ToArray(), password, recipient));
                var current = prefix ?? this;
                if (current.Revisions.Count != revision || current.Revisions[^1].ByteLength != Revisions[revision - 1].ByteLength)
                {
                    findings.Add("InconsistentRevision");
                    break;
                }
                if (prefix != null && file.Diagnostics is { } report)
                    prefix.CheckAppliedSeeds(report,cancellationToken);
                var controls = current.DeclaredRestrictions;
                if (current.Signatures.Count > 256)
                    throw new InvalidDataException("Signature inventory limit.");
                if (previous != null || current.Signatures.Count > 0 && revision < total)
                {
                    var updated = new SnapshotReader(current, budget).Read();
                    if (previous != null)
                    {
                        // Table 257 and EC3 #131 exempt only incremental
                        // saves dedicated to validation data and timestamps.
                        List<(string Kind, int? Number, string? Field)> pending = [];
                        CompareStates(previous, updated, (kind, number, field) =>
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (pending.Count + changes.Count >= 100_000)
                                throw new InvalidDataException("Signature change limit.");
                            pending.Add((kind, number, field));
                        });
                        bool renewalOnly = pending.All(x => x.Kind is "DSS" or "DocumentTimestamp");
                        foreach (var entry in pending) Add(entry.Kind, entry.Number, entry.Field, renewalOnly);
                    }
                    previous = updated;
                }
                findings.UnionWith(controls.Findings);
                int added = 0;
                foreach (var signature in current.Signatures)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    signed = true;
                    if (signature.Integrity != "Match" || signature.CoveredRevision is not int covered)
                    {
                        findings.Add("UnverifiedSignature");
                        continue;
                    }
                    if (covered == revision)
                    {
                        if (++added > 1 || !originals.Add((covered, signature.Field))) findings.Add("DuplicateSignature");
                    }
                    else if (!originals.Contains((covered, signature.Field))) findings.Add("MissingOriginalSignature");
                }
                foreach (var rule in controls.Transforms)
                {
                    if (rule.Revision != revision || current.Signatures[rule.SignatureIndex].Integrity != "Match") continue;
                    rules.Add(rule);
                    active.Add((rule, current.Version == "2.0"));
                }

                void Add(string kind, int? number, string? name, bool renewalOnly)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (changes.Count >= 100_000 || (checks -= active.Count) < 0)
                        throw new InvalidDataException("Signature change limit.");
                    var rejected = active.Where(a => !TransformAllows(a.Rule, kind, name, a.Modern, renewalOnly))
                        .Select(a => a.Rule).ToList().AsReadOnly();
                    if (rejected.Count > 0) forbidden = true;
                    if (kind == "Signature.Removed") findings.Add("SignatureRemoved");
                    changes.Add(new(revision, kind, number, name, rejected));
                }
            }
        }
        catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
        {
            findings.Add(ex is UnauthorizedAccessException or System.Security.Cryptography.CryptographicException
                ? "RevisionCredentials" : "InconclusiveRevision");
        }
        return Report(forbidden ? "Forbidden" : findings.Count > 0 ? "NotVerified" :
            !signed ? "Unsigned" : changes.Count == 0 ? "Unchanged" : rules.Count == 0 ? "Unrestricted" : "Permitted");
    }

    void ValidateSignedChanges(PdfDiagnostics report, string? password, X509Certificate2? recipient, CancellationToken token)
    {
        if (!HasPossibleSignedHistory) return;
        var review = CheckSignatureChanges(password, recipient, token);
        if (review.Status == "Forbidden")
            foreach (var change in review.Changes.Where(c => !c.Permitted))
                report.Add("12.8.2", "SignatureChangeForbidden",
                    $"Revision {change.Revision} violates a signature transform ({change.Kind}).");
        if (review.Findings.Contains("SignatureRemoved"))
            report.Add("12.8", "SignatureRemoved", "A later revision removed or changed an earlier signature.");
        if (review.Status == "NotVerified")
            report.Add("12.8.2", "SignatureChangesNotVerified", "Could not verify the complete signed history.", "Limitation");
    }
}
