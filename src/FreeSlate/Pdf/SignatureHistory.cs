using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One signature as found in its original incremental save. A covering
/// document timestamp binds that save and the evidence available at renewal.</summary>
public sealed record PdfArchivedSignature(int Revision, int? TimestampRevision, bool PresentInCurrentFile,
    string Status, IReadOnlyList<string> Findings, PdfSignatureChain Verification);

/// <summary>Offline document timestamp chain. Status concerns the evidence and exact
/// prefixes only. Signature transform restrictions have a separate evaluation.</summary>
public sealed record PdfSignatureHistory(string Status, int RevisionCount, int? LastTimestampRevision,
    IReadOnlyList<PdfArchivedSignature> Signatures, IReadOnlyList<string> Findings);

public sealed partial class PdfDocument
{
    /// <summary>ISO 32000-2 12.8.4–5. Verify the newest document timestamp at the caller's
    /// instant, then work back through independently reopened revisions. Only a verified
    /// timestamp with complete certificate status evidence can advance the proof to an
    /// earlier instant. Supply credentials again for independently encrypted snapshots.</summary>
    public PdfSignatureHistory VerifySignatureHistory(IEnumerable<X509Certificate2> trustAnchors,
        DateTimeOffset verificationTime, IEnumerable<X509Certificate2>? intermediates = null,
        IEnumerable<ReadOnlyMemory<byte>>? crls = null, PdfSignaturePolicy? verificationPolicy = null,
        string? password = null, X509Certificate2? recipient = null, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        ArgumentNullException.ThrowIfNull(trustAnchors);
        cancellationToken.ThrowIfCancellationRequested();
        var roots = trustAnchors.Take(129).ToArray();
        if (roots.Length is 0 or > 128) throw new ArgumentException("Supply 1 to 128 trust anchors.");
        var issuers = intermediates?.Take(129).ToArray() ?? [];
        var lists = crls?.Take(129).ToArray() ?? [];
        var requested = (verificationPolicy ?? new()).Snapshot();
        var rules = requested with { UseEmbeddedEvidence = true, OcspResponses = requested.OcspResponses.Take(257).ToArray() };
        List<PdfArchivedSignature> items = [];
        HashSet<string> findings = [];
        int? last = null, covering = null;
        long remaining = 512L << 20;
        var at = verificationTime.ToUniversalTime();
        if (Revisions.Count is 0 or > 128 || Revisions.Any(r => !r.ByteLength.HasValue) ||
            Revisions[^1].ByteLength != file.Source.Length)
            return new("Incomplete", Revisions.Count, null, [], ["UnverifiedOrExcessiveHistory"]);
        if (Revisions.Sum(r => (long)r.ByteLength!.Value) > remaining)
            return new("Incomplete", Revisions.Count, null, [], ["RevisionBudget"]);

        static string Identity(PdfDocument doc, int index) =>
            doc.signatures[index].Get("Contents") is byte[] contents
                ? $"{doc.Signatures[index].SignedLength}/{Convert.ToHexString(SHA256.HashData(contents))}" : "";
        static Dictionary<string, int> Index(PdfDocument doc)
        {
            Dictionary<string, int> result = [];
            if (doc.Signatures.Count > 256) throw new InvalidDataException("Signature inventory limit.");
            for (int i = 0; i < doc.Signatures.Count; i++)
            {
                var id = Identity(doc, i);
                if (!result.TryAdd(id, i)) result[id] = -1;
            }
            return result;
        }
        // Each earlier signature must be the same object of authentication
        // in the original save and the prefix covered by the renewal timestamp.
        var current = Index(this);
        var discovered = new HashSet<string>();
        var coveringIndex = current;
        var paths = VerifySignatureChains(roots, at, issuers, lists, rules, cancellationToken);
        PdfSignature? enclosing = null;
        for (int revision = Revisions.Count; revision > 0; revision--)
        {
            cancellationToken.ThrowIfCancellationRequested();
            using var earlier = revision == Revisions.Count ? null :
                new PdfDocument(new PdfFile(file.RevisionBytes(revision).ToArray(), password, recipient));
            var original = earlier ?? this;
            if (original.Revisions.Count != revision || original.Revisions[^1].ByteLength != Revisions[revision - 1].ByteLength)
            {
                findings.Add("InconsistentRevision");
                break;
            }
            int count = 0;
            DateTimeOffset? previousTime = null;
            PdfSignature? previousStamp = null;
            var originalIndex = Index(original);
            for (int i = 0; i < original.Signatures.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var signature = original.Signatures[i];
                var id = Identity(original, i);
                if (signature.CoveredRevision != revision)
                {
                    if (signature.CoveredRevision == null) findings.Add("UnverifiedSignatureRange");
                    continue;
                }
                List<string> failures = [];
                if (++count > 1 || !discovered.Add(id) || originalIndex[id] < 0) failures.Add("DuplicateSignature");
                bool retained = current.GetValueOrDefault(id, -1) >= 0;
                if (!retained) failures.Add("SignatureRemoved");
                int selected = coveringIndex.GetValueOrDefault(id, -1);
                PdfSignatureChain verification;
                if (selected < 0)
                {
                    failures.Add("MissingFromCoveringRevision");
                    verification = new(signature, at, "NotChecked", ["MissingFromCoveringRevision"], [], "NotChecked");
                }
                else
                {
                    verification = paths[selected];
                    var seen = verification.Signature;
                    if (seen.SubFilter != signature.SubFilter || seen.Integrity != signature.Integrity ||
                        seen.CertificateSha256 != signature.CertificateSha256 || seen.Field != signature.Field)
                        failures.Add("SignatureChanged");
                }
                if (signature.Integrity != "Match") failures.Add("Integrity" + signature.Integrity);
                if (verification.Chain != "Valid") failures.Add("Chain" + verification.Chain);
                if (verification.PolicyStatus != "Satisfied") failures.Add("Policy" + verification.PolicyStatus);
                if (verification.Revocation is not ("Good" or "NotListed")) failures.Add("Revocation" + verification.Revocation);
                bool timestamp = signature.SubFilter == "ETSI.RFC3161";
                if (timestamp)
                {
                    if (verification.TimestampPolicyStatus != "Satisfied" || signature.TimestampUtc == null)
                        failures.Add("TimestampNotVerified");
                    if (enclosing != null && signature.TimestampUtc is DateTimeOffset t &&
                        enclosing.TimestampUtc is DateTimeOffset next)
                    {
                        bool ordered = signature.CertificateSha256 == enclosing.CertificateSha256 &&
                            signature.TimestampOrdering && enclosing.TimestampOrdering;
                        long uncertainty = ordered ? 0 : 10 * ((signature.TimestampAccuracyMicroseconds ?? 0) +
                            (enclosing.TimestampAccuracyMicroseconds ?? 0));
                        if (t.UtcTicks + uncertainty >= next.UtcTicks) failures.Add("TimestampOrder");
                    }
                    if (failures.Count == 0)
                    {
                        previousTime = signature.TimestampUtc;
                        previousStamp = signature;
                    }
                }
                else if (covering == null) failures.Add("NoCoveringTimestamp");
                bool invalid = failures.Any(f => f is "SignatureRemoved" or "SignatureChanged" or "DuplicateSignature" or
                    "MissingFromCoveringRevision" or "IntegrityMismatch" or "IntegrityMalformed" or "IntegrityInvalidByteRange" or
                    "ChainInvalid" or "PolicyRejected" or "RevocationRevoked" or "TimestampOrder");
                var status = failures.Count == 0 ? "Verified" : invalid ? "Invalid" : "Incomplete";
                items.Add(new(revision, covering, retained, status, failures.AsReadOnly(), verification));
            }
            if (count != 1 || previousTime == null) continue;
            last ??= revision;
            covering = revision;
            enclosing = previousStamp;
            at = previousTime.Value;
            // Do not use any DSS update after the covering timestamp to
            // establish evidence for the older save at this earlier time.
            coveringIndex = originalIndex;
            if (revision > 1) paths = original.VerifySignatureChains(roots, at, issuers, lists, rules, cancellationToken);
        }
        if (current.Keys.Any(id => !discovered.Contains(id))) findings.Add("UnverifiedSignatureRange");
        if (last != Revisions.Count) findings.Add("UnsealedCurrentFile");
        items.Reverse();
        string result = items.Any(i => i.Status == "Invalid") ? "Invalid" :
            items.Count == 0 && current.Count == 0 ? "NoSignatures" :
            findings.Count > 0 || items.Any(i => i.Status != "Verified") ? "Incomplete" : "Verified";
        return new(result, Revisions.Count, last, items.AsReadOnly(), findings.ToArray());
    }
}
