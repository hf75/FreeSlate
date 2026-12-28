using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Independent clock, trust anchors and offline verification inputs
/// for an additive PDF 2.0 document security store update. OCSP responses and
/// explicit PAdES policies belong in Policy. VRI creation times are optional
/// audit claims. No keys, URLs or implicit system authorities are used.</summary>
public sealed record PdfValidationDataRequest(DateTimeOffset VerificationTime, IReadOnlyCollection<X509Certificate2> TrustAnchors)
{
    public IReadOnlyCollection<X509Certificate2> Intermediates { get; init; } = [];
    public IReadOnlyCollection<ReadOnlyMemory<byte>> Crls { get; init; } = [];
    public PdfSignaturePolicy Policy { get; init; } = new();
    public bool IncludeVri { get; init; } = true;
    public DateTimeOffset? VriCreationTime { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Preserve the source prefix and add validation material used
    /// by successful offline checks. Optionally append and verify a document
    /// timestamp using a separate blank field and provider. Without a new
    /// timestamp the DSS itself remains unsealed. No output bytes are
    /// published until the resulting document has been reopened and checked.
    /// Faults the document had before, other than of its signatures, stay as they are.
    /// The caller retains all certificates and supplies any reopening credentials.</summary>
    public PdfDocumentSecurityStore WriteValidationDataCopy(Stream output, PdfValidationDataRequest request,
        PdfSignatureRequest? timestamp = null, PdfSignatureProvider? provider = null,
        string? password = null, X509Certificate2? recipient = null, PdfSigningIdentity? timestampIdentity = null,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        ArgumentNullException.ThrowIfNull(request);
        ArgumentNullException.ThrowIfNull(request.TrustAnchors);
        ArgumentNullException.ThrowIfNull(request.Intermediates);
        ArgumentNullException.ThrowIfNull(request.Crls);
        ArgumentNullException.ThrowIfNull(request.Policy);
        CheckNewOutput(output);
        cancellationToken.ThrowIfCancellationRequested();
        if (Version != "2.0" || HasXfa || DocumentIntegrity != null)
            throw new NotSupportedException("A store update requires a PDF 2.0 document without XFA or a document MAC.");
        if (!AccessRights.CanModify || SignatureRestrictions.Transforms.Any(t => !TransformAllows(t, "DSS", null, true)))
            throw new UnauthorizedAccessException("PDF permissions prohibit a document security store update.");
        if ((timestamp == null) != (provider == null) || timestamp is { SubFilter: not "ETSI.RFC3161" } ||
            timestamp == null && timestampIdentity != null)
            throw new ArgumentException("Supply both a document timestamp request and its provider for a renewal.");
        if (request.VriCreationTime is { } created &&
            (!request.IncludeVri || created.Ticks % TimeSpan.TicksPerSecond != 0))
            throw new ArgumentException("An audit time requires a VRI and whole seconds.");
        if (fieldChanges.Count != 0 || manualLayers.Count != 0)
            throw new InvalidOperationException("Save pending form and layer changes before archiving signatures.");
        if (Signatures.Count == 0) throw new InvalidOperationException("The document has no signatures to preserve.");

        var pool = new PdfEvidencePool();
        var roots = request.TrustAnchors.Take(129).ToArray();
        var issuers = request.Intermediates.Take(129).ToArray();
        var crls = request.Crls.Take(129).ToArray();
        var policy = request.Policy.Snapshot();
        var rules = policy with { CollectEvidence = pool, UseEmbeddedEvidence = true,
            OcspResponses = policy.OcspResponses.Take(257).ToArray() };
        PriorFindings? prior = null;
        var evidence = Check(this, file.Original.ToArray(), Revisions.Count, true, false);
        var plan = file.CreatePlan();
        AppendValidationEvidence(plan, request, evidence, pool, cancellationToken);
        var extra = plan.Empty ? [] : file.RevisionUpdate(DateTime.UtcNow, null, plan,
            touchInfo: false, token: cancellationToken);
        var bytes = new byte[checked(file.Original.Length + extra.Length)];
        file.Original.Span.CopyTo(bytes);
        extra.CopyTo(bytes, file.Original.Length);
        int expected = Revisions.Count + (extra.Length == 0 ? 0 : 1);
        using var updated = Reopen(bytes);
        // Verify that the document now carries the required evidence without
        // access to the caller's extra intermediates, CRLs or responses.
        Check(updated, bytes, expected, false, false);
        var result = updated.DocumentSecurityStore ?? throw new InvalidDataException("Missing document security store.");
        if (timestamp != null)
        {
            using var buffer = new MemoryStream();
            updated.WriteSignedCopy(buffer, timestamp, provider!, password, recipient, timestampIdentity, cancellationToken);
            bytes = buffer.ToArray();
            using var renewed = Reopen(bytes);
            // The new TSA may have its own externally supplied evidence. It
            // will be included in the DSS when this timestamp is renewed.
            Check(renewed, bytes, expected + 1, true, true);
            result = renewed.DocumentSecurityStore ?? throw new InvalidDataException("Missing renewed document security store.");
        }
        cancellationToken.ThrowIfCancellationRequested();
        ObjectDisposedException.ThrowIf(disposed, this);
        if (!bytes.AsSpan(0, file.Original.Length).SequenceEqual(file.Original.Span))
            throw new InvalidDataException("The signed source prefix was changed.");
        CheckNewOutput(output);
        output.Write(bytes);
        return result;

        PdfDocument Reopen(byte[] data) =>
            new(new PdfFile(data, password, recipient, external: file.ExternalInputs));

        Dictionary<int,PdfEvidenceSelection> Check(PdfDocument doc, byte[] data, int revisions,
            bool supplemental, bool sealedFile)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var history = doc.VerifySignatureHistory(roots, request.VerificationTime,
                supplemental ? issuers : [], supplemental ? crls : [],
                supplemental ? rules : rules with { OcspResponses = [] }, password, recipient, cancellationToken);
            if (history.Signatures.Count != doc.Signatures.Count || history.Signatures.Count == 0 ||
                history.Findings.Any(item => item != "UnsealedCurrentFile") || history.Status == "Invalid" ||
                sealedFile && (history.Status != "Verified" || history.LastTimestampRevision != revisions))
                throw new InvalidDataException("Unable to verify the complete signed history.");
            Dictionary<int,PdfEvidenceSelection> selections = [];
            Dictionary<int,PdfPadesPolicy> approved = [];
            int assertions = 0;
            foreach (var item in history.Signatures)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var path = item.Verification;
                if (item.Findings.Any(value => value != "NoCoveringTimestamp") ||
                    !Verified(path) || path.SelectedEvidence == null ||
                    path.Signature.CoveredRevision != item.Revision || !item.PresentInCurrentFile ||
                    !selections.TryAdd(item.Revision, path.SelectedEvidence))
                    throw new InvalidDataException("A signature lacks a verified path, status, coverage or policy.");
                if (path.Signature.Pades?.Policy is { } reference)
                    approved.Add(item.Revision, rules.PadesPolicies[reference.Id]);
                if (path.ExternalAssertionStatus == "AcceptedByCaller") assertions++;
                var selected = path.SelectedEvidence;
                if (path.ContentTimestamp is { } content)
                {
                    if (!Verified(content)) throw new InvalidDataException("Unverified content timestamp.");
                    selected.Include(content.SelectedEvidence);
                }
                if (path.SigningTimestampProof is { } proof) selected.Include(proof.SelectedEvidence);
                for (int i = 0; i < path.SignatureTimestamps.Count; i++)
                {
                    var stamp = path.SignatureTimestamps[i];
                    if (Verified(stamp) || i == path.SigningTimestampIndex)
                        selected.Include(stamp.SelectedEvidence);
                }
                if (path.VriTimestamp is { } audit && Verified(audit)) selected.Include(audit.SelectedEvidence);
            }
            var report = ValidateFile(checks => new PdfFile(data, password, recipient,
                diagnostics: checks, external: file.ExternalInputs), password, recipient, cancellationToken, true, null);
            report = PadesSigningRules.Resolve(report, approved, assertions);
            var cause = prior == null ? report.Issues.FirstOrDefault(ConcernsSigning) :
                report.Outcome == "NoViolationsDetected" ? null : prior.New(report);
            prior ??= new PriorFindings(report);
            if (cause != null || report.EffectiveVersion != Version || report.RevisionCount != revisions || report.PageCount == 0)
                throw new InvalidDataException("Unable to validate the security store update. " +
                    (cause?.Code ?? "Check the version and revision boundaries."));
            return selections;
        }

        static bool Verified(PdfSignatureChain check) => check is
            { Chain: "Valid", PolicyStatus: "Satisfied", Revocation: "Good" or "NotListed" };
    }

    void AppendValidationEvidence(ObjectPlan plan, PdfValidationDataRequest request,
        Dictionary<int,PdfEvidenceSelection> evidence, PdfEvidencePool pool, CancellationToken token)
    {
        var old = file.Dictionary(file.Catalog.Get("DSS"));
        var result = ObjectPlan.Copy(old);
        result["Type"] = "DSS";
        Dictionary<(string Kind, string Id),Reference> known = [];
        var items = DocumentSecurityStore?.Items ?? [];
        foreach (var kind in new[] { "Certs", "CRLs", "OCSPs" })
        {
            var entries = file.Array(old?.Get(kind)).ToList();
            var hashes = items.Where(item => item.Kind == kind).ToDictionary(item => item.ObjectNumber, item => item.Sha256);
            foreach (var item in entries.OfType<Reference>())
                if (hashes.TryGetValue(item.Id, out var digest)) known.TryAdd((kind, digest), item);
            int before = entries.Count;
            foreach (var key in evidence.Values.SelectMany(v => v.Used).Distinct()
                .Where(key => key.Kind == kind).OrderBy(key => key.Id, StringComparer.Ordinal))
            {
                token.ThrowIfCancellationRequested();
                if (known.ContainsKey(key)) continue;
                var stream = new Dict { Stream = PdfFile.Deflated(pool.Get(key).ToArray()), ["Filter"] = "FlateDecode" };
                var reference = plan.Add(stream);
                entries.Add(reference);
                known.Add(key, reference);
            }
            if (entries.Count > before) result[kind] = entries.ToArray();
        }

        if (request.IncludeVri)
        {
            var map = ObjectPlan.Copy(file.Dictionary(old?.Get("VRI")));
            int before = map.Count;
            HashSet<string> unique = [];
            long budget = 256L << 20;
            for (int i = 0; i < Signatures.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                if (signatures[i].Get("Contents") is not byte[] data || (budget -= data.Length) < 0 ||
                    Signatures[i].CoveredRevision is not int revision || !evidence.TryGetValue(revision, out var used))
                    throw new InvalidDataException("Cannot index a signed revision.");
                // Table 261 uses the complete, padded Contents octets.
                string key = Convert.ToHexString(SHA1.HashData(data));
                if (!unique.Add(key)) throw new InvalidDataException("Ambiguous validation reference key.");
                if (map.ContainsKey(key)) continue; // An existing successful record keeps its original selection and audit time.
                var vri = new Dict { ["Type"] = "VRI" };
                if (request.VriCreationTime is { } time) vri["TU"] = InfoStamp(time.UtcDateTime);
                foreach (var (group, entry) in new[] { ("Certs", "Cert"), ("CRLs", "CRL"), ("OCSPs", "OCSP") })
                {
                    var references = used.Used.Where(key => key.Kind == group).Select(key => known[key])
                        .OrderBy(r => r.Id).Cast<object?>().ToArray();
                    if (references.Length > 0) vri[entry] = references;
                }
                map[key] = plan.Add(vri);
            }
            if (map.Count > before) result["VRI"] = plan.Add(map);
        }
        if (!plan.Empty) plan.Patch(file.Catalog)["DSS"] = plan.Add(result);
    }
}
