using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Supply one DER encoded detached CMS signature or document timestamp
/// over the concatenation of the two supplied ranges. The provider owns its
/// keys, trust decisions, revocation checks and any timestamp service.</summary>
public delegate byte[] PdfSignatureProvider(ReadOnlySpan<byte> beforeContents, ReadOnlySpan<byte> afterContents,
    CancellationToken cancellationToken);

/// <summary>One signature on an existing, empty field. Handler is the PDF
/// name of the creating handler without its leading slash. Leave the
/// certification level unset for an approval or a document timestamp.</summary>
public sealed record PdfSignatureRequest(string Field, string Handler)
{
    public string SubFilter { get; init; } = "adbe.pkcs7.detached";
    /// <summary>Required signed policy OID for an explicit PAdES policy.
    /// The signing identity must supply its pinned digest and rules.</summary>
    public string? PadesPolicyId { get; init; }
    /// <summary>Optional local appearance. A visible widget otherwise receives
    /// a neutral signature label. Invisible fields cannot use a named label.</summary>
    public PdfSignatureAppearance? Appearance { get; init; }
    public int? CertificationLevel { get; init; }
    public int Capacity { get; init; } = 16384;
    public string? Reason { get; init; }
    public string? Location { get; init; }
    public string? ContactInfo { get; init; }
    /// <summary>Optional author statement in the catalog when certifying.</summary>
    public string? LegalAttestation { get; init; }
    public DateTimeOffset? SigningTime { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Append a single signed revision. Supply reopening credentials
    /// for an encrypted source. PDF 1.7 and fields requiring AddRevInfo also
    /// need an explicit offline signing identity. No PDF bytes are written until the candidate
    /// has passed byte coverage, integrity, conformance and modification checks.
    /// Faults the document had before do not prevent a signature, except faults of its
    /// signatures and their fields: earlier ones have to be intact and verifiable.
    /// Trust is bounded by the supplied identity, anchors and verification
    /// instant. The claimed signing time itself remains unverified.
    /// Earlier revisions and all their contents remain in the result.</summary>
    public PdfSignature WriteSignedCopy(Stream output, PdfSignatureRequest request, PdfSignatureProvider provider,
        string? password = null, X509Certificate2? recipient = null, PdfSigningIdentity? identity = null,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        ArgumentNullException.ThrowIfNull(request);
        ArgumentNullException.ThrowIfNull(provider);
        CheckNewOutput(output);
        cancellationToken.ThrowIfCancellationRequested();
        if (Version is not ("1.7" or "2.0") || HasXfa || DocumentIntegrity != null)
            throw new NotSupportedException("Signing requires a PDF 1.7 or 2.0 AcroForm without XFA or a document MAC.");
        if (fieldChanges.Count != 0 || manualLayers.Count != 0)
            throw new InvalidOperationException("Save pending form and layer changes before signing.");
        if (request.Capacity is < 1 or > 16_777_216)
            throw new ArgumentOutOfRangeException(nameof(request), "Expected a positive reservation up to 16 MiB.");
        if (request.Handler is not { Length: > 0 and <= 127 } || request.Handler[0] == '/' ||
            request.CertificationLevel is < 1 or > 3 || string.IsNullOrEmpty(request.Field))
            throw new ArgumentException("Expected a PDF handler name, field and optional permission level 1 to 3.", nameof(request));
        bool stamp = request.SubFilter == "ETSI.RFC3161";
        if (request.SubFilter != "adbe.pkcs7.detached" &&
            (Version != "2.0" || !stamp && request.SubFilter != "ETSI.CAdES.detached"))
            throw new NotSupportedException("Expected a supported detached signature or a PDF 2.0 document timestamp.");
        if (request.LegalAttestation != null && !request.CertificationLevel.HasValue)
            throw new ArgumentException("Only a certification can add an author statement.", nameof(request));
        if (stamp && (request.CertificationLevel.HasValue || request.SigningTime.HasValue || request.Reason != null ||
            request.Location != null || request.ContactInfo != null || request.Appearance != null))
            throw new ArgumentException("Document timestamps do not accept certification or signer claims.", nameof(request));

        var binding = Binding(request.Field);
        var plan = file.CreatePlan();
        var policies = new PadesSigningRules(request, identity);
        var slot = PrepareSignature(plan, binding, request, stamp, policies, cancellationToken);
        bool addRevInfo = file.Resolve(file.Dictionary(binding.Owner.Get("SV"))?.Get("AddRevInfo")) is true;
        if (addRevInfo && (request.SubFilter != "adbe.pkcs7.detached" || identity == null))
            throw new NotSupportedException("AddRevInfo requires detached CMS and explicit signer and issuer evidence.");
        if (Version == "1.7" && identity == null)
            throw new ArgumentException("Supply an offline signing identity for PDF 1.7.", nameof(identity));
        // Verify the source and issuer chain before asking a provider to sign anything.
        bool verifiedRevocation = false;
        PriorFindings? prior = null;
        ValidateRevision(file.Original.ToArray(), Revisions.Count, null);
        var authority = identity == null ? null : new SigningAuthority(identity, request, cancellationToken);
        var suffix = file.RevisionUpdate(DateTime.UtcNow, null, plan, touchInfo: false, token: cancellationToken);
        int prefix = file.Original.Length - file.Source.Length;
        var candidate = new byte[checked(file.Original.Length + suffix.Length)];
        file.Original.Span.CopyTo(candidate);
        suffix.CopyTo(candidate, file.Original.Length);
        Span<byte> pdf = candidate.AsSpan(prefix);
        slot.SetRange(pdf);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] response = provider(pdf[..slot.Start], pdf[slot.End..], cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        ObjectDisposedException.ThrowIf(disposed, this);
        slot.Fill(pdf, response);
        if (!candidate.AsSpan(0, file.Original.Length).SequenceEqual(file.Original.Span))
            throw new InvalidDataException("A previous revision changed while signing.");

        PdfSignature? result = null;
        ValidateRevision(candidate, Revisions.Count + 1, check =>
        {
            if (check.Signatures.Count != Signatures.Count + 1) return;
            for (int i = 0; i < check.Signatures.Count; i++)
            {
                var signature = check.Signatures[i];
                if (signature.Field != request.Field || signature.SubFilter != request.SubFilter ||
                    signature.CoveredRevision != check.Revisions.Count || !signature.CoversCurrentFile ||
                    signature.Integrity != "Match" || signature.LegacyDigest ||
                    !check.signaturePaths.TryGetValue(i, out var input)) continue;
                if (signature.Pades?.Policy?.Id != request.PadesPolicyId)
                    throw new InvalidDataException("The signed policy identifier differs from the requested policy.");
                authority?.Verify(signature, input, addRevInfo, cancellationToken);
                verifiedRevocation = addRevInfo && authority != null;
                result = signature;
            }
        });
        if (result == null)
            throw new InvalidDataException("The provider did not return a supported signature for the exact proposed revision.");
        cancellationToken.ThrowIfCancellationRequested();
        CheckNewOutput(output);
        output.Write(candidate);
        return result;

        void ValidateRevision(byte[] bytes, int revisions, Action<PdfDocument>? inspect)
        {
            Dictionary<int,PdfPadesPolicy> accepted = [];
            int assertions = 0;
            var report = ValidateFile(checks => new PdfFile(bytes, password, recipient,
                diagnostics: checks, external: file.ExternalInputs), password, recipient, cancellationToken, true, check =>
            {
                inspect?.Invoke(check);
                accepted = policies.Accepted(check, cancellationToken, out assertions);
            });
            report = PadesSigningRules.Resolve(report, accepted, assertions);
            // Only the new signature can have this pending decision. The
            // original revision passed separately, and Verify checked both
            // the exact provider certificate and its signed status material.
            if (verifiedRevocation && report.Issues.Count(i => i.Code == "form.seedRevocationTrust") == 1)
                report = report with { Issues = report.Issues.Where(i =>
                    i.Code != "form.seedRevocationTrust" || i.Severity != "Limitation").ToArray() };
            // Only this writer knows which local appearance it selected for
            // the new signature. A later independent inspection still reports
            // the missing external association. Never waive another seed.
            if (inspect != null && request.Appearance != null &&
                file.Dictionary(binding.Owner.Get("SV"))?.Number is int sourceSeed &&
                report.Issues.Count(i => i.Code == "form.seedAppearanceUnknown") == 1)
                report = report with { Issues = report.Issues.Where(i => i.ObjectNumber != sourceSeed ||
                    i.Code != "form.seedAppearanceUnknown" || i.Severity != "Limitation").ToArray() };
            var cause = prior == null ? report.Issues.FirstOrDefault(ConcernsSigning) :
                report.Completed && report.Outcome == "NoViolationsDetected" ? null : prior.New(report);
            prior ??= new PriorFindings(report);
            if (cause != null || report.EffectiveVersion != Version || report.RevisionCount != revisions || report.PageCount == 0)
                throw new InvalidDataException("Unable to validate the signature revision. " +
                    (cause?.Code ?? "Check the version and revision boundaries."));
        }
    }

    /// <summary>Whether a finding is about a signature or its field, so that another signature must not be put on top of it.</summary>
    static bool ConcernsSigning(PdfValidationIssue issue) => issue.Severity is "Error" or "Limitation" &&
        (issue.Clause == "12.8" || issue.Clause.StartsWith("12.8.", StringComparison.Ordinal) || issue.Clause is "12.7.4.5" or "12.7.5.5" ||
         issue.Code.StartsWith("form.seed", StringComparison.Ordinal));
}
