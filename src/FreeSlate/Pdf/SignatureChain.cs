using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

/// <summary>One certificate selected by the platform, ordered from signer to anchor.
/// Revocation is a separate check against the caller's CRLs, excluding the anchor.</summary>
public sealed record PdfCertificatePathElement(string Sha256, string Source, IReadOnlyList<string> Status,
    string Revocation, string? CrlSha256)
{
    public string? OcspSha256 { get; init; }
    public string? BaseCrlSha256 { get; init; }
    public DateTimeOffset? RevokedAtUtc { get; init; }
    public int? RevocationReason { get; init; }
}

/// <summary>Offline path result for the specified instant. Chain describes the certificate path
/// only. Even a valid path does not imply absence of revocation, trusted signing time, coverage of
/// subsequent revisions, policy compliance or legal effect.</summary>
public sealed record PdfSignatureChain(PdfSignature Signature, DateTimeOffset VerificationTimeUtc,
    string Chain, IReadOnlyList<string> Findings, IReadOnlyList<PdfCertificatePathElement> Path, string Revocation)
{
    internal PdfEvidenceSelection? SelectedEvidence { get; init; }
    internal ReadOnlyMemory<byte> AssertionHolder { get; init; }
    /// <summary>NotApplicable, NotChecked, Rejected or AcceptedByCaller.
    /// Acceptance delegates the external claim decision to the supplied rule.</summary>
    public string ExternalAssertionStatus { get; init; } = "NotApplicable";
    public string TimestampPolicyStatus { get; init; } = "NotChecked";
    public string PolicyStatus { get; init; } = "NotChecked";
    public IReadOnlyList<PdfSignatureChain> SignatureTimestamps { get; init; } = [];
    public PdfSignatureChain? VriTimestamp { get; init; }
    /// <summary>Time stamp over the original content, distinct from a stamp on the signature value.</summary>
    public PdfSignatureChain? ContentTimestamp { get; init; }
    /// <summary>Capabilities of an explicitly authorized usage-rights issuer.
    /// These do not override the security handler or execute an operation.</summary>
    public IReadOnlyList<string> RecognizedUsageRights { get; init; } = [];
    /// <summary>Present only after path, revocation, granting authority and history checks.</summary>
    public PdfUsagePermission? UsagePermission { get; init; }

    /// <summary>Combine a capability such as Form.FillIn with its application
    /// default. The security handler and document restrictions still apply.</summary>
    public bool PermitsUsage(string capability, bool applicationDefault = false) =>
        UsagePermission is not { } grant ? applicationDefault :
        RecognizedUsageRights.Contains(capability, StringComparer.Ordinal) ||
        capability == "Document.FullSave" && grant.MaySave ||
        applicationDefault && !grant.RestrictToGrants;
    public string? ValidationReferenceKey { get; init; }
    /// <summary>Zero-based index in the current timestamp checks and a
    /// separate proof at token time for a historical PAdES path.</summary>
    public int? SigningTimestampIndex { get; init; }
    public PdfSignatureChain? SigningTimestampProof { get; init; }
    public bool HasVerifiedTimestamp => SigningTimestampProof != null || SignatureTimestamps.Any(x => x.Chain == "Valid" &&
        x.TimestampPolicyStatus == "Satisfied" && x.PolicyStatus == "Satisfied" &&
        x.Revocation is "Good" or "NotListed");
}

public sealed partial class PdfDocument
{
    /// <summary>
    /// Checks paths for matching CMS signatures and document timestamps using explicit self-issued
    /// CA roots. Only caller-provided or embedded intermediates are accepted. No AIA issuer fetches
    /// or online revocation checks. Evaluate at the caller's instant and, for PDF 2.0 PAdES,
    /// at a verified signature timestamp. Never infer the clock from a PDF's M entry.
    /// Direct complete and delta CRLs can be supplied for offline checks.
    /// Chain results are Valid, Invalid, NotChecked, Unsupported or Limit. Revocation is independently
    /// NotChecked, Unknown, Revoked, Good or NotListed. Explicit policy evaluation uses the overload below.
    /// The caller retains ownership of all supplied certificates.
    /// </summary>
    public IReadOnlyList<PdfSignatureChain> VerifySignatureChains(IEnumerable<X509Certificate2> trustAnchors,
        DateTimeOffset verificationTime, IEnumerable<X509Certificate2>? intermediates = null,
        IEnumerable<ReadOnlyMemory<byte>>? crls = null, CancellationToken cancellationToken = default) =>
        VerifySignatureChains(trustAnchors, verificationTime, intermediates, crls, new PdfSignaturePolicy(), cancellationToken);

    /// <summary>Apply explicit offline rules independently to document signatures, document timestamps
    /// and timestamps attached to a signature. The input certificates remain caller-owned.</summary>
    public IReadOnlyList<PdfSignatureChain> VerifySignatureChains(IEnumerable<X509Certificate2> trustAnchors,
        DateTimeOffset verificationTime, IEnumerable<X509Certificate2>? intermediates,
        IEnumerable<ReadOnlyMemory<byte>>? crls, PdfSignaturePolicy verificationPolicy,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        ArgumentNullException.ThrowIfNull(verificationPolicy);
        var rules = verificationPolicy.Snapshot();
        ArgumentNullException.ThrowIfNull(trustAnchors);
        cancellationToken.ThrowIfCancellationRequested();
        if (OperatingSystem.IsBrowser()) throw new PlatformNotSupportedException();
        var roots = CollectPathCertificates(trustAnchors, true);
        if (roots.Count == 0) throw new ArgumentException("Supply at least one trusted CA.", nameof(trustAnchors));
        var issuers = CollectPathCertificates(intermediates ?? [], false);
        var at = verificationTime.ToUniversalTime();
        var store = rules.UseEmbeddedEvidence ? Store : null;
        _ = Signatures;
        using var material = new PathEvidence(issuers, at, rules, crls, store, signaturePaths.Values, cancellationToken);
        var results = new List<PdfSignatureChain>();
        int remaining = 512, assertions = 1024;
        foreach (var signature in Signatures)
        {
            material.Prefer(store, results.Count);
            signaturePaths.TryGetValue(results.Count, out var input);
            var result = Evaluate(signature, input);
            if (store != null)
            {
                if (store.Selected.TryGetValue(results.Count, out var selection))
                    result = result with { ValidationReferenceKey = selection.Key };
                if (store.AuditTimestamps.TryGetValue(results.Count, out var audit))
                    result = result with { VriTimestamp = Evaluate(audit.Signature, audit.Input) };
                if (store.Info.Findings.Count > 0) result = result with
                {
                    Findings = [.. result.Findings, .. store.Info.Findings],
                    PolicyStatus = "Rejected"
                };
            }
            if (signature.Pades?.ExternalAssertions.Count > 0) result = result with { ExternalAssertionStatus = "NotChecked" };
            if (result.Chain == "Valid") result = ApplyPadesRules(result, rules, cancellationToken, ref assertions);
            if (signature.Pades != null && result.PolicyStatus == "Satisfied" &&
                result.Revocation is "Unknown" or "NotChecked")
                result = result with { PolicyStatus = "NotChecked",
                    Findings = [.. result.Findings, "PadesRevocationIncomplete"] };
            if (rules.UsageRightsSigners.Contains(signature.CertificateSha256, StringComparer.OrdinalIgnoreCase) &&
                result is { Chain: "Valid", PolicyStatus: "Satisfied", Revocation: "Good" or "NotListed" } &&
                signature.CoveredRevision.HasValue &&
                DeclaredRestrictions.Transforms.Any(t => t.Method == "UR" && t.SignatureIndex == results.Count))
            {
                var history = CheckSignatureChanges(cancellationToken: cancellationToken);
                if (history.Status is "Unchanged" or "Permitted" &&
                    history.Transforms.FirstOrDefault(t => t.Method == "UR" && t.Revision == signature.CoveredRevision &&
                        t.Field == signature.Field) is { } grant)
                    result = result with { RecognizedUsageRights = grant.UsageRights,
                        UsagePermission = PdfUsagePermission.From(grant, Version == "2.0") };
            }
            results.Add(result);
        }
        return results.AsReadOnly();

        PdfSignatureChain Evaluate(PdfSignature signature, CmsPathInput? input)
        {
            cancellationToken.ThrowIfCancellationRequested();
            PdfSignatureChain Skip(string status, string reason) => new(signature, at, status, [reason], [], "NotChecked");
            if (signature.Integrity != "Match" || input == null)
                return Skip("NotChecked", "Integrity" + signature.Integrity);
            if (--remaining < 0) return Skip("Limit", "CertificateCheckLimit");
            try
            {
                var chain = CheckPath(signature, input, roots, material, at, rules, cancellationToken);
                var stamps = new List<PdfSignatureChain>();
                for (int i = 0; i < signature.SignatureTimestamps.Count; i++)
                    stamps.Add(Evaluate(signature.SignatureTimestamps[i], input.TimestampPaths[i]));
                if (Version == "2.0" && signature is { Pades: not null, CoveredRevision: not null } && stamps.Count != 0)
                    chain = VerifyAtSignatureTime(chain, input, stamps, roots, material, at, rules, ref remaining, cancellationToken);
                chain = chain with { SignatureTimestamps = stamps.AsReadOnly() };
                if (signature.Pades?.ContentTimestamp is { } content)
                    chain = chain with { ContentTimestamp = Evaluate(content,input.ContentTimestampPath) };
                if (rules.RequireSignatureTimestamp && signature.SubFilter != "ETSI.RFC3161" && !chain.HasVerifiedTimestamp)
                    chain = chain with { PolicyStatus = "Rejected", Findings = [..chain.Findings, "SignatureTimestampRequired"] };
                return chain;
            }
            catch (Exception ex) when (ex is AsnContentException or CryptographicException or ArgumentException)
            {
                return Skip("Invalid", "CertificateError");
            }
            catch (NotSupportedException) { return Skip("Unsupported", "PlatformOrAlgorithm"); }
        }
    }

    static Dictionary<string, X509Certificate2> CollectPathCertificates(IEnumerable<X509Certificate2> source, bool anchor)
    {
        var set = new Dictionary<string, X509Certificate2>();
        int count = 0;
        foreach (var certificate in source)
        {
            ArgumentNullException.ThrowIfNull(certificate);
            if (++count > 128 || certificate.RawDataMemory.Length > 1_048_576)
                throw new ArgumentException("Supply at most 128 certificates per collection, 1 MiB per certificate.");
            if (anchor && (certificate.Extensions["2.5.29.19"] is not X509BasicConstraintsExtension { CertificateAuthority: true } ||
                !certificate.SubjectName.RawData.AsSpan().SequenceEqual(certificate.IssuerName.RawData)))
                throw new ArgumentException("Each trust anchor must be a self-issued CA certificate.");
            set.TryAdd(certificate.GetCertHashString(HashAlgorithmName.SHA256), certificate);
        }
        return set;
    }

    static PdfSignatureChain CheckPath(PdfSignature signature, CmsPathInput input,
        Dictionary<string, X509Certificate2> roots, PathEvidence material, DateTimeOffset at,
        PdfSignaturePolicy rules, CancellationToken cancellationToken, EvidenceWindow? window = null)
    {
        var issuers = material.Issuers;
        var evidence = material.Crls;
        var ocsp = material.Ocsp;
        var embedded = new Dictionary<string, X509Certificate2>();
        try
        {
            // The CertificateSet is unsigned. Identify the exact signer selected by the integrity
            // check and never trust a root just because it is present in that set.
            var certificates = new AsnReader(input.Certificates, AsnEncodingRules.DER)
                .ReadSetOf(new Asn1Tag(TagClass.ContextSpecific, 0, true));
            int count = 0;
            while (certificates.HasData)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var der = certificates.ReadEncodedValue();
                if (++count > 128 || der.Length > 1_048_576)
                    return new(signature, at, "Limit", ["CertificateSetLimit"], [], "NotChecked");
                if (der.Span[0] != 0x30) continue;
                string hash = Convert.ToHexString(SHA256.HashData(der.Span));
                if (!embedded.ContainsKey(hash))
                {
                    var certificate = X509CertificateLoader.LoadCertificate(der.Span);
                    embedded.Add(hash, certificate);
                    if (!certificate.RawDataMemory.Span.SequenceEqual(der.Span))
                        return new(signature, at, "Invalid", ["CertificateEncoding"], [], "NotChecked");
                }
            }

            if (!embedded.TryGetValue(signature.CertificateSha256, out var signer))
                return new(signature, at, "Invalid", ["SignerMissing"], [], "NotChecked");
            List<string> findings = [];
            // RFC 5280 §§4.2.1.3, 4.2.1.12. If EKU is present require the designated
            // purpose. The stricter RFC 3161 TSA EKU rule is checked by VerifyCms.
            string usage = signature.SubFilter == "ETSI.RFC3161" ? "1.3.6.1.5.5.7.3.8" : "1.3.6.1.5.5.7.3.36";
            if (signer.Extensions["2.5.29.19"] is X509BasicConstraintsExtension { CertificateAuthority: true })
                findings.Add("SignerIsCA");
            if (signer.Extensions["2.5.29.15"] is X509KeyUsageExtension ku &&
                (ku.KeyUsages & (X509KeyUsageFlags.DigitalSignature | X509KeyUsageFlags.NonRepudiation)) == 0)
                findings.Add("NotValidForSigning");
            if (signer.Extensions["2.5.29.37"] is X509EnhancedKeyUsageExtension eku &&
                !eku.EnhancedKeyUsages.Cast<Oid>().Any(id => id.Value == usage))
                findings.Add("ExtendedKeyUsageMismatch");

            using var chain = new X509Chain();
            var policy = chain.ChainPolicy;
            policy.TrustMode = X509ChainTrustMode.CustomRootTrust;
            policy.DisableCertificateDownloads = true;
            policy.RevocationMode = X509RevocationMode.NoCheck;
            policy.VerificationFlags = X509VerificationFlags.NoFlag;
            policy.VerificationTime = at.UtcDateTime;
            policy.ApplicationPolicy.Add(new Oid(usage));
            foreach (var oid in rules.CertificatePolicies) policy.CertificatePolicy.Add(new Oid(oid));
            foreach (var root in roots.Values) policy.CustomTrustStore.Add(root);
            foreach (var (id, cert) in issuers.Concat(embedded).OrderBy(pair => material.Rank(pair.Key)))
                if (id != signature.CertificateSha256 && !roots.ContainsKey(id)) policy.ExtraStore.Add(cert);

            bool built = chain.Build(signer);
            var nodes = chain.ChainElements;
            findings.AddRange(Flags(chain.ChainStatus));
            var path = new List<PdfCertificatePathElement>();
            for (int i = 0; i < nodes.Count; i++)
            {
                var node = nodes[i];
                var cert = node.Certificate;
                string id = cert.GetCertHashString(HashAlgorithmName.SHA256);
                // Some platform chain builders may propose a cached intermediate.
                // Neither it nor a platform root can replace an explicit input.
                string source = roots.ContainsKey(id) ? "Anchor" : embedded.ContainsKey(id) ? "Embedded" :
                    material.DssCerts.Contains(id) ? "DSS" : issuers.ContainsKey(id) ? "Supplied" : "Other";
                if (source == "Other") findings.Add("UnexpectedCertificate");
                if (i == 0 && id != signature.CertificateSha256) findings.Add("UnexpectedSigner");
                if (i > 0 && (input.Bindings.Count > 1 && !MatchesBinding(cert, input.Bindings) ||
                    input.LegacyBindings.Count > 1 && !MatchesBinding(cert, input.LegacyBindings)))
                    findings.Add("EssPathMismatch");
                path.Add(new(id, source, Flags(node.ChainElementStatus), "NotChecked", null));
            }
            if (path.Count < 2 || path[^1].Source != "Anchor") findings.Add("MissingAnchor");
            if (!built && findings.Count == 0) findings.Add("PathBuildFailed");
            string status = built && findings.Count == 0 ? "Valid" : "Invalid";
            if (signature.SigningCertificatePolicyCount != 0)
            {
                if (rules.CertificatePolicies.Count == 0 || signature.HasPolicyQualifiers)
                {
                    findings.Add("EssPoliciesNotEvaluated");
                    if (status == "Valid") status = "Unsupported";
                }
                else if (signature.SigningCertificatePolicies.Any(p => !rules.CertificatePolicies.Contains(p)))
                {
                    findings.Add("EssPolicyMismatch");
                    status = "Invalid";
                }
            }
            string timePolicy = ApplyTimePolicy(signature, rules, window?.ObservedAt ?? at, nodes, findings);
            bool legacy = signature.LegacyDigest || signature.SigningCertificateDigestAlgorithm == "SHA1";
            if (!rules.AllowLegacyDigests && legacy) findings.Add("WeakDigest");
            string policyStatus = timePolicy == "Rejected" || !rules.AllowLegacyDigests && legacy ? "Rejected" :
                status != "Valid" ? "NotChecked" : "Satisfied";

            var selected = rules.CollectEvidence?.Begin();
            string revocation = "NotChecked";
            if (status == "Valid" && (evidence.HasInput || ocsp.HasInput))
            {
                revocation = "NotListed";
                if (window != null) window = window with { Expires = signer.NotAfter.ToUniversalTime() };
                for (int i = 0; i + 1 < nodes.Count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    selected?.Certificate(nodes[i].Certificate);
                    var lists = selected?.Fork();
                    var (crl, hash, baseId, listRevoked) = evidence.Check(nodes[i].Certificate, nodes[i+1].Certificate,
                        nodes, issuers.Values.Concat(embedded.Values), window, lists);
                    if (crl != "Unknown") selected?.Include(lists);
                    var (response, id, responseRevoked) = ocsp.Check(nodes, i, window, selected);
                    var revoked = RevocationDetail.Merge(listRevoked, responseRevoked);
                    string result = crl == "Revoked" || response == "Revoked" ? "Revoked" :
                        response == "Good" ? "Good" : crl == "NotListed" ? "NotListed" : "Unknown";
                    path[i] = path[i] with { Revocation = result, CrlSha256 = hash, BaseCrlSha256 = baseId, OcspSha256 = id,
                        RevokedAtUtc = revoked?.When, RevocationReason = revoked is { Reason: > 0 } known ? known.Reason : null };
                    if (result == "Revoked" || result == "Unknown" && revocation != "Revoked" ||
                        result == "Good" && revocation == "NotListed") revocation = result;
                }
            }
            return new(signature, at, status, findings.Distinct().ToArray(), path.AsReadOnly(), revocation)
            {
                TimestampPolicyStatus = timePolicy, PolicyStatus = policyStatus, SelectedEvidence = selected,
                AssertionHolder = signature.Pades?.CertifiedAttributes > 0 ? signer.RawDataMemory : default
            };
        }
        finally
        {
            foreach (var certificate in embedded.Values) certificate.Dispose();
        }

        static string[] Flags(X509ChainStatus[] status) => status.Where(s => s.Status != X509ChainStatusFlags.NoError)
            .Select(s => s.Status.ToString()).ToArray();

        // RFC 5035 §3. With more than one ESSCertIDv2 our conservative profile
        // requires a match for every issuer selected, including the trust anchor.
        static bool MatchesBinding(X509Certificate2 cert, List<EssBinding> bindings)
        {
            var sha256 = cert.GetCertHash(HashAlgorithmName.SHA256);
            var serial = cert.SerialNumberBytes.Span;
            if (serial.Length > 1 && serial[0] == 0) serial = serial[1..];
            for (int i = 1; i < bindings.Count; i++)
                if (bindings[i].Matches(cert, cert.RawDataMemory.Span, sha256, serial)) return true;
            return false;
        }
    }
}
