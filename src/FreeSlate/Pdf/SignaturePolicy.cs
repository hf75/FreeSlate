using System.Formats.Asn1;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

/// <summary>Local requirements for the offline certificate and timestamp checks.
/// An empty timestamp policy list places no restriction on the TSA policy OID.
/// Caller-provided times are UTC instants independent of a PDF's M entry.</summary>
public sealed record PdfSignaturePolicy
{
    public IReadOnlyCollection<string> TimestampPolicies { get; init; } = [];
    public IReadOnlyCollection<string> CertificatePolicies { get; init; } = [];
    /// <summary>Local policy evaluators keyed by explicit signed policy OID.
    /// No policy is implicitly accepted when absent from this dictionary.</summary>
    public IReadOnlyDictionary<string,PdfPadesPolicy> PadesPolicies { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,PdfPadesPolicy>.Empty;
    /// <summary>SHA-256 certificate fingerprints independently authorized by the caller
    /// to issue usage rights. The default recognizes no usage rights authorities.</summary>
    public IReadOnlyCollection<string> UsageRightsSigners { get; init; } = [];
    public TimeSpan MaximumClockSkew { get; init; } = TimeSpan.Zero;
    public TimeSpan? MaximumTimestampAccuracy { get; init; }
    public bool RequireOrdering { get; init; }
    public string? ExpectedNonceHex { get; init; }
    /// <summary>Required noncritical extension OIDs and exact SHA-256 digests of their extnValue octets.</summary>
    public IReadOnlyDictionary<string,string> RequiredExtensionSha256 { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,string>.Empty;
    public bool RejectAdditionalExtensions { get; init; }
    public bool AllowLegacyDigests { get; init; }
    /// <summary>Use DSS, VRI and embedded revocation data as additional untrusted
    /// inputs. Trust anchors are always supplied separately.</summary>
    public bool UseEmbeddedEvidence { get; init; }
    /// <summary>Caller policy for externally defined signed assertions.
    /// No decision is inferred from an unknown type or a missing callback.</summary>
    public PdfPadesAssertionEvaluator? EvaluatePadesAssertion { get; init; }
    internal PdfEvidencePool? CollectEvidence { get; init; }
    public IEnumerable<ReadOnlyMemory<byte>> OcspResponses { get; init; } = [];
    /// <summary>Caller-attested latest capture times, keyed by SHA-256 of
    /// exact DER CRLs or OCSP responses. These are separate from timestamp
    /// proofs and never establish the identity or validity of an issuer.</summary>
    public IReadOnlyDictionary<string,DateTimeOffset> EvidenceCaptureBounds { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,DateTimeOffset>.Empty;
    public TimeSpan MaximumOcspAgeWithoutNextUpdate { get; init; } = TimeSpan.FromDays(1);
    /// <summary>Requires a matching time stamp on the signature value, with a valid TSA path
    /// and complete revocation checks. A PDF signing date cannot satisfy this option.</summary>
    public bool RequireSignatureTimestamp { get; init; }

    internal PdfSignaturePolicy Snapshot()
    {
        ArgumentNullException.ThrowIfNull(OcspResponses);
        if (MaximumOcspAgeWithoutNextUpdate < TimeSpan.Zero)
            throw new ArgumentOutOfRangeException(nameof(MaximumOcspAgeWithoutNextUpdate));
        if (MaximumClockSkew < TimeSpan.Zero || MaximumClockSkew > TimeSpan.FromDays(1) ||
            MaximumTimestampAccuracy is { } accuracy && accuracy < TimeSpan.Zero)
            throw new ArgumentOutOfRangeException(nameof(MaximumClockSkew));
        static void ValidateOid(string oid)
        {
            if (string.IsNullOrEmpty(oid) || oid.Length > 256) throw new ArgumentException("Expected a policy or extension OID.");
            new AsnWriter(AsnEncodingRules.DER).WriteObjectIdentifier(oid);
        }
        static string[] Values(IReadOnlyCollection<string> source)
        {
            ArgumentNullException.ThrowIfNull(source);
            if (source.Count > 128) throw new ArgumentException("Too many policy identifiers.");
            var values = source.Distinct(StringComparer.Ordinal).ToArray();
            foreach (var value in values) ValidateOid(value);
            return values;
        }
        static string Hex(string value)
        {
            if (string.IsNullOrEmpty(value) || value.Length > 2048) throw new ArgumentException("Invalid hex value.");
            try { return Convert.ToHexString(Convert.FromHexString(value)); }
            catch (FormatException) { throw new ArgumentException("Expected an even number of hexadecimal digits."); }
        }
        ArgumentNullException.ThrowIfNull(EvidenceCaptureBounds);
        if (EvidenceCaptureBounds.Count > 1024) throw new ArgumentException("Too many evidence capture times.");
        Dictionary<string,DateTimeOffset> captures = [];
        foreach (var (digest, captured) in EvidenceCaptureBounds)
        {
            if (digest is not { Length: 64 }) throw new ArgumentException("Expected SHA-256 evidence identifiers.");
            captures.Add(Hex(digest), captured.ToUniversalTime());
        }
        ArgumentNullException.ThrowIfNull(UsageRightsSigners);
        if (UsageRightsSigners.Count > 128 || UsageRightsSigners.Any(x => x is not { Length: 64 }))
            throw new ArgumentException("Expected up to 128 SHA-256 fingerprints of usage rights signers.");
        ArgumentNullException.ThrowIfNull(RequiredExtensionSha256);
        if (RequiredExtensionSha256.Count > 128) throw new ArgumentException("Too many timestamp extensions.");
        Dictionary<string,string> expected = [];
        foreach (var (oid, digest) in RequiredExtensionSha256)
        {
            ValidateOid(oid);
            if (digest is not { Length: 64 }) throw new ArgumentException("Expected a SHA-256 digest.");
            expected.Add(oid, Hex(digest));
        }
        ArgumentNullException.ThrowIfNull(PadesPolicies);
        if (PadesPolicies.Count > 128) throw new ArgumentException("Too many explicit signature policies.");
        Dictionary<string,PdfPadesPolicy> pades = new(StringComparer.Ordinal);
        foreach (var (oid,rule) in PadesPolicies)
        {
            ValidateOid(oid);
            ArgumentNullException.ThrowIfNull(rule);
            ArgumentNullException.ThrowIfNull(rule.Evaluate);
            int size = rule.DigestAlgorithm switch
            {
                "SHA1" or "RIPEMD160" => 40, "SHA256" or "SHA3-256" => 64, "SHA384" or "SHA3-384" => 96,
                "SHA512" or "SHA3-512" or "SHAKE256" => 128, _ => 0
            };
            if (size == 0 || rule.DigestHex?.Length != size || rule.DigestHex.All(c => c == '0'))
                throw new ArgumentException("An explicit policy requires a known digest of the declared size.");
            if (rule.SupersededSeedValues is not { Count: <= 5 } || rule.SupersededSeedValues.Any(name =>
                name is not ("Filter" or "SubFilter" or "Reasons" or "DigestMethod" or "TimeStamp")))
                throw new ArgumentException("Unsupported signature policy seed override.");
            pades.Add(oid,rule with { DigestHex = Hex(rule.DigestHex),
                SupersededSeedValues = Array.AsReadOnly(rule.SupersededSeedValues.Distinct().ToArray()) });
        }
        return this with { UsageRightsSigners = UsageRightsSigners.Select(Hex).Distinct().ToArray(),
            PadesPolicies = pades.AsReadOnly(), EvidenceCaptureBounds = captures.AsReadOnly(),
            TimestampPolicies = Values(TimestampPolicies), CertificatePolicies = Values(CertificatePolicies),
            RequiredExtensionSha256 = expected.AsReadOnly(), ExpectedNonceHex = ExpectedNonceHex == null ? null : Hex(ExpectedNonceHex) };
    }
}

public sealed partial class PdfDocument
{
    // Keep path, claimed generation time, and requested timestamp constraints
    // separate. Accuracy denotes an interval, not a shift of the timestamp.
    static string ApplyTimePolicy(PdfSignature signature, PdfSignaturePolicy rules, DateTimeOffset at,
        X509ChainElementCollection nodes, List<string> findings)
    {
        if (signature.SubFilter != "ETSI.RFC3161") return "NotApplicable";
        int start = findings.Count;
        if (signature.TimestampUtc is not DateTimeOffset generated) return "NotChecked";
        long tolerance = (signature.TimestampAccuracyMicroseconds ?? 0) * 10;
        if (generated.UtcTicks + tolerance > at.UtcTicks + rules.MaximumClockSkew.Ticks)
            findings.Add("TimestampInFuture");
        if (nodes.Count == 0) findings.Add("TimestampPathMissing");
        foreach (var node in nodes)
        {
            var cert = node.Certificate;
            if (generated.UtcTicks - tolerance < cert.NotBefore.ToUniversalTime().Ticks ||
                generated.UtcTicks + tolerance > cert.NotAfter.ToUniversalTime().Ticks)
            {
                findings.Add("TimestampOutsideValidity");
                break;
            }
        }
        if (rules.TimestampPolicies.Count > 0 && (signature.TimestampPolicy == null ||
            !rules.TimestampPolicies.Contains(signature.TimestampPolicy))) findings.Add("TimestampPolicyMismatch");
        if (rules.RequireOrdering && !signature.TimestampOrdering) findings.Add("TimestampNotOrdered");
        if (rules.MaximumTimestampAccuracy is TimeSpan maximum &&
            (signature.TimestampAccuracyMicroseconds == null || tolerance > maximum.Ticks)) findings.Add("TimestampAccuracy");
        if (rules.ExpectedNonceHex != null && rules.ExpectedNonceHex != signature.TimestampNonceHex)
            findings.Add("TimestampNonceMismatch");
        foreach (var (oid, value) in rules.RequiredExtensionSha256)
            if (signature.TimestampExtensionSha256.GetValueOrDefault(oid) != value)
                findings.Add("TimestampExtensionMismatch");
        if (rules.RejectAdditionalExtensions &&
            signature.TimestampExtensionSha256.Keys.Any(id => !rules.RequiredExtensionSha256.ContainsKey(id)))
            findings.Add("TimestampUnknownExtension");
        return findings.Count == start ? "Satisfied" : "Rejected";
    }
}
