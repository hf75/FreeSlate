using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

/// <summary>Public certificate and status material for an offline signing
/// decision. Supply the actual verification instant independently of PDF
/// claims. The caller retains all certificate objects and the private key.</summary>
public sealed record PdfSigningIdentity(X509Certificate2 Certificate, DateTimeOffset VerificationTime,
    IReadOnlyCollection<X509Certificate2> TrustAnchors)
{
    public IReadOnlyCollection<X509Certificate2> Intermediates { get; init; } = [];
    public IReadOnlyCollection<ReadOnlyMemory<byte>> Crls { get; init; } = [];
    public IReadOnlyCollection<ReadOnlyMemory<byte>> OcspResponses { get; init; } = [];
    public PdfPadesAssertionEvaluator? EvaluatePadesAssertion { get; init; }
    /// <summary>Independently reviewed policy versions for PAdES-E-EPES.
    /// Include policies needed for earlier signatures if present.</summary>
    public IReadOnlyDictionary<string,PdfPadesPolicy> PadesPolicies { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,PdfPadesPolicy>.Empty;
}

public sealed partial class PdfDocument
{
    // Use the reader's offline issuer, usage, time and revocation rules for
    // both the proposed signer and the signed evidence actually returned.
    sealed class SigningAuthority
    {
        readonly Dictionary<string, X509Certificate2> anchors, intermediates;
        readonly DateTimeOffset instant;
        readonly string fingerprint;

        internal SigningAuthority(PdfSigningIdentity identity, PdfSignatureRequest request, CancellationToken token)
        {
            ArgumentNullException.ThrowIfNull(identity.Certificate);
            ArgumentNullException.ThrowIfNull(identity.TrustAnchors);
            ArgumentNullException.ThrowIfNull(identity.Intermediates);
            ArgumentNullException.ThrowIfNull(identity.Crls);
            ArgumentNullException.ThrowIfNull(identity.OcspResponses);
            anchors = CollectPathCertificates(identity.TrustAnchors, true);
            intermediates = CollectPathCertificates(identity.Intermediates, false);
            if (anchors.Count == 0 || identity.Certificate.RawDataMemory.Length > 1_048_576)
                throw new ArgumentException("Supply trusted CAs and a signer certificate up to 1 MiB.", nameof(identity));
            instant = identity.VerificationTime.ToUniversalTime();
            fingerprint = identity.Certificate.GetCertHashString(HashAlgorithmName.SHA256);
            var proposed = new PdfSignature(request.Field, "", "", "", request.SubFilter, 0, false, "Pending", "", fingerprint);
            var set = new AsnWriter(AsnEncodingRules.DER);
            using (set.PushSetOf(new Asn1Tag(TagClass.ContextSpecific, 0, true)))
                set.WriteEncodedValue(identity.Certificate.RawDataMemory.Span);
            RequirePath(proposed, new CmsPathInput(set.Encode(), [], []), identity.Crls, identity.OcspResponses, token);
        }

        void RequirePath(PdfSignature signature, CmsPathInput input, IEnumerable<ReadOnlyMemory<byte>> crls,
            IEnumerable<ReadOnlyMemory<byte>> responses, CancellationToken token)
        {
            var rules = new PdfSignaturePolicy { OcspResponses = responses };
            using var evidence = new PathEvidence(intermediates, instant, rules, crls, null, [], token);
            var path = CheckPath(signature, input, anchors, evidence, instant, rules, token);
            if (path.Chain != "Valid" || path.Revocation is not ("Good" or "NotListed"))
                throw new InvalidDataException("A verified signer path and complete revocation checks are required.");
        }

        internal void Verify(PdfSignature signature, CmsPathInput input, bool requireEvidence, CancellationToken token)
        {
            if (signature.CertificateSha256 != fingerprint)
                throw new InvalidDataException("The returned signature used a different certificate.");
            if (requireEvidence)
                RequirePath(signature, input, input.SignedCrls, input.SignedOcsp, token);
        }
    }
}
