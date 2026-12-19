using System.Formats.Asn1;
using System.Security.Cryptography;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A signed reference to an external policy. The hash is over the input
/// defined by that policy. Nothing is fetched or trusted by the PDF reader.</summary>
public sealed record PdfPadesPolicyReference(string Id, string DigestAlgorithm, string DigestHex,
    IReadOnlyList<string> Qualifiers)
{
    public bool HasKnownHash => DigestHex.Any(c => c != '0');
}

/// <summary>Profile claims in ETSI.CAdES.detached, distinct from CMS integrity,
/// certificate trust, effective signing time and acceptance of a policy.</summary>
public sealed record PdfPadesAttributes(string Profile, DateTimeOffset? SigningTimeUtc, bool HasSignerLocation,
    string? CommitmentType, PdfPadesPolicyReference? Policy, PdfSignature? ContentTimestamp,
    IReadOnlyList<string> Findings, IReadOnlyList<string> Limitations)
{
    public int ClaimedAttributes { get; init; }
    public int CertifiedAttributes { get; init; }
    public int SignedAssertions { get; init; }
    public IReadOnlyList<PdfPadesAssertion> ExternalAssertions { get; init; } = [];
    public bool HasCommitmentQualifiers { get; init; }
}

/// <summary>Application approval of one policy version. The supplied digest pins
/// the exact external policy. The evaluator is responsible for all of its rules.</summary>
public sealed record PdfPadesPolicy(string DigestAlgorithm, string DigestHex, Func<PdfSignatureChain,bool> Evaluate)
{
    /// <summary>Workflow entries this policy explicitly replaces while signing.
    /// Allowed names are Filter, SubFilter, Reasons, DigestMethod and TimeStamp.
    /// The evaluator must enforce the replacement constraints.</summary>
    public IReadOnlyCollection<string> SupersededSeedValues { get; init; } = [];
}

public sealed partial class PdfDocument
{
    // The CMS chain can be valid even when the PDF profile or an explicitly
    // referenced policy is not. Never promote an unverified result, or use
    // document-supplied seed values as the verifier's own policy.
    static PdfSignatureChain ApplyPadesRules(PdfSignatureChain result, PdfSignaturePolicy rules,
        CancellationToken token, ref int remaining)
    {
        if (result.Signature.Pades is not { } info) return result;
        PdfSignatureChain Mark(string status, params IReadOnlyList<string> reasons) => result with
        {
            PolicyStatus = result.PolicyStatus == "Rejected" ? "Rejected" : status,
            Findings = [.. result.Findings, .. reasons]
        };
        if (info.Findings.Count > 0) return Mark("Rejected",info.Findings);
        if (!result.Signature.CoveredRevision.HasValue)
            return Mark("NotChecked","PadesUnverifiedCoverage");
        if (info.Limitations.Any(code => code != "PadesExternalAssertion"))
            return Mark("NotChecked", info.Limitations);
        if (result.ContentTimestamp is { } content)
        {
            if (content.Chain == "Invalid" || content.PolicyStatus == "Rejected" || content.Revocation == "Revoked")
                return Mark("Rejected","PadesContentTimestampInvalid");
            if (content.Chain != "Valid" || content.TimestampPolicyStatus != "Satisfied" ||
                content.PolicyStatus != "Satisfied" || content.Revocation == "Unknown")
                return Mark("NotChecked","PadesContentTimestampNotVerified");
        }
        if (info.ExternalAssertions.Count > 0)
        {
            result = ApplyAssertionRules(result, info, rules, token, ref remaining);
            if (result.ExternalAssertionStatus != "AcceptedByCaller") return result;
        }
        if (info.Policy is not { } policy) return result;
        if (!policy.HasKnownHash || !rules.PadesPolicies.TryGetValue(policy.Id,out var rule))
            return Mark("NotChecked","PadesPolicyNotEvaluated");
        if (policy.DigestAlgorithm != rule.DigestAlgorithm ||
            !string.Equals(policy.DigestHex,rule.DigestHex,StringComparison.OrdinalIgnoreCase))
            return Mark("Rejected","PadesPolicyMismatch");
        if (!rules.AllowLegacyDigests && policy.DigestAlgorithm is "SHA1" or "RIPEMD160")
            return Mark("Rejected","PadesWeakPolicyHash");
        if (result.PolicyStatus != "Satisfied") return result;
        return rule.Evaluate(result) ? result : Mark("Rejected","PadesPolicyRejected");
    }

    // ISO 32000-2 12.8.3.4 and EN 319 122-1 5.2. These checks are independent
    // of the cryptographic match. An author may correctly sign a nonconforming
    // set of attributes. Do not lose that distinction or trust the attributes.
    sealed partial class PadesReader(Dict dictionary)
    {
        const string Aa = "1.2.840.113549.1.9.16.2.";
        const string PolicyId = Aa + "15", Commitment = Aa + "16", Location = Aa + "17",
            ContentTime = Aa + "20", ReferenceId = Aa + "10", Identifier = Aa + "7", Hints = Aa + "4",
            SigningTime = "1.2.840.113549.1.9.5", AttributesV2 = "0.4.0.19122.1.1";
        readonly HashSet<string> seen = new(StringComparer.Ordinal);
        readonly HashSet<string> errors = new(StringComparer.Ordinal);
        readonly HashSet<string> unsupported = new(StringComparer.Ordinal);
        readonly int[] assertions = new int[3];
        DateTimeOffset? time;
        string? commitment;
        bool qualifiers, parsed, policySeen;
        PdfPadesPolicyReference? policy;
        PdfSignature? timestamp;
        public CmsPathInput? TimestampPath { get; private set; }

        public void Problem(string code) => errors.Add(code);
        public void CheckedAttributes(bool binding)
        {
            parsed = true;
            if (!binding) Problem("PadesMissingBinding");
        }

        public PdfPadesAttributes Finish()
        {
            if (dictionary.Get("Cert") != null) Problem("PadesCertificate");
            if (seen.Contains(SigningTime) && dictionary.Get("M") != null) Problem("PadesTimeConflict");
            if (seen.Contains(Location) && dictionary.Get("Location") != null) Problem("PadesLocationConflict");
            if (seen.Contains(Commitment) && dictionary.Get("Reason") != null) Problem("PadesReasonConflict");
            string profile = !parsed || policySeen && policy == null ? "Undetermined" :
                policy == null ? "PAdES-E-BES" : "PAdES-E-EPES";
            return new(profile,time,seen.Contains(Location),commitment,policy,timestamp,
                errors.Order().ToArray(),unsupported.Order().ToArray())
            {
                HasCommitmentQualifiers = qualifiers, ClaimedAttributes = assertions[0],
                CertifiedAttributes = assertions[1], SignedAssertions = assertions[2], ExternalAssertions = external.AsReadOnly()
            };
        }

        // A separate reader leaves the bytes used for digest verification intact.
        // Every supported attribute has exactly one AttributeValue.
        public void Read(string key, AsnReader values, bool signed, string field,
            ReadOnlyMemory<byte> first, ReadOnlyMemory<byte> second)
        {
            if (key is "1.2.840.113549.1.9.6" or ReferenceId or Identifier or Hints)
            {
                Problem("PadesForbiddenAttribute");
                return;
            }
            if (key is not (SigningTime or PolicyId or Commitment or Location or AttributesV2 or ContentTime)) return;
            if (key == PolicyId) policySeen = true;
            if (!signed) { Problem("PadesUnsignedAttribute"); return; }
            if (!seen.Add(key)) { Problem("PadesDuplicateAttribute"); return; }
            try
            {
                var value = new AsnReader(values.ReadEncodedValue(), AsnEncodingRules.DER);
                values.ThrowIfNotEmpty();
                switch (key)
                {
                    case SigningTime:
                        if (value.PeekTag() == Asn1Tag.UtcTime) time = value.ReadUtcTime(2049);
                        else
                        {
                            var bytes = value.PeekContentBytes();
                            time = value.ReadGeneralizedTime();
                            Require(time.Value.Year is < 1950 or >= 2050 && bytes.Length == 15);
                        }
                        break;
                    case Location: ReadLocation(value.ReadSequence()); break;
                    case Commitment:
                        var type = value.ReadSequence();
                        commitment = Oid(type);
                        qualifiers = Qualifiers(type,false).Count != 0;
                        break;
                    case PolicyId: policy = ReadPolicy(value.ReadSequence()); break;
                    case AttributesV2: ReadAssertions(value.ReadSequence()); break;
                    case ContentTime:
                        var encoded = value.ReadEncodedValue();
                        timestamp = new(field,"","","","ETSI.RFC3161",0,false,"Unsupported","","");
                        try
                        {
                            timestamp = VerifyCms(timestamp,encoded.ToArray(),first,second,out var input,1);
                            TimestampPath = input;
                        }
                        catch (Exception ex) when (ex is AsnContentException or CryptographicException or
                            InvalidDataException or ArgumentException)
                        {
                            timestamp = timestamp with { Integrity = "Malformed" };
                        }
                        catch (NotSupportedException) { }
                        if (timestamp.Integrity is "Mismatch" or "Malformed") Problem("PadesContentTimestamp");
                        else if (timestamp.Integrity != "Match") unsupported.Add("PadesContentTimestampNotVerified");
                        break;
                }
                value.ThrowIfNotEmpty();
            }
            catch (Exception ex) when (ex is AsnContentException or InvalidDataException or ArgumentException or OverflowException)
            {
                Problem(key == PolicyId ? "PadesSignaturePolicy" : "PadesAttributeEncoding");
            }
        }

        static void Require(bool condition)
        {
            if (!condition) throw new InvalidDataException("Malformed PAdES attribute.");
        }

        static string Oid(AsnReader value)
        {
            Require(value.PeekContentBytes().Length <= 256);
            return value.ReadObjectIdentifier();
        }

        static List<string> Qualifiers(AsnReader owner, bool required)
        {
            List<string> result = [];
            if (!owner.HasData) return result;
            var list = owner.ReadSequence();
            owner.ThrowIfNotEmpty();
            Require(list.HasData);
            while (list.HasData)
            {
                Require(result.Count < 128);
                var qualifier = list.ReadSequence();
                result.Add(Oid(qualifier));
                if (required || qualifier.HasData) qualifier.ReadEncodedValue();
                qualifier.ThrowIfNotEmpty();
            }
            return result;
        }

        PdfPadesPolicyReference ReadPolicy(AsnReader entry)
        {
            string id = Oid(entry);
            var pair = entry.ReadSequence();
            var identifier = pair.ReadSequence();
            string algorithm = Oid(identifier);
            var digest = HashName(algorithm);
            if (identifier.HasData) identifier.ReadNull();
            identifier.ThrowIfNotEmpty();
            Require(pair.PeekContentBytes().Length is > 0 and <= 128);
            byte[] hash = pair.ReadOctetString();
            pair.ThrowIfNotEmpty();
            if (digest.Name == null) unsupported.Add("PadesPolicyAlgorithm");
            else if (hash.AsSpan().IndexOfAnyExcept((byte)0) != -1)
                Require(hash.Length == SignatureDigest(digest).GetDigestSize());
            var details = Qualifiers(entry,true);
            return new(id,digest.Name ?? algorithm,Convert.ToHexString(hash),details.AsReadOnly());
        }

        static Asn1Tag Context(int number) => new(TagClass.ContextSpecific,number,true);

        // SignerLocation uses explicitly tagged DirectoryString choices.
        // Consume and validate values without exporting a signer's address.
        static void DirectoryString(AsnReader input)
        {
            var tag = input.PeekTag();
            Require(tag.TagClass == TagClass.Universal && tag.TagValue is 12 or 19 or 20 or 28 or 30 &&
                input.PeekContentBytes().Length is > 0 and <= 65536 && !tag.IsConstructed);
            if (tag.TagValue == 28)
            {
                var bytes = input.PeekContentBytes().Span;
                Require(bytes.Length % 4 == 0);
                for (int i = 0; i < bytes.Length; i += 4)
                    Require(System.Text.Rune.IsValid(System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(bytes[i..])));
                input.ReadEncodedValue();
            }
            else input.ReadCharacterString((UniversalTagNumber)tag.TagValue);
        }

        static void ReadLocation(AsnReader location)
        {
            Require(location.HasData);
            for (int i = 0; i < 3 && location.HasData; i++)
            {
                if (location.PeekTag() != Context(i)) continue;
                var field = location.ReadSequence(Context(i));
                if (i < 2) DirectoryString(field);
                else
                {
                    var lines = field.ReadSequence();
                    Require(lines.HasData);
                    for (int j = 0; lines.HasData; j++) { Require(j < 6); DirectoryString(lines); }
                }
                field.ThrowIfNotEmpty();
            }
            location.ThrowIfNotEmpty();
        }

        void ReadAssertions(AsnReader fields)
        {
            Require(fields.HasData);
            for (int i = 0; i < 3 && fields.HasData; i++)
            {
                if (fields.PeekTag() != Context(i)) continue;
                var field = fields.ReadSequence(Context(i));
                var list = field.ReadSequence();
                field.ThrowIfNotEmpty();
                Require(list.HasData);
                while (list.HasData)
                {
                    Require(++assertions[i] <= 128);
                    if (i == 1)
                    {
                        var tag = list.PeekTag();
                        Require(tag == Context(0) || tag == Context(1));
                        var encoded = list.ReadSequence(tag);
                        if (tag == Context(0)) External("AttributeCertificate", null, encoded.ReadEncodedValue());
                        else
                        {
                            var cert = encoded.ReadSequence();
                            External("OtherAttributeCertificate", Oid(cert), cert.ReadEncodedValue());
                            cert.ThrowIfNotEmpty();
                        }
                        encoded.ThrowIfNotEmpty();
                    }
                    else
                    {
                        var entry = list.ReadSequence();
                        string type = Oid(entry);
                        if (i == 0)
                        {
                            var items = entry.ReadSetOf();
                            Require(items.HasData);
                            for (int j = 0; items.HasData; j++) { Require(j < 128); ValidateValue(items, 0); }
                        }
                        else External("SignedAssertion", type, entry.ReadEncodedValue());
                        entry.ThrowIfNotEmpty();
                    }
                }
            }
            fields.ThrowIfNotEmpty();
        }
    }
}
