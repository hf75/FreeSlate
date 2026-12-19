using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // RFC 5035 §4. The issuerSerial is an additional condition on the
    // certificate selected by the first signed hash, independent of CMS sid.
    sealed record EssBinding(HashAlgorithmName HashName, byte[] Hash, ReadOnlyMemory<byte> Issuer,
        ReadOnlyMemory<byte> Serial)
    {
        public static EssBinding? Read(AsnReader id, HashAlgorithmName algorithm)
        {
            if (!id.TryReadPrimitiveOctetString(out var hash) ||
                hash.Length != SignatureDigest(algorithm).GetDigestSize())
                throw new InvalidDataException("Incorrect signing certificate hash length.");
            ReadOnlyMemory<byte> issuer = default, serial = default;
            if (id.HasData)
            {
                var pair = id.ReadSequence();
                var names = pair.ReadSequence();
                var directoryName = new Asn1Tag(TagClass.ContextSpecific, 4, true);
                if (!names.HasData || names.PeekTag() != directoryName) return null;
                var directory = names.ReadSequence(directoryName);
                if (!directory.HasData || directory.PeekTag() != Asn1Tag.Sequence) return null;
                issuer = directory.ReadEncodedValue();
                directory.ThrowIfNotEmpty();
                names.ThrowIfNotEmpty();
                serial = pair.ReadIntegerBytes();
                pair.ThrowIfNotEmpty();
                if (serial.Span[0] >= 128) throw new InvalidDataException("Negative certificate serial.");
                if (serial.Length > 1 && serial.Span[0] == 0) serial = serial[1..];
            }
            id.ThrowIfNotEmpty();
            return new(algorithm, hash.ToArray(), issuer, serial);
        }

        public bool Matches(X509Certificate2 certificate, ReadOnlySpan<byte> der,
            ReadOnlySpan<byte> sha256, ReadOnlySpan<byte> serial)
        {
            if (!Issuer.IsEmpty && (!Issuer.Span.SequenceEqual(certificate.IssuerName.RawData) ||
                !Serial.Span.SequenceEqual(serial))) return false;
            if (HashName == HashAlgorithmName.SHA256)
                return CryptographicOperations.FixedTimeEquals(Hash, sha256);
            return CryptographicOperations.FixedTimeEquals(Hash, ComputeDigest(HashName, der));
        }
    }

    // Parse policy identifiers and qualifier envelopes only. The policy
    // assertions are for path validation, outside the byte integrity check.
    static bool ReadEssPolicies(AsnReader binding, List<string> ids, ref bool hasQualifiers)
    {
        if (!binding.HasData) return true;
        var policies = binding.ReadSequence();
        binding.ThrowIfNotEmpty();
        int count = 0, budget = 256;
        while (policies.HasData)
        {
            if (++count > 128) return false;
            var policy = policies.ReadSequence();
            ids.Add(policy.ReadObjectIdentifier());
            if (!policy.HasData) continue;
            hasQualifiers = true;
            var qualifiers = policy.ReadSequence();
            policy.ThrowIfNotEmpty();
            if (!qualifiers.HasData) throw new InvalidDataException("Empty policy qualifier list.");
            while (qualifiers.HasData)
            {
                if (--budget < 0) return false;
                var qualifier = qualifiers.ReadSequence();
                qualifier.ReadObjectIdentifier();
                qualifier.ReadEncodedValue();
                qualifier.ThrowIfNotEmpty();
            }
        }
        return true;
    }

    static bool SupportedAuthorityName(ReadOnlyMemory<byte> encoded)
    {
        var name = new AsnReader(encoded, AsnEncodingRules.DER);
        var tag = name.PeekTag();
        if (tag.TagClass != TagClass.ContextSpecific) return false;
        switch (tag.TagValue)
        {
            case 4:
                var directory = name.ReadSequence(tag);
                if (!directory.ReadSequence().HasData) return false;
                directory.ThrowIfNotEmpty();
                break;
            case 1 or 2 or 6:
                if (encoded.Length > 8192 || name.ReadCharacterString(UniversalTagNumber.IA5String, tag).Length == 0)
                    return false;
                break;
            case 7:
                if (!name.TryReadPrimitiveOctetString(out var ip, tag) || ip.Length is not (4 or 16)) return false;
                break;
            case 8:
                name.ReadObjectIdentifier(tag);
                break;
            default:
                return false;
        }
        return !name.HasData;
    }

    // RFC 3161 §2.4.2 and RFC 5816 §2.2.2. Only exact DER equality is
    // supported. Do not equate names through formatted strings or DNS lookups.
    static bool MatchesTimestampAuthority(ReadOnlyMemory<byte> encoded, X509Certificate2 certificate)
    {
        if (encoded.Span[0] == 0xa4)
        {
            var name = new AsnReader(encoded, AsnEncodingRules.DER);
            var directory = name.ReadSequence(new Asn1Tag(TagClass.ContextSpecific, 4, true));
            if (directory.ReadEncodedValue().Span.SequenceEqual(certificate.SubjectName.RawData)) return true;
        }
        if (certificate.Extensions["2.5.29.17"] is not { } alternativeNames) return false;
        var der = new AsnReader(alternativeNames.RawData, AsnEncodingRules.DER);
        var names = der.ReadSequence();
        der.ThrowIfNotEmpty();
        bool found = false;
        int remaining = 1024;
        while (names.HasData)
        {
            if (--remaining < 0) return false;
            found |= names.ReadEncodedValue().Span.SequenceEqual(encoded.Span);
        }
        return found;
    }
}
