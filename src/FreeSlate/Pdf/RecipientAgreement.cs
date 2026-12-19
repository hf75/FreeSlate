using System.Buffers.Binary;
using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate.Pdf;

sealed partial class Security
{
    static bool IssuerMatches(AsnReader id, X509Certificate2 certificate)
    {
        bool match = id.ReadEncodedValue().Span.SequenceEqual(certificate.IssuerName.RawData);
        var serial = id.ReadIntegerBytes().Span;
        id.ThrowIfNotEmpty();
        if (serial.IsEmpty || serial[0] >= 128)
            throw new InvalidDataException("Negative CMS recipient serial number.");
        return match && serial.TrimStart((byte)0).SequenceEqual(certificate.SerialNumberBytes.Span.TrimStart((byte)0));
    }

    static bool IdentifierMatches(byte[] id, X509Certificate2 certificate)
    {
        if (certificate.Extensions["2.5.29.14"] is not { } ext) return false;
        var expected = new AsnReader(ext.RawData, AsnEncodingRules.DER);
        bool match = id.AsSpan().SequenceEqual(expected.ReadOctetString());
        expected.ThrowIfNotEmpty();
        return match;
    }

    static void CheckUsage(X509Certificate2 certificate, X509KeyUsageFlags permitted)
    {
        if (certificate.Extensions["2.5.29.15"] is X509KeyUsageExtension usage && (usage.KeyUsages & permitted) == 0)
            throw new UnauthorizedAccessException("Certificate key usage does not permit the selected recipient operation.");
    }

    static byte[]? TransportKey(AsnReader info, X509Certificate2 certificate)
    {
        if (!info.TryReadInt32(out int version)) throw new InvalidDataException("Invalid recipient version.");
        bool matches = version switch
        {
            0 => IssuerMatches(info.ReadSequence(), certificate),
            2 => IdentifierMatches(info.ReadOctetString(new Asn1Tag(TagClass.ContextSpecific, 0)), certificate),
            _ => throw new InvalidDataException("Invalid key transport recipient version.")
        };
        if (!matches) return null;
        if (certificate.PublicKey.Oid.Value != "1.2.840.113549.1.1.1")
            throw new NotSupportedException("Unsupported PDF certificate key restrictions.");
        CheckUsage(certificate, X509KeyUsageFlags.KeyEncipherment);
        var padding = KeyTransport(info.ReadSequence());
        using var key = certificate.GetRSAPrivateKey() ?? throw new NotSupportedException("RSA key required.");
        var wrapped = info.ReadOctetString();
        info.ThrowIfNotEmpty();
        return key.Decrypt(wrapped, padding);
    }

    // RFC 5652 6.2.2 and RFC 5753 3.1. The certificate identifies a
    // recipient in the nested list. Do not select by position or curve.
    static byte[]? AgreementKey(AsnReader info, X509Certificate2 certificate, ref int remaining)
    {
        static Asn1Tag Context(int n) => new(TagClass.ContextSpecific, n, true);
        if (!info.TryReadInt32(out int version) || version != 3)
            throw new InvalidDataException("Invalid key agreement recipient version.");
        var originator = info.ReadSequence(Context(0));
        byte[]? ukm = null;
        if (info.PeekTag() == Context(1))
        {
            var field = info.ReadSequence(Context(1));
            if (field.PeekContentBytes().Length > 65536) throw new NotSupportedException("CMS user keying material limit.");
            ukm = field.ReadOctetString();
            field.ThrowIfNotEmpty();
        }
        var algorithm = info.ReadSequence();
        var recipients = info.ReadSequence();
        info.ThrowIfNotEmpty();
        byte[]? wrapped = null;
        while (recipients.HasData)
        {
            if (--remaining < 0) throw new InvalidDataException("Too many key agreement records.");
            var entry = recipients.ReadSequence();
            bool matches;
            if (entry.PeekTag() == Asn1Tag.Sequence) matches = IssuerMatches(entry.ReadSequence(), certificate);
            else
            {
                var id = entry.ReadSequence(Context(0));
                matches = IdentifierMatches(id.ReadOctetString(), certificate);
                if (id.HasData && id.PeekTag().HasSameClassAndValue(new Asn1Tag(UniversalTagNumber.GeneralizedTime)))
                    id.ReadGeneralizedTime();
                if (id.HasData)
                {
                    var other = id.ReadSequence();
                    other.ReadObjectIdentifier();
                    if (other.HasData) other.ReadEncodedValue();
                    other.ThrowIfNotEmpty();
                }
                id.ThrowIfNotEmpty();
            }
            if (!matches) continue;
            if (wrapped != null) throw new InvalidDataException("Duplicate matching CMS recipient keys.");
            wrapped = entry.ReadOctetString();
            entry.ThrowIfNotEmpty();
        }
        if (wrapped == null) return null;
        CheckUsage(certificate, X509KeyUsageFlags.KeyAgreement);
        if (originator.PeekTag() != Context(1))
            throw new NotSupportedException("Expected an ephemeral CMS originator public key.");
        var origin = originator.ReadSequence(Context(1));
        originator.ThrowIfNotEmpty();
        var originAlgorithm = origin.ReadSequence();
        if (originAlgorithm.ReadObjectIdentifier() != "1.2.840.10045.2.1")
            throw new NotSupportedException("Unsupported CMS originator algorithm.");
        using var recipient = certificate.GetECDiffieHellmanPrivateKey() ??
            throw new NotSupportedException("An ECDH recipient private key is required.");
        var curve = recipient.ExportParameters(false).Curve;
        if (curve.Oid.Value is not ("1.2.840.10045.3.1.7" or "1.3.132.0.34" or "1.3.132.0.35"))
            throw new NotSupportedException("Unsupported CMS agreement curve.");
        if (originAlgorithm.HasData)
        {
            if (originAlgorithm.PeekTag() == Asn1Tag.Null) originAlgorithm.ReadNull();
            else if (originAlgorithm.ReadObjectIdentifier() != curve.Oid.Value)
                throw new InvalidDataException("Mismatched CMS agreement curves.");
        }
        originAlgorithm.ThrowIfNotEmpty();
        var point = origin.ReadBitString(out int unused);
        origin.ThrowIfNotEmpty();
        int size = (recipient.KeySize + 7) / 8;
        if (unused != 0 || point.Length != 2 * size + 1 || point[0] != 4)
            throw new InvalidDataException("Expected an uncompressed CMS originator point.");
        // The platform validates the point and performs the private-key operation.
        ECDiffieHellman Originator()
        {
            try
            {
                return ECDiffieHellman.Create(new ECParameters
                {
                    Curve = curve, Q = new ECPoint { X = point[1..(1 + size)], Y = point[(1 + size)..] }
                });
            }
            catch (Exception ex) when (ex is PlatformNotSupportedException or CryptographicException or ArgumentException)
            {
                throw new InvalidDataException("Invalid CMS originator point for recipient curve.", ex);
            }
        }
        using var sender = Originator();
        using var senderKey = sender.PublicKey;

        // The admitted NIST curves have cofactor 1. Both agreement families
        // therefore use the same provider operation on these curves.
        var hash = algorithm.ReadObjectIdentifier() switch
        {
            "1.3.133.16.840.63.0.2" or "1.3.133.16.840.63.0.3" => HashAlgorithmName.SHA1,
            "1.3.132.1.11.1" or "1.3.132.1.14.1" => HashAlgorithmName.SHA256,
            "1.3.132.1.11.2" or "1.3.132.1.14.2" => HashAlgorithmName.SHA384,
            "1.3.132.1.11.3" or "1.3.132.1.14.3" => HashAlgorithmName.SHA512,
            _ => throw new NotSupportedException("Unsupported CMS agreement key derivation.")
        };
        var wrap = algorithm.ReadSequence();
        algorithm.ThrowIfNotEmpty();
        string oid = wrap.ReadObjectIdentifier();
        int bytes = oid switch
        {
            desWrap => 24,
            "2.16.840.1.101.3.4.1.5" or "2.16.840.1.101.3.4.1.8" => 16,
            "2.16.840.1.101.3.4.1.25" or "2.16.840.1.101.3.4.1.28" => 24,
            "2.16.840.1.101.3.4.1.45" or "2.16.840.1.101.3.4.1.48" => 32,
            _ => throw new NotSupportedException("Unsupported CMS wrapping algorithm.")
        };
        if (oid == desWrap) wrap.ReadNull();
        wrap.ThrowIfNotEmpty();

        if (wrapped.Length is < 16 or > 40 || wrapped.Length % 8 != 0)
            throw new InvalidDataException("Invalid wrapped CMS content key length.");
        var kek=AgreementWrappingKey(recipient,senderKey,hash,oid,ukm,bytes);
        try
        {
            if (oid == desWrap) return UnwrapTripleDes(kek, wrapped);
            using var aes = Aes.Create();
            aes.Key = kek;
            return oid.EndsWith('8') ? aes.DecryptKeyWrapPadded(wrapped) : Unwrap(aes, wrapped);
        }
        finally { CryptographicOperations.ZeroMemory(kek); }
    }

    const string desWrap = "1.2.840.113549.1.9.16.3.6";
    static byte[] AgreementWrappingKey(ECDiffieHellman recipient,ECDiffieHellmanPublicKey senderKey,
        HashAlgorithmName hash,string oid,byte[]? ukm,int bytes)
    {
        static Asn1Tag Context(int n) => new(TagClass.ContextSpecific, n, true);
        var shared = new AsnWriter(AsnEncodingRules.DER);
        shared.PushSequence();
        shared.PushSequence();
        shared.WriteObjectIdentifier(oid);
        if (oid == desWrap) shared.WriteNull();
        shared.PopSequence();
        if (ukm != null)
        {
            shared.PushSequence(Context(0));
            shared.WriteOctetString(ukm);
            shared.PopSequence(Context(0));
        }
        shared.PushSequence(Context(2));
        Span<byte> fieldSize = stackalloc byte[4];
        BinaryPrimitives.WriteInt32BigEndian(fieldSize, bytes * 8);
        shared.WriteOctetString(fieldSize);
        shared.PopSequence(Context(2));
        shared.PopSequence();
        byte[] context = shared.Encode();
        Span<byte> counter = stackalloc byte[4];
        byte[] kek = new byte[bytes];
        byte[] secret = recipient.DeriveRawSecretAgreement(senderKey);
        try
        {
            using var kdf = IncrementalHash.CreateHash(hash);
            for (int i = 1, start = 0; start < kek.Length; i++)
            {
                BinaryPrimitives.WriteInt32BigEndian(counter, i);
                kdf.AppendData(secret);
                kdf.AppendData(counter);
                kdf.AppendData(context);
                var digest = kdf.GetHashAndReset();
                int take = Math.Min(bytes - start, digest.Length);
                digest.AsSpan(0, take).CopyTo(kek.AsSpan(start));
                CryptographicOperations.ZeroMemory(digest);
                start += take;
            }
            return kek;
        }
        catch
        {
            CryptographicOperations.ZeroMemory(kek);
            throw;
        }
        finally { CryptographicOperations.ZeroMemory(secret); }
    }

    // RFC 3217 3.2. Read legacy envelopes, including the checksum and
    // DES parity checks, without choosing this algorithm for new content.
    static byte[] UnwrapTripleDes(byte[] kek, byte[] wrapped)
    {
        if (wrapped.Length != 40) throw new InvalidDataException("Invalid Triple-DES wrap length.");
        using var des = TripleDES.Create();
        des.Key = kek;
        var reversed = des.DecryptCbc(wrapped, Convert.FromHexString("4ADDA22C79E82105"), PaddingMode.None);
        System.Array.Reverse(reversed);
        var checkedKey = des.DecryptCbc(reversed.AsSpan(8), reversed.AsSpan(0, 8), PaddingMode.None);
        try
        {
            var key = checkedKey.AsSpan(0, 24);
            Span<byte> digest = stackalloc byte[20];
            SHA1.HashData(key, digest);
            bool valid = CryptographicOperations.FixedTimeEquals(digest[..8], checkedKey.AsSpan(24));
            foreach (byte value in key) valid &= (System.Numerics.BitOperations.PopCount((uint)value) & 1) == 1;
            if (!valid) throw new CryptographicException("Invalid wrapped key.");
            return key.ToArray();
        }
        finally
        {
            CryptographicOperations.ZeroMemory(reversed);
            CryptographicOperations.ZeroMemory(checkedKey);
        }
    }

    // RFC 3394 2.2.2, 2.2.3.1. .NET exposes the distinct padded variant
    // directly. Classic CMS AES key wrap has the fixed A6 integrity value.
    internal static byte[] Unwrap(Aes aes, byte[] wrapped)
    {
        if (wrapped.Length < 24) throw new InvalidDataException("Short CMS AES key wrap.");
        int n = wrapped.Length / 8 - 1;
        Span<byte> half = stackalloc byte[32];
        Span<byte> block = stackalloc byte[16];
        Span<byte> decrypted = stackalloc byte[16];
        wrapped.AsSpan(8).CopyTo(half);
        ulong a = BinaryPrimitives.ReadUInt64BigEndian(wrapped);
        try
        {
            for (int j = 5; j >= 0; j--)
                for (int i = n; i >= 1; i--)
                {
                    BinaryPrimitives.WriteUInt64BigEndian(block, a ^ (uint)(n*j+i));
                    var r = half.Slice((i-1)*8, 8);
                    r.CopyTo(block[8..]);
                    aes.DecryptEcb(block, decrypted, PaddingMode.None);
                    a = BinaryPrimitives.ReadUInt64BigEndian(decrypted);
                    decrypted[8..].CopyTo(r);
                }
            Span<byte> expected = stackalloc byte[8];
            expected.Fill(0xa6);
            if (!CryptographicOperations.FixedTimeEquals(decrypted[..8], expected))
                throw new CryptographicException("Invalid wrapped key.");
            return half[..(n*8)].ToArray();
        }
        finally
        {
            CryptographicOperations.ZeroMemory(half);
            CryptographicOperations.ZeroMemory(block);
            CryptographicOperations.ZeroMemory(decrypted);
        }
    }
}
