using System.Buffers.Binary;
using System.Formats.Asn1;
using System.Security.Cryptography;

namespace FreeSlate.Pdf;

// ISO/TS 32004:2024, clauses 5 and 6. The token authenticates a PDF
// revision. It never authenticates the identity of a document signer.
internal static class PdfMacToken
{
    const string Authenticated = "1.2.840.113549.1.9.16.1.2";
    const string Signed = "1.2.840.113549.1.7.2";
    const string ContentType = "1.2.840.113549.1.9.3";
    const string MessageDigest = "1.2.840.113549.1.9.4";
    const string AlgorithmProtection = "1.2.840.113549.1.9.52";
    const string Integrity = "1.0.32004.1.0";
    const string PdfKdf = "1.0.32004.1.1";
    const string Attribute = "1.0.32004.1.2";
    const string AesWrap = "2.16.840.1.101.3.4.1.45";
    const string Hmac = "1.2.840.113549.2.9";
    const string Sha256 = "2.16.840.1.101.3.4.2.1";
    static Asn1Tag Context(int n) => new(TagClass.ContextSpecific, n, true);

    static void Expect(bool valid, string field)
    {
        if (!valid) throw new InvalidDataException($"Invalid PDF MAC {field}.");
    }

    static AsnReader Encoded(AsnReader parent, int n)
    {
        var explicitField = parent.ReadSequence(Context(n));
        var result = explicitField.ReadSequence();
        explicitField.ThrowIfNotEmpty();
        return result;
    }

    static string Algorithm(AsnReader raw, int tag = -1)
    {
        var id = tag < 0 ? raw.ReadSequence() : raw.ReadSequence(Context(tag));
        var oid = id.ReadObjectIdentifier();
        if (id.HasData) id.ReadNull();
        id.ThrowIfNotEmpty();
        return oid;
    }

    // RFC 5652. The unsigned attribute and the signature octets are
    // selected from the very same SignerInfo. No certificate assertion
    // is made here. Signature checking has its own separate result.
    internal static (byte[] Encoded, byte[] Signature) Attached(byte[] contents)
    {
        AsnDecoder.ReadEncodedValue(contents, AsnEncodingRules.DER, out _, out _, out int used);
        Expect(contents.AsSpan(used).IndexOfAnyExcept((byte)0) < 0, "signature padding");
        var outer = new AsnReader(contents.AsMemory(0, used), AsnEncodingRules.DER).ReadSequence();
        Expect(outer.ReadObjectIdentifier() == Signed, "signature content type");
        var data = Encoded(outer, 0);
        outer.ThrowIfNotEmpty();
        data.ReadInteger();
        data.ReadSetOf();
        data.ReadSequence();
        if (data.PeekTag() == Context(0)) data.ReadEncodedValue();
        if (data.PeekTag() == Context(1)) data.ReadEncodedValue();
        var signers = data.ReadSetOf();
        data.ThrowIfNotEmpty();
        var signer = signers.ReadSequence();
        signers.ThrowIfNotEmpty();
        signer.ReadInteger();
        signer.ReadEncodedValue();
        signer.ReadSequence();
        if (signer.PeekTag() == Context(0)) signer.ReadEncodedValue();
        signer.ReadSequence();
        byte[] signature = signer.ReadOctetString();
        var attrs = signer.ReadSetOf(Context(1));
        signer.ThrowIfNotEmpty();
        byte[]? token = null;
        int budget = 1024;
        while (attrs.HasData)
        {
            if (--budget < 0) throw new NotSupportedException("PDF MAC attribute count limit.");
            var attr = attrs.ReadSequence();
            if (attr.ReadObjectIdentifier() != Attribute) continue;
            Expect(token == null, "duplicate signature attribute");
            var values = attr.ReadSetOf();
            attr.ThrowIfNotEmpty();
            token = values.ReadEncodedValue().ToArray();
            values.ThrowIfNotEmpty();
        }
        return (token ?? throw new InvalidDataException("Missing attached PDF MAC."), signature);
    }

    internal static string Verify(byte[] token, byte[] kek, ReadOnlySpan<byte> before,
        ReadOnlySpan<byte> after, byte[]? signature)
    {
        if (token.Length > 4_194_304) throw new NotSupportedException("PDF MAC object limit.");
        var encoded = new AsnReader(token, AsnEncodingRules.DER);
        var outer = encoded.ReadSequence();
        encoded.ThrowIfNotEmpty();
        Expect(outer.ReadObjectIdentifier() == Authenticated, "content type");
        var data = Encoded(outer, 0);
        outer.ThrowIfNotEmpty();
        Expect(data.TryReadInt32(out int version) && version == 0, "AuthenticatedData version");
        if (data.PeekTag() == Context(0)) data.ReadSequence(Context(0));
        var recipients = data.ReadSetOf();
        var password = recipients.ReadSequence(Context(3));
        recipients.ThrowIfNotEmpty();
        Expect(password.TryReadInt32(out version) && version == 0, "recipient version");
        Expect(Algorithm(password, 0) == PdfKdf, "key derivation");
        Expect(Algorithm(password) == AesWrap, "key wrapping");
        var wrapped = password.ReadOctetString();
        password.ThrowIfNotEmpty();
        Expect(wrapped.Length == 40, "wrapped key size");
        Expect(Algorithm(data) == Hmac, "HMAC algorithm");
        string digestId = Algorithm(data, 1);
        var digest = digestId switch
        {
            Sha256 => HashAlgorithmName.SHA256,
            "2.16.840.1.101.3.4.2.2" => HashAlgorithmName.SHA384,
            "2.16.840.1.101.3.4.2.3" => HashAlgorithmName.SHA512,
            "2.16.840.1.101.3.4.2.8" => HashAlgorithmName.SHA3_256,
            "2.16.840.1.101.3.4.2.9" => HashAlgorithmName.SHA3_384,
            "2.16.840.1.101.3.4.2.10" => HashAlgorithmName.SHA3_512,
            _ => throw new InvalidDataException("Unexpected PDF MAC digest algorithm.")
        };
        var encap = data.ReadSequence();
        Expect(encap.ReadObjectIdentifier() == Integrity, "encapsulated type");
        var value = encap.ReadSequence(Context(0));
        var content = value.ReadOctetString();
        value.ThrowIfNotEmpty();
        encap.ThrowIfNotEmpty();
        var contents = new AsnReader(content, AsnEncodingRules.DER);
        var info = contents.ReadSequence();
        contents.ThrowIfNotEmpty();
        Expect(info.TryReadInt32(out version) && version == 0, "integrity info version");
        var documentDigest = info.ReadOctetString();
        var signatureDigest = signature == null ? null : info.ReadOctetString(new Asn1Tag(TagClass.ContextSpecific, 0));
        info.ThrowIfNotEmpty();

        // RFC 5652 section 9.2 authenticates the DER SET OF encoding,
        // including its tag and length, in place of the implicit [2] tag.
        Expect(data.PeekTag() == Context(2), "authenticated attributes");
        var authenticated = data.ReadEncodedValue().ToArray();
        authenticated[0] = 0x31;
        var mac = data.ReadOctetString();
        data.ThrowIfNotEmpty();
        Expect(mac.Length == 32, "authentication code size");
        using var aes = Aes.Create();
        aes.Key = kek;
        var macKey = Security.Unwrap(aes, wrapped);
        try
        {
            Expect(CryptographicOperations.FixedTimeEquals(mac, HMACSHA256.HashData(macKey, authenticated)),
                "authentication code");
        }
        finally { CryptographicOperations.ZeroMemory(macKey); }

        var fields = new AsnReader(authenticated, AsnEncodingRules.DER).ReadSetOf();
        bool contentType = false, algorithm = false;
        byte[]? expected = null;
        int budget = 1024;
        while (fields.HasData)
        {
            if (--budget < 0) throw new NotSupportedException("PDF MAC attribute count limit.");
            var field = fields.ReadSequence();
            var id = field.ReadObjectIdentifier();
            var values = field.ReadSetOf();
            field.ThrowIfNotEmpty();
            switch (id)
            {
                case ContentType:
                    Expect(!contentType && values.ReadObjectIdentifier() == Integrity, "content type attribute");
                    contentType = true;
                    break;
                case MessageDigest:
                    Expect(expected == null, "duplicate message digest");
                    expected = values.ReadOctetString();
                    break;
                case AlgorithmProtection:
                    var protection = values.ReadSequence();
                    Expect(!algorithm && Algorithm(protection) == digestId && Algorithm(protection, 2) == Hmac,
                        "algorithm protection");
                    protection.ThrowIfNotEmpty();
                    algorithm = true;
                    break;
                default:
                    Expect(values.HasData, "empty attribute");
                    continue;
            }
            values.ThrowIfNotEmpty();
        }
        Expect(contentType && expected != null, "required attributes");
        using var hash = IncrementalHash.CreateHash(digest);
        hash.AppendData(content);
        Expect(CryptographicOperations.FixedTimeEquals(hash.GetHashAndReset(), expected), "message digest");
        if (signature != null)
        {
            hash.AppendData(signature);
            Expect(CryptographicOperations.FixedTimeEquals(hash.GetHashAndReset(), signatureDigest), "signature digest");
        }
        hash.AppendData(before);
        hash.AppendData(after);
        Expect(CryptographicOperations.FixedTimeEquals(hash.GetHashAndReset(), documentDigest), "document digest");
        return digest.Name!;
    }

    // A standalone token has a fixed DER length for this algorithm suite.
    // Allocate and size it before committing the trailer offsets.
    internal static byte[] Create(byte[] kek, ReadOnlySpan<byte> documentDigest)
    {
        Expect(documentDigest.Length == 32, "writer digest size");
        var info = new AsnWriter(AsnEncodingRules.DER);
        info.PushSequence();
        info.WriteInteger(0);
        info.WriteOctetString(documentDigest);
        info.PopSequence();
        var content = info.Encode();

        var attrs = new AsnWriter(AsnEncodingRules.DER);
        void Begin(string oid)
        {
            attrs.PushSequence();
            attrs.WriteObjectIdentifier(oid);
            attrs.PushSetOf();
        }
        void End()
        {
            attrs.PopSetOf();
            attrs.PopSequence();
        }
        static void Id(AsnWriter writer, string oid, Asn1Tag? tag = null)
        {
            writer.PushSequence(tag);
            writer.WriteObjectIdentifier(oid);
            writer.PopSequence(tag);
        }
        attrs.PushSetOf();
        Begin(ContentType);
        attrs.WriteObjectIdentifier(Integrity);
        End();
        Begin(MessageDigest);
        attrs.WriteOctetString(SHA256.HashData(content));
        End();
        Begin(AlgorithmProtection);
        attrs.PushSequence();
        Id(attrs, Sha256);
        Id(attrs, Hmac, Context(2));
        attrs.PopSequence();
        End();
        attrs.PopSetOf();
        var authenticated = attrs.Encode();
        Span<byte> macKey = stackalloc byte[32];
        RandomNumberGenerator.Fill(macKey);
        byte[] wrapped, mac;
        try
        {
            wrapped = Wrap(kek, macKey);
            mac = HMACSHA256.HashData(macKey, authenticated);
        }
        finally { CryptographicOperations.ZeroMemory(macKey); }
        authenticated[0] = 0xa2;

        var token = new AsnWriter(AsnEncodingRules.DER);
        token.PushSequence();
        token.WriteObjectIdentifier(Authenticated);
        token.PushSequence(Context(0));
        token.PushSequence();
        token.WriteInteger(0);
        token.PushSetOf();
        token.PushSequence(Context(3));
        token.WriteInteger(0);
        Id(token, PdfKdf, Context(0));
        Id(token, AesWrap);
        token.WriteOctetString(wrapped);
        token.PopSequence(Context(3));
        token.PopSetOf();
        Id(token, Hmac);
        Id(token, Sha256, Context(1));
        token.PushSequence();
        token.WriteObjectIdentifier(Integrity);
        token.PushSequence(Context(0));
        token.WriteOctetString(content);
        token.PopSequence(Context(0));
        token.PopSequence();
        token.WriteEncodedValue(authenticated);
        token.WriteOctetString(mac);
        token.PopSequence();
        token.PopSequence(Context(0));
        token.PopSequence();
        return token.Encode();
    }

    // RFC 3394, 2.2.1, with n=4 for the HMAC-SHA256 key in Table 9.
    static byte[] Wrap(byte[] kek, ReadOnlySpan<byte> key)
    {
        using var aes = Aes.Create();
        aes.Key = kek;
        var wrapped = new byte[40];
        var first = wrapped.AsSpan(0, 8);
        first.Fill(0xa6);
        key.CopyTo(wrapped.AsSpan(8));
        Span<byte> block = stackalloc byte[16], cipher = stackalloc byte[16];
        try
        {
            for (int j = 0; j < 6; j++)
                for (int i = 1; i <= 4; i++)
                {
                    var r = wrapped.AsSpan(i * 8, 8);
                    first.CopyTo(block);
                    r.CopyTo(block[8..]);
                    aes.EncryptEcb(block, cipher, PaddingMode.None);
                    BinaryPrimitives.WriteUInt64BigEndian(first,
                        BinaryPrimitives.ReadUInt64BigEndian(cipher) ^ (uint)(4*j+i));
                    cipher[8..].CopyTo(r);
                }
            return wrapped;
        }
        catch
        {
            CryptographicOperations.ZeroMemory(wrapped);
            throw;
        }
        finally
        {
            CryptographicOperations.ZeroMemory(block);
            CryptographicOperations.ZeroMemory(cipher);
        }
    }
}
