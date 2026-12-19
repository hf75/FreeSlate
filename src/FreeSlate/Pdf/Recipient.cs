using System.Buffers.Binary;
using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate.Pdf;

sealed partial class Security
{
    sealed record RecipientSet(string Method, int Version, int Length, bool SeedOnly, bool ClearMetadata,
        List<byte[]> Envelopes);
    // ISO 32000-1, 7.6.4 and 32000-2, 7.6.5-6. Each crypt filter has
    // its own recipient set and key. Never reuse a grant from another filter.
    public Security(PdfFile file, Dict d, X509Certificate2? certificate)
    {
        this.file = file;
        encryption = d;
        publicKey = true;
        int version = (int)file.Num(d.Get("V"));
        string sub = file.Name(d.Get("SubFilter"));
        int bits = (int)file.Num(d.Get("Length"), 40);
        int budget = 16_777_216;
        if (sub is "adbe.pkcs7.s3" or "adbe.pkcs7.s4" && version is 1 or 2)
        {
            metadata = true;
            (streams, permissionWord) = Recipient(d, "V2", version == 1 ? 40 : bits, false, false);
            if (!streams.Authorized) throw new UnauthorizedAccessException("The supplied certificate is not a PDF recipient.");
            strings = embeddedFiles = streams;
            return;
        }
        if (sub != "adbe.pkcs7.s5" || version is not (4 or 5 or 6))
            throw new NotSupportedException("Unsupported public-key PDF encryption version.");

        string stream = file.Name(d.Get("StmF"), "Identity"), str = file.Name(d.Get("StrF"), "Identity");
        string embedded = file.Name(d.Get("EFF"), stream);
        var filters = file.Dictionary(d.Get("CF")) ?? new();
        if (filters.Count > 256) throw new InvalidDataException("Too many PDF crypt filters.");
        metadata = stream=="Identity" || file.Resolve(file.Dictionary(filters.Get(stream))?.Get("EncryptMetadata")) is not false;
        foreach (var (name, value) in filters)
        {
            if (name == "Identity" || value==null) continue;
            var filter = file.Dictionary(value) ?? throw new InvalidDataException("Invalid PDF crypt filter.");
            string method = file.Name(filter.Get("CFM"), "None");
            bool document = name == stream || name == str;
            if (version == 4 ? method is not ("V2" or "AESV2") : method != "AESV3" && !(version == 6 && method == "AESV4"))
            {
                if (document) throw new NotSupportedException("Unsupported recipient encryption method.");
                methods[name] = new("Unsupported");
                continue;
            }
            int length = method switch
            {
                "AESV2" => 128, "AESV3" or "AESV4" => 256,
                _ => (int)file.Num(filter.Get("Length"), bits)
            };
            // StmF and StrF always authorize on open, even with an explicit
            // EFOpen. Separate embedded-file filters can be opened later.
            bool deferred = !document && file.Name(filter.Get("AuthEvent")) == "EFOpen";
            var (entry, permissions) = Recipient(filter, method, length, !document, name == stream && !metadata, deferred);
            if (document && !entry.Authorized)
                throw new UnauthorizedAccessException("The supplied certificate is not a PDF recipient.");
            methods[name] = entry;
            if (name == stream || name == str && stream == "Identity") permissionWord = permissions;
        }
        streams = Filter(stream);
        strings = Filter(str);
        embeddedFiles = Filter(embedded);

        (Crypt, int?) Recipient(Dict source, string method, int length, bool allowSeedOnly, bool clearMetadata, bool deferred = false)
        {
            if (method is "AESV3" or "AESV4" ? length != 256 : length is < 40 or > 128 || length % 8 != 0)
                throw new InvalidDataException("Invalid recipient key length.");
            var recipients = file.Resolve(source.Get("Recipients"));
            bool seedOnly = allowSeedOnly && recipients is byte[];
            object?[] list = seedOnly ? [recipients] : file.Array(recipients);
            if (list.Length is 0 or > 256) throw new InvalidDataException("Missing or excessive PDF recipient list.");
            var envelopes = new List<byte[]>();
            foreach (var item in list)
            {
                if (file.Validating && (item is Reference || seedOnly && source.Get("Recipients") is Reference))
                    file.Violation("7.6","IndirectEncryptionString","Strings in the encryption dictionary must be direct objects.");
                if (file.Resolve(item) is not byte[] envelope || envelope.Length > budget)
                    throw new InvalidDataException("Invalid PDF recipient envelope.");
                budget -= envelope.Length;
                envelopes.Add(envelope);
            }
            var set = new RecipientSet(method, version, length, seedOnly, clearMetadata, envelopes);
            if (certificate == null || !certificate.HasPrivateKey)
            {
                if (deferred) return (new Crypt(method, Authorized: false, Deferred: set), null);
                throw new UnauthorizedAccessException("A PDF recipient certificate with its private key is required.");
            }
            var grant = Authorize(set, certificate);
            if (!grant.Item1.Authorized && deferred)
                return (grant.Item1 with { Deferred = set }, null);
            return grant;
        }
    }

    static (Crypt, int?) Authorize(RecipientSet set, X509Certificate2 certificate)
    {
        var (method, version, length, seedOnly, clearMetadata, envelopes) = set;
        byte[]? plain = null;
        try
        {
            foreach (var envelope in envelopes)
                if ((plain = OpenEnvelope(envelope, certificate)) != null) break;
            if (plain == null) return (new Crypt(method, Authorized: false), null);
            if (plain.Length != (seedOnly ? 20 : 24)) throw new InvalidDataException("Invalid PDF recipient information.");
            int? permissions = seedOnly ? null : BinaryPrimitives.ReadInt32LittleEndian(plain.AsSpan(20));
            var key=RecipientFileKey(plain.AsSpan(0,20),envelopes,version,length,clearMetadata);
            return (new Crypt(method,key,RawGrant:permissions),permissions);
        }
        catch (AsnContentException ex) { throw new InvalidDataException("Malformed PDF recipient envelope.", ex); }
        catch (CryptographicException) { throw new UnauthorizedAccessException("Cannot decrypt the recipient envelope."); }
        finally { if (plain != null) CryptographicOperations.ZeroMemory(plain); }
    }

    static byte[] RecipientFileKey(ReadOnlySpan<byte> seed,IReadOnlyList<byte[]> envelopes,int version,
        int length,bool clearMetadata)
    {
        using var hash = IncrementalHash.CreateHash(version >= 5 ? HashAlgorithmName.SHA256 : HashAlgorithmName.SHA1);
        hash.AppendData(seed);
        foreach (var envelope in envelopes) hash.AppendData(envelope);
        if (clearMetadata) hash.AppendData([255, 255, 255, 255]);
        var digest=hash.GetHashAndReset();
        try { return digest[..(length/8)]; }
        finally { CryptographicOperations.ZeroMemory(digest); }
    }

    // RFC 3560 §3, RFC 4055 §4. The RSA API supports MGF1 with a matching
    // digest and an empty label. Never ignore unsupported OAEP parameters.
    static RSAEncryptionPadding KeyTransport(AsnReader algorithm)
    {
        string oid = algorithm.ReadObjectIdentifier();
        if (oid == "1.2.840.113549.1.1.1")
        {
            if (algorithm.HasData) algorithm.ReadNull();
            algorithm.ThrowIfNotEmpty();
            return RSAEncryptionPadding.Pkcs1;
        }
        if (oid != "1.2.840.113549.1.1.7")
            throw new NotSupportedException("Unsupported PDF key transport algorithm.");
        var parameters = algorithm.ReadSequence();
        algorithm.ThrowIfNotEmpty();
        static Asn1Tag Tag(int number) => new(TagClass.ContextSpecific, number, true);
        static string Hash(AsnReader parent)
        {
            var identifier = parent.ReadSequence();
            string hash = identifier.ReadObjectIdentifier();
            if (identifier.HasData) identifier.ReadNull();
            identifier.ThrowIfNotEmpty();
            parent.ThrowIfNotEmpty();
            return hash;
        }
        const string sha1 = "1.3.14.3.2.26";
        string digest = sha1, maskDigest = sha1;
        if (parameters.HasData && parameters.PeekTag() == Tag(0))
            digest = Hash(parameters.ReadSequence(Tag(0)));
        if (parameters.HasData && parameters.PeekTag() == Tag(1))
        {
            var field = parameters.ReadSequence(Tag(1));
            var mask = field.ReadSequence();
            field.ThrowIfNotEmpty();
            if (mask.ReadObjectIdentifier() != "1.2.840.113549.1.1.8")
                throw new NotSupportedException("Unsupported RSA-OAEP mask generator.");
            maskDigest = Hash(mask);
        }
        if (parameters.HasData && parameters.PeekTag() == Tag(2))
        {
            var field = parameters.ReadSequence(Tag(2));
            var source = field.ReadSequence();
            field.ThrowIfNotEmpty();
            if (source.ReadObjectIdentifier() != "1.2.840.113549.1.1.9" || source.ReadOctetString().Length != 0)
                throw new NotSupportedException("Unsupported RSA-OAEP label.");
            source.ThrowIfNotEmpty();
        }
        parameters.ThrowIfNotEmpty();
        if (digest != maskDigest) throw new NotSupportedException("Unsupported RSA-OAEP mask digest.");
        return digest switch
        {
            sha1 => RSAEncryptionPadding.OaepSHA1,
            "2.16.840.1.101.3.4.2.1" => RSAEncryptionPadding.OaepSHA256,
            "2.16.840.1.101.3.4.2.2" => RSAEncryptionPadding.OaepSHA384,
            "2.16.840.1.101.3.4.2.3" => RSAEncryptionPadding.OaepSHA512,
            _ => throw new NotSupportedException("Unsupported RSA-OAEP digest.")
        };
    }

    // RFC 5652 §6. KeyTransRecipientInfo uses either issuer and serial
    // (version 0) or the certificate's subject key identifier (version 2).
    static byte[]? OpenEnvelope(byte[] encoded, X509Certificate2 certificate)
    {
        var tag = new Asn1Tag(TagClass.ContextSpecific, 0, true);
        var reader = new AsnReader(encoded, AsnEncodingRules.BER);
        var outer = reader.ReadSequence();
        reader.ThrowIfNotEmpty();
        if (outer.ReadObjectIdentifier() != "1.2.840.113549.1.7.3") throw new InvalidDataException("Expected EnvelopedData.");
        var wrapper = outer.ReadSequence(tag);
        var env = wrapper.ReadSequence();
        wrapper.ThrowIfNotEmpty();
        outer.ThrowIfNotEmpty();
        if (!env.TryReadInt32(out int envelopeVersion) || envelopeVersion is not (0 or 2 or 3 or 4))
            throw new InvalidDataException("Invalid CMS envelope version.");
        if (env.PeekTag() == tag) env.ReadEncodedValue();
        var recipients = env.ReadSetOf();
        int remaining = 4096;
        while (recipients.HasData)
        {
            if (--remaining < 0) throw new InvalidDataException("Too many key transport records.");
            byte[]? contentKey;
            if (recipients.PeekTag() == Asn1Tag.Sequence)
                contentKey = TransportKey(recipients.ReadSequence(), certificate);
            else if (recipients.PeekTag() == new Asn1Tag(TagClass.ContextSpecific, 1, true))
                contentKey = AgreementKey(recipients.ReadSequence(new Asn1Tag(TagClass.ContextSpecific, 1, true)),
                    certificate, ref remaining);
            else
            {
                // KEK, password and other recipients cannot use this X.509 credential.
                recipients.ReadEncodedValue();
                continue;
            }
            if (contentKey == null) continue;
            try
            {
                var content = env.ReadSequence();
                if (content.ReadObjectIdentifier() != "1.2.840.113549.1.7.1") throw new InvalidDataException("Expected CMS data.");
                var algorithm = content.ReadSequence();
                string oid = algorithm.ReadObjectIdentifier();
                var cipherText = content.ReadOctetString(new Asn1Tag(TagClass.ContextSpecific, 0));
                content.ThrowIfNotEmpty();
                if (env.HasData && env.PeekTag() == new Asn1Tag(TagClass.ContextSpecific, 1, true))
                    env.ReadEncodedValue(); // optional unprotectedAttrs
                env.ThrowIfNotEmpty();
                if (cipherText.Length > 64) throw new InvalidDataException("Unexpected recipient information length.");
                if (oid == "1.2.840.113549.3.4" && contentKey.Length is > 0 and <= 32)
                {
                    if (algorithm.HasData) algorithm.ReadNull();
                    algorithm.ThrowIfNotEmpty();
                    return Rc4(contentKey, cipherText);
                }
                // RFC 3370 §5.2. Legacy CMS RC2-CBC parameters encode the effective
                // key size via a version number. Only accept matching key sizes.
                if (oid == "1.2.840.113549.3.2")
                {
                    var parameters = algorithm.ReadSequence();
                    algorithm.ThrowIfNotEmpty();
                    if (!parameters.TryReadInt32(out int rc2Version) ||
                        (rc2Version, contentKey.Length) is not ((160, 5) or (120, 8) or (58, 16)))
                        throw new NotSupportedException("Unsupported CMS RC2 effective key length.");
                    algorithm = parameters;
                }
                using SymmetricAlgorithm cipher = oid switch
                {
                    "2.16.840.1.101.3.4.1.2" when contentKey.Length == 16 => Aes.Create(),
                    "2.16.840.1.101.3.4.1.22" when contentKey.Length == 24 => Aes.Create(),
                    "2.16.840.1.101.3.4.1.42" when contentKey.Length == 32 => Aes.Create(),
                    "1.3.14.3.2.7" when contentKey.Length == 8 => DES.Create(),
                    "1.2.840.113549.3.7" when contentKey.Length is 16 or 24 => TripleDES.Create(),
                    "1.2.840.113549.3.2" => RC2.Create(),
                    _ => throw new NotSupportedException("Unsupported PDF envelope cipher.")
                };
                byte[] iv = algorithm.ReadOctetString();
                algorithm.ThrowIfNotEmpty();
                if (iv.Length != cipher.BlockSize / 8) throw new InvalidDataException("Invalid recipient IV.");
                cipher.Key = contentKey;
                return cipher.DecryptCbc(cipherText, iv);
            }
            finally { CryptographicOperations.ZeroMemory(contentKey); }
        }
        return null;
    }
}
