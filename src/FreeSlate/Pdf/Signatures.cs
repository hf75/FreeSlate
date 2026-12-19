using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Cryptographic integrity of explicitly covered bytes only. No certificate trust, revocation,
/// trusted time, DocMDP policy or interpretation of later updates is implied. Name and date are untrusted metadata.</summary>
public sealed record PdfSignature(string Field, string Name, string Reason, string Date, string SubFilter,
    long SignedLength, bool CoversCurrentFile, string Integrity, string DigestAlgorithm, string CertificateSha256)
{
    /// <summary>One-based revision ending at SignedLength, if its boundary could be established.
    /// Matching a boundary implies neither signature integrity nor certificate trust.</summary>
    public int? CoveredRevision { get; init; }
    public string? SignatureAlgorithm { get; init; }
    public string? SigningCurve { get; init; }
    /// <summary>Whether the named curve and digest are a pair in ISO/TS 32002 tables 3 and 4.</summary>
    public bool? CurveDigestAllowed { get; init; }
    public bool LegacyDigest => DigestAlgorithm is "SHA1" or "RIPEMD160" || ImprintAlgorithm == "SHA1" ||
        SubFilter == "adbe.pkcs7.sha1";
    /// <summary>Classify byte coverage independently of CMS integrity or signer identity.
    /// A prefix outside the active revision chain is never a verified historical save.</summary>
    public string Coverage => PartialByteCount > 0 ? "PartialRanges" : SignedLength == 0 ? "Unavailable" : CoveredRevision.HasValue
        ? CoversCurrentFile ? "CurrentRevision" : "EarlierRevision"
        : CoversCurrentFile ? "UnverifiedFile" : "UnverifiedPrefix";
    /// <summary>Number of selected bytes for a partial signature. Even an
    /// exact match to these bytes does not authenticate a PDF revision.</summary>
    public int PartialByteCount { get; init; }
    /// <summary>Claim from TSTInfo, never a trusted time, even when the cryptographic checks match.</summary>
    public DateTimeOffset? TimestampUtc { get; init; }
    public string? TimestampPolicy { get; init; }
    public string? ImprintAlgorithm { get; init; }
    /// <summary>Compares the timestamp message imprint to the covered PDF bytes independently of CMS.</summary>
    public bool? ImprintMatches { get; init; }
    /// <summary>First ESSCertIDv2 digest. Certificate path checks require an explicit VerifySignatureChains call.</summary>
    public string? SigningCertificateDigestAlgorithm { get; init; }
    public int SigningCertificateIdCount { get; init; }
    public int SigningCertificatePolicyCount { get; init; }
    /// <summary>Exact match of an optional TSA name within the signing certificate. No trust implication.</summary>
    public bool? TimestampAuthorityNameMatched { get; init; }
    public int UninterpretedTimestampExtensionCount => TimestampExtensionSha256.Count;
    public IReadOnlyDictionary<string,string> TimestampExtensionSha256 { get; init; } =
        System.Collections.ObjectModel.ReadOnlyDictionary<string,string>.Empty;
    public string? TimestampNonceHex { get; init; }
    public string? TimestampSerialHex { get; init; }
    public bool TimestampOrdering { get; init; }
    public long? TimestampAccuracyMicroseconds { get; init; }
    /// <summary>A timestamp on the signature value itself has no PDF byte range of its own.</summary>
    public IReadOnlyList<PdfSignature> SignatureTimestamps { get; init; } = [];
    public IReadOnlyList<string> SigningCertificatePolicies { get; init; } = [];
    /// <summary>Identifiers of other evidence in the signed Adobe revocation
    /// attribute. Opaque values never supply trusted certificate status.</summary>
    public IReadOnlyList<string> OtherRevocationTypes { get; init; } = [];
    /// <summary>Structural profile checks for ETSI.CAdES.detached only.</summary>
    public PdfPadesAttributes? Pades { get; init; }
    public bool HasLegacyCertificateBinding { get; init; }
    public bool HasPolicyQualifiers { get; init; }
}

public sealed partial class PdfDocument
{
    IReadOnlyList<PdfSignature>? signatureList;
    // Keep references into the existing decoded CMS bytes, never live X509 objects.
    // Only successful integrity checks can supply a signer for path validation.
    sealed record CmsPathInput(ReadOnlyMemory<byte> Certificates, List<EssBinding> Bindings,
        List<EssBinding> LegacyBindings)
    {
        internal CmsPathInput? ContentTimestampPath { get; init; }
        internal IReadOnlyList<CmsPathInput?> TimestampPaths { get; init; } = [];
        internal ReadOnlyMemory<byte> Value { get; init; }
        internal List<ReadOnlyMemory<byte>> Crls { get; init; } = [];
        internal List<ReadOnlyMemory<byte>> Ocsp { get; init; } = [];
        internal List<ReadOnlyMemory<byte>> SignedCrls { get; init; } = [];
        internal List<ReadOnlyMemory<byte>> SignedOcsp { get; init; } = [];
    }
    readonly Dictionary<int, CmsPathInput> signaturePaths = [];
    public IReadOnlyList<PdfSignature> Signatures => signatureList ??= CheckSignatures();

    IReadOnlyList<PdfSignature> CheckSignatures()
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        _ = DisplayFields;
        ReadPermissionSignatures();
        var results = new List<PdfSignature>();
        long budget = 1L << 30;
        for (int i = 0; i < signatures.Count; i++)
        {
            var d = signatures[i];
            var format = file.Name(d.Get("SubFilter"));
            string Claim(string key) => Version == "2.0" && format == "ETSI.RFC3161" ? "" : file.Text(d.Get(key));
            var record = new PdfSignature(signatureNames[i], Claim("Name"), Claim("Reason"),
                Claim("M"), format, 0, false, "Unsupported", "", "");
            if (i >= 256 || budget <= 0) { results.Add(record with { Integrity = "Limit" }); continue; }
            PadesReader? profile = null;
            try
            {
                bool requireWhole = format is "ETSI.CAdES.detached" or "ETSI.RFC3161" ||
                    Version == "2.0" && signatures.Count > 1;
                if (!SignatureBytes(d, requireWhole, ref budget, ref record, out var value, out var first, out var second))
                {
                    results.Add(record.Integrity == "Limit" ? record : record with { Integrity = "InvalidByteRange" });
                    continue;
                }
                if (format is "adbe.pkcs7.detached" or "ETSI.CAdES.detached" or "ETSI.RFC3161" or
                    "adbe.pkcs7.sha1" or "adbe.x509.rsa_sha1" && !OperatingSystem.IsBrowser())
                {
                    if (format == "ETSI.CAdES.detached") profile = new(d);
                    CmsPathInput? path;
                    record = format == "adbe.x509.rsa_sha1"
                        ? VerifyPkcs1(record, d, value, first, second, out path)
                        : VerifyCms(record, value, first, second, out path, profile:profile);
                    if (record.PartialByteCount > 0)
                    {
                        if (record.Integrity == "Match") record = record with { Integrity = "PartialMatch" };
                    }
                    else if (path != null) signaturePaths[i] = path;
                }
            }
            catch (Exception ex) when (ex is AsnContentException or CryptographicException or InvalidDataException or ArgumentException)
            {
                record = record with { Integrity = "Malformed" };
            }
            catch (NotSupportedException) { }
            if (profile != null) record = record with { Pades = profile.Finish() };
            results.Add(record);
        }
        return results.AsReadOnly();
    }

    // RFC 5652 §§5.3-5.6. A DER SignedData with one SignerInfo
    // and an issuer/serial or subject key identifier. No network or trust-chain operations.
    static PdfSignature VerifyCms(PdfSignature record, byte[] contents, ReadOnlyMemory<byte> first, ReadOnlyMemory<byte> second,
        out CmsPathInput? path, int nesting = 0, PadesReader? profile = null)
    {
        path = null;
        const string dataOid = "1.2.840.113549.1.7.1";
        const string timestampOid = "1.2.840.113549.1.9.16.1.4";
        const string essV2 = "1.2.840.113549.1.9.16.2.47";
        const string essV1 = "1.2.840.113549.1.9.16.2.12";
        const string timestampAttribute = "1.2.840.113549.1.9.16.2.14";
        const string algorithmProtection = "1.2.840.113549.1.9.52";
        static string Algorithm(AsnReader parent) => ReadAlgorithm(parent, out _);
        static string ReadAlgorithm(AsnReader parent, out bool hasParameters)
        {
            var a = parent.ReadSequence();
            string oid = a.ReadObjectIdentifier();
            hasParameters = a.HasData;
            if (hasParameters) a.ReadNull();
            if (oid == "2.16.840.1.101.3.4.2.12" && hasParameters)
                throw new InvalidDataException("SHAKE256 parameters must be absent.");
            a.ThrowIfNotEmpty();
            return oid;
        }
        // RFC 4056 §3, RFC 8017 Appendix A.2.3. The platform PSS verifier
        // supports MGF1 with the same hash and a digest-sized salt. Omitting
        // [0], [1] or [2] would select SHA-1, MGF1/SHA-1 or 20 bytes.
        static bool SupportedPss(AsnReader identifier, string hashOid, int digestSize)
        {
            static Asn1Tag Field(int index) => new(TagClass.ContextSpecific, index, true);
            if (!identifier.HasData || identifier.PeekTag() != Asn1Tag.Sequence) return false;
            var parameters = identifier.ReadSequence();
            identifier.ThrowIfNotEmpty();
            if (!parameters.HasData || parameters.PeekTag() != Field(0)) return false;
            var hash = parameters.ReadSequence(Field(0));
            if (Algorithm(hash) != hashOid) return false;
            hash.ThrowIfNotEmpty();
            if (!parameters.HasData || parameters.PeekTag() != Field(1)) return false;
            var mask = parameters.ReadSequence(Field(1));
            var mgf = mask.ReadSequence();
            mask.ThrowIfNotEmpty();
            if (mgf.ReadObjectIdentifier() != "1.2.840.113549.1.1.8" || !mgf.HasData || Algorithm(mgf) != hashOid)
                return false;
            mgf.ThrowIfNotEmpty();
            if (!parameters.HasData || parameters.PeekTag() != Field(2)) return false;
            var salt = parameters.ReadSequence(Field(2));
            if (!salt.TryReadInt32(out int length) || length != digestSize) return false;
            salt.ThrowIfNotEmpty();
            // DER omits the default trailerFieldBC(1). No other trailer or
            // additional fields are supported.
            return !parameters.HasData;
        }
        static void Require(bool condition)
        {
            if (!condition) throw new InvalidDataException("Malformed CMS signature.");
        }
        var tag = new Asn1Tag(TagClass.ContextSpecific, 0, true);
        var der = new AsnReader(contents, AsnEncodingRules.DER);
        int size = der.PeekEncodedValue().Length;
        Require(nesting == 0 ? contents.AsSpan(size).IndexOfAnyExcept((byte)0) == -1 : size == contents.Length);
        var wrapper = der.ReadSequence();
        if (wrapper.ReadObjectIdentifier() != "1.2.840.113549.1.7.2") return record;
        var explicitData = wrapper.ReadSequence(tag);
        var signed = explicitData.ReadSequence();
        explicitData.ThrowIfNotEmpty();
        wrapper.ThrowIfNotEmpty();
        if (!signed.TryReadInt32(out int cmsVersion) || cmsVersion is not (1 or 3 or 4 or 5)) return record;
        var hashes = signed.ReadSetOf();
        var oid = ReadAlgorithm(hashes, out bool hashParameters);
        if (hashes.HasData) return record;
        var algorithm = HashName(oid);
        if (algorithm.Name == null) return record;
        record = record with { DigestAlgorithm = algorithm.Name };
        var encapsulated = signed.ReadSequence();
        bool timestamp = record.SubFilter == "ETSI.RFC3161";
        string contentType = timestamp ? timestampOid : dataOid;
        if (encapsulated.ReadObjectIdentifier() != contentType)
        {
            profile?.Problem("PadesContentType");
            return record;
        }
        // Both PDF editions require the signer certificate in SignedData.
        if (signed.PeekTag() != tag) throw new InvalidDataException("CMS signing certificate missing.");
        byte[]? token = null;
        ReadOnlyMemory<byte> tsa = default;
        if (record.SubFilter == "adbe.pkcs7.sha1")
        {
            var encapsulatedHash = encapsulated.ReadSequence(tag);
            token = encapsulatedHash.ReadOctetString();
            encapsulatedHash.ThrowIfNotEmpty();
            Require(token.Length == 20);
            bool matches = CryptographicOperations.FixedTimeEquals(token,
                ComputeDigest(HashAlgorithmName.SHA1, first.Span, second.Span));
            record = record with { ImprintAlgorithm = "SHA1", ImprintMatches = matches };
            if (!matches) return record with { Integrity = "Mismatch" };
        }
        if (timestamp)
        {
            Require(cmsVersion == 3);
            var explicitContent = encapsulated.ReadSequence(tag);
            token = explicitContent.ReadOctetString();
            explicitContent.ThrowIfNotEmpty();
            var encoded = new AsnReader(token, AsnEncodingRules.DER);
            var info = encoded.ReadSequence();
            encoded.ThrowIfNotEmpty();
            if (info.ReadInteger() != 1) return record;
            string policy = info.ReadObjectIdentifier();
            var imprint = info.ReadSequence();
            var imprintHash = HashName(Algorithm(imprint));
            if (imprintHash.Name == null) return record;
            byte[] expected = imprint.ReadOctetString();
            imprint.ThrowIfNotEmpty();
            var serialNumber = info.ReadIntegerBytes();
            Require(serialNumber.Length <= 21 && serialNumber.Span[0] < 128);
            record = record with { TimestampSerialHex = UnsignedHex(serialNumber.Span) };
            var time = info.ReadGeneralizedTime();
            if (!ReadTimestampOptions(info, out tsa, ref record)) return record;
            byte[] calculated = ComputeDigest(imprintHash, first.Span, second.Span);
            Require(expected.Length == calculated.Length);
            bool matches = CryptographicOperations.FixedTimeEquals(expected, calculated);
            record = record with { TimestampUtc = time.ToUniversalTime(), TimestampPolicy = policy,
                ImprintAlgorithm = imprintHash.Name, ImprintMatches = matches };
            if (!matches) return record with { Integrity = "Mismatch" };
        }
        encapsulated.ThrowIfNotEmpty();
        var certificateSet = signed.PeekEncodedValue();
        var certificates = signed.ReadSetOf(tag);
        List<ReadOnlyMemory<byte>> archivedCrls = [], archivedOcsp = [], signedCrls = [], signedOcsp = [];
        bool signedEvidence = false;
        if (signed.PeekTag() == new Asn1Tag(TagClass.ContextSpecific, 1, true))
        {
            var choices = signed.ReadSetOf(new Asn1Tag(TagClass.ContextSpecific, 1, true));
            int left = 128;
            while (choices.HasData)
            {
                if (--left < 0) return record with { Integrity = "Limit" };
                if (choices.PeekTag() == Asn1Tag.Sequence) archivedCrls.Add(choices.ReadEncodedValue());
                else
                {
                    var other = choices.ReadSequence(new Asn1Tag(TagClass.ContextSpecific, 1, true));
                    if (other.ReadObjectIdentifier() == "1.3.6.1.5.5.7.16.2")
                        archivedOcsp.Add(other.ReadEncodedValue());
                    else other.ReadEncodedValue();
                    other.ThrowIfNotEmpty();
                }
            }
        }
        var signers = signed.ReadSetOf();
        signed.ThrowIfNotEmpty();
        if (!signers.HasData) profile?.Problem("PadesSignerCount");
        var signer = signers.ReadSequence();
        if (signers.HasData) profile?.Problem("PadesSignerCount");
        if (signers.HasData || !signer.TryReadInt32(out int version)) return record;
        byte[]? keyId = null;
        List<EssBinding> bindings = [], legacy = [];
        List<string> policies = [];
        bool qualifiers = false;
        AsnReader? protectedSignature = null;
        ReadOnlyMemory<byte> issuer = default;
        ReadOnlySpan<byte> serial = default;
        if (version == 1)
        {
            var sid = signer.ReadSequence();
            issuer = sid.ReadEncodedValue();
            serial = sid.ReadIntegerBytes().Span;
            sid.ThrowIfNotEmpty();
            Require(serial[0] < 128);
            if (serial.Length > 1 && serial[0] == 0) serial = serial[1..];
        }
        else if (version == 3)
        {
            Require(cmsVersion >= 3);
            keyId = signer.ReadOctetString(new Asn1Tag(TagClass.ContextSpecific, 0));
            Require(keyId.Length > 0);
        }
        else return record;
        Require(ReadAlgorithm(signer, out bool signerHashParameters) == oid);
        ReadOnlyMemory<byte> signedFirst = token == null ? first : token;
        ReadOnlyMemory<byte> signedSecond = token == null ? second : default;
        byte[] digest = ComputeDigest(algorithm, signedFirst.Span, signedSecond.Span);
        if (timestamp) Require(signer.PeekTag() == tag);
        if (signer.PeekTag() != tag) profile?.Problem("PadesSignedAttributes");
        if (signer.PeekTag() == tag)
        {
            byte[] toHash = signer.PeekEncodedValue().ToArray();
            toHash[0] = 0x31; // DER universal SET OF, without the implicit context tag.
            var attributes = signer.ReadSetOf(tag);
            byte[]? messageDigest = null;
            bool typeFound = false;
            int attributeCount = 0;
            while (attributes.HasData)
            {
                if (++attributeCount > 256) return record with { Integrity = "Limit" };
                var attribute = attributes.ReadSequence();
                string key = attribute.ReadObjectIdentifier();
                var values = attribute.ReadSetOf();
                attribute.ThrowIfNotEmpty();
                Require(values.HasData);
                profile?.Read(key,values,true,record.Field,first,second);
                if (key == "1.2.840.113549.1.9.4")
                {
                    Require(messageDigest == null);
                    messageDigest = values.ReadOctetString();
                    values.ThrowIfNotEmpty();
                }
                else if (key == "1.2.840.113549.1.9.3")
                {
                    Require(!typeFound && values.ReadObjectIdentifier() == contentType);
                    typeFound = true;
                    values.ThrowIfNotEmpty();
                }
                else if (key is essV2 or essV1)
                {
                    var current = key == essV2 ? bindings : legacy;
                    Require(current.Count == 0);
                    var signingCertificate = values.ReadSequence();
                    var ids = signingCertificate.ReadSequence();
                    int count = 0;
                    while (ids.HasData)
                    {
                        if (++count > 128) return record with { Integrity = "Limit" };
                        var id = ids.ReadSequence();
                        var hashName = key == essV1 ? HashAlgorithmName.SHA1 :
                            id.HasData && id.PeekTag() == Asn1Tag.Sequence
                            ? HashName(Algorithm(id)) : HashAlgorithmName.SHA256;
                        if (hashName.Name == null) return record;
                        var entry = EssBinding.Read(id, hashName);
                        // Only the first identifier can select the signer (RFC 5035).
                        if (entry == null) return record;
                        current.Add(entry);
                    }
                    Require(current.Count > 0);
                    if (!ReadEssPolicies(signingCertificate, policies, ref qualifiers)) return record;
                    record = record with { SigningCertificateDigestAlgorithm = (bindings.FirstOrDefault() ?? legacy[0]).HashName.Name,
                        SigningCertificateIdCount = bindings.Count + legacy.Count, SigningCertificatePolicyCount = policies.Count,
                        HasLegacyCertificateBinding = legacy.Count > 0, HasPolicyQualifiers = qualifiers,
                        SigningCertificatePolicies = policies.AsReadOnly() };
                    values.ThrowIfNotEmpty();
                }
                else if (key == "1.2.840.113583.1.1.8")
                {
                    Require(!signedEvidence);
                    signedEvidence = true;
                    List<string> types = [];
                    ReadArchivedEvidence(values, signedCrls, signedOcsp, types);
                    if (types.Count != 0) record = record with { OtherRevocationTypes = types.AsReadOnly() };
                    archivedCrls.AddRange(signedCrls);
                    archivedOcsp.AddRange(signedOcsp);
                }
                else if (key == timestampAttribute)
                    throw new InvalidDataException("A signature timestamp must be an unsigned attribute.");
                else if (key == algorithmProtection)
                {
                    // RFC 6211 §§3-4. Ignore parameter encoding differences only for
                    // algorithms whose parameters are absent or NULL in our subset.
                    Require(protectedSignature == null);
                    var protection = values.ReadSequence();
                    Require(Algorithm(protection) == oid);
                    protectedSignature = protection.ReadSequence(new Asn1Tag(TagClass.ContextSpecific, 1, true));
                    protection.ThrowIfNotEmpty();
                    values.ThrowIfNotEmpty();
                }
                else profile?.SignedExtension(key, values);
            }
            if (!typeFound || messageDigest == null) profile?.Problem("PadesSignedAttributes");
            Require(typeFound && messageDigest != null);
            if (!CryptographicOperations.FixedTimeEquals(digest, messageDigest)) return record with { Integrity = "Mismatch" };
            signedFirst = toHash;
            signedSecond = default;
            digest = ComputeDigest(algorithm, toHash);
        }
        profile?.CheckedAttributes(bindings.Count != 0 || legacy.Count != 0);
        if (timestamp && bindings.Count == 0 && legacy.Count == 0) return record;
        var signatureAlgorithm = signer.ReadSequence();
        string signatureOid = signatureAlgorithm.ReadObjectIdentifier();
        string? family = SignatureFamily(signatureOid, algorithm.Name);
        if (family == null) return record;
        record = record with { SignatureAlgorithm = family };
        if (signatureOid is IdEd25519 or IdEd448)
            Require(!hashParameters && !signerHashParameters);
        bool requireAbsent = family is "Ed25519" or "Ed448" or "ECDSA" or "DSA" || signatureOid == RsaPssShake256;
        if (protectedSignature != null)
        {
            Require(protectedSignature.ReadObjectIdentifier() == signatureOid);
            if (signatureOid == RsaPss)
            {
                if (!SupportedPss(protectedSignature, oid, digest.Length)) return record;
            }
            else
            {
                if (!requireAbsent && protectedSignature.HasData) protectedSignature.ReadNull();
                protectedSignature.ThrowIfNotEmpty();
            }
        }
        if (signatureOid == RsaPss)
        {
            if (!SupportedPss(signatureAlgorithm, oid, digest.Length)) return record;
        }
        else
        {
            if (!requireAbsent && signatureAlgorithm.HasData) signatureAlgorithm.ReadNull();
            signatureAlgorithm.ThrowIfNotEmpty();
        }
        var signature = signer.ReadOctetString();
        List<PdfSignature> timestamps = [];
        List<CmsPathInput?> timestampPaths = [];
        if (signer.HasData)
        {
            var unsigned = signer.ReadSetOf(new Asn1Tag(TagClass.ContextSpecific, 1, true));
            int count = 0;
            while (unsigned.HasData)
            {
                if (++count > 256) return record with { Integrity = "Limit" };
                var attribute = unsigned.ReadSequence();
                var key = attribute.ReadObjectIdentifier();
                Require(key is not (essV1 or essV2 or algorithmProtection or
                    "1.2.840.113549.1.9.3" or "1.2.840.113549.1.9.4" or "1.2.840.113583.1.1.8"));
                var values = attribute.ReadSetOf();
                Require(values.HasData);
                profile?.Read(key,values,false,record.Field,first,second);
                if (key == "1.2.840.113549.1.9.16.2.24")
                    ReadArchivedEvidence(values, archivedCrls, archivedOcsp);
                if (key == timestampAttribute)
                {
                    while (values.HasData)
                    {
                        if (nesting >= 2 || timestamps.Count >= 16) return record with { Integrity = "Limit" };
                        var bytes = values.ReadEncodedValue();
                        var stamp = new PdfSignature(record.Field, "", "", "", "ETSI.RFC3161",
                            0, false, "Unsupported", "", "");
                        CmsPathInput? input = null;
                        try
                        {
                            stamp = VerifyCms(stamp, bytes.ToArray(), signature, default, out input, nesting + 1);
                        }
                        catch (Exception ex) when (ex is AsnContentException or CryptographicException or
                            InvalidDataException or ArgumentException)
                        {
                            stamp = stamp with { Integrity = "Malformed" };
                        }
                        catch (NotSupportedException) { }
                        timestamps.Add(stamp);
                        timestampPaths.Add(input);
                    }
                }
                attribute.ThrowIfNotEmpty();
            }
        }
        signer.ThrowIfNotEmpty();
        if (timestamps.Count > 0) record = record with { SignatureTimestamps = timestamps.AsReadOnly() };
        int remaining = 128;
        while (certificates.HasData && --remaining >= 0)
        {
            var bytes = certificates.ReadEncodedValue();
            if (bytes.Span[0] != 0x30) continue;
            if (bytes.Length > 1_048_576) return record with { Integrity = "Limit" };
            using var cert = X509CertificateLoader.LoadCertificate(bytes.Span);
            Require(cert.RawDataMemory.Span.SequenceEqual(bytes.Span));
            // Some platforms preserve DER's positive sign octet in SerialNumberBytes.
            var candidate = cert.SerialNumberBytes.Span;
            if (candidate.Length > 1 && candidate[0] == 0) candidate = candidate[1..];
            if (keyId != null)
            {
                if (cert.Extensions["2.5.29.14"] is not { } ext) continue;
                var expected = new AsnReader(ext.RawData, AsnEncodingRules.DER);
                if (!keyId.AsSpan().SequenceEqual(expected.ReadOctetString())) continue;
                expected.ThrowIfNotEmpty();
            }
            else if (!issuer.Span.SequenceEqual(cert.IssuerName.RawData) || !serial.SequenceEqual(candidate)) continue;
            var fingerprint = SHA256.HashData(bytes.Span);
            if (bindings.Count > 0 && !bindings[0].Matches(cert, bytes.Span, fingerprint, candidate) ||
                legacy.Count > 0 && !legacy[0].Matches(cert, bytes.Span, fingerprint, candidate)) continue;
            if (timestamp)
            {
                if (!tsa.IsEmpty)
                {
                    bool matchName = MatchesTimestampAuthority(tsa, cert);
                    record = record with { TimestampAuthorityNameMatched = matchName };
                    if (!matchName) continue;
                }
                if (cert.Extensions["2.5.29.37"] is not X509EnhancedKeyUsageExtension { Critical: true } eku ||
                    eku.EnhancedKeyUsages.Count != 1 || eku.EnhancedKeyUsages[0].Value != "1.3.6.1.5.5.7.3.8") return record;
            }
            record = record with { CertificateSha256 = Convert.ToHexString(fingerprint) };
            bool match = CheckSignatureValue(ref record, cert, signature, digest, signedFirst.Span, signedSecond.Span);
            if (match) path = new(certificateSet, bindings, legacy)
                { TimestampPaths = timestampPaths, ContentTimestampPath = profile?.TimestampPath,
                    Value = signature, Crls = archivedCrls, Ocsp = archivedOcsp,
                    SignedCrls = signedCrls, SignedOcsp = signedOcsp };
            return record with { Integrity = match ? "Match" : "Mismatch" };
        }
        return record;
    }

    static string UnsignedHex(ReadOnlySpan<byte> serial) =>
        Convert.ToHexString(serial.Length > 1 && serial[0] == 0 ? serial[1..] : serial);

    // RFC 3161 §2.4.2. A nonce can be matched to an explicitly supplied
    // request. No request or clock is inferred from PDF metadata.
    static bool ReadTimestampOptions(AsnReader info, out ReadOnlyMemory<byte> tsa, ref PdfSignature record)
    {
        tsa = default;
        if (info.HasData && info.PeekTag() == Asn1Tag.Sequence)
        {
            var accuracy = info.ReadSequence();
            int seconds = 0;
            if (accuracy.HasData && accuracy.PeekTag() == Asn1Tag.Integer &&
                (!accuracy.TryReadInt32(out seconds) || seconds < 0))
                throw new InvalidDataException("Invalid time accuracy.");
            long us = seconds * 1_000_000L;
            for (int i = 0; i < 2; i++)
            {
                var tag = new Asn1Tag(TagClass.ContextSpecific, i);
                if (!accuracy.HasData || accuracy.PeekTag() != tag) continue;
                if (!accuracy.TryReadInt32(out int fraction, tag) || fraction is < 1 or > 999)
                    throw new InvalidDataException("Invalid time accuracy.");
                us += fraction * (i == 0 ? 1000 : 1);
            }
            accuracy.ThrowIfNotEmpty();
            record = record with { TimestampAccuracyMicroseconds = us };
        }
        if (info.HasData && info.PeekTag() == Asn1Tag.Boolean)
        {
            if (!info.ReadBoolean()) throw new InvalidDataException("Explicit default ordering is not DER.");
            record = record with { TimestampOrdering = true };
        }
        if (info.HasData && info.PeekTag() == Asn1Tag.Integer)
        {
            var nonce = info.ReadIntegerBytes();
            if (nonce.Length > 1024 || nonce.Span[0] > 127)
                throw new InvalidDataException("Invalid timestamp nonce.");
            record = record with { TimestampNonceHex = UnsignedHex(nonce.Span) };
        }
        var nameTag = new Asn1Tag(TagClass.ContextSpecific, 0, true);
        if (info.HasData && info.PeekTag() == nameTag)
        {
            var name = info.ReadSequence(nameTag);
            tsa = name.ReadEncodedValue();
            name.ThrowIfNotEmpty();
            if (!SupportedAuthorityName(tsa)) return false;
        }
        var extensionsTag = new Asn1Tag(TagClass.ContextSpecific, 1, true);
        if (info.HasData && info.PeekTag() == extensionsTag)
        {
            var extensions = info.ReadSequence(extensionsTag);
            var hashes = new Dictionary<string, string>();
            if (!extensions.HasData) return false;
            while (extensions.HasData)
            {
                if (hashes.Count >= 128) return false;
                var ext = extensions.ReadSequence();
                if (ext.PeekContentBytes().Length > 128) return false;
                var oid = ext.ReadObjectIdentifier();
                if (hashes.ContainsKey(oid)) throw new InvalidDataException("Duplicate timestamp extension.");
                if (ext.HasData && ext.PeekTag() == Asn1Tag.Boolean)
                {
                    if (ext.ReadBoolean()) return false;
                    throw new InvalidDataException("Explicit default extension criticality is not DER.");
                }
                // A verifier can require the exact noncritical value agreed
                // with a TSA without exposing opaque bytes from an input file.
                if (!ext.TryReadPrimitiveOctetString(out var value)) return false;
                hashes.Add(oid, Convert.ToHexString(SHA256.HashData(value.Span)));
                ext.ThrowIfNotEmpty();
            }
            record = record with { TimestampExtensionSha256 = hashes.AsReadOnly() };
        }
        return !info.HasData;
    }
}
