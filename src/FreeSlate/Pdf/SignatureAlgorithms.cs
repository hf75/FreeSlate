using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;
using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Asn1.X9;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Digests;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Parameters;
using Org.BouncyCastle.Crypto.Signers;
using Org.BouncyCastle.Math.EC.Rfc8032;
using Big = Org.BouncyCastle.Math.BigInteger;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    const string RsaEncryption = "1.2.840.113549.1.1.1", RsaPss = "1.2.840.113549.1.1.10",
        RsaPssShake256 = "1.3.6.1.5.5.7.6.31", IdEd25519 = "1.3.101.112", IdEd448 = "1.3.101.113",
        EcKey = "1.2.840.10045.2.1", DsaKey = "1.2.840.10040.4.1";

    // ISO 32000-2 Table 260 with ISO/TS 32001. In particular id-shake256
    // produces 512 bits. A different length or id-shake256-len is not a synonym.
    static HashAlgorithmName HashName(string name) => name switch
    {
        "1.3.14.3.2.26" => HashAlgorithmName.SHA1,
        "1.3.36.3.2.1" => new("RIPEMD160"),
        "2.16.840.1.101.3.4.2.1" => HashAlgorithmName.SHA256,
        "2.16.840.1.101.3.4.2.2" => HashAlgorithmName.SHA384,
        "2.16.840.1.101.3.4.2.3" => HashAlgorithmName.SHA512,
        "2.16.840.1.101.3.4.2.8" => HashAlgorithmName.SHA3_256,
        "2.16.840.1.101.3.4.2.9" => HashAlgorithmName.SHA3_384,
        "2.16.840.1.101.3.4.2.10" => HashAlgorithmName.SHA3_512,
        "2.16.840.1.101.3.4.2.12" => new("SHAKE256"),
        _ => default
    };

    static IDigest SignatureDigest(HashAlgorithmName name) => name.Name switch
    {
        "SHA1" => new Sha1Digest(),
        "RIPEMD160" => new RipeMD160Digest(),
        "SHA256" => new Sha256Digest(),
        "SHA384" => new Sha384Digest(),
        "SHA512" => new Sha512Digest(),
        "SHA3-256" => new Sha3Digest(256),
        "SHA3-384" => new Sha3Digest(384),
        "SHA3-512" => new Sha3Digest(512),
        "SHAKE256" => new ShakeDigest(256),
        _ => throw new NotSupportedException("Unsupported CMS digest.")
    };

    static byte[] ComputeDigest(HashAlgorithmName name, ReadOnlySpan<byte> first, ReadOnlySpan<byte> second = default)
    {
        if (name.Name is "SHA1" or "SHA256" or "SHA384" or "SHA512")
        {
            using var hash = IncrementalHash.CreateHash(name);
            hash.AppendData(first);
            hash.AppendData(second);
            return hash.GetHashAndReset();
        }
        var engine = SignatureDigest(name);
        engine.BlockUpdate(first);
        engine.BlockUpdate(second);
        byte[] digest = new byte[engine.GetDigestSize()];
        engine.DoFinal(digest, 0);
        return digest;
    }

    // A CMS signatureAlgorithm containing a combined identifier must match
    // digestAlgorithm even when both algorithms would produce the same size.
    static string? SignatureFamily(string oid, string name) => oid switch
    {
        RsaEncryption when name != "SHAKE256" => "RSA",
        "1.2.840.113549.1.1.5" when name == "SHA1" => "RSA",
        "1.3.36.3.3.1.2" when name == "RIPEMD160" => "RSA",
        "1.2.840.113549.1.1.11" when name == "SHA256" => "RSA",
        "1.2.840.113549.1.1.12" when name == "SHA384" => "RSA",
        "1.2.840.113549.1.1.13" when name == "SHA512" => "RSA",
        "2.16.840.1.101.3.4.3.14" when name == "SHA3-256" => "RSA",
        "2.16.840.1.101.3.4.3.15" when name == "SHA3-384" => "RSA",
        "2.16.840.1.101.3.4.3.16" when name == "SHA3-512" => "RSA",
        RsaPss when name is not ("SHAKE256" or "RIPEMD160") => "RSA-PSS",
        RsaPssShake256 when name == "SHAKE256" => "RSA-PSS",
        DsaKey when name is "SHA1" or "SHA256" or "SHA384" or "SHA512" => "DSA",
        "1.2.840.10040.4.3" when name == "SHA1" => "DSA",
        "2.16.840.1.101.3.4.3.2" when name == "SHA256" => "DSA",
        "2.16.840.1.101.3.4.3.3" when name == "SHA384" => "DSA",
        "2.16.840.1.101.3.4.3.4" when name == "SHA512" => "DSA",
        "2.16.840.1.101.3.4.3.6" when name == "SHA3-256" => "DSA",
        "2.16.840.1.101.3.4.3.7" when name == "SHA3-384" => "DSA",
        "2.16.840.1.101.3.4.3.8" when name == "SHA3-512" => "DSA",
        "1.2.840.10045.4.1" when name == "SHA1" => "ECDSA",
        "1.2.840.10045.4.3.2" when name == "SHA256" => "ECDSA",
        "1.2.840.10045.4.3.3" when name == "SHA384" => "ECDSA",
        "1.2.840.10045.4.3.4" when name == "SHA512" => "ECDSA",
        "2.16.840.1.101.3.4.3.10" when name == "SHA3-256" => "ECDSA",
        "2.16.840.1.101.3.4.3.11" when name == "SHA3-384" => "ECDSA",
        "2.16.840.1.101.3.4.3.12" when name == "SHA3-512" => "ECDSA",
        IdEd25519 when name == "SHA512" => "Ed25519",
        IdEd448 when name == "SHAKE256" => "Ed448",
        _ => null
    };

    // ISO/TS 32002 Table 3. Use only named curves. Signature integrity
    // and use of an allowed curve/digest pairing are separate conclusions.
    static (string Name, bool Allowed) CurveDescriptor(string curve, string digest) => curve switch
    {
        "1.2.840.10045.3.1.7" => ("P-256", digest is "SHA256" or "SHA3-256"),
        "1.3.132.0.34" => ("P-384", digest is "SHA384" or "SHA3-384"),
        "1.3.132.0.35" => ("P-521", digest is "SHA512" or "SHA3-512"),
        "1.3.36.3.3.2.8.1.1.7" => ("brainpoolP256r1", digest is "SHA256" or "SHA384" or "SHA512" or
            "SHA3-256" or "SHA3-384" or "SHA3-512"),
        "1.3.36.3.3.2.8.1.1.11" => ("brainpoolP384r1", digest is "SHA384" or "SHA512" or "SHA3-384" or "SHA3-512"),
        "1.3.36.3.3.2.8.1.1.13" => ("brainpoolP512r1", digest is "SHA512" or "SHA3-512"),
        _ => throw new NotSupportedException("Unrecognized ECDSA curve.")
    };

    static bool CheckSignatureValue(ref PdfSignature record, X509Certificate2 certificate, byte[] signature,
        byte[] digest, ReadOnlySpan<byte> first, ReadOnlySpan<byte> second)
    {
        string family = record.SignatureAlgorithm!;
        var publicKey = certificate.PublicKey;
        byte[] value = publicKey.EncodedKeyValue.RawData;
        if (signature.Length > 16384 || value.Length > 16384)
            throw new NotSupportedException("Excessive signature or key length.");
        try
        {
            switch (family)
            {
                case "Ed25519":
                case "Ed448":
                    // RFC 8419 uses PureEdDSA over the signed attributes or
                    // the original data. Never pass the CMS digest as input.
                    bool small = family == "Ed25519";
                    record = record with { SigningCurve = family, CurveDigestAllowed = true };
                    if (publicKey.Oid.Value != (small ? IdEd25519 : IdEd448) ||
                        publicKey.EncodedParameters?.RawData is { Length: > 0 } ||
                        value.Length != (small ? 32 : 57) || signature.Length != (small ? 64 : 114))
                        return false;
                    if (!(small ? Ed25519.ValidatePublicKeyFull(value, 0) : Ed448.ValidatePublicKeyFull(value, 0)))
                        return false;
                    ISigner verifier = small ? new Ed25519Signer() : new Ed448Signer([]);
                    verifier.Init(false, small ? new Ed25519PublicKeyParameters(value, 0) : new Ed448PublicKeyParameters(value, 0));
                    verifier.BlockUpdate(first);
                    verifier.BlockUpdate(second);
                    return verifier.VerifySignature(signature);

                case "ECDSA":
                    if (publicKey.Oid.Value != EcKey) return false;
                    var parameters = new AsnReader(publicKey.EncodedParameters?.RawData ?? [], AsnEncodingRules.DER);
                    string oid = parameters.ReadObjectIdentifier();
                    parameters.ThrowIfNotEmpty();
                    var (name, allowed) = CurveDescriptor(oid, record.DigestAlgorithm);
                    record = record with { SigningCurve = name, CurveDigestAllowed = allowed };
                    if (value.Length is 0 or > 133 || value[0] is not (2 or 3 or 4) || signature.Length > 141)
                        return false;
                    var encoded = new AsnReader(signature, AsnEncodingRules.DER);
                    var pair = encoded.ReadSequence();
                    encoded.ThrowIfNotEmpty();
                    var r = pair.ReadIntegerBytes();
                    var s = pair.ReadIntegerBytes();
                    pair.ThrowIfNotEmpty();
                    if (r.Span[0] >= 128 || s.Span[0] >= 128) return false;
                    var x9 = ECNamedCurveTable.GetByOid(new DerObjectIdentifier(oid));
                    var domain = new ECDomainParameters(x9);
                    var ec = new ECDsaSigner();
                    ec.Init(false, new ECPublicKeyParameters(x9.Curve.DecodePoint(value), domain));
                    return ec.VerifySignature(digest, new Big(1, r.ToArray()), new Big(1, s.ToArray()));

                case "DSA":
                    if (publicKey.Oid.Value != DsaKey || value.Length > 520 || signature.Length > 140) return false;
                    return VerifyDsa(publicKey, value, digest, signature);

                case "RSA":
                case "RSA-PSS":
                    if (publicKey.Oid.Value != RsaEncryption) return false;
                    using (var rsa = certificate.GetRSAPublicKey())
                    {
                        if (rsa == null || rsa.KeySize > 16384 || signature.Length != (rsa.KeySize + 7) / 8) return false;
                        if (record.DigestAlgorithm is "SHA1" or "SHA256" or "SHA384" or "SHA512")
                            return rsa.VerifyHash(digest, signature, new HashAlgorithmName(record.DigestAlgorithm),
                                family == "RSA-PSS" ? RSASignaturePadding.Pss : RSASignaturePadding.Pkcs1);
                        var key = rsa.ExportParameters(false);
                        if (key.Exponent == null || key.Modulus == null || key.Exponent.Length > 16) return false;
                        var hash = SignatureDigest(new HashAlgorithmName(record.DigestAlgorithm));
                        ISigner check = family == "RSA" ? new RsaDigestSigner(hash)
                            : new PssSigner(new RsaEngine(), hash, SignatureDigest(new(record.DigestAlgorithm)), digest.Length);
                        check.Init(false, new RsaKeyParameters(false, new Big(1, key.Modulus), new Big(1, key.Exponent)));
                        check.BlockUpdate(first);
                        check.BlockUpdate(second);
                        return check.VerifySignature(signature);
                    }
                default: throw new NotSupportedException("Unknown signature algorithm.");
            }
        }
        catch (Exception ex) when (ex is CryptoException or ArithmeticException or InvalidOperationException)
        {
            throw new InvalidDataException("Invalid signature or public key.", ex);
        }
    }

    // Some platform providers cannot import DSA keys with a 256-bit q.
    // Bound every integer before using the public parameters for verification.
    static bool VerifyDsa(PublicKey publicKey, byte[] value, byte[] digest, byte[] signature)
    {
        static Big Positive(AsnReader input, int maxLength)
        {
            var bytes = input.ReadIntegerBytes();
            if (bytes.Length > maxLength + 1 || bytes.Span[0] >= 128)
                throw new InvalidDataException("Invalid DSA integer.");
            var n = new Big(1, bytes.ToArray());
            if (n.SignValue == 0 || n.BitLength > maxLength * 8)
                throw new InvalidDataException("Invalid DSA integer size.");
            return n;
        }
        var encoded = new AsnReader(publicKey.EncodedParameters?.RawData ?? [], AsnEncodingRules.DER);
        var parameters = encoded.ReadSequence();
        encoded.ThrowIfNotEmpty();
        var p = Positive(parameters, 512);
        var q = Positive(parameters, 32);
        var g = Positive(parameters, 512);
        parameters.ThrowIfNotEmpty();
        if (p.BitLength < 512 || q.BitLength is not (160 or 224 or 256) ||
            g.CompareTo(Big.One) <= 0 || g.CompareTo(p) >= 0 ||
            !p.Subtract(Big.One).Mod(q).Equals(Big.Zero) || !g.ModPow(q, p).Equals(Big.One)) return false;
        var key = new AsnReader(value, AsnEncodingRules.DER);
        var y = Positive(key, 512);
        key.ThrowIfNotEmpty();
        var raw = new AsnReader(signature, AsnEncodingRules.DER);
        var sequence = raw.ReadSequence();
        raw.ThrowIfNotEmpty();
        var r = Positive(sequence, 32);
        var s = Positive(sequence, 32);
        sequence.ThrowIfNotEmpty();
        var dsa = new DsaSigner();
        dsa.Init(false, new DsaPublicKeyParameters(y, new DsaParameters(p, q, g)));
        return dsa.VerifySignature(digest, r, s);
    }

    // ISO 32000-1 12.8.3.2 and ISO 32000-2 Table 260. The signature is a
    // DER OCTET STRING. Its DigestInfo, rather than the historical name of
    // the subfilter, selects the hash. Cert is a string or a chain, leaf first.
    PdfSignature VerifyPkcs1(PdfSignature record, Dict dictionary, byte[] contents,
        ReadOnlyMemory<byte> first, ReadOnlyMemory<byte> second, out CmsPathInput? path)
    {
        path = null;
        var der = new AsnReader(contents, AsnEncodingRules.DER);
        int size = der.PeekEncodedValue().Length;
        if (contents.AsSpan(size).IndexOfAnyExcept((byte)0) >= 0)
            throw new InvalidDataException("Nonzero signature padding.");
        byte[] signature = der.ReadOctetString();
        object? entry = file.Resolve(dictionary.Get("Cert"));
        object?[] items = entry is object?[] certs ? certs : [entry];
        if (items.Length is 0 or > 128) throw new InvalidDataException("Missing or excessive PKCS#1 chain.");
        var set = new AsnWriter(AsnEncodingRules.DER);
        var tag = new Asn1Tag(TagClass.ContextSpecific, 0, true);
        int remaining = 16_777_216;
        byte[]? leaf = null;
        using (set.PushSetOf(tag))
        {
            foreach (var item in items)
            {
                if (file.Resolve(item) is not byte[] { Length: > 0 and <= 1_048_576 } bytes ||
                    (remaining -= bytes.Length) < 0 || bytes[0] != 0x30)
                    throw new InvalidDataException("Invalid PKCS#1 certificate.");
                leaf ??= bytes;
                set.WriteEncodedValue(bytes);
            }
        }
        using var cert = X509CertificateLoader.LoadCertificate(leaf!);
        if (!cert.RawDataMemory.Span.SequenceEqual(leaf) || cert.PublicKey.Oid.Value != RsaEncryption)
            throw new InvalidDataException("Invalid PKCS#1 signer.");
        record = record with { CertificateSha256 = Convert.ToHexString(SHA256.HashData(leaf!)),
            SignatureAlgorithm = "RSA" };
        foreach (var name in new[] { "SHA256", "SHA384", "SHA512", "SHA1", "RIPEMD160" })
        {
            record = record with { DigestAlgorithm = name };
            var digest = ComputeDigest(new(name), first.Span, second.Span);
            if (!CheckSignatureValue(ref record, cert, signature, digest, first.Span, second.Span)) continue;
            path = new(set.Encode(), [], []);
            return record with { Integrity = "Match" };
        }
        return record with { Integrity = "Mismatch", DigestAlgorithm = "" };
    }
}
