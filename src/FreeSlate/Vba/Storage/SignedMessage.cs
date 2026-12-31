using System.Formats.Asn1;
using System.Security.Cryptography;
using FreeSlate.Opc;
using Org.BouncyCastle.Asn1;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Parameters;
using Org.BouncyCastle.Crypto.Signers;
using Big = Org.BouncyCastle.Math.BigInteger;

namespace FreeSlate.Vba.Storage;

/// <summary>
/// A signed message (PKCS #7 1.5, RFC 2315, and its successor CMS, RFC 5652) as projects have it: what was signed, the certificates that came along, and the part of the one who
/// signed. It is judged without the platform's own means, which a browser does not have.
/// </summary>
sealed class SignedMessage
{
    const string Data = "1.2.840.113549.1.7.1", Signed = "1.2.840.113549.1.7.2", OfType = "1.2.840.113549.1.9.3", OfDigest = "1.2.840.113549.1.9.4", OfTime = "1.2.840.113549.1.9.5",
        Counter = "1.2.840.113549.1.9.6", Stamp = "1.3.6.1.4.1.311.3.3.1", StampInfo = "1.2.840.113549.1.9.16.1.4";

    /// <summary>What is said of a signature that nobody here can judge.</summary>
    internal const string Strange = "The signature is made in a way that is not known.";

    /// <summary>More certificates than a chain and that of a time stamp have.</summary>
    const int Most = 50;

    static readonly Asn1Tag Zero = new(TagClass.ContextSpecific, 0, true), One = new(TagClass.ContextSpecific, 1, true);

    /// <summary>What was signed, by the number of its kind, without the tag and the length it begins with.</summary>
    public string ContentType { get; private init; } = "";
    public ReadOnlyMemory<byte> Content { get; private init; }

    readonly List<Certificate> certificates = [];
    Part? signer;

    /// <summary>The part of one signer: who, how, what else was signed, and the signature.</summary>
    sealed record Part(ReadOnlyMemory<byte> Issuer, byte[] Number, string? Hash, ReadOnlyMemory<byte>? Attributes, string Method, byte[] Value, ReadOnlyMemory<byte>? Unsigned)
    {
        public static Part Read(AsnReader reader)
        {
            var info = reader.ReadSequence();
            info.ReadInteger();
            var who = info.ReadSequence();
            var (issuer, number) = (who.ReadEncodedValue(), who.ReadIntegerBytes().ToArray());
            var hash = SignedMessage.Hash(info.ReadSequence().ReadObjectIdentifier());
            var attributes = Optional(info, Zero);
            var method = info.ReadSequence().ReadObjectIdentifier();
            return new Part(issuer, number, hash, attributes, method, info.ReadOctetString(), Optional(info, One));
        }

        static ReadOnlyMemory<byte>? Optional(AsnReader reader, Asn1Tag tag)
        {
            if (!reader.HasData || !reader.PeekTag().HasSameClassAndValue(tag))
                return null;
            return reader.ReadEncodedValue();
        }

        /// <summary>The value of an attribute that was signed, or of one that was added later.</summary>
        public ReadOnlyMemory<byte>? Attribute(string id, bool later = false)
        {
            if ((later ? Unsigned : Attributes) is not { } list)
                return null;
            var all = new AsnReader(list, AsnEncodingRules.BER).ReadSetOf(later ? One : Zero);
            while (all.HasData)
            {
                var attribute = all.ReadSequence();
                if (attribute.ReadObjectIdentifier() == id)
                    return attribute.ReadSetOf().ReadEncodedValue();
            }
            return null;
        }
    }

    public static SignedMessage Read(ReadOnlyMemory<byte> bytes)
    {
        var all = new AsnReader(bytes, AsnEncodingRules.BER).ReadSequence();
        if (all.PeekTag().HasSameClassAndValue(Asn1Tag.ObjectIdentifier))
        {
            if (all.ReadObjectIdentifier() != Signed)
                throw new InvalidDataException("The message is not signed.");
            all = all.ReadSequence(Zero).ReadSequence();
        }
        all.ReadInteger();
        all.ReadSetOf();
        var inner = all.ReadSequence();
        var type = inner.ReadObjectIdentifier();
        var content = inner.HasData ? inner.ReadSequence(Zero) : null;
        var message = new SignedMessage { ContentType = type, Content = content == null ? default : content.PeekTag().HasSameClassAndValue(Asn1Tag.PrimitiveOctetString) ? content.ReadOctetString() : content.PeekContentBytes() };
        while (all.HasData && all.PeekTag().TagClass == TagClass.ContextSpecific)
        {
            if (!all.PeekTag().HasSameClassAndValue(Zero))
            {
                all.ReadEncodedValue();
                continue;
            }
            var list = all.ReadSetOf(Zero);
            while (list.HasData && message.certificates.Count < Most)
            {
                var one = list.ReadEncodedValue();
                try
                {
                    message.certificates.Add(new Certificate(one));
                }
                catch (Exception e) when (e is AsnContentException or InvalidDataException)
                {
                    // One of another kind than X.509: whoever signed with it is not found below.
                }
            }
        }
        var signers = all.ReadSetOf();
        message.signer = signers.HasData ? Part.Read(signers) : null;
        return message;
    }

    /// <summary>The certificate of the one who signed; null where none is there. What is wrong with the signature is added to the findings.</summary>
    public Certificate? Judge(List<string> findings)
    {
        if (signer == null || Of(signer) is not { } certificate)
        {
            findings.Add("The signature has no certificate.");
            return null;
        }
        if (Problem(signer, certificate, ContentType, Content) is { } problem)
            findings.Add(problem);
        return certificate;
    }

    Certificate? Of(Part part) => certificates.Find(c => c.Issuer.AsSpan().SequenceEqual(part.Issuer.Span) && c.Number.AsSpan().SequenceEqual(part.Number));

    /// <summary>What is wrong with a signer's part: signed are the attributes, one of which is the digest of the content; without any the content itself.</summary>
    static string? Problem(Part part, Certificate certificate, string type, ReadOnlyMemory<byte> content)
    {
        if (part.Hash == null || !certificate.Knows(part.Method))
            return Strange;
        var signed = content.ToArray();
        if (part.Attributes is { } attributes)
        {
            if (part.Attribute(OfType) is { } named && new AsnReader(named, AsnEncodingRules.BER).ReadObjectIdentifier() != type
                || part.Attribute(OfDigest) is not { } digest || !new AsnReader(digest, AsnEncodingRules.BER).ReadOctetString().AsSpan().SequenceEqual(Digest(part.Hash, signed)))
                return "What the signature signs was changed.";
            // They were signed as the set they are, not with the tag that says which part of the message they are.
            signed = attributes.ToArray();
            signed[0] = 0x31;
        }
        return certificate.Verifies(part.Hash, signed, part.Value) ? null : "The signature was not made with the certificate it has, or it was changed.";
    }

    /// <summary>The certificates that came along.</summary>
    public IReadOnlyList<Certificate> All => certificates;

    /// <summary>
    /// When a service for time stamps saw the signature: it signed the signature again, together with the time; with its certificate and those that came along. Null where there
    /// is no stamp, or none that holds.
    /// </summary>
    public (DateTimeOffset Time, Certificate Service, IReadOnlyList<Certificate> All)? Stamped()
    {
        if (signer == null)
            return null;
        if (signer.Attribute(Counter, later: true) is { } counter)
        {
            var part = Part.Read(new AsnReader(counter, AsnEncodingRules.BER));
            if (Of(part) is { } service && Problem(part, service, Data, signer.Value) == null && part.Attribute(OfTime) is { } time)
                return (TimeOf(new AsnReader(time, AsnEncodingRules.BER)), service, certificates);
        }
        else if (signer.Attribute(Stamp, later: true) is { } token)
            return Stamped(token, signer.Value, this);
        return null;
    }

    /// <summary>
    /// When a service for time stamps saw bytes, as a message of its own says (RFC 3161), which names them by their digest; with it the certificate of the service and all
    /// that came along. Null for a message that does not hold, or is about something else.
    /// </summary>
    /// <param name="around">A message whose certificates count too.</param>
    public static (DateTimeOffset Time, Certificate Service, IReadOnlyList<Certificate> All)? Stamped(ReadOnlyMemory<byte> token, byte[] seen, SignedMessage? around = null)
    {
        var message = Read(token);
        if (message.ContentType != StampInfo || message.signer is not { } part || (message.Of(part) ?? around?.Of(part)) is not { } service || Problem(part, service, StampInfo, message.Content) != null)
            return null;
        var info = new AsnReader(message.Content, AsnEncodingRules.BER).ReadSequence();
        info.ReadInteger();
        info.ReadObjectIdentifier();
        var what = info.ReadSequence();
        var hash = Hash(what.ReadSequence().ReadObjectIdentifier());
        if (hash == null || !what.ReadOctetString().AsSpan().SequenceEqual(Digest(hash, seen)))
            return null;
        info.ReadInteger();
        return (TimeOf(info), service, message.certificates);
    }

    static DateTimeOffset TimeOf(AsnReader reader) => reader.PeekTag().HasSameClassAndValue(Asn1Tag.UtcTime) ? reader.ReadUtcTime() : reader.ReadGeneralizedTime();

    /// <summary>The digests signatures are made with, and the numbers that stand for them.</summary>
    static readonly (string Id, string? Name)[] digests =
    [
        ("1.2.840.113549.2.5", "MD5"), ("1.3.14.3.2.26", "SHA1"), ("2.16.840.1.101.3.4.2.1", "SHA256"), ("2.16.840.1.101.3.4.2.2", "SHA384"), ("2.16.840.1.101.3.4.2.3", "SHA512"),
    ];

    /// <summary>The number that stands for a digest.</summary>
    public static string Number(string hash) => Array.Find(digests, d => d.Name == hash).Id;

    /// <summary>Who gave a certificate and under which number, which is how a message names it.</summary>
    public static (ReadOnlyMemory<byte> Issuer, ReadOnlyMemory<byte> Number) Named(ReadOnlyMemory<byte> certificate) => new Certificate(certificate) is var read ? (read.Issuer, read.Number) : default;

    /// <summary>The name of a digest its number stands for; null for one that is not known.</summary>
    public static string? Hash(string id) => Array.Find(digests, d => d.Id == id).Name;

    public static byte[] Digest(string hash, byte[] bytes) => hash switch
    {
        "MD5" => ManagedCrypto.Md5(bytes),
        "SHA1" => SHA1.HashData(bytes),
        "SHA384" => SHA384.HashData(bytes),
        "SHA512" => SHA512.HashData(bytes),
        _ => SHA256.HashData(bytes),
    };

    /// <summary>A certificate (X.509, RFC 5280): whose it is, who gave it, and its key.</summary>
    public sealed class Certificate
    {
        const string Rsa = "1.2.840.113549.1.1.1", Curve = "1.2.840.10045.2.1";

        readonly string key;
        readonly byte[]? parameters;
        readonly byte[] point;

        public ReadOnlyMemory<byte> Bytes { get; }
        public byte[] Issuer { get; }
        public byte[] Number { get; }

        /// <summary>The name of the holder: the common name, or where there is none the unit, the organization or the address of e-mail.</summary>
        public string Name { get; }

        public Certificate(ReadOnlyMemory<byte> bytes)
        {
            Bytes = bytes.ToArray();
            var body = new AsnReader(Bytes, AsnEncodingRules.BER).ReadSequence().ReadSequence();
            if (body.PeekTag().HasSameClassAndValue(Zero))
                body.ReadSequence(Zero);
            Number = body.ReadIntegerBytes().ToArray();
            body.ReadSequence();
            Issuer = body.ReadEncodedValue().ToArray();
            body.ReadSequence();
            Name = Known(body.ReadSequence());
            var info = body.ReadSequence();
            var algorithm = info.ReadSequence();
            (key, parameters, point) = (algorithm.ReadObjectIdentifier(), algorithm.HasData ? algorithm.ReadEncodedValue().ToArray() : null, info.ReadBitString(out _));
        }

        static string Known(AsnReader name)
        {
            var parts = new Dictionary<string, string>();
            while (name.HasData)
            {
                var set = name.ReadSetOf();
                while (set.HasData)
                {
                    var part = set.ReadSequence();
                    var id = part.ReadObjectIdentifier();
                    var tag = part.PeekTag();
                    if (tag.TagClass == TagClass.Universal && (UniversalTagNumber)tag.TagValue is UniversalTagNumber.UTF8String or UniversalTagNumber.PrintableString or UniversalTagNumber.IA5String
                        or UniversalTagNumber.BMPString or UniversalTagNumber.T61String or UniversalTagNumber.NumericString or UniversalTagNumber.VisibleString)
                        parts[id] = part.ReadCharacterString((UniversalTagNumber)tag.TagValue);
                }
            }
            return new[] { "2.5.4.3", "2.5.4.11", "2.5.4.10", "1.2.840.113549.1.9.1" }.Select(parts.GetValueOrDefault).FirstOrDefault(p => !string.IsNullOrEmpty(p)) ?? "";
        }

        /// <summary>Whether a signature by a method can have been made with a key of this kind: the method names the key alone, or a digest with it.</summary>
        public bool Knows(string method) => key == Rsa ? method.StartsWith("1.2.840.113549.1.1.", StringComparison.Ordinal) && method != "1.2.840.113549.1.1.10" : key == Curve && method.StartsWith("1.2.840.10045.", StringComparison.Ordinal);

        /// <summary>Whether the key signed bytes: RSA with the padding of PKCS #1 1.5, or ECDSA.</summary>
        public bool Verifies(string hash, byte[] bytes, byte[] value)
        {
            try
            {
                if (key == Rsa)
                {
                    var pair = new AsnReader(point, AsnEncodingRules.BER).ReadSequence();
                    return new RsaPublic(pair.ReadIntegerBytes().Span, pair.ReadIntegerBytes().Span).Holds(Array.Find(digests, d => d.Name == hash).Id, Digest(hash, bytes), value);
                }
                // Only the curves that have a name: one described by numbers could be made to fit any signature.
                if (parameters == null || new AsnReader(parameters, AsnEncodingRules.BER) is var named && !named.PeekTag().HasSameClassAndValue(Asn1Tag.ObjectIdentifier)
                    || Org.BouncyCastle.Asn1.X9.ECNamedCurveTable.GetByOid(new DerObjectIdentifier(named.ReadObjectIdentifier())) is not { } curve)
                    return false;
                var two = new AsnReader(value, AsnEncodingRules.BER).ReadSequence();
                var check = new ECDsaSigner();
                check.Init(false, new ECPublicKeyParameters(curve.Curve.DecodePoint(point), new ECDomainParameters(curve)));
                return check.VerifySignature(Digest(hash, bytes), new Big(1, two.ReadIntegerBytes().ToArray()), new Big(1, two.ReadIntegerBytes().ToArray()));
            }
            catch (Exception e) when (e is AsnContentException or CryptoException or ArithmeticException or ArgumentException or InvalidOperationException or InvalidDataException or IOException)
            {
                return false;
            }
        }
    }
}
