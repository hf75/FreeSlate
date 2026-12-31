using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Vba.Storage;

namespace XlsxCheck.Vba;

/// <summary>
/// Signs projects for the checks, in memory and with certificates made for them: nothing touches the user's certificates. The signatures are built after
/// [MS-OSHARED] 2.3.2.
/// </summary>
sealed record ProjectSigner(X509Certificate2 Signer)
{
    const string Indirect = "1.3.6.1.4.1.311.2.1.4";

    /// <summary>The digest of the signature, and of the project where it is one of the later kinds.</summary>
    public HashAlgorithmName Hash { get; init; } = HashAlgorithmName.SHA256;

    /// <summary>Whether the signature begins with its length, as among the properties of an old file.</summary>
    public bool Headed { get; init; }

    /// <summary>A service that puts its time on the signature: as a signature of the signature, or as a message of its own.</summary>
    public X509Certificate2? Service { get; init; }
    public bool Token { get; init; }
    public DateTimeOffset Time { get; init; } = new(2026, 3, 4, 5, 6, 7, TimeSpan.Zero);

    /// <summary>The key that signs, where it is another than the one of the signer's certificate.</summary>
    public RSA? Key { get; init; }

    /// <summary>The digest of the compiled code in the structure of the later kinds; without one its place is said all the same, as Word wants it.</summary>
    public byte[] Compiled { get; init; } = [];

    /// <summary>What happens to that structure, and to what says which form it has, before they are signed.</summary>
    public Func<byte[], byte[]> Numbers { get; init; } = static b => b;
    public byte[] Form { get; init; } = [12, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0];

    /// <summary>Whether that form stands in a tag of its own, as the specification has it and Office does not.</summary>
    public bool Tagged { get; init; }

    /// <summary>What happens to the bytes that are digested, to sign something else.</summary>
    public Func<byte[], byte[]> Before { get; init; } = static b => b;

    public static X509Certificate2 Certificate(string name, bool curve = false, string purpose = "1.3.6.1.5.5.7.3.3")
    {
        using var rsa = curve ? null : RSA.Create(2048);
        using var other = curve ? ECDsa.Create(ECCurve.NamedCurves.nistP256) : null;
        var request = rsa != null ? new CertificateRequest(name, rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1) : new CertificateRequest(name, other!, HashAlgorithmName.SHA256);
        request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension([new Oid(purpose)], false));
        return request.CreateSelfSigned(new DateTimeOffset(2020, 1, 1, 0, 0, 0, TimeSpan.Zero), new DateTimeOffset(2045, 1, 1, 0, 0, 0, TimeSpan.Zero));
    }

    /// <summary>The signature of a kind as the file keeps it.</summary>
    public byte[] Sign(VbaSignatureKind kind, byte[] project)
    {
        var covered = Before(VbaDigest.Covered(kind, CompoundStorage.Read(project)));
        var message = Message(kind == VbaSignatureKind.Legacy ? Content("1.3.6.1.4.1.311.2.1.29", [], MD5.HashData(covered)) : InNumbers(covered));
        var store = Store();
        using var output = new MemoryStream();
        using var writer = new BinaryWriter(output);
        const int Numbers = 36, Header = 8;
        var after = Header + Numbers + message.Length + store.Length;
        if (Headed)
        {
            writer.Write(after - Header + 4);
            writer.Write(Header);
        }
        foreach (var number in new[] { message.Length, Header + Numbers, store.Length, Header + Numbers + message.Length, 0, after, 0, 0, after + 2 })
            writer.Write(number);
        writer.Write(message);
        writer.Write(store);
        writer.Write(0);
        return output.ToArray();
    }

    byte[] InNumbers(byte[] covered)
    {
        var (name, digest) = (Encoding.ASCII.GetBytes(Id(Hash) + "\0"), Hashed(Hash, covered));
        return Content("1.3.6.1.4.1.311.2.1.31", Form, Numbers([.. Bytes(name.Length, Compiled.Length, digest.Length, 24, 24 + name.Length, 24 + name.Length + Compiled.Length), .. name, .. Compiled, .. digest]));
        static byte[] Bytes(params int[] numbers) => [.. numbers.SelectMany(BitConverter.GetBytes)];
    }

    /// <summary>What says that a project is signed: which kind it is, and its digest.</summary>
    byte[] Content(string type, byte[] about, byte[] digest)
    {
        var writer = new AsnWriter(AsnEncodingRules.DER);
        using (writer.PushSequence())
        {
            using (writer.PushSequence())
            {
                writer.WriteObjectIdentifier(type);
                if (Tagged)
                {
                    using (writer.PushSequence(Tag(0)))
                        writer.WriteOctetString(about);
                }
                else
                    writer.WriteOctetString(about);
            }
            using (writer.PushSequence())
            {
                Algorithm(writer, Id(Hash));
                writer.WriteOctetString(digest);
            }
        }
        return writer.Encode();
    }

    static Asn1Tag Tag(int number) => new(TagClass.ContextSpecific, number, true);

    static string Id(HashAlgorithmName hash) => hash.Name switch { "MD5" => "1.2.840.113549.2.5", "SHA1" => "1.3.14.3.2.26", "SHA384" => "2.16.840.1.101.3.4.2.2", "SHA512" => "2.16.840.1.101.3.4.2.3", _ => "2.16.840.1.101.3.4.2.1" };

    static byte[] Hashed(HashAlgorithmName hash, byte[] bytes) => hash.Name switch { "MD5" => MD5.HashData(bytes), "SHA1" => SHA1.HashData(bytes), "SHA384" => SHA384.HashData(bytes), "SHA512" => SHA512.HashData(bytes), _ => SHA256.HashData(bytes) };

    static void Algorithm(AsnWriter writer, string id)
    {
        using (writer.PushSequence())
        {
            writer.WriteObjectIdentifier(id);
            writer.WriteNull();
        }
    }

    /// <summary>The message (PKCS #7) with the content, signed.</summary>
    byte[] Message(byte[] content) => Message(Indirect, w => w.WriteEncodedValue(content), new AsnReader(content, AsnEncodingRules.DER).PeekContentBytes().ToArray(), Signer, Service, null);

    byte[] Message(string type, Action<AsnWriter> content, byte[] signed, X509Certificate2 signer, X509Certificate2? service, DateTimeOffset? time)
    {
        var writer = new AsnWriter(AsnEncodingRules.DER);
        using (writer.PushSequence())
        {
            writer.WriteObjectIdentifier("1.2.840.113549.1.7.2");
            using (writer.PushSequence(Tag(0)))
            using (writer.PushSequence())
            {
                writer.WriteInteger(1);
                using (writer.PushSetOf())
                    Algorithm(writer, Id(Hash));
                using (writer.PushSequence())
                {
                    writer.WriteObjectIdentifier(type);
                    using (writer.PushSequence(Tag(0)))
                        content(writer);
                }
                using (writer.PushSetOf(Tag(0)))
                {
                    writer.WriteEncodedValue(signer.RawData);
                    if (service != null && !Token)
                        writer.WriteEncodedValue(service.RawData);
                }
                using (writer.PushSetOf())
                    Part(writer, type, signed, signer, service, time);
            }
        }
        return writer.Encode();
    }

    /// <summary>The part of a signer: who it is, the attributes, and the signature of these.</summary>
    void Part(AsnWriter writer, string type, byte[] content, X509Certificate2 signer, X509Certificate2? service, DateTimeOffset? time)
    {
        var attributes = new AsnWriter(AsnEncodingRules.DER);
        using (attributes.PushSetOf())
        {
            Attribute(attributes, "1.2.840.113549.1.9.3", w => w.WriteObjectIdentifier(type));
            Attribute(attributes, "1.2.840.113549.1.9.4", w => w.WriteOctetString(Hashed(Hash, content)));
            if (time is { } when)
                Attribute(attributes, "1.2.840.113549.1.9.5", w => w.WriteUtcTime(when));
            else
            {
                Attribute(attributes, "1.3.6.1.4.1.311.2.1.11", w => { using (w.PushSequence()) w.WriteObjectIdentifier("1.3.6.1.4.1.311.2.1.21"); });
                Attribute(attributes, "1.3.6.1.4.1.311.2.1.12", w => { using (w.PushSequence()) { } });
            }
        }
        var signed = attributes.Encode();
        var value = ((signer == Signer ? Key : null) ?? signer.GetRSAPrivateKey()) is { } key ? key.SignData(signed, Hash, RSASignaturePadding.Pkcs1) : signer.GetECDsaPrivateKey()!.SignData(signed, Hash, DSASignatureFormat.Rfc3279DerSequence);
        using (writer.PushSequence())
        {
            writer.WriteInteger(1);
            using (writer.PushSequence())
            {
                writer.WriteEncodedValue(signer.IssuerName.RawData);
                writer.WriteInteger(signer.SerialNumberBytes.Span);
            }
            Algorithm(writer, Id(Hash));
            var inside = signed.ToArray();
            inside[0] = 0xA0;
            writer.WriteEncodedValue(inside);
            if (signer.GetRSAPublicKey() != null)
                Algorithm(writer, "1.2.840.113549.1.1.1");
            else
            {
                using (writer.PushSequence())
                    writer.WriteObjectIdentifier("1.2.840.10045.4.3.2");
            }
            writer.WriteOctetString(value);
            if (service == null)
                return;
            using (writer.PushSetOf(Tag(1)))
            {
                if (Token)
                    Attribute(writer, "1.3.6.1.4.1.311.3.3.1", w => w.WriteEncodedValue(Seen(value, service)));
                else
                    Attribute(writer, "1.2.840.113549.1.9.6", w => Part(w, "1.2.840.113549.1.7.1", value, service, null, Time));
            }
        }
    }

    /// <summary>What a service says of a signature it saw (RFC 3161).</summary>
    byte[] Seen(byte[] value, X509Certificate2 service)
    {
        var info = new AsnWriter(AsnEncodingRules.DER);
        using (info.PushSequence())
        {
            info.WriteInteger(1);
            info.WriteObjectIdentifier("1.2.3.4.5");
            using (info.PushSequence())
            {
                Algorithm(info, Id(Hash));
                info.WriteOctetString(Hashed(Hash, value));
            }
            info.WriteInteger(17);
            info.WriteGeneralizedTime(Time);
        }
        var bytes = info.Encode();
        return Message("1.2.840.113549.1.9.16.1.4", w => w.WriteOctetString(bytes), bytes, service, null, Time);
    }

    static void Attribute(AsnWriter writer, string id, Action<AsnWriter> value)
    {
        using (writer.PushSequence())
        {
            writer.WriteObjectIdentifier(id);
            using (writer.PushSetOf())
                value(writer);
        }
    }

    /// <summary>The certificate of the signer once more, in a store as Windows writes one to a file.</summary>
    byte[] Store()
    {
        using var output = new MemoryStream();
        using var writer = new BinaryWriter(output);
        writer.Write(0);
        writer.Write(0x54524543);
        writer.Write(0x20);
        writer.Write(1);
        writer.Write(Signer.RawData.Length);
        writer.Write(Signer.RawData);
        writer.Write(new byte[12]);
        return output.ToArray();
    }

    /// <summary>The workbook, document or deck with signatures of its project.</summary>
    public static byte[] Attach(byte[] file, params (VbaSignatureKind Kind, byte[] Bytes)[] signatures)
    {
        using var package = OpcPackage.Open(file);
        var part = package.PartNames.First(n => n.EndsWith("/vbaProject.bin", StringComparison.OrdinalIgnoreCase));
        var parts = new Dictionary<string, byte[]?>();
        foreach (var (kind, bytes) in signatures)
        {
            var (name, type) = VbaProject.PartOf(kind);
            var target = part.Replace("vbaProject.bin", name + ".bin", StringComparison.OrdinalIgnoreCase);
            FreeSlate.Xlsx.PackageParts.Add(package, parts, part, target, name, "application/vnd.ms-office." + name, type);
            parts[target] = bytes;
        }
        using var output = new MemoryStream();
        package.Save(output, parts);
        return output.ToArray();
    }
}
