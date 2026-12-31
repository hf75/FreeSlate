using System.Buffers.Binary;
using System.Formats.Asn1;
using System.Text;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

namespace FreeSlate.Vba.Storage;

/// <summary>
/// Signs the macros of a workbook, a document or a deck ([MS-OVBA] 2.4, [MS-OSHARED] 2.3.2), and takes their signatures away. A project has one
/// signer, whose signature is there three times: for all versions of Office, for those since 2013, and for those since 2021, each covering more of
/// it. The form is that of the add-ins Microsoft signed itself. When it was signed is said by a service for time stamps alone: a time the signer gives has no place in it.
/// </summary>
static class VbaSigner
{
    const string Indirect = "1.3.6.1.4.1.311.2.1.4", First = "1.3.6.1.4.1.311.2.1.29", Second = "1.3.6.1.4.1.311.2.1.31";
    const string Statement = "1.3.6.1.4.1.311.2.1.11", Individual = "1.3.6.1.4.1.311.2.1.21", Opus = "1.3.6.1.4.1.311.2.1.12", Stamp = "1.3.6.1.4.1.311.3.3.1";
    const string Kinds = "application/vnd.ms-office.";

    /// <summary>The purpose a certificate that has any has to be given for ([MS-OSHARED] 2.3.2.4.6.1): signing programs.</summary>
    internal const string OfPrograms = "1.3.6.1.5.5.7.3.3";

    static readonly Asn1Tag Zero = new(TagClass.ContextSpecific, 0), One = new(TagClass.ContextSpecific, 1);

    /// <summary>The part with the project of a file; null where it has none.</summary>
    static string? Project(OpcPackage package) =>
        package.FirstRelationship("/", "officeDocument") is { External: false } main && package.FirstRelationship(main.Target, "vbaProject") is { External: false } project && package.Exists(project.Target) ? project.Target : null;

    /// <summary>What a file is saved with to have its macros signed, in place of who signed them before.</summary>
    /// <exception cref="InvalidOperationException">The file has no macros, the certificate is for something else, or the signer says what has no place in such a signature.</exception>
    /// <exception cref="InvalidDataException">The project is damaged.</exception>
    public static Dictionary<string, byte[]?> Signed(OpcPackage package, DocumentSigner signer)
    {
        if (Project(package) is not { } project)
            throw new InvalidOperationException("The file has no macros that could be signed.");
        if (signer.Comment != null || signer.IsOfDocument)
            throw new InvalidOperationException("The signature of macros says who signed them and nothing else: there is no place for a comment, a role, a line and the like.");
        if (signer.Certificate!.Purposes is { Count: > 0 } purposes && !purposes.Contains(OfPrograms))
            throw new InvalidOperationException("The certificate was not given for signing programs: Office would not take the signature of macros for valid.");
        var parts = Without(package) ?? new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        var storage = CompoundStorage.Read(package.ReadBytes(project));
        foreach (var kind in Enum.GetValues<VbaSignatureKind>())
        {
            var (name, relationship) = VbaProject.PartOf(kind);
            var part = PackageParts.Sibling(project, name + ".bin");
            parts[part] = Kept(Message(kind, VbaDigest.Covered(kind, storage), signer), signer.Certificate.Bytes.Span);
            PackageParts.Add(package, parts, project, part, name, Kinds + name, relationship);
        }
        return parts;
    }

    /// <summary>
    /// A signature as the file keeps it ([MS-OSHARED] 2.3.2.1): where the message is, where the certificate that made it stands once more in a store of its own
    /// (2.3.2.5.5), and two texts nobody uses, all places counted from eight bytes before the numbers.
    /// </summary>
    static byte[] Kept(byte[] message, ReadOnlySpan<byte> certificate)
    {
        const int numbers = 36, before = 8, head = 20, tail = 12;
        var (store, bytes) = (head + certificate.Length + tail, new byte[numbers + message.Length + head + certificate.Length + tail + 4]);
        var at = 0;
        foreach (var number in new[] { message.Length, before + numbers, store, before + numbers + message.Length, 0, before + numbers + message.Length + store, 0, 0, before + numbers + message.Length + store + 2 })
            Put(number);
        message.CopyTo(bytes, at);
        at += message.Length;
        // The store: its version, its kind ("CERT"), and one entry: a certificate, in DER, of so many bytes.
        foreach (var number in new[] { 0, 0x54524543, 0x20, 1, certificate.Length })
            Put(number);
        certificate.CopyTo(bytes.AsSpan(at));
        return bytes;

        void Put(int number)
        {
            BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(at), number);
            at += 4;
        }
    }

    /// <summary>The signed message of one kind ([MS-OSHARED] 2.3.2.4): what was signed, the certificates, and the part of the signer.</summary>
    static byte[] Message(VbaSignatureKind kind, byte[] covered, DocumentSigner signer)
    {
        var certificate = signer.Certificate!;
        var hash = certificate.Strength;
        var content = Content(kind, covered, hash);
        // What is signed are three attributes, one of them the digest of the content, which counts without its tag and its length.
        var body = new AsnReader(content, AsnEncodingRules.DER).PeekContentBytes().ToArray();
        var attributes = Attributes(SignedMessage.Digest(hash, body));
        var value = signer.Sign(attributes);
        if (certificate.IsCurve)
            value = Pair(value);
        var stamp = signer.Stamp(value);
        // In the message they carry the tag that says which of its pieces they are.
        attributes[0] = 0xA0;

        var writer = new AsnWriter(AsnEncodingRules.DER);
        using (writer.PushSequence())
        {
            writer.WriteObjectIdentifier("1.2.840.113549.1.7.2");
            using (writer.PushSequence(Zero))
            using (writer.PushSequence())
            {
                writer.WriteInteger(1);
                using (writer.PushSetOf())
                    Method(writer, SignedMessage.Number(hash));
                using (writer.PushSequence())
                {
                    writer.WriteObjectIdentifier(Indirect);
                    using (writer.PushSequence(Zero))
                        writer.WriteEncodedValue(content);
                }
                using (writer.PushSetOf(Zero))
                {
                    foreach (var one in signer.Authorities.Prepend(certificate))
                        writer.WriteEncodedValue(one.Bytes.Span);
                }
                using (writer.PushSetOf())
                using (writer.PushSequence())
                {
                    writer.WriteInteger(1);
                    using (writer.PushSequence())
                    {
                        var (issuer, number) = SignedMessage.Named(certificate.Bytes);
                        writer.WriteEncodedValue(issuer.Span);
                        writer.WriteInteger(number.Span);
                    }
                    Method(writer, SignedMessage.Number(hash));
                    writer.WriteEncodedValue(attributes);
                    if (certificate.IsCurve)
                        Method(writer, hash switch { "SHA384" => "1.2.840.10045.4.3.3", "SHA512" => "1.2.840.10045.4.3.4", _ => "1.2.840.10045.4.3.2" }, false);
                    else
                        Method(writer, "1.2.840.113549.1.1.1");
                    writer.WriteOctetString(value);
                    if (stamp != null)
                    {
                        using (writer.PushSetOf(One))
                            Attribute(writer, Stamp, w => w.WriteEncodedValue(stamp));
                    }
                }
            }
        }
        return writer.Encode();
    }

    /// <summary>
    /// What is signed ([MS-OSHARED] 2.3.2.4.3): the digest of the project. That of the first kind is always MD5, whatever the method is called, for the older versions
    /// of Office; that of the later ones stands in a structure of numbers (see <see cref="VbaSignature"/>).
    /// </summary>
    static byte[] Content(VbaSignatureKind kind, byte[] covered, string hash)
    {
        var digest = SignedMessage.Digest(kind == VbaSignatureKind.Legacy ? "MD5" : hash, covered);
        var writer = new AsnWriter(AsnEncodingRules.DER);
        using (writer.PushSequence())
        {
            using (writer.PushSequence())
            {
                writer.WriteObjectIdentifier(kind == VbaSignatureKind.Legacy ? First : Second);
                // The first says nothing here; the later ones the size of this structure, its version and that of the one with the digest.
                writer.WriteOctetString(kind == VbaSignatureKind.Legacy ? [] : [12, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0]);
            }
            using (writer.PushSequence())
            {
                Method(writer, SignedMessage.Number(hash));
                writer.WriteOctetString(kind == VbaSignatureKind.Legacy ? digest : Later());
            }
        }
        return writer.Encode();

        // Without a digest of the compiled code, as the specification has it: nobody compiles it here. Its place has to be said all the same, the one where it would
        // stand: Word calls a signature manipulated that says zero, as the specification wants it (measured), and asks for the source alone.
        byte[] Later()
        {
            var name = Encoding.ASCII.GetBytes(SignedMessage.Number(hash) + "\0");
            var bytes = new byte[24 + name.Length + digest.Length];
            var at = 0;
            foreach (var number in new[] { name.Length, 0, digest.Length, 24, 24 + name.Length, 24 + name.Length })
            {
                BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(at), number);
                at += 4;
            }
            name.CopyTo(bytes, at);
            digest.CopyTo(bytes, at + name.Length);
            return bytes;
        }
    }

    /// <summary>The attributes that are signed, as a set: what kind of content it is, that a person signed it, the digest, and an empty description of the program.</summary>
    static byte[] Attributes(byte[] digest)
    {
        var writer = new AsnWriter(AsnEncodingRules.DER);
        using (writer.PushSetOf())
        {
            Attribute(writer, "1.2.840.113549.1.9.3", w => w.WriteObjectIdentifier(Indirect));
            Attribute(writer, "1.2.840.113549.1.9.4", w => w.WriteOctetString(digest));
            Attribute(writer, Statement, w =>
            {
                using (w.PushSequence())
                    w.WriteObjectIdentifier(Individual);
            });
            Attribute(writer, Opus, w =>
            {
                using (w.PushSequence())
                using (w.PushSequence(Zero))
                    w.WriteCharacterString(UniversalTagNumber.BMPString, "", Zero);
            });
        }
        return writer.Encode();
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

    static void Method(AsnWriter writer, string id, bool empty = true)
    {
        using (writer.PushSequence())
        {
            writer.WriteObjectIdentifier(id);
            if (empty)
                writer.WriteNull();
        }
    }

    /// <summary>The two numbers of a signature with a curve as a message has them; the signer gives them one behind the other.</summary>
    static byte[] Pair(byte[] value)
    {
        var writer = new AsnWriter(AsnEncodingRules.DER);
        using (writer.PushSequence())
        {
            writer.WriteIntegerUnsigned(Trimmed(value.AsSpan(0, value.Length / 2)));
            writer.WriteIntegerUnsigned(Trimmed(value.AsSpan(value.Length / 2)));
        }
        return writer.Encode();

        static ReadOnlySpan<byte> Trimmed(ReadOnlySpan<byte> number)
        {
            while (number.Length > 1 && number[0] == 0)
                number = number[1..];
            return number;
        }
    }

    /// <summary>What a file is saved with to be without the signatures of its macros; null where it has none.</summary>
    public static Dictionary<string, byte[]?>? Without(OpcPackage package)
    {
        if (Project(package) is not { } project)
            return null;
        var parts = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        foreach (var link in package.Relationships(project).Where(r => !r.External && VbaProject.KindOf(r) != null).ToList())
            PackageParts.Remove(package, parts, project, link);
        return parts.Count == 0 ? null : parts;
    }
}
