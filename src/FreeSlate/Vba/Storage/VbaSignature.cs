using System.Buffers.Binary;
using System.Formats.Asn1;
using System.Text;
using FreeSlate.Opc;
using FreeSlate.Vba.Storage;

namespace FreeSlate.Vba;

/// <summary>The generations of signatures: a project may have one of each, and Office of today makes all three.</summary>
public enum VbaSignatureKind
{
    /// <summary>The one all versions of Office know. It covers the code, but neither the dialogs nor what procedures and the project say of themselves.</summary>
    Legacy,

    /// <summary>That of Office 2013 and later, which covers the dialogs too.</summary>
    Agile,

    /// <summary>That of Office 2021 and later, which covers the references, the settings and the attributes too.</summary>
    V3,
}

/// <summary>
/// A signature of a project: who vouches for its macros, and whether they are still those that were signed. Whether the one who signed can be trusted is for
/// the host to say: it has the <see cref="Certificate"/> and knows the authorities.
/// </summary>
public sealed class VbaSignature
{
    /// <summary>More bytes than a signature with a chain of certificates and a time stamp has.</summary>
    const int Largest = 1 << 22;

    const string Indirect = "1.3.6.1.4.1.311.2.1.4", First = "1.3.6.1.4.1.311.2.1.29", Second = "1.3.6.1.4.1.311.2.1.31";

    readonly List<string> findings = [];

    internal VbaSignature(VbaSignatureKind kind, byte[] bytes, CompoundStorage project)
    {
        Kind = kind;
        try
        {
            var message = SignedMessage.Read(Message(bytes));
            var judged = message.Judge(findings);
            (Certificate, Signer, Time) = (judged == null ? null : Read(judged.Bytes), judged?.Name, message.Stamped());
            Compare(message, project);
        }
        catch (Exception e) when (e is AsnContentException or InvalidDataException or ArgumentException or OverflowException)
        {
            findings.Add("The signature is damaged.");
        }
    }

    public VbaSignatureKind Kind { get; }

    /// <summary>Whether the macros are those that were signed, and the signature was made with the key of its certificate.</summary>
    public bool Holds => findings.Count == 0;

    /// <summary>What speaks against the signature, each in a sentence; empty for one that holds.</summary>
    public IReadOnlyList<string> Findings => findings;

    /// <summary>The certificate of the signer, of the same class as those of signed files; null where the signature has none, or one that is damaged.</summary>
    public SignerCertificate? Certificate { get; }

    /// <summary>The name of the signer as the certificate gives it; null where the signature has none.</summary>
    public string? Signer { get; }

    /// <summary>When a service for time stamps saw the signature; null where none did.</summary>
    public DateTimeOffset? Time { get; }

    public override string ToString() => $"{Kind}: {Signer}{(Holds ? "" : ", " + findings[0])}";

    static SignerCertificate? Read(ReadOnlyMemory<byte> bytes)
    {
        try
        {
            return new SignerCertificate(bytes.Span);
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>
    /// The signature among what the file keeps with it ([MS-OSHARED] 2.3.2): numbers that say where it is, counted from eight bytes before them, which only the property of an old
    /// file has; behind it the certificate once more, and texts nobody uses.
    /// </summary>
    static ReadOnlyMemory<byte> Message(byte[] bytes)
    {
        if (bytes.Length > Largest)
            throw new InvalidDataException("The signature is larger than signatures are.");
        // The property begins with its length and the place of the numbers, which is 8; no signature stands that far in front.
        var start = Number(4) == 8 ? 8 : 0;
        var (size, offset) = (Number(start), Number(start + 4) - 8 + start);
        if (offset < 36 || offset > bytes.Length || size > bytes.Length - offset)
            throw new InvalidDataException("The signature leads out of its part.");
        return bytes.AsMemory((int)offset, (int)size);

        long Number(int at) => at + 4 <= bytes.Length ? BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(at)) : throw new InvalidDataException("The signature is cut short.");
    }

    /// <summary>Holds the digest that was signed against that of the project.</summary>
    void Compare(SignedMessage message, CompoundStorage project)
    {
        if (message.ContentType != Indirect)
            throw new InvalidDataException("The signature signs something else than a project.");
        var content = new AsnReader(message.Content, AsnEncodingRules.BER);
        var type = content.ReadSequence().ReadObjectIdentifier();
        var info = content.ReadSequence();
        var hash = SignedMessage.Hash(info.ReadSequence().ReadObjectIdentifier());
        var digest = info.ReadOctetString();
        switch (type)
        {
            // The digest of the first kind is always MD5, whatever the signature says it is, for the older versions of Office.
            case First:
                hash = "MD5";
                break;
            case Second:
                (hash, digest) = Later(digest);
                break;
            default:
                throw new InvalidDataException("The signature signs something else than a project.");
        }
        if (hash == null)
            findings.Add("The signature is made in a way that is not known.");
        else if (!SignedMessage.Digest(hash, VbaDigest.Covered(Kind, project)).AsSpan().SequenceEqual(digest))
            findings.Add("The macros were changed after they were signed.");
    }

    /// <summary>
    /// The digest of the later kinds, which stands in a structure of its own: six numbers (the sizes of the name of the method, of the digest of compiled code and of that of
    /// the source, and where each is), then these. The specification says that this is ASN.1; what Office signs has plain numbers. The compiled code is no matter here: nobody runs it.
    /// </summary>
    static (string? Hash, byte[] Digest) Later(byte[] data)
    {
        if (data.Length < 24)
            throw new InvalidDataException("The digest is cut short.");
        var name = Encoding.ASCII.GetString(Piece(0, 12)).TrimEnd('\0');
        return (SignedMessage.Hash(name), Piece(8, 20));

        byte[] Piece(int size, int place)
        {
            var (length, start) = (BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(size)), BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(place)));
            return start <= data.Length && length <= data.Length - start ? data[(int)start..(int)(start + length)] : throw new InvalidDataException("The digest leads out of its place.");
        }
    }
}
