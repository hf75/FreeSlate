using System.Security.Cryptography;

namespace FreeSlate.Opc;

// What is said with a signature on a file of Word, Excel or PowerPoint beyond what one of OpenDocument says.
public sealed partial class DocumentSigner
{
    /// <summary>What the signer declares by signing, as Office's dialog offers it (Commitment Type); of files of Office alone, as are the properties below.</summary>
    public SignatureCommitment Commitment { get; init; }

    /// <summary>The part the signer has in the matter ("Chair"): the title Office's dialog asks for under Details.</summary>
    public string? Role { get; init; }

    /// <summary>Where it is signed; null for nothing said.</summary>
    public SigningPlace? Place { get; init; }

    /// <summary>
    /// The signature line the signature is for, by its id (<see cref="SignatureLine.Id"/>), one of those the file has
    /// (<see cref="OfficeSignatures.Lines"/>); null for a signature that shows nowhere. On the line stands what <see cref="Picture"/>
    /// or <see cref="Text"/> gives, else the signer's name as the certificate has it.
    /// </summary>
    public Guid? Line { get; init; }

    /// <summary>The name the signer types on the line, of up to 100 characters.</summary>
    public string? Text { get; init; }

    /// <summary>A picture on the line in place of a name, of the signer's hand for instance: the bytes of a PNG, JPEG, BMP or GIF file, or a metafile.</summary>
    public ReadOnlyMemory<byte> Picture { get; init; }

    /// <summary>
    /// Asks an authority for time stamps when the signature was made (RFC 3161), so that it can still be judged when the certificate has
    /// run out: it gets the bytes to be stamped and gives the authority's answer or the token out of it. The engine itself asks nobody;
    /// Rfc3161TimestampRequest.CreateFromData of Microsoft's package System.Security.Cryptography.Pkcs makes a request of them. Null for a
    /// signature without a stamp.
    /// </summary>
    public Func<byte[], byte[]>? TimeStamp { get; init; }

    /// <summary>Whether something is asked for that only signatures of Office's files have.</summary>
    internal bool IsOfOffice => IsOfDocument || TimeStamp != null;

    /// <summary>Whether something is said that only the signature of a whole document of Office has a place for, not that of its macros.</summary>
    internal bool IsOfDocument => Commitment != SignatureCommitment.None || Role != null || Place != null || Line != null || Text != null || !Picture.IsEmpty;

    /// <summary>The stamp of an authority on bytes, held against them; null where none is asked for.</summary>
    /// <exception cref="CryptographicException">What the authority gave is no stamp, or one of something else.</exception>
    internal byte[]? Stamp(byte[] bytes)
    {
        if (TimeStamp == null)
            return null;
        var token = TimeStampToken.Of(TimeStamp(bytes));
        return token != null && TimeStampToken.Read(token, bytes) != null ? token : throw new CryptographicException("What the authority for time stamps gave is no stamp of this signature.");
    }
}

/// <summary>Where a file is signed, as Office's dialog asks for it (Details); what is null is not said.</summary>
public sealed record SigningPlace
{
    public string? Address { get; init; }

    /// <summary>The second line of the address.</summary>
    public string? Address2 { get; init; }
    public string? City { get; init; }

    /// <summary>The state or province.</summary>
    public string? State { get; init; }
    public string? PostalCode { get; init; }
    public string? Country { get; init; }
}
