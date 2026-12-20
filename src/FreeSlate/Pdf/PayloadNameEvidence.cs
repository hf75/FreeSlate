using System.Security.Cryptography;

namespace FreeSlate;

/// <summary>Trusted producer or archive declarations about one specific
/// wrapper. The digest binds the declarations to an input and does not
/// authenticate their author. Neither a missing file name nor a file name
/// chosen by the PDF itself establishes the original name.</summary>
public sealed class PdfPayloadNameEvidence
{
    readonly byte[] digest;
    readonly Dictionary<(PdfPayloadNameField,string),PdfPayloadKeyOrigin> records=[];
    int bytesLeft=(8<<20)+2*65536;
    internal PdfPayloadSourceName Source { get; }

    /// <summary>Use the SHA-256 digest recorded by the archive for the entire
    /// wrapper file, including any enclosing bytes.</summary>
    public PdfPayloadNameEvidence(PdfPayloadSourceName source,ReadOnlySpan<byte> wrapperSha256)
    {
        ArgumentNullException.ThrowIfNull(source);
        if (wrapperSha256.Length!=SHA256.HashSizeInBytes)
            throw new ArgumentException("Expected a complete SHA-256 digest.",nameof(wrapperSha256));
        Source=source;
        digest=wrapperSha256.ToArray();
    }

    /// <summary>Associate an independent or derived origin with one field
    /// and its exact PDF string bytes. Omit entries of unknown origin. An F
    /// declaration does not cover a matching UF or name tree entry.</summary>
    public void Add(PdfPayloadNameField field,ReadOnlySpan<byte> value,PdfPayloadKeyOrigin origin)
    {
        if (!Enum.IsDefined(field)) throw new ArgumentOutOfRangeException(nameof(field));
        if (origin is not (PdfPayloadKeyOrigin.Independent or PdfPayloadKeyOrigin.Derived))
            throw new ArgumentOutOfRangeException(nameof(origin));
        if (Source.Original==null)
            throw new InvalidOperationException("Name origin requires a named source.");
        lock (records)
        {
            if (value.Length>65536 || value.Length>bytesLeft || records.Count>=65538)
                throw new InvalidDataException("Payload name evidence limit.");
            if (!records.TryAdd((field,Convert.ToHexString(value)),origin))
                throw new ArgumentException("Duplicate payload name evidence.",nameof(value));
            bytesLeft-=value.Length;
        }
    }

    internal Dictionary<(PdfPayloadNameField,string),PdfPayloadKeyOrigin> ForWrapper(ReadOnlySpan<byte> document)
    {
        if (!digest.AsSpan().SequenceEqual(SHA256.HashData(document)))
            throw new InvalidDataException("The naming evidence identifies a different wrapper.");
        lock (records) return new(records);
    }
}
