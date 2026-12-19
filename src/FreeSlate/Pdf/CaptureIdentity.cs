using System.Security.Cryptography;

namespace FreeSlate;

/// <summary>ISO 32000, 14.10.3. Local operations on supplied data only.
/// Identifiers are MD5 by definition of this legacy file format. They
/// do not authenticate a source or establish document integrity.</summary>
public static class PdfCaptureIdentity
{
    /// <summary>Original image data, a PDF input file, or the text-only
    /// part of a source for the optional page-set TID.</summary>
    public static byte[] Identifier(ReadOnlySpan<byte> source) => MD5.HashData(source);

    /// <summary>Use the byte strings of auxiliary identifiers, in order
    /// of first reference. PDF sources never include auxiliary inputs.</summary>
    public static byte[] PageIdentifier(ReadOnlySpan<byte> source,IEnumerable<byte[]> auxiliaries,bool pdfSource=false)
    {
        if (pdfSource) return Identifier(source);
        ArgumentNullException.ThrowIfNull(auxiliaries);
        using var digest=IncrementalHash.CreateHash(HashAlgorithmName.MD5);
        digest.AppendData(source);
        var known=new HashSet<Guid>();
        foreach (var id in auxiliaries)
        {
            if (id is not {Length:16}) throw new ArgumentException("Expected 16-byte capture identifiers.",nameof(auxiliaries));
            if (known.Add(new Guid(id))) digest.AppendData(id);
        }
        return digest.GetHashAndReset();
    }

    /// <summary>Return the original destination bytes with the escaped
    /// page-set identifier appended. No text encoding conversion.</summary>
    public static byte[] DestinationName(ReadOnlySpan<byte> original,ReadOnlySpan<byte> pageId)
    {
        Span<byte> suffix=stackalloc byte[32];
        int n=Escape(pageId,suffix);
        var result=new byte[checked(original.Length+n)];
        original.CopyTo(result);
        suffix[..n].CopyTo(result.AsSpan(original.Length));
        return result;
    }

    /// <summary>Append a suffix consisting entirely of A through P after
    /// escaping special bytes. Dots in the field hierarchy remain intact.</summary>
    public static string FieldName(string original,ReadOnlySpan<byte> pageId)
    {
        ArgumentNullException.ThrowIfNull(original);
        Span<byte> suffix=stackalloc byte[32];
        Span<char> encoded=stackalloc char[64];
        int n=Escape(pageId,suffix);
        for (int i=0;i<n;i++)
        {
            encoded[2*i]=(char)('A'+(suffix[i]>>4));
            encoded[2*i+1]=(char)('A'+(suffix[i]&15));
        }
        return string.Concat(original.AsSpan(),encoded[..(n*2)]);
    }

    static int Escape(ReadOnlySpan<byte> id,Span<byte> destination)
    {
        if (id.Length!=16) throw new ArgumentException("A capture identifier must have 16 bytes.",nameof(id));
        int pos=0;
        foreach (byte value in id)
        {
            if (value is 0 or 46 or 92) destination[pos++]=92;
            destination[pos++]=value switch { 0 => 48, 46 => 112, _ => value };
        }
        return pos;
    }
}
