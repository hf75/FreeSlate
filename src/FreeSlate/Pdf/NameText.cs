using System.Text;

namespace FreeSlate;

/// <summary>Presentation of name objects under 7.3.5. Object lookup,
/// comparison and serialization use the original byte sequence.</summary>
public static class PdfNameText
{
    static readonly UTF8Encoding Utf8 = new(false,true);

    /// <summary>Convert a PDF name with one character per decoded byte
    /// into a display label. Do not supply raw PDF syntax. Invalid UTF-8
    /// retains the one-to-one byte mapping. No normalization is applied.</summary>
    public static string Display(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        if (name.AsSpan().IndexOfAnyInRange('\u0080','\u00ff') < 0 ||
            name.AsSpan().IndexOfAnyExceptInRange('\0','\u00ff') >= 0) return name;
        try { return Utf8.GetString(Encoding.Latin1.GetBytes(name)); }
        catch (DecoderFallbackException) { return name; }
    }
}
