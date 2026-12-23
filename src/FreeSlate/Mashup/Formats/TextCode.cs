using System.Text;

namespace FreeSlate.Mashup;

/// <summary>Texts as bytes: code pages by their numbers (<c>TextEncoding.Type</c>), and the marks at the beginning of a text that tell its code.</summary>
static class TextCode
{
    public const int Utf16 = 1200, BigEndian = 1201, Windows = 1252, Ascii = 20127, Utf8 = 65001;

    /// <summary>The code an argument names; UTF-8 where it is left out.</summary>
    public static Encoding Of(Call call, int parameter)
    {
        if (!call.Has(parameter))
            return Encoding.UTF8;
        return Of(call.Whole(parameter)) ?? throw MException.Expression("No text code has the number.", call[parameter]);
    }

    public static Encoding? Of(int page)
    {
        switch (page)
        {
            case Utf16:
                return Encoding.Unicode;
            case BigEndian:
                return Encoding.BigEndianUnicode;
            case Utf8:
                return Encoding.UTF8;
            case Ascii:
                return Encoding.ASCII;
            case 28591:
                return Encoding.Latin1;
            case 12000:
                return Encoding.UTF32;
        }
        try
        {
            return CodePagesEncodingProvider.Instance.GetEncoding(page);
        }
        catch (ArgumentException)
        {
            return null;
        }
        catch (NotSupportedException)
        {
            return null;
        }
    }

    public static byte[] Bytes(string text, Encoding code, bool mark) => mark ? [.. code.GetPreamble(), .. code.GetBytes(text)] : code.GetBytes(text);

    /// <summary>
    /// The text the bytes of an argument stand for. Where the call names no code, a mark at their beginning tells it, and
    /// otherwise it is UTF-8; of a code the call names only its own mark is left out (measured).
    /// </summary>
    public static string Text(Call call, int bytes, int code) => call.Has(code) ? Text(call.Bytes(bytes), Of(call, code)) : Text(call.Bytes(bytes));

    public static string Text(ReadOnlySpan<byte> bytes) => Text(bytes, bytes switch
    {
        [0xFF, 0xFE, 0, 0, ..] => Encoding.UTF32,
        [0xFF, 0xFE, ..] => Encoding.Unicode,
        [0xFE, 0xFF, ..] => Encoding.BigEndianUnicode,
        _ => Encoding.UTF8,
    });

    public static string Text(ReadOnlySpan<byte> bytes, Encoding code)
    {
        var mark = code.GetPreamble();
        return code.GetString(mark.Length > 0 && bytes.StartsWith(mark) ? bytes[mark.Length..] : bytes);
    }
}
