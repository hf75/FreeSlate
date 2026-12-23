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

    /// <summary>The text bytes stand for. A mark at their beginning tells the code whatever the call says.</summary>
    public static string Text(ReadOnlySpan<byte> bytes, Encoding code)
    {
        var (size, marked) = bytes switch
        {
            [0xEF, 0xBB, 0xBF, ..] => (3, Encoding.UTF8),
            [0xFF, 0xFE, 0, 0, ..] => (4, Encoding.UTF32),
            [0xFF, 0xFE, ..] => (2, Encoding.Unicode),
            [0xFE, 0xFF, ..] => (2, Encoding.BigEndianUnicode),
            _ => (0, code),
        };
        return marked.GetString(bytes[size..]);
    }
}
