using System.Text;

namespace FreeSlate.Mashup;

/// <summary>The characters of a source, read as they are needed: a text, or bytes in a code.</summary>
sealed class Characters
{
    readonly string? text;
    readonly byte[] bytes = [];
    readonly Decoder? decoder;
    int place;

    public Characters(string text) => this.text = text;

    /// <summary>
    /// Bytes in a code; a mark at their beginning tells it whatever is given. What is left of a character the bytes break
    /// off in is left out (measured with Csv.Document: the bytes 61 E4 are "a").
    /// </summary>
    public Characters(byte[] bytes, Encoding code)
    {
        (code, place) = bytes switch
        {
            [0xEF, 0xBB, 0xBF, ..] => (Encoding.UTF8, 3),
            [0xFF, 0xFE, 0, 0, ..] => (Encoding.UTF32, 4),
            [0xFF, 0xFE, ..] => (Encoding.Unicode, 2),
            [0xFE, 0xFF, ..] => (Encoding.BigEndianUnicode, 2),
            [0, 0, 0xFE, 0xFF, ..] => (new UTF32Encoding(true, true), 4),
            _ => (code, 0),
        };
        this.bytes = bytes;
        decoder = code.GetDecoder();
    }

    /// <summary>Reads some characters, at most as many as there is room for; none are left where it gives 0.</summary>
    public int Read(Span<char> into)
    {
        if (text != null)
        {
            var count = Math.Min(into.Length, text.Length - place);
            text.AsSpan(place, count).CopyTo(into);
            place += count;
            return count;
        }
        while (place < bytes.Length && into.Length > 1)
        {
            decoder!.Convert(bytes.AsSpan(place, Math.Min(bytes.Length - place, 1 << 16)), into, false, out var used, out var made, out _);
            place += used;
            if (made > 0)
                return made;
        }
        return 0;
    }

    /// <summary>All of it as one text.</summary>
    public string Rest()
    {
        if (text != null)
            return place == 0 ? text : text[place..];
        var all = new StringBuilder();
        var part = new char[Math.Min(1 << 16, bytes.Length + 2)];
        while (Read(part) is var count and > 0)
            all.Append(part, 0, count);
        return all.ToString();
    }

    /// <summary>The contents an argument gives: a text, or bytes in the code another says; everything else is an error.</summary>
    public static Characters Of(Call call, int contents, int code) => Of(call[contents], () => TextCode.Of(call, code));

    public static Characters Of(MValue contents, Func<Encoding> code) => contents switch
    {
        MText text => new Characters(text.Text),
        MBinary bytes => new Characters(bytes.Bytes, code()),
        _ => throw MException.Expression("The contents are a text or the bytes of one.", contents),
    };
}
