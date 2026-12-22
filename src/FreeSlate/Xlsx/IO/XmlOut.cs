using System.Buffers;
using System.Globalization;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx;

/// <summary>Markup written as UTF-8 bytes: what a sheet of millions of cells is written with.</summary>
sealed class XmlOut
{
    readonly ArrayBufferWriter<byte> buffer = new(1 << 16);

    /// <summary>How parts are read: no DTDs, whitespace reported (a value may be nothing but blanks).</summary>
    public static readonly XmlReaderSettings Document = new()
    {
        DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true, CheckCharacters = false,
    };

    /// <summary>How markup kept from a part is read again.</summary>
    public static readonly XmlReaderSettings Fragment = new()
    {
        DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, ConformanceLevel = ConformanceLevel.Fragment, CheckCharacters = false,
    };

    public const string Declaration = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";

    /// <summary>
    /// The text of the element the reader stands on, as Excel takes it: without the blanks, tabs and line ends around
    /// it unless the markup asks to preserve them (xml:space, on the element or around it). Moves behind the element.
    /// </summary>
    public static string ReadText(XmlReader reader, bool preserve = false)
    {
        preserve |= reader.XmlSpace == XmlSpace.Preserve;
        var text = reader.ReadElementContentAsString();
        return preserve ? text : Trim(text);
    }

    /// <summary>A text without the whitespace of markup around it: blanks, tabs, line ends, nothing else.</summary>
    public static string Trim(string text)
    {
        var (start, end) = (0, text.Length);
        while (start < end && text[start] is ' ' or '\t' or '\n' or '\r')
            start++;
        while (end > start && text[end - 1] is ' ' or '\t' or '\n' or '\r')
            end--;
        return end - start == text.Length ? text : text[start..end];
    }

    /// <summary>A part's bytes as text: UTF-8 unless a byte order mark says UTF-16.</summary>
    public static string Decode(byte[] bytes) =>
        bytes is [0xFF, 0xFE, ..] ? Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2)
        : bytes is [0xFE, 0xFF, ..] ? Encoding.BigEndianUnicode.GetString(bytes, 2, bytes.Length - 2)
        : bytes is [0xEF, 0xBB, 0xBF, ..] ? Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3)
        : Encoding.UTF8.GetString(bytes);

    public int Length => buffer.WrittenCount;

    public byte[] ToArray() => buffer.WrittenSpan.ToArray();

    /// <summary>The bytes written so far, to be read before the next are written.</summary>
    public ReadOnlySpan<byte> Written => buffer.WrittenSpan;

    /// <summary>Forgets what is written; the room stays.</summary>
    public void Clear() => buffer.ResetWrittenCount();

    /// <summary>Markup as it is.</summary>
    public XmlOut Raw(ReadOnlySpan<char> markup)
    {
        var target = buffer.GetSpan(Encoding.UTF8.GetMaxByteCount(markup.Length));
        buffer.Advance(Encoding.UTF8.GetBytes(markup, target));
        return this;
    }

    public XmlOut Raw(ReadOnlySpan<byte> markup)
    {
        buffer.Write(markup);
        return this;
    }

    /// <summary>Characters as an element's content.</summary>
    public XmlOut Text(ReadOnlySpan<char> text) => Escaped(text, attribute: false);

    /// <summary>An attribute with its value, a blank in front: name="value".</summary>
    public XmlOut Attribute(ReadOnlySpan<char> name, ReadOnlySpan<char> value)
    {
        Raw(" ").Raw(name).Raw("=\"");
        return Escaped(value, attribute: true).Raw("\"");
    }

    public XmlOut Attribute(ReadOnlySpan<char> name, int value)
    {
        Raw(" ").Raw(name).Raw("=\"");
        return Number(value).Raw("\"");
    }

    public XmlOut Attribute(ReadOnlySpan<char> name, double value)
    {
        Raw(" ").Raw(name).Raw("=\"");
        return Number(value).Raw("\"");
    }

    public XmlOut Number(int value)
    {
        var target = buffer.GetSpan(16);
        value.TryFormat(target, out var written, default, CultureInfo.InvariantCulture);
        buffer.Advance(written);
        return this;
    }

    /// <summary>A number with the fewest digits that read back as the same number.</summary>
    public XmlOut Number(double value)
    {
        var target = buffer.GetSpan(40);
        value.TryFormat(target, out var written, default, CultureInfo.InvariantCulture);
        buffer.Advance(written);
        return this;
    }

    XmlOut Escaped(ReadOnlySpan<char> text, bool attribute)
    {
        while (text.Length > 0)
        {
            var at = attribute ? text.IndexOfAny("<>&\"\r\n\t") : text.IndexOfAny("<>&\r");
            if (at < 0)
            {
                Raw(text);
                break;
            }
            Raw(text[..at]);
            Raw(Entity(text[at]));
            text = text[(at + 1)..];
        }
        return this;
    }

    static string Entity(char c) => c switch
    {
        '<' => "&lt;",
        '>' => "&gt;",
        '&' => "&amp;",
        '"' => "&quot;",
        '\r' => "&#13;",
        '\n' => "&#10;",
        _ => "&#9;",
    };

    /// <summary>Characters as markup carries them, for texts built as strings.</summary>
    public static void Escape(StringBuilder result, string text, bool attribute)
    {
        foreach (var c in text)
        {
            if (c is '<' or '>' or '&' or '\r' || attribute && c is '"' or '\n' or '\t')
                result.Append(Entity(c));
            else
                result.Append(c);
        }
    }

    public static string Escape(string text, bool attribute)
    {
        if (text.AsSpan().IndexOfAny(attribute ? "<>&\"\r\n\t" : "<>&\r") < 0)
            return text;
        var result = new StringBuilder(text.Length + 8);
        Escape(result, text, attribute);
        return result.ToString();
    }
}
