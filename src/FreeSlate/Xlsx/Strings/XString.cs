using System.Text;

namespace FreeSlate.Xlsx.Strings;

/// <summary>
/// The escapes of the markup's texts (ST_Xstring): a character XML cannot carry is written _xHHHH_ with its code
/// (a carriage return as _x000D_), and an underscore that would begin such an escape as _x005F_.
/// </summary>
static class XString
{
    public static string Decode(string text)
    {
        var at = text.IndexOf("_x", StringComparison.Ordinal);
        if (at < 0)
            return text;
        var result = new StringBuilder(text.Length);
        var from = 0;
        while (at >= 0)
        {
            if (IsEscape(text, at, out var code))
            {
                result.Append(text, from, at - from).Append((char)code);
                from = at + 7;
                at = text.IndexOf("_x", from, StringComparison.Ordinal);
            }
            else
                at = text.IndexOf("_x", at + 1, StringComparison.Ordinal);
        }
        return from == 0 ? text : result.Append(text, from, text.Length - from).ToString();
    }

    static bool IsEscape(string text, int at, out int code)
    {
        code = 0;
        if (at + 6 >= text.Length || text[at] != '_' || text[at + 1] != 'x' || text[at + 6] != '_')
            return false;
        for (var i = at + 2; i < at + 6; i++)
        {
            var digit = Hex(text[i]);
            if (digit < 0)
                return false;
            code = code * 16 + digit;
        }
        return true;
    }

    static int Hex(char c) => c switch
    {
        >= '0' and <= '9' => c - '0',
        >= 'A' and <= 'F' => c - 'A' + 10,
        >= 'a' and <= 'f' => c - 'a' + 10,
        _ => -1,
    };

    /// <summary>Whether a text needs escapes: a control character, a lone surrogate, or what reads as an escape.</summary>
    public static bool NeedsEncoding(string text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c < ' ' && c is not ('\t' or '\n') || c is '\uFFFE' or '\uFFFF')
                return true;
            if (c == '_' && IsEscape(text, i, out _))
                return true;
            if (char.IsSurrogate(c))
            {
                if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                    i++;
                else
                    return true;
            }
        }
        return false;
    }

    public static string Encode(string text)
    {
        if (!NeedsEncoding(text))
            return text;
        var result = new StringBuilder(text.Length + 16);
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (c < ' ' && c is not ('\t' or '\n') || c is '\uFFFE' or '\uFFFF')
                Escape(result, c);
            else if (c == '_' && IsEscape(text, i, out _))
                result.Append("_x005F_");
            else if (char.IsSurrogate(c))
            {
                if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                    result.Append(c).Append(text[++i]);
                else
                    Escape(result, c);
            }
            else
                result.Append(c);
        }
        return result.ToString();
    }

    /// <summary>A text as an attribute has it: tabs and line breaks are escaped too, with small letters (_x000a_), since XML makes blanks of them.</summary>
    public static string EncodeAttribute(string text)
    {
        text = Encode(text);
        return text.AsSpan().IndexOfAny('\t', '\n') < 0 ? text : text.Replace("\n", "_x000a_").Replace("\t", "_x0009_");
    }

    static void Escape(StringBuilder result, char c) =>
        result.Append("_x").Append(((int)c).ToString("X4", System.Globalization.CultureInfo.InvariantCulture)).Append('_');
}
