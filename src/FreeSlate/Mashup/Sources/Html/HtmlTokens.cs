using System.Buffers;
using System.IO.Compression;
using System.Text;

namespace FreeSlate.Mashup.Html;

enum HtmlTokenKind { Text, Start, End, Doctype, Done }

/// <summary>A piece of the text of a page.</summary>
/// <param name="Kind">What it is.</param>
/// <param name="Name">The name of the tag, in small letters; the characters of a text; the text of a doctype.</param>
/// <param name="Attributes">Those of a tag at the beginning of an element, their names as they are written.</param>
/// <param name="IsClosed">Whether that tag ends with "/>".</param>
readonly record struct HtmlToken(HtmlTokenKind Kind, string Name, List<(string Name, string Value)> Attributes, bool IsClosed);

/// <summary>
/// Takes the text of a page apart into tags and texts, as the HTML standard has it (html.spec.whatwg.org, 13.2.5): any
/// text is a page, what is no tag is text. Comments, instructions and sections of XML are left out.
/// </summary>
sealed class HtmlTokens(string text)
{
    static readonly List<(string, string)> None = [];

    /// <summary>The page with LF alone for the ends of its lines; what a sign stands for stays (measured: "&amp;#xD;" is a CR).</summary>
    readonly string page = text.Contains('\r') ? text.Replace("\r\n", "\n").Replace('\r', '\n') : text;
    int at;

    /// <summary>Until which end tag the text goes on without other tags in it; null for ordinary text.</summary>
    string? raw;

    /// <summary>Whether signs such as "&amp;amp;" count in it.</summary>
    bool isDecoded;

    /// <summary>Whether sections of XML (CDATA) are texts here, as they are in drawings.</summary>
    public bool HasSections { get; set; }

    /// <summary>What follows is text up to an end tag; without a name all that is left.</summary>
    public void Raw(string name, bool decoded) => (raw, isDecoded) = (name, decoded);

    /// <summary>Goes past the end of a line that stands here.</summary>
    public void SkipBreak()
    {
        if (at < page.Length && page[at] == '\n')
            at++;
    }

    public HtmlToken Next()
    {
        if (raw != null)
        {
            var end = EndOf(raw);
            var plain = page[at..end];
            at = end;
            var decoded = isDecoded;
            raw = null;
            if (plain.Length > 0)
                return new HtmlToken(HtmlTokenKind.Text, decoded ? Decoded(plain, false) : plain, None, false);
        }
        StringBuilder? made = null;
        var from = at;
        while (at < page.Length)
        {
            var next = page.IndexOf('<', at);
            if (next < 0 || next + 1 == page.Length)
            {
                at = page.Length;
                break;
            }
            var c = page[next + 1];
            var isEnd = c == '/' && next + 2 < page.Length;
            if (char.IsAsciiLetter(c) || isEnd && char.IsAsciiLetter(page[next + 2]))
            {
                if (next > from || made != null)
                {
                    at = next;
                    break;
                }
                at = next + (isEnd ? 2 : 1);
                if (Tag(isEnd) is { } tag)
                    return tag;
                // A tag the page ends in is not there.
                return new HtmlToken(HtmlTokenKind.Done, "", None, false);
            }
            if (c is not ('!' or '?') && !isEnd)
            {
                at = next + 1;
                continue;
            }
            // What stands before is given first where this is something of its own.
            var isDoctype = c == '!' && string.Compare(page, next + 2, "doctype", 0, 7, StringComparison.OrdinalIgnoreCase) == 0;
            if (isDoctype && (next > from || made != null))
            {
                at = next;
                break;
            }
            (made ??= new StringBuilder()).Append(Decoded(page[from..next], false));
            if (HasSections && string.CompareOrdinal(page, next, "<![CDATA[", 0, 9) == 0)
            {
                var end = page.IndexOf("]]>", next + 9, StringComparison.Ordinal);
                made.Append(page, next + 9, (end < 0 ? page.Length : end) - next - 9);
                at = end < 0 ? page.Length : end + 3;
            }
            else
                at = EndOfComment(next, isEnd);
            from = at;
            if (isDoctype)
                return new HtmlToken(HtmlTokenKind.Doctype, page[(next + 9)..Math.Max(next + 9, at - 1)], None, false);
        }
        var rest = Decoded(page[from..at], false);
        if (made != null)
            rest = made.Append(rest).ToString();
        return rest.Length > 0 ? new HtmlToken(HtmlTokenKind.Text, rest, None, false)
            : at < page.Length ? Next() : new HtmlToken(HtmlTokenKind.Done, "", None, false);
    }

    /// <summary>Where a comment or what else begins with "&lt;!", "&lt;?" or "&lt;/" and is no tag is over.</summary>
    int EndOfComment(int from, bool isEnd)
    {
        if (!isEnd && string.CompareOrdinal(page, from, "<!--", 0, 4) == 0)
        {
            // <!--> and <!---> are whole comments; --!> ends one, too.
            for (var i = from + 4; i < page.Length; i++)
            {
                if (page[i] != '>')
                    continue;
                if (i == from + 4 || i == from + 5 && page[i - 1] == '-' || i >= from + 6 && page[i - 1] == '-' && page[i - 2] == '-'
                    || i >= from + 7 && page[i - 1] == '!' && page[i - 2] == '-' && page[i - 3] == '-')
                    return i + 1;
            }
            return page.Length;
        }
        var end = page.IndexOf('>', from + 2);
        return end < 0 ? page.Length : end + 1;
    }

    /// <summary>Where the end tag of a name begins, or the page ends.</summary>
    int EndOf(string name)
    {
        for (var from = at; name.Length > 0;)
        {
            var next = page.IndexOf("</", from, StringComparison.Ordinal);
            if (next < 0)
                break;
            from = next + 2;
            var end = from + name.Length;
            if (string.Compare(page, from, name, 0, name.Length, StringComparison.OrdinalIgnoreCase) == 0 && end < page.Length && (IsWhite(page[end]) || page[end] is '/' or '>'))
                return next;
        }
        return page.Length;
    }

    HtmlToken? Tag(bool isEnd)
    {
        var from = at;
        while (at < page.Length && !IsWhite(page[at]) && page[at] is not ('/' or '>'))
            at++;
        var name = Small(page.AsSpan(from, at - from));
        List<(string Name, string Value)>? attributes = null;
        HashSet<string>? taken = null;
        while (true)
        {
            var isClosed = false;
            for (; at < page.Length && (IsWhite(page[at]) || page[at] == '/'); at++)
                isClosed = page[at] == '/';
            if (at >= page.Length)
                return null;
            if (page[at] == '>')
            {
                at++;
                return new HtmlToken(isEnd ? HtmlTokenKind.End : HtmlTokenKind.Start, name, attributes ?? None, isClosed);
            }
            from = at++;
            while (at < page.Length && !IsWhite(page[at]) && page[at] is not ('/' or '>' or '='))
                at++;
            var attribute = page[from..at];
            while (at < page.Length && IsWhite(page[at]))
                at++;
            var value = "";
            if (at < page.Length && page[at] == '=')
            {
                for (at++; at < page.Length && IsWhite(page[at]);)
                    at++;
                if (at >= page.Length)
                    return null;
                if (page[at] is '"' or '\'')
                {
                    var end = page.IndexOf(page[at], at + 1);
                    if (end < 0)
                    {
                        at = page.Length;
                        return null;
                    }
                    value = page[(at + 1)..end];
                    at = end + 1;
                }
                else
                {
                    for (from = at; at < page.Length && !IsWhite(page[at]) && page[at] != '>';)
                        at++;
                    value = page[from..at];
                }
            }
            // Of several with one name the first counts.
            if (!(taken ??= new HashSet<string>(StringComparer.OrdinalIgnoreCase)).Add(attribute) || isEnd)
                continue;
            (attributes ??= []).Add((attribute, Decoded(value, true)));
        }
    }

    internal static bool IsWhite(char c) => c is ' ' or '\t' or '\n' or '\f' or '\r';

    /// <summary>A name in small letters, those beyond ASCII as they are.</summary>
    internal static string Small(ReadOnlySpan<char> name) => name.IndexOfAnyInRange('A', 'Z') < 0 ? name.ToString() : string.Create(name.Length, name, static (to, from) =>
    {
        for (var i = 0; i < to.Length; i++)
            to[i] = from[i] is >= 'A' and <= 'Z' ? (char)(from[i] | 0x20) : from[i];
    });

    // --- Signs for characters -------------------------------------------------------------------------------------

    /// <summary>What the numbers 128 to 159 mean where a page gives a character by its number: those of Windows-1252, as the standard has it.</summary>
    static readonly string Windows = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";

    /// <summary>
    /// The text with the characters its signs stand for: numbers and names, some of these without their semicolon, too, as
    /// pages of old write them; others stay as they are.
    /// </summary>
    static string Decoded(string text, bool isAttribute)
    {
        if (!text.Contains('&'))
            return text;
        var made = new StringBuilder(text.Length);
        for (var i = 0; i < text.Length;)
        {
            if (text[i] != '&' || i + 1 == text.Length)
            {
                made.Append(text[i++]);
                continue;
            }
            var end = i + 1;
            if (text[end] == '#')
            {
                var isHex = ++end < text.Length && text[end] is 'x' or 'X';
                var from = isHex ? ++end : end;
                long number = 0;
                for (; end < text.Length && (isHex ? char.IsAsciiHexDigit(text[end]) : char.IsAsciiDigit(text[end])); end++)
                    number = Math.Min(number * (isHex ? 16 : 10) + (char.IsAsciiDigit(text[end]) ? text[end] - '0' : (text[end] | 0x20) - 'a' + 10), 0x110000);
                if (end == from)
                {
                    made.Append(text, i, end - i);
                    i = end;
                    continue;
                }
                if (number is >= 0x80 and < 0xA0)
                    made.Append(Windows[(int)number - 0x80]);
                else if (number is 0 or > 0x10FFFF or >= 0xD800 and < 0xE000)
                    made.Append('\uFFFD');
                else
                    made.Append(char.ConvertFromUtf32((int)number));
                i = end < text.Length && text[end] == ';' ? end + 1 : end;
                continue;
            }
            while (end < text.Length && char.IsAsciiLetterOrDigit(text[end]) && end - i < 32)
                end++;
            var known = Named(text.AsSpan(i + 1, end - i - 1), end < text.Length && text[end] == ';', out var used);
            // In an attribute a name without a semicolon is none where the text goes on: addresses hold "&copy=1".
            if (known == null || isAttribute && !used.Closed && i + 1 + used.Length < text.Length && (text[i + 1 + used.Length] == '=' || char.IsAsciiLetterOrDigit(text[i + 1 + used.Length])))
            {
                made.Append(text, i, end - i);
                i = end;
                continue;
            }
            made.Append(known);
            i += 1 + used.Length + (used.Closed ? 1 : 0);
        }
        return made.ToString();
    }

    static string? Named(ReadOnlySpan<char> name, bool isClosed, out (int Length, bool Closed) used)
    {
        used = (name.Length, isClosed);
        if (name.Length == 0)
            return null;
        var names = Names.Value.GetAlternateLookup<ReadOnlySpan<char>>();
        if (isClosed && names.TryGetValue(name, out var whole))
            return whole.Text;
        // Without a semicolon the longest counts that may stand so; none has more than six letters.
        for (var length = Math.Min(name.Length, 6); length > 1; length--)
        {
            if (names.TryGetValue(name[..length], out var known) && known.IsBare)
            {
                used = (length, false);
                return known.Text;
            }
        }
        return null;
    }

    /// <summary>
    /// The names of characters the HTML standard has (13.5), and whether they count without a semicolon: lines of a name, a
    /// tab and its characters, a star before those that do. Excel knows all of them (measured with one of two characters).
    /// </summary>
    static readonly Lazy<Dictionary<string, (string Text, bool IsBare)>> Names = new(() =>
    {
        using var packed = new DeflateStream(typeof(HtmlTokens).Assembly.GetManifestResourceStream("html-names.bin")!, CompressionMode.Decompress);
        using var lines = new StreamReader(packed, Encoding.UTF8);
        var names = new Dictionary<string, (string, bool)>(StringComparer.Ordinal);
        while (lines.ReadLine() is { } line)
        {
            // Two of them are the ends of lines themselves.
            if (line.IndexOf('\t') is var tab && tab > 0)
                names[line[0] == '*' ? line[1..tab] : line[..tab]] = (line[(tab + 1)..], line[0] == '*');
        }
        names["NewLine"] = ("\n", false);
        return names;
    });
}
