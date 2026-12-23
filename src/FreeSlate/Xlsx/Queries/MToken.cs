using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a piece of a text in the language M is.</summary>
enum MTokenKind : byte
{
    /// <summary>A name: Source, Int64.Type, #"Changed Type".</summary>
    Name,
    /// <summary>One of the language's own words: let, each, #table.</summary>
    Keyword,
    /// <summary>A number, or a value that could not be read when it was entered (#!"…").</summary>
    Literal,
    Text,
    /// <summary>An operator or a sign that separates: =, =>, (, ;.</summary>
    Sign,
    /// <summary>The end of the text.</summary>
    End,
}

/// <summary>A piece of a text in the language M: where it stands and what it says.</summary>
/// <param name="Value">A name as it is meant (#"Changed Type" is Changed Type), a text without its quotes, anything else as it is written.</param>
readonly record struct MToken(MTokenKind Kind, int Start, int Length, string Value)
{
    public int End => Start + Length;

    public bool Is(string sign) => Kind is MTokenKind.Sign or MTokenKind.Keyword && Value == sign;
}

/// <summary>
/// The pieces a text in the language M is made of (the lexical grammar of the language's specification, "Consolidated
/// Grammar"): enough to find names in it and to change them where they stand. The language itself is evaluated elsewhere.
/// </summary>
static class MLexer
{
    static readonly HashSet<string> keywords =
    [
        "and", "as", "each", "else", "error", "false", "if", "in", "is", "let", "meta", "not", "null", "or", "otherwise", "section", "shared", "then", "true",
        "try", "type",
    ];

    static readonly HashSet<string> hashed =
        ["#binary", "#date", "#datetime", "#datetimezone", "#duration", "#infinity", "#nan", "#sections", "#shared", "#table", "#time"];

    /// <summary>Whether a word is one of the language's own, which only a name in quotes can be.</summary>
    public static bool IsKeyword(string word) => keywords.Contains(word);

    /// <summary>The pieces of a text, the last one its end; null where it cannot be read: a text or a comment without its end, a stray sign.</summary>
    /// <param name="open">Whether the text ends in a comment that goes to the end of its line: what is written behind it has to begin a new one.</param>
    public static List<MToken>? Read(string text, out bool open)
    {
        open = false;
        var tokens = new List<MToken>();
        var at = 0;
        while (true)
        {
            // Blanks and comments.
            while (at < text.Length)
            {
                var c = text[at];
                if (char.IsWhiteSpace(c) || c == '\uFEFF')
                    at++;
                else if (c == '/' && at + 1 < text.Length && text[at + 1] == '/')
                {
                    while (at < text.Length && !NewLine(text[at]))
                        at++;
                    open = at == text.Length;
                }
                else if (c == '/' && at + 1 < text.Length && text[at + 1] == '*')
                {
                    var end = text.IndexOf("*/", at + 2, StringComparison.Ordinal);
                    if (end < 0)
                        return null;
                    at = end + 2;
                }
                else
                    break;
            }
            if (at >= text.Length)
            {
                tokens.Add(new MToken(MTokenKind.End, text.Length, 0, ""));
                return tokens;
            }
            var start = at;
            var first = text[at];
            if (first == '"')
            {
                if (Quoted(text, ref at) is not { } said)
                    return null;
                tokens.Add(new MToken(MTokenKind.Text, start, at - start, said));
            }
            else if (first == '#')
            {
                if (at + 1 >= text.Length)
                    return null;
                if (text[at + 1] == '"')
                {
                    at++;
                    if (Quoted(text, ref at) is not { } said)
                        return null;
                    tokens.Add(new MToken(MTokenKind.Name, start, at - start, said));
                }
                else if (text[at + 1] == '!' && at + 2 < text.Length && text[at + 2] == '"')
                {
                    at += 2;
                    if (Quoted(text, ref at) is not { } said)
                        return null;
                    tokens.Add(new MToken(MTokenKind.Literal, start, at - start, said));
                }
                else
                {
                    at++;
                    while (at < text.Length && Part(text, at, out var length))
                        at += length;
                    var word = text[start..at];
                    if (!hashed.Contains(word))
                        return null;
                    tokens.Add(new MToken(MTokenKind.Keyword, start, at - start, word));
                }
            }
            else if (char.IsAsciiDigit(first) || first == '.' && at + 1 < text.Length && char.IsAsciiDigit(text[at + 1]))
            {
                at = Number(text, at);
                tokens.Add(new MToken(MTokenKind.Literal, start, at - start, text[start..at]));
            }
            else if (Begins(text, at, out var length))
            {
                at += length;
                while (at < text.Length)
                {
                    if (Part(text, at, out length))
                        at += length;
                    else if (text[at] == '.' && Begins(text, at + 1, out length))
                        at += 1 + length;
                    else
                        break;
                }
                var word = text[start..at];
                tokens.Add(new MToken(keywords.Contains(word) ? MTokenKind.Keyword : MTokenKind.Name, start, at - start, word));
            }
            else
            {
                var sign = Sign(text, at);
                if (sign == null)
                    return null;
                at += sign.Length;
                tokens.Add(new MToken(MTokenKind.Sign, start, sign.Length, sign));
            }
        }
    }

    static string? Sign(string text, int at)
    {
        ReadOnlySpan<char> rest = text.AsSpan(at);
        foreach (var sign in signs)
        {
            if (rest.StartsWith(sign, StringComparison.Ordinal))
                return sign;
        }
        return null;
    }

    /// <summary>The operators and signs, the longer ones first.</summary>
    static readonly string[] signs = ["...", "=>", "<=", ">=", "<>", "??", "..", ",", ";", "=", "<", ">", "+", "-", "*", "/", "&", "(", ")", "[", "]", "{", "}", "@", "?", "!"];

    static bool NewLine(char c) => c is '\r' or '\n' or '\u0085' or '\u2028' or '\u2029';

    static int Number(string text, int at)
    {
        if (text[at] == '0' && at + 2 < text.Length && text[at + 1] is 'x' or 'X' && char.IsAsciiHexDigit(text[at + 2]))
        {
            at += 2;
            while (at < text.Length && char.IsAsciiHexDigit(text[at]))
                at++;
            return at;
        }
        while (at < text.Length && char.IsAsciiDigit(text[at]))
            at++;
        // 1..5 is a range of a list, no number with two points.
        if (at + 1 < text.Length && text[at] == '.' && char.IsAsciiDigit(text[at + 1]))
        {
            at++;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
                at++;
        }
        if (at < text.Length && text[at] is 'e' or 'E')
        {
            var after = at + 1 < text.Length && text[at + 1] is '+' or '-' ? at + 2 : at + 1;
            if (after < text.Length && char.IsAsciiDigit(text[after]))
            {
                at = after;
                while (at < text.Length && char.IsAsciiDigit(text[at]))
                    at++;
            }
        }
        return at;
    }

    /// <summary>Whether a name can begin at a place, and how many characters its first one has.</summary>
    static bool Begins(string text, int at, out int length) => Of(text, at, out length) is UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter
        or UnicodeCategory.TitlecaseLetter or UnicodeCategory.ModifierLetter or UnicodeCategory.OtherLetter or UnicodeCategory.LetterNumber || at < text.Length && text[at] == '_';

    /// <summary>Whether a name can go on at a place.</summary>
    static bool Part(string text, int at, out int length) => Begins(text, at, out length) || Of(text, at, out length) is UnicodeCategory.DecimalDigitNumber
        or UnicodeCategory.ConnectorPunctuation or UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.Format;

    static UnicodeCategory Of(string text, int at, out int length)
    {
        length = 1;
        if (at >= text.Length)
            return UnicodeCategory.OtherNotAssigned;
        if (char.IsHighSurrogate(text[at]) && at + 1 < text.Length && char.IsLowSurrogate(text[at + 1]))
            length = 2;
        return CharUnicodeInfo.GetUnicodeCategory(text, at);
    }

    /// <summary>A text in quotes from its first quote on, with what its escapes stand for; the place goes behind the last quote. Null for one without its end.</summary>
    static string? Quoted(string text, ref int at)
    {
        var made = new StringBuilder();
        for (at++; at < text.Length; at++)
        {
            var c = text[at];
            if (c == '"')
            {
                if (at + 1 < text.Length && text[at + 1] == '"')
                    at++;
                else
                {
                    at++;
                    return made.ToString();
                }
            }
            else if (c == '#' && at + 1 < text.Length && text[at + 1] == '(' && Escape(text, at, out var end) is { } meant)
            {
                made.Append(meant);
                at = end;
                continue;
            }
            made.Append(c);
        }
        return null;
    }

    /// <summary>What an escape stands for: #(cr), #(lf), #(tab), #(#), #(00A7), #(cr,lf); null where it is none.</summary>
    static string? Escape(string text, int at, out int end)
    {
        end = text.IndexOf(')', at);
        if (end < 0 || end - at > 200)
            return null;
        var made = new StringBuilder();
        foreach (var one in text[(at + 2)..end].Split(','))
        {
            switch (one)
            {
                case "cr":
                    made.Append('\r');
                    break;
                case "lf":
                    made.Append('\n');
                    break;
                case "tab":
                    made.Append('\t');
                    break;
                case "#":
                    made.Append('#');
                    break;
                default:
                    if (one.Length is not (4 or 8) || !int.TryParse(one, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code) || code is < 0 or > 0x10FFFF or >= 0xD800 and < 0xE000)
                        return null;
                    made.Append(char.ConvertFromUtf32(code));
                    break;
            }
        }
        return made.ToString();
    }

    /// <summary>
    /// A name as the language writes it: Q1 as it is, one with blanks or other signs, or one that is a word of the
    /// language, between quotes: #"First one".
    /// </summary>
    public static string Name(string name) => IsPlain(name) ? name : "#" + Text(name);

    /// <summary>A text as the language writes it: between quotes, those in it doubled, line ends and tabs as escapes.</summary>
    public static string Text(string text)
    {
        var made = new StringBuilder("\"");
        for (var i = 0; i < text.Length; i++)
        {
            made.Append(text[i] switch
            {
                '"' => "\"\"",
                '\r' => "#(cr)",
                '\n' => "#(lf)",
                '\t' => "#(tab)",
                '#' when i + 1 < text.Length && text[i + 1] == '(' => "#(#)",
                var c => c.ToString(),
            });
        }
        return made.Append('"').ToString();
    }

    static bool IsPlain(string name)
    {
        if (name.Length == 0 || keywords.Contains(name) || !Begins(name, 0, out var length))
            return false;
        for (var at = length; at < name.Length; at += length)
        {
            if (!Part(name, at, out length))
                return false;
        }
        return true;
    }
}
