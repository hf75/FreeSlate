using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>What a token is to the parser.</summary>
enum Lexeme : byte
{
    End,
    Space,
    Comment,

    /// <summary>A word: a keyword, a function, a table without quotation marks, a variable.</summary>
    Word,

    /// <summary>A table's name in single quotation marks.</summary>
    Quoted,

    /// <summary>A column's or measure's name in brackets.</summary>
    Bracketed,
    Number,
    Text,

    /// <summary>A date written dt"2024-01-31".</summary>
    Date,
    Parameter,
    Plus,
    Minus,
    Times,
    Divide,
    Power,
    Join,
    And,
    Or,
    Equal,
    StrictEqual,
    NotEqual,
    Less,
    LessEqual,
    Greater,
    GreaterEqual,
    Open,
    Close,
    OpenBrace,
    CloseBrace,
    Comma,
    Semicolon,
    Colon,
    Arrow,
    Dot,

    /// <summary>A character the language has no use for, or a name or text that does not end.</summary>
    Bad,
}

/// <summary>A piece of a formula's text.</summary>
readonly record struct Token(Lexeme Kind, int Start, int Length)
{
    public int End => Start + Length;
}

/// <summary>
/// Cuts a formula into its tokens. Names in quotation marks and brackets double the closing mark inside them ('It''s', [a]]b]), texts
/// their quotation mark; a comment begins with // or -- and goes to the end of the line, or stands between /* and */, which nest (measured).
/// Every character belongs to a token, so that an editor can colour a text that is not finished.
/// </summary>
static class DaxLexer
{
    public static List<Token> Read(string text)
    {
        var tokens = new List<Token>(text.Length / 4 + 4);
        var at = 0;
        while (at < text.Length)
        {
            var token = Next(text, at);
            tokens.Add(token);
            at = token.End;
        }
        tokens.Add(new Token(Lexeme.End, text.Length, 0));
        return tokens;
    }

    static Token Next(string text, int at)
    {
        var c = text[at];
        var next = at + 1 < text.Length ? text[at + 1] : '\0';
        if (IsSpace(c))
        {
            var end = at + 1;
            while (end < text.Length && IsSpace(text[end]))
                end++;
            return new Token(Lexeme.Space, at, end - at);
        }
        switch (c)
        {
            case '/' when next == '/':
            case '-' when next == '-':
                {
                    var end = text.AsSpan(at).IndexOfAny('\r', '\n');
                    return new Token(Lexeme.Comment, at, end < 0 ? text.Length - at : end);
                }
            case '/' when next == '*':
                {
                    var (end, open) = (at + 2, 1);
                    while (open > 0 && end + 1 < text.Length)
                    {
                        var (mark, after) = (text[end], text[end + 1]);
                        if (mark == '*' && after == '/')
                            (end, open) = (end + 2, open - 1);
                        else if (mark == '/' && after == '*')
                            (end, open) = (end + 2, open + 1);
                        else
                            end++;
                    }
                    return open > 0 ? new Token(Lexeme.Bad, at, text.Length - at) : new Token(Lexeme.Comment, at, end - at);
                }
            case '"':
                return Enclosed(text, at, at, '"', Lexeme.Text);
            case '\'':
                return Enclosed(text, at, at, '\'', Lexeme.Quoted);
            case '[':
                return Enclosed(text, at, at, ']', Lexeme.Bracketed);
            case '+': return One(Lexeme.Plus);
            case '-': return One(Lexeme.Minus);
            case '*': return One(Lexeme.Times);
            case '/': return One(Lexeme.Divide);
            case '^': return One(Lexeme.Power);
            case '&': return next == '&' ? Two(Lexeme.And) : One(Lexeme.Join);
            case '|': return next == '|' ? Two(Lexeme.Or) : One(Lexeme.Bad);
            case '=': return next == '=' ? Two(Lexeme.StrictEqual) : next == '>' ? Two(Lexeme.Arrow) : One(Lexeme.Equal);
            case '<': return next == '>' ? Two(Lexeme.NotEqual) : next == '=' ? Two(Lexeme.LessEqual) : One(Lexeme.Less);
            case '>': return next == '=' ? Two(Lexeme.GreaterEqual) : One(Lexeme.Greater);
            case '(': return One(Lexeme.Open);
            case ')': return One(Lexeme.Close);
            case '{': return One(Lexeme.OpenBrace);
            case '}': return One(Lexeme.CloseBrace);
            case ',': return One(Lexeme.Comma);
            case ';': return One(Lexeme.Semicolon);
            case ':': return One(Lexeme.Colon);
            case '@':
                {
                    var end = at + 1;
                    while (end < text.Length && IsWordPart(text[end]))
                        end++;
                    return new Token(end == at + 1 ? Lexeme.Bad : Lexeme.Parameter, at, end - at);
                }
            case '.' when !char.IsAsciiDigit(next):
                return One(Lexeme.Dot);
        }
        if (char.IsAsciiDigit(c) || c == '.')
            return Number(text, at);
        if (IsWordStart(c))
        {
            // A date: dt"2024-01-31", without a space between.
            if (c is 'd' or 'D' && next is 't' or 'T' && at + 2 < text.Length && text[at + 2] == '"')
                return Enclosed(text, at, at + 2, '"', Lexeme.Date);
            var end = at + 1;
            while (end < text.Length && (IsWordPart(text[end]) || text[end] == '.' && end + 1 < text.Length && IsWordStart(text[end + 1])))
                end++;
            return new Token(Lexeme.Word, at, end - at);
        }
        return new Token(Lexeme.Bad, at, char.IsHighSurrogate(c) && char.IsLowSurrogate(next) ? 2 : 1);

        Token One(Lexeme kind) => new(kind, at, 1);
        Token Two(Lexeme kind) => new(kind, at, 2);
    }

    /// <summary>What stands between two marks, the second of them doubled where it belongs to what is between.</summary>
    static Token Enclosed(string text, int start, int open, char close, Lexeme kind)
    {
        for (var at = open + 1; at < text.Length; at++)
        {
            if (text[at] != close)
                continue;
            if (at + 1 < text.Length && text[at + 1] == close)
                at++;
            else
                return new Token(kind, start, at + 1 - start);
        }
        return new Token(Lexeme.Bad, start, text.Length - start);
    }

    static Token Number(string text, int start)
    {
        var at = start;
        while (at < text.Length && char.IsAsciiDigit(text[at]))
            at++;
        if (at < text.Length && text[at] == '.')
        {
            at++;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
                at++;
        }
        if (at < text.Length && text[at] is 'e' or 'E')
        {
            var digits = at + 1;
            if (digits < text.Length && text[digits] is '+' or '-')
                digits++;
            if (digits < text.Length && char.IsAsciiDigit(text[digits]))
            {
                at = digits;
                while (at < text.Length && char.IsAsciiDigit(text[at]))
                    at++;
            }
        }
        return new Token(Lexeme.Number, start, at - start);
    }

    public static bool IsSpace(char c) => c is ' ' or '\t' or '\r' or '\n' or '\v' or '\f' or '\u00A0' || c > 0x7F && char.IsWhiteSpace(c);

    public static bool IsWordStart(char c) => char.IsAsciiLetter(c) || c == '_' || c > 0x7F && (char.IsLetter(c) || char.IsSurrogate(c));

    public static bool IsWordPart(char c) => IsWordStart(c) || char.IsAsciiDigit(c) || c > 0x7F && (char.IsLetterOrDigit(c) || CharUnicodeInfo.GetUnicodeCategory(c) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark);

    /// <summary>What a token with marks around it says: the marks taken off, those doubled inside made one.</summary>
    public static string Inside(string text, Token token)
    {
        var from = token.Kind == Lexeme.Date ? token.Start + 2 : token.Start;
        var inner = text[(from + 1)..(token.End - 1)];
        var close = token.Kind switch { Lexeme.Quoted => '\'', Lexeme.Bracketed => ']', _ => '"' };
        return inner.Contains(close) ? inner.Replace(new string(close, 2), new string(close, 1), StringComparison.Ordinal) : inner;
    }

    /// <summary>A table's name as a formula writes it: in quotation marks where it is no plain word, or is one of the language's or that of a function.</summary>
    public static string Table(string name)
    {
        var plain = name.Length > 0 && (char.IsAsciiLetter(name[0]) || name[0] == '_') && DaxWords.IsPlain(name, false) && DaxFunctions.Find(name) == null;
        foreach (var c in name)
            plain &= char.IsAsciiLetterOrDigit(c) || c == '_';
        return plain ? name : "'" + name.Replace("'", "''", StringComparison.Ordinal) + "'";
    }

    /// <summary>A column's or measure's name as a formula writes it, in brackets.</summary>
    public static string Bracket(string name) => "[" + name.Replace("]", "]]", StringComparison.Ordinal) + "]";

    /// <summary>A text as a formula writes it.</summary>
    public static string Text(string text)
    {
        var writer = new StringBuilder(text.Length + 2).Append('"');
        writer.Append(text.Replace("\"", "\"\"", StringComparison.Ordinal));
        return writer.Append('"').ToString();
    }
}
