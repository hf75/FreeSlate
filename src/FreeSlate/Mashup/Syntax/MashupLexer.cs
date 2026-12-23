using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup.Syntax;

/// <summary>What a token is: the words and signs of the language each have a kind of their own.</summary>
enum Token
{
    End, Number, Text, Verbatim, Name,
    // Words.
    And, As, Each, Else, Error, False, If, In, Is, Let, Meta, Not, Null, Or, Otherwise, Section, Shared, Then, True, Try, Type,
    // Names that begin with a number sign: values the language itself has (#date, #shared).
    Intrinsic, Infinity, NaN,
    // Signs.
    Comma, Semicolon, Equal, Less, LessOrEqual, Greater, GreaterOrEqual, NotEqual, Plus, Minus, Star, Slash, Ampersand, OpenParen, CloseParen,
    OpenBracket, CloseBracket, OpenBrace, CloseBrace, At, Bang, Question, Coalesce, Arrow, DotDot, Ellipsis,
}

/// <summary>
/// Cuts a text into the tokens of M, one at a time from where the parser asks: names of fields have rules of their own
/// ([Base Line], [2019 Sales]), so the parser reads the same place in one way or the other.
/// </summary>
sealed class MashupLexer(string text)
{
    public string Source { get; } = text;

    /// <summary>Where the next token is looked for; the parser may set it back.</summary>
    public int Position { get; set; }

    // The token read last.
    public Token Kind { get; private set; }
    public int Start { get; private set; }
    public int End { get; private set; }

    /// <summary>The name, or the content of a text without its marks.</summary>
    public string Text { get; private set; } = "";

    /// <summary>Whether the name stands in quotes (#"…").</summary>
    public bool Quoted { get; private set; }

    public MValue Number { get; private set; } = MNull.Value;

    static readonly Dictionary<string, Token> Words = new(StringComparer.Ordinal)
    {
        ["and"] = Token.And, ["as"] = Token.As, ["each"] = Token.Each, ["else"] = Token.Else, ["error"] = Token.Error, ["false"] = Token.False,
        ["if"] = Token.If, ["in"] = Token.In, ["is"] = Token.Is, ["let"] = Token.Let, ["meta"] = Token.Meta, ["not"] = Token.Not, ["null"] = Token.Null,
        ["or"] = Token.Or, ["otherwise"] = Token.Otherwise, ["section"] = Token.Section, ["shared"] = Token.Shared, ["then"] = Token.Then,
        ["true"] = Token.True, ["try"] = Token.Try, ["type"] = Token.Type,
        ["#binary"] = Token.Intrinsic, ["#date"] = Token.Intrinsic, ["#datetime"] = Token.Intrinsic, ["#datetimezone"] = Token.Intrinsic,
        ["#duration"] = Token.Intrinsic, ["#sections"] = Token.Intrinsic, ["#shared"] = Token.Intrinsic, ["#table"] = Token.Intrinsic, ["#time"] = Token.Intrinsic,
        ["#infinity"] = Token.Infinity, ["#nan"] = Token.NaN,
    };

    /// <summary>Whether a name is a word of the language and stands for a value only in quotes.</summary>
    public static bool IsKeyword(string name) => Words.ContainsKey(name);

    public static bool IsNewLine(char c) => c is '\r' or '\n' or '\u0085' or '\u2028' or '\u2029';

    static bool IsBlank(char c) => c is '\t' or '\v' or '\f' || IsNewLine(c) || char.GetUnicodeCategory(c) == UnicodeCategory.SpaceSeparator;

    MashupSyntaxException Wrong(int start, int end, string message) => new(Source, start, Math.Min(end, Source.Length), message);

    /// <summary>Goes over blanks and comments from the position on.</summary>
    public void SkipBlanks()
    {
        var text = Source;
        var i = Position;
        while (i < text.Length)
        {
            if (IsBlank(text[i]))
                i++;
            else if (text[i] == '/' && i + 1 < text.Length && text[i + 1] == '/')
            {
                i += 2;
                while (i < text.Length && !IsNewLine(text[i]))
                    i++;
            }
            else if (text[i] == '/' && i + 1 < text.Length && text[i + 1] == '*')
            {
                var end = text.IndexOf("*/", i + 2, StringComparison.Ordinal);
                if (end < 0)
                    throw Wrong(i, text.Length, "The comment does not end.");
                i = end + 2;
            }
            // The mark some old editors put at the end of a file.
            else if (text[i] == '\u001a' && i == text.Length - 1)
                i++;
            else
                break;
        }
        Position = i;
    }

    /// <summary>Whether a text ends in a comment that goes on to the end of its line: what is put behind it needs a line of its own.</summary>
    public static bool EndsInComment(string text)
    {
        var lexer = new MashupLexer(text);
        var end = 0;
        try
        {
            for (lexer.Read(); lexer.Kind != Token.End; lexer.Read())
                end = lexer.End;
        }
        catch (MashupSyntaxException)
        {
            // Names in brackets are read in another way; a line too many does no harm.
            return true;
        }
        while (end < text.Length)
        {
            if (text[end] != '/')
                end++;
            else if (text[end + 1] == '*')
                end = text.IndexOf("*/", end + 2, StringComparison.Ordinal) + 2;
            else
            {
                while (end < text.Length && !IsNewLine(text[end]))
                    end++;
                if (end == text.Length)
                    return true;
            }
        }
        return false;
    }

    /// <summary>Reads the next token.</summary>
    public void Read()
    {
        SkipBlanks();
        var text = Source;
        var i = Position;
        Start = i;
        Quoted = false;
        if (i >= text.Length)
        {
            (Kind, End) = (Token.End, i);
            return;
        }
        var c = text[i];
        if (c is >= '0' and <= '9' || c == '.' && i + 1 < text.Length && text[i + 1] is >= '0' and <= '9')
            ReadNumber();
        else if (c == '"')
        {
            Text = ReadQuoted(i);
            Kind = Token.Text;
        }
        else if (c == '#')
            ReadHash();
        else if (NameStart(i) > 0)
        {
            var end = NameEnd(i);
            Text = text[i..end];
            Kind = Words.GetValueOrDefault(Text, Token.Name);
            End = end;
        }
        else
            ReadSign(c);
        Position = End;
    }

    /// <summary>How many characters a letter or an underscore at a place takes; 0 where there is none.</summary>
    int NameStart(int i)
    {
        if (Source[i] == '_')
            return 1;
        var size = Size(i);
        return CharUnicodeInfo.GetUnicodeCategory(Source, i) is UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or UnicodeCategory.TitlecaseLetter
            or UnicodeCategory.ModifierLetter or UnicodeCategory.OtherLetter or UnicodeCategory.LetterNumber ? size : 0;
    }

    int NamePart(int i)
    {
        if (Source[i] == '_')
            return 1;
        var size = Size(i);
        return CharUnicodeInfo.GetUnicodeCategory(Source, i) is UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or UnicodeCategory.TitlecaseLetter
            or UnicodeCategory.ModifierLetter or UnicodeCategory.OtherLetter or UnicodeCategory.LetterNumber or UnicodeCategory.DecimalDigitNumber
            or UnicodeCategory.ConnectorPunctuation or UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.Format ? size : 0;
    }

    int Size(int i) => char.IsHighSurrogate(Source[i]) && i + 1 < Source.Length && char.IsLowSurrogate(Source[i + 1]) ? 2 : 1;

    /// <summary>The end of a name with its parts between dots, which may begin with digits: Table.Group, Step.1.</summary>
    int NameEnd(int i)
    {
        while (true)
        {
            i = PartEnd(i);
            if (i >= Source.Length || Source[i] != '.' || i + 1 < Source.Length && Source[i + 1] == '.')
                return i;
            if (i + 1 >= Source.Length || NamePart(i + 1) == 0)
                throw Wrong(Start, i + 1, "Nothing follows the dot of the name.");
            i++;
        }
    }

    int PartEnd(int i)
    {
        while (i < Source.Length && NamePart(i) is var size && size > 0)
            i += size;
        return i;
    }

    void ReadNumber()
    {
        var text = Source;
        var i = Start;
        if (text[i] == '0' && i + 1 < text.Length && text[i + 1] is 'x' or 'X')
        {
            i += 2;
            var first = i;
            while (i < text.Length && char.IsAsciiHexDigit(text[i]))
                i++;
            if (i == first)
                throw Wrong(Start, i, "A hexadecimal number has digits after 0x.");
            Number = MNumber.FromHexadecimal(text.AsSpan(first, i - first));
        }
        else
        {
            i = Digits(i);
            if (i + 1 < text.Length && text[i] == '.' && text[i + 1] is >= '0' and <= '9')
                i = Digits(i + 1);
            if (i < text.Length && text[i] is 'e' or 'E')
            {
                var e = i + 1;
                if (e < text.Length && text[e] is '+' or '-')
                    e++;
                if (e < text.Length && text[e] is >= '0' and <= '9')
                    i = Digits(e);
            }
            Number = MNumber.FromLiteral(text.AsSpan(Start, i - Start));
        }
        (Kind, End) = (Token.Number, i);
    }

    int Digits(int i)
    {
        while (i < Source.Length && Source[i] is >= '0' and <= '9')
            i++;
        return i;
    }

    void ReadHash()
    {
        var text = Source;
        var next = Start + 1 < text.Length ? text[Start + 1] : '\0';
        if (next == '"')
        {
            Text = ReadQuoted(Start + 1);
            (Kind, Quoted) = (Token.Name, true);
            return;
        }
        if (next == '!' && Start + 2 < text.Length && text[Start + 2] == '"')
        {
            Text = ReadQuoted(Start + 2);
            Kind = Token.Verbatim;
            return;
        }
        var end = Start + 1 < text.Length ? PartEnd(Start + 1) : Start + 1;
        Text = text[Start..end];
        End = end;
        Kind = Words.TryGetValue(Text, out var word) ? word : throw Wrong(Start, Math.Max(end, Start + 1), "This is no name the language has.");
    }

    /// <summary>
    /// The content of a text between quotes, the first of which stands at a place: quotes written twice and escapes such
    /// as #(lf) read. An escape the language has not makes the whole text one that cannot be read.
    /// </summary>
    string ReadQuoted(int quote)
    {
        var text = Source;
        var content = new StringBuilder();
        var i = quote + 1;
        var wrong = false;
        while (true)
        {
            if (i >= text.Length)
                throw Wrong(Start, text.Length, "The text does not end.");
            var c = text[i];
            if (c == '"')
            {
                if (i + 1 >= text.Length || text[i + 1] != '"')
                    break;
                content.Append('"');
                i += 2;
            }
            else if (c == '#' && i + 1 < text.Length && text[i + 1] == '(')
            {
                var close = text.AsSpan(i).IndexOfAny(')', '"') is var length && length > 0 && text[i + length] == ')' ? i + length : -1;
                wrong |= close < 0 || !Unescape(text.AsSpan(i + 2, close - i - 2), content);
                i = close < 0 ? i + 2 : close + 1;
            }
            else
            {
                content.Append(c);
                i++;
            }
        }
        End = i + 1;
        return wrong ? throw Wrong(Start, End, "The text holds an escape sequence the language has not; a number sign before a parenthesis is written #(#).") : content.ToString();
    }

    /// <summary>What stands between the parentheses of an escape: cr, lf, tab, # and codes of four or eight digits, more than one between commas.</summary>
    static bool Unescape(ReadOnlySpan<char> escapes, StringBuilder content)
    {
        foreach (var range in escapes.Split(','))
        {
            var one = escapes[range];
            if (one is "cr")
                content.Append('\r');
            else if (one is "lf")
                content.Append('\n');
            else if (one is "tab")
                content.Append('\t');
            else if (one is "#")
                content.Append('#');
            else if (one.Length is 4 or 8 && uint.TryParse(one, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var code) && (one.Length == 4 || Rune.IsValid(code)))
            {
                if (one.Length == 4)
                    content.Append((char)code);
                else
                    content.Append(new Rune(code).ToString());
            }
            else
                return false;
        }
        return true;
    }

    void ReadSign(char c)
    {
        var text = Source;
        var next = Start + 1 < text.Length ? text[Start + 1] : '\0';
        var size = 1;
        switch (c)
        {
            case ',': Kind = Token.Comma; break;
            case ';': Kind = Token.Semicolon; break;
            case '=' when next == '>': (Kind, size) = (Token.Arrow, 2); break;
            case '=': Kind = Token.Equal; break;
            case '<' when next == '=': (Kind, size) = (Token.LessOrEqual, 2); break;
            case '<' when next == '>': (Kind, size) = (Token.NotEqual, 2); break;
            case '<': Kind = Token.Less; break;
            case '>' when next == '=': (Kind, size) = (Token.GreaterOrEqual, 2); break;
            case '>': Kind = Token.Greater; break;
            case '+': Kind = Token.Plus; break;
            case '-': Kind = Token.Minus; break;
            case '*': Kind = Token.Star; break;
            case '/': Kind = Token.Slash; break;
            case '&': Kind = Token.Ampersand; break;
            case '(': Kind = Token.OpenParen; break;
            case ')': Kind = Token.CloseParen; break;
            case '[': Kind = Token.OpenBracket; break;
            case ']': Kind = Token.CloseBracket; break;
            case '{': Kind = Token.OpenBrace; break;
            case '}': Kind = Token.CloseBrace; break;
            case '@': Kind = Token.At; break;
            case '!': Kind = Token.Bang; break;
            case '?' when next == '?': (Kind, size) = (Token.Coalesce, 2); break;
            case '?': Kind = Token.Question; break;
            case '.' when next == '.' && Start + 2 < text.Length && text[Start + 2] == '.': (Kind, size) = (Token.Ellipsis, 3); break;
            case '.' when next == '.': (Kind, size) = (Token.DotDot, 2); break;
            default: throw Wrong(Start, Start + Size(Start), "This sign has no meaning here.");
        }
        End = Start + size;
    }

    /// <summary>
    /// Reads the name of a field from the position on: in quotes, or words with blanks between them, which may be words
    /// of the language or begin with a digit ([Base Line], [if], [1st], [1.5]). False, with the position as it was, where no
    /// name stands.
    /// </summary>
    public bool ReadFieldName()
    {
        var back = Position;
        SkipBlanks();
        var text = Source;
        Start = Position;
        Quoted = false;
        if (Start + 1 < text.Length && text[Start] == '#' && text[Start + 1] == '"')
        {
            Text = ReadQuoted(Start + 1);
            (Kind, Quoted, Position) = (Token.Name, true, End);
            return true;
        }
        // Letters, digits and, from the second character on, dots, with blanks between them; words of the language too.
        var (i, end) = (Start, Start);
        while (i < text.Length && (text[i] == '.' && end > Start ? 1 : NamePart(i)) is var size && size > 0)
        {
            end = i += size;
            while (i < text.Length && text[i] == ' ')
                i++;
        }
        if (end == Start)
        {
            Position = back;
            return false;
        }
        // Several blanks between two words are part of the name as they stand.
        Text = text[Start..end];
        (Kind, End, Position) = (Token.Name, end, end);
        return true;
    }
}
