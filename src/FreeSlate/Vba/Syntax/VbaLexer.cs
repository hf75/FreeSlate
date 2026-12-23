using System.Globalization;

namespace FreeSlate.Vba.Syntax;

/// <summary>
/// Takes the text of a module apart ([MS-VBAL] 3): lines joined by " _", names with the signs of types behind them, numbers of
/// each type, texts, dates, comments. Nothing is refused here: what cannot be becomes a token of the kind Bad.
/// </summary>
sealed class VbaLexer
{
    readonly string text;
    readonly List<VbaToken> tokens = [];
    readonly List<int> lineStarts = [0];
    int at;
    bool spaced;

    /// <summary>How many lines " _" may join to one: 24 in Excel (measured), the first not counted.</summary>
    public const int MostContinuations = 24;

    VbaLexer(string text) => this.text = text;

    /// <summary>The tokens of a text, each line ended by a token of its own, and where the lines of the text begin.</summary>
    public static (List<VbaToken> Tokens, List<int> LineStarts) Read(string text)
    {
        var lexer = new VbaLexer(text);
        lexer.Run();
        return (lexer.tokens, lexer.lineStarts);
    }

    char Current => at < text.Length ? text[at] : '\0';

    char Peek(int by = 1) => at + by < text.Length ? text[at + by] : '\0';

    static bool IsBreak(char c) => c is '\r' or '\n' or '\u2028' or '\u2029';

    /// <summary>A blank. That of 160, which no line is broken at, is none: Excel takes it for a letter of a name.</summary>
    static bool IsBlank(char c) => c is ' ' or '\t' or '\x19' || c > '\xA0' && char.GetUnicodeCategory(c) == UnicodeCategory.SpaceSeparator;

    /// <summary>Whether a name can begin with a character: a letter, or any that stands in the upper half of a code page, signs too ([MS-VBAL] 3.3.5.1): "§" and "€" are names.</summary>
    internal static bool IsNameStart(char c) => char.IsAsciiLetter(c) || c > '\x9F' && !IsBlank(c) && !IsBreak(c);

    internal static bool IsNamePart(char c) => char.IsAsciiLetterOrDigit(c) || c == '_' || c > '\x9F' && !IsBlank(c) && !IsBreak(c);

    void Run()
    {
        var joined = 0;
        while (true)
        {
            spaced = SkipBlanks(ref joined);
            if (at >= text.Length)
            {
                if (tokens.Count == 0 || tokens[^1].Kind != VbaTokenKind.EndOfLine)
                    Add(VbaTokenKind.EndOfLine, at, 0);
                return;
            }
            var c = Current;
            if (IsBreak(c))
            {
                Add(VbaTokenKind.EndOfLine, at, 0);
                Break();
                joined = 0;
            }
            else if (c == '\'')
                Comment();
            else if (IsNameStart(c))
                Name();
            else if (char.IsAsciiDigit(c) || c == '.' && char.IsAsciiDigit(Peek()))
                Number();
            else if (c == '"')
                Text();
            else if (!(c == '[' && Bracketed() || c == '#' && Date() || c == '&' && Peek() is 'h' or 'H' or 'o' or 'O' or (>= '0' and <= '7') && Radix()))
                Sign();
        }
    }

    void Add(VbaTokenKind kind, int start, int length, VbaWord word = VbaWord.None, char suffix = '\0', object? value = null) =>
        tokens.Add(new VbaToken(kind, start, length, word, suffix, value, spaced));

    /// <summary>Goes past the end of a line of the text.</summary>
    void Break()
    {
        at += Current == '\r' && Peek() == '\n' ? 2 : 1;
        lineStarts.Add(at);
    }

    /// <summary>Skips blanks and the ends of lines that " _" joins to the next; tells whether blanks alone stood there.</summary>
    bool SkipBlanks(ref int joined)
    {
        var (any, continued) = (false, false);
        while (at < text.Length)
        {
            if (IsBlank(Current))
            {
                at++;
                any = true;
            }
            else if (any && Current == '_' && Joins(out var end))
            {
                at = end;
                Break();
                continued = true;
                if (++joined == MostContinuations + 1)
                    tokens.Add(new VbaToken(VbaTokenKind.Bad, end, 0, value: VbaErrorCode.TooManyLineContinuations));
            }
            else
                break;
        }
        return any && !continued;
    }

    /// <summary>Whether the underscore here ends its line, blanks behind it aside.</summary>
    bool Joins(out int end)
    {
        end = at + 1;
        while (end < text.Length && IsBlank(text[end]))
            end++;
        return end < text.Length && IsBreak(text[end]);
    }

    /// <summary>A comment goes to the end of the line, and with " _" to the end of the next.</summary>
    void Comment()
    {
        var start = at;
        while (at < text.Length && !IsBreak(Current))
        {
            if (Current == '_' && at > start && IsBlank(text[at - 1]) && Joins(out var end))
            {
                at = end;
                Break();
            }
            else
                at++;
        }
        Add(VbaTokenKind.Comment, start, at - start);
    }

    bool AfterDot => tokens.Count > 0 && !spaced && (tokens[^1].Is('.') || tokens[^1].Is('!'));

    void Name()
    {
        var start = at;
        while (IsNamePart(Current))
            at++;
        var word = VbaWords.Find(text.AsSpan(start, at - start));
        if (word == VbaWord.Rem && !AfterDot && (at >= text.Length || !IsNamePart(Current)))
        {
            at = start;
            Comment();
            return;
        }
        // The sign of a type stands right behind the name: "a!b" is an entry of a, "a!" a Single; the number of a file may stand right behind the word: "Print#1, a".
        var suffix = '\0';
        if (Current is '%' or '&' or '^' or '!' or '#' or '@' or '$' && !(Current == '!' && (IsNameStart(Peek()) || Peek() == '[')) && !(Current == '#' && VbaWords.IsReserved(word) && IsNamePart(Peek())))
        {
            suffix = Current;
            at++;
        }
        if (at - start > 255 + (suffix == '\0' ? 0 : 1))
            Add(VbaTokenKind.Bad, start, at - start, value: VbaErrorCode.NameTooLong);
        else
            Add(VbaWords.IsReserved(word) && !AfterDot ? VbaTokenKind.Keyword : VbaTokenKind.Name, start, at - start, word, suffix);
    }

    bool Bracketed()
    {
        // Brackets within belong to it, as in the reference to a column of a table, [Sales[Price]].
        var (end, open, first) = (at + 1, 1, -1);
        for (; end < text.Length && !IsBreak(text[end]); end++)
        {
            if (text[end] == '[')
                open++;
            else if (text[end] == ']')
            {
                first = first < 0 ? end : first;
                if (--open == 0)
                    break;
            }
        }
        if (first < 0)
            return false;
        end = open == 0 ? end : first;
        Add(VbaTokenKind.Bracketed, at, end + 1 - at, value: text[(at + 1)..end]);
        at = end + 1;
        return true;
    }

    /// <summary>How far the columns of a line are counted, and what they are there.</summary>
    int counted, column;

    /// <summary>The column of the sign that is read now.</summary>
    int Column()
    {
        if (counted < lineStarts[^1])
            (counted, column) = (lineStarts[^1], 0);
        for (; counted < at; counted++)
            column = text[counted] == '\t' ? (column / 8 + 1) * 8 : column + 1;
        return column;
    }

    void Text()
    {
        var start = at++;
        var value = new System.Text.StringBuilder();
        while (at < text.Length && !IsBreak(Current))
        {
            if (Current == '"')
            {
                if (Peek() != '"')
                    break;
                at++;
            }
            // Office keeps no tabs: one in a text is the blanks up to the next column that is a multiple of eight (measured).
            if (Current == '\t')
                value.Append(' ', 8 - Column() % 8);
            else
                value.Append(Current);
            at++;
        }
        // A text the line ends is closed there, as the editor closes it. It goes on in no other line.
        if (Current == '"')
            at++;
        else if (at - start > 2 && text[at - 1] == '_' && IsBlank(text[at - 2]) && at < text.Length)
        {
            Add(VbaTokenKind.Bad, start, at - start, value: VbaErrorCode.Syntax);
            return;
        }
        Add(VbaTokenKind.Text, start, at - start, value: value.ToString());
    }

    void Number()
    {
        var start = at;
        while (char.IsAsciiDigit(Current))
            at++;
        var whole = true;
        if (Current == '.' && !(Peek() == '.'))
        {
            whole = false;
            at++;
            while (char.IsAsciiDigit(Current))
                at++;
        }
        if (Current is 'e' or 'E' or 'd' or 'D')
        {
            var digits = Peek() is '+' or '-' ? 2 : 1;
            if (char.IsAsciiDigit(Peek(digits)))
            {
                whole = false;
                at += digits;
                while (char.IsAsciiDigit(Current))
                    at++;
            }
        }
        var spelled = text.AsSpan(start, at - start);
        var suffix = Current;
        if (suffix is '%' or '&' or '^' && whole || suffix is '!' or '#' or '@')
            at++;
        else
            suffix = '\0';
        var value = whole && suffix is not ('!' or '#' or '@') ? Whole(spelled, suffix) : Fraction(spelled, suffix);
        Add(value == null ? VbaTokenKind.Bad : VbaTokenKind.Number, start, at - start, value: value ?? VbaErrorCode.Overflow);
    }

    /// <summary>
    /// A number without a point: an Integer or a Long, the smaller it fits; larger ones are Doubles, where no sign asks for
    /// another type (3000000000 is one: the editor writes "#" behind it).
    /// </summary>
    static object? Whole(ReadOnlySpan<char> digits, char suffix)
    {
        if (!ulong.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            return suffix == '\0' ? Fraction(digits, '#') : null;
        return suffix switch
        {
            '%' => number <= 32767 ? (object)VbaValue.Integer((short)number) : null,
            '&' => number <= int.MaxValue ? (object)VbaValue.Long((int)number) : null,
            '^' => number <= long.MaxValue ? (object)VbaValue.LongLong((long)number) : null,
            _ => number <= 32767 ? VbaValue.Integer((short)number) : number <= int.MaxValue ? VbaValue.Long((int)number) : VbaValue.Double(number),
        };
    }

    static object? Fraction(ReadOnlySpan<char> digits, char suffix)
    {
        Span<char> spelled = digits.Length <= 128 ? stackalloc char[digits.Length] : new char[digits.Length];
        digits.CopyTo(spelled);
        spelled.Replace('d', 'E');
        spelled.Replace('D', 'E');
        if (suffix == '@')
            return decimal.TryParse(spelled, NumberStyles.Float, CultureInfo.InvariantCulture, out var amount) && VbaConvert.TryCurrency(amount, out var currency) ? (object)VbaValue.Currency(currency) : null;
        if (!double.TryParse(spelled, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) || !double.IsFinite(number))
            return null;
        if (suffix != '!')
            return VbaValue.Double(number);
        var single = (float)number;
        return float.IsFinite(single) ? (object)VbaValue.Single(single) : null;
    }

    /// <summary>A number in hexadecimal (&amp;HFF) or octal (&amp;O17, &amp;17) digits: by its digits an Integer, a Long or, with a sign behind it, another type.</summary>
    bool Radix()
    {
        var (start, bits) = (at, Peek() is 'h' or 'H' ? 4 : 3);
        var end = at + (Peek() is 'h' or 'H' or 'o' or 'O' ? 2 : 1);
        var first = end;
        ulong number = 0;
        var over = false;
        for (; end < text.Length; end++)
        {
            var c = text[end];
            var digit = char.IsAsciiDigit(c) ? c - '0' : bits == 4 && char.IsAsciiHexDigit(c) ? (c | 0x20) - 'a' + 10 : 16;
            if (digit >= 1 << bits)
                break;
            over |= number >> (64 - bits) != 0;
            number = number << bits | (uint)digit;
        }
        if (end == first)
            return false;
        at = end;
        var suffix = Current is '%' or '&' or '^' ? text[at++] : '\0';
        object? value = over ? null : suffix switch
        {
            '%' => number <= 0xFFFF ? (object)VbaValue.Integer((short)number) : null,
            '&' => number <= 0xFFFFFFFF ? (object)VbaValue.Long((int)number) : null,
            '^' => VbaValue.LongLong((long)number),
            _ => number <= 0xFFFF ? VbaValue.Integer((short)number) : number <= 0xFFFFFFFF ? (object)VbaValue.Long((int)number) : null,
        };
        Add(value == null ? VbaTokenKind.Bad : VbaTokenKind.Number, start, at - start, value: value ?? VbaErrorCode.Overflow);
        return true;
    }

    /// <summary>A date between two signs "#", where what stands between reads as one: "#1" alone is the number of a file.</summary>
    bool Date()
    {
        var end = at + 1;
        while (end < text.Length && text[end] != '#' && !IsBreak(text[end]))
            end++;
        if (end >= text.Length || text[end] != '#' || end - at is < 4 or > 60 || !VbaDates.TryParseLiteral(text.AsSpan(at + 1, end - at - 1), out var date))
            return false;
        Add(VbaTokenKind.Date, at, end + 1 - at, value: VbaValue.Date(date));
        at = end + 1;
        return true;
    }

    /// <summary>The signs, those of two characters as one: '≠' for &lt;&gt;, '≤', '≥' and ':' with '=' as '←'.</summary>
    void Sign()
    {
        var (start, sign) = (at, Current);
        at++;
        // Between the two signs of a comparison blanks may stand, and "><", "=<" and "=>" mean the same.
        if (sign is '<' or '>' or '=')
        {
            var next = at;
            while (next < text.Length && IsBlank(text[next]))
                next++;
            var other = next < text.Length ? text[next] : '\0';
            var both = (sign, other) switch
            {
                ('<', '>') or ('>', '<') => '≠',
                ('<', '=') or ('=', '<') => '≤',
                ('>', '=') or ('=', '>') => '≥',
                _ => '\0',
            };
            if (both != '\0')
                (sign, at) = (both, next + 1);
        }
        else if (sign == ':')
        {
            var next = at;
            while (next < text.Length && IsBlank(text[next]))
                next++;
            if (next < text.Length && text[next] == '=')
                (sign, at) = ('←', next + 1);
        }
        var known = sign is '(' or ')' or ',' or '.' or '!' or '#' or '&' or '*' or '+' or '-' or '/' or ':' or ';' or '<' or '=' or '>' or '?' or '\\' or '^' or '≠' or '≤' or '≥' or '←' or '%' or '$' or '@' or '{' or '}';
        Add(known ? VbaTokenKind.Sign : VbaTokenKind.Bad, start, at - start, suffix: sign, value: known ? null : VbaErrorCode.InvalidCharacter);
    }
}
