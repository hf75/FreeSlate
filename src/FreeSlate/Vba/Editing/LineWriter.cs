using System.Globalization;
using System.Text;

namespace FreeSlate.Vba.Syntax;

/// <summary>
/// Writes the lines of a module as Office's editor does when one is left (measured with 750 lines that Excel wrote anew when it saved them):
/// words of the language as they are spelled, one blank around operators and behind commas, numbers and dates in one form, "If a GoTo 10" with its Then.
/// The first statement of a line, one behind a colon and a comment keep the column they stand in, a label goes to the first one, and tabs become blanks. A line that cannot be read stays
/// as it is.
/// </summary>
sealed class LineWriter
{
    readonly ModuleSyntax module;
    readonly LineMarks marks;
    readonly Spellings names;
    readonly StringBuilder written = new(), line = new();
    readonly HashSet<int> unread = [];

    /// <summary>Where the next token goes: to a column, or so many blanks behind the last; -1 for as the tokens want it.</summary>
    int column = -1, blanks = -1;

    /// <summary>Whether nothing was written yet of the line of the text; whether no blank stands before the next token.</summary>
    bool isFresh, isTight;

    /// <summary>Whether a value is expected next: a minus is one's sign then. Whether a parenthesis next belongs to what stands before it.</summary>
    bool wantsOperand, takesParenthesis;

    /// <summary>Whether the statement is one of DefInt and its like.</summary>
    bool isDef;

    public LineWriter(ModuleSyntax module, LineMarks marks, Spellings names)
    {
        (this.module, this.marks, this.names) = (module, marks, names);
        foreach (var error in module.Errors)
        {
            if (error.IsUnread)
                unread.Add(module.LineEndOf(error.Start));
        }
    }

    // ---- Lines

    /// <summary>The module's text with all its lines written anew.</summary>
    public string Write()
    {
        for (var (first, from) = (0, 0); first < module.Tokens.Count;)
        {
            var last = EndOf(first);
            Write(first, last, from);
            // The end of the line itself stays what it is.
            var end = module.Tokens[last].Start;
            from = Following(end);
            written.Append(module.Text, end, from - end);
            first = last + 1;
        }
        return written.ToString();
    }

    /// <summary>One line anew, with those that " _" joins to it; the rest of the text as it is.</summary>
    public string Write(int number)
    {
        var from = module.LineStarts[number];
        var first = 0;
        while (first < module.Tokens.Count && module.Tokens[EndOf(first)].Start < from)
            first = EndOf(first) + 1;
        if (first >= module.Tokens.Count)
            return module.Text;
        var begin = first == 0 ? 0 : Following(module.Tokens[first - 1].Start);
        var last = EndOf(first);
        written.Append(module.Text, 0, begin);
        Write(first, last, begin);
        var end = module.Tokens[last].Start;
        return written.Append(module.Text, end, module.Text.Length - end).ToString();
    }

    int EndOf(int token)
    {
        while (module.Tokens[token].Kind != VbaTokenKind.EndOfLine)
            token++;
        return token;
    }

    /// <summary>Where the line behind the one ending here begins.</summary>
    int Following(int end)
    {
        var number = module.LineOf(end) + 1;
        return number < module.LineStarts.Count ? module.LineStarts[number] : module.Text.Length;
    }

    /// <summary>Tells the names of the module, those declared apart from those used.</summary>
    public void Collect(Spellings spellings)
    {
        for (var first = 0; first < module.Tokens.Count;)
        {
            var last = EndOf(first);
            if (!Stays(first, last))
            {
                for (var i = first; i < last; i++)
                {
                    var token = module.Tokens[i];
                    if (token.Kind is not (VbaTokenKind.Name or VbaTokenKind.Keyword) || IsWord(i))
                        continue;
                    if (marks.Declared.Contains(token.Start))
                        spellings.Declare(NameOf(token));
                    else
                        spellings.See(NameOf(token));
                }
            }
            first = last + 1;
        }
    }

    /// <summary>Whether a line is not written anew: it cannot be read, it is an attribute, which no editor shows, or Rem stands in it without a colon before.</summary>
    bool Stays(int first, int last)
    {
        if (unread.Contains(module.Tokens[last].Start) || module.Tokens[first].Is(VbaWord.Attribute))
            return true;
        return last - 2 >= first && module.Tokens[last - 1] is { Kind: VbaTokenKind.Comment } comment && module.Text[comment.Start] != '\'' && !module.Tokens[last - 2].Is(':') && !module.Tokens[last - 2].Is(VbaWord.Else)
            && !module.Tokens[last - 2].Is(VbaWord.Then) && !marks.Labels.Contains(module.Tokens[last - 2].Start);
    }

    void Write(int first, int last, int from)
    {
        var tokens = module.Tokens;
        if (Stays(first, last))
        {
            written.Append(module.Text, from, tokens[last].Start - from);
            return;
        }
        var number = module.LineOf(from);
        Restart();
        Begin(tokens[first].Start, number);
        for (var i = first; i <= last; i++)
        {
            var token = tokens[i];
            // The ends of lines that " _" joins.
            for (; number < module.LineOf(token.Start); number++)
            {
                TrimEnd();
                if (line.Length > 0)
                    line.Append(' ');
                line.Append('_');
                Break(number);
                Begin(token.Start, number + 1);
            }
            if (token.Kind == VbaTokenKind.EndOfLine)
                break;
            if (token.Kind == VbaTokenKind.Comment)
            {
                Comment(token);
                number = module.LineOf(token.End);
                continue;
            }
            if (marks.Labels.Contains(token.Start))
            {
                line.Clear();
                Append(token.Kind == VbaTokenKind.Number ? Whole(token) : names.Of(NameOf(token)));
                if (tokens[i + 1].Is(':'))
                {
                    line.Append(':');
                    i++;
                }
                Restart();
                column = module.LineOf(tokens[i + 1].Start) == number ? ColumnOf(tokens[i + 1].Start) : -1;
                continue;
            }
            if (token.Is(':') && !marks.Dropped.Contains(token.Start))
            {
                if (isFresh)
                    line.Clear();
                (column, blanks) = (-1, -1);
                isTight = true;
                Append(":");
                Restart();
                if (tokens[i + 1].Is(':'))
                    isTight = true;
                // One blank stands behind it; where more do, the statement stays in its column, as a comment does anyway.
                else if (module.LineOf(tokens[i + 1].Start) == number && (tokens[i + 1].Kind == VbaTokenKind.Comment || ColumnOf(tokens[i + 1].Start) - ColumnOf(token.End) > 1))
                    column = ColumnOf(tokens[i + 1].Start);
                else
                    blanks = 1;
                continue;
            }
            Token(i);
            if (marks.After.TryGetValue(token.Start, out var more))
                Insert(more);
        }
        // A line of blanks keeps them.
        if (line.Length > 0 && line.ToString().AsSpan().ContainsAnyExcept(' '))
            TrimEnd();
        written.Append(line);
    }

    /// <summary>Begins a line of the text: what is first in it keeps its column.</summary>
    void Begin(int first, int number)
    {
        line.Clear();
        if (module.LineOf(first) == number)
            line.Append(' ', ColumnOf(first));
        (column, blanks) = (-1, -1);
        isFresh = isTight = true;
    }

    void Break(int number)
    {
        written.Append(line);
        var end = number + 1 < module.LineStarts.Count ? module.LineStarts[number + 1] : module.Text.Length;
        var start = end;
        while (start > module.LineStarts[number] && module.Text[start - 1] is '\r' or '\n' or '\u2028' or '\u2029')
            start--;
        written.Append(module.Text, start, end - start);
    }

    void TrimEnd()
    {
        while (line.Length > 0 && line[^1] == ' ')
            line.Length--;
    }

    /// <summary>The column a place of the text stands in; a tab goes to the next multiple of eight.</summary>
    int ColumnOf(int position)
    {
        var at = 0;
        for (var i = module.LineStarts[module.LineOf(position)]; i < position; i++)
            at = module.Text[i] == '\t' ? (at / 8 + 1) * 8 : at + 1;
        return at;
    }

    /// <summary>A statement begins.</summary>
    void Restart() => (column, blanks, isTight, wantsOperand, takesParenthesis, isDef) = (-1, -1, false, true, false, false);

    // ---- Tokens

    void Append(string text, bool isSpaced = false)
    {
        if (column >= 0)
            line.Append(' ', Math.Max(column - line.Length, line.Length > 0 ? 1 : 0));
        else if (blanks >= 0)
            line.Append(' ', blanks);
        else if (isSpaced && !isTight && !isFresh)
            line.Append(' ');
        (column, blanks) = (-1, -1);
        isFresh = isTight = false;
        line.Append(text);
    }

    void Comment(VbaToken token)
    {
        if (!isFresh && blanks < 0)
            column = ColumnOf(token.Start);
        var text = WithoutTabs(token).TrimEnd();
        Append(text[0] == '\'' ? text : string.Concat("Rem", text.AsSpan(3)));
    }

    /// <summary>The text of a token, blanks up to the next multiple of eight instead of tabs.</summary>
    string WithoutTabs(VbaToken token)
    {
        var typed = module.Text.AsSpan(token.Start, token.Length);
        if (!typed.Contains('\t'))
            return typed.ToString();
        var text = new StringBuilder();
        var at = ColumnOf(token.Start);
        foreach (var c in typed)
        {
            var width = c == '\t' ? 8 - at % 8 : 1;
            text.Append(c == '\t' ? ' ' : c, width);
            at = c is '\r' or '\n' ? 0 : at + width;
        }
        return text.ToString();
    }

    /// <summary>What nobody typed: a word, or signs behind the last token.</summary>
    void Insert(string text)
    {
        if (char.IsLetter(text[0]))
        {
            Append(text, true);
            (wantsOperand, takesParenthesis) = (true, false);
            return;
        }
        line.Append(text);
        if (text == ":")
        {
            Restart();
            blanks = 1;
        }
        else if (text == ";")
            (wantsOperand, takesParenthesis) = (true, false);
        else
            takesParenthesis = false;
    }

    void Token(int index)
    {
        var token = module.Tokens[index];
        if (marks.Dropped.Contains(token.Start))
            return;
        if (marks.Arguments.Contains(token.Start))
            (wantsOperand, takesParenthesis) = (true, false);
        switch (token.Kind)
        {
            case VbaTokenKind.Sign:
                Sign(token);
                break;
            case VbaTokenKind.Number:
                Value(Number(token));
                break;
            case VbaTokenKind.Date:
                Value(Date(((VbaValue)token.Value!).Number));
                break;
            case VbaTokenKind.Text:
                var typed = module.Text.AsSpan(token.Start, token.Length);
                var isClosed = typed.Length > 1 && typed[^1] == '"' && (typed.Length - typed.TrimEnd('"').Length) % 2 == (typed.IndexOfAnyExcept('"') < 0 ? 0 : 1);
                Value(isClosed ? WithoutTabs(token) : WithoutTabs(token) + "\"");
                break;
            case VbaTokenKind.Bracketed:
                Value(module.Text.Substring(token.Start, token.Length));
                takesParenthesis = true;
                break;
            case VbaTokenKind.Name or VbaTokenKind.Keyword:
                Name(index);
                break;
            default:
                Value(module.Text.Substring(token.Start, token.Length));
                break;
        }
    }

    void Value(string text)
    {
        Append(text, true);
        (wantsOperand, takesParenthesis) = (false, false);
    }

    void Name(int index)
    {
        var token = module.Tokens[index];
        var suffix = token.Suffix == '\0' ? "" : token.Suffix.ToString();
        if (marks.Instead.TryGetValue(token.Start, out var other))
        {
            Append(other, true);
            (wantsOperand, takesParenthesis) = (true, false);
        }
        else if (!IsWord(index))
        {
            Append(names.Of(NameOf(token)) + suffix, true);
            (wantsOperand, takesParenthesis) = (false, true);
        }
        else if (isDef)
            Append(module.Text.Substring(token.Start, token.Length).ToUpperInvariant(), true);
        else
        {
            Append((token.Word == VbaWord.EndIf ? "End If" : VbaWords.Text(token.Word)) + suffix, true);
            isDef |= token.Word is >= VbaWord.DefBool and <= VbaWord.DefVar;
            takesParenthesis = token.Word is VbaWord.Abs or VbaWord.CBool or VbaWord.CByte or VbaWord.CCur or VbaWord.CDate or VbaWord.CDbl or VbaWord.CInt or VbaWord.CLng or VbaWord.CLngLng or VbaWord.CLngPtr or VbaWord.CSng
                or VbaWord.CStr or VbaWord.CVar or VbaWord.CVErr or VbaWord.Fix or VbaWord.Int or VbaWord.InputB or VbaWord.LBound or VbaWord.Len or VbaWord.LenB or VbaWord.Me or VbaWord.Mid or VbaWord.MidB or VbaWord.Sgn
                or VbaWord.Spc or VbaWord.Tab or VbaWord.UBound || IsType(token.Word);
            wantsOperand = !takesParenthesis && token.Word is not (VbaWord.Debug or VbaWord.True or VbaWord.False or VbaWord.Nothing or VbaWord.Empty or VbaWord.Null);
        }
    }

    static bool IsType(VbaWord word) => word is VbaWord.Any or VbaWord.Boolean or VbaWord.Byte or VbaWord.Currency or VbaWord.Date or VbaWord.Double or VbaWord.Integer or VbaWord.Long or VbaWord.LongLong or VbaWord.LongPtr
        or VbaWord.Object or VbaWord.Single or VbaWord.String or VbaWord.Variant;

    /// <summary>
    /// Whether a token is a word of the language where it stands. Some of the reserved words are functions of the library and spelled as names are: "date" and "string" stay what they
    /// are where nobody says how to spell them, but behind As they are types.
    /// </summary>
    bool IsWord(int index)
    {
        var token = module.Tokens[index];
        if (marks.Words.Contains(token.Start))
            return true;
        if (token.Word == VbaWord.Property)
            return index > 0 && module.Tokens[index - 1].Word is VbaWord.End or VbaWord.Exit;
        return token.Kind == VbaTokenKind.Keyword && token.Word is not (VbaWord.Array or VbaWord.CDec or VbaWord.Date or VbaWord.DoEvents or VbaWord.Input or VbaWord.Seek or VbaWord.String)
            // The letters of DefInt are written large.
            || token.Length == 1 && StandsBehindDef(index);
    }

    bool StandsBehindDef(int index)
    {
        while (--index >= 0 && module.Tokens[index].Kind is not (VbaTokenKind.EndOfLine or VbaTokenKind.Keyword) && !module.Tokens[index].Is(':'))
        {
        }
        return index >= 0 && module.Tokens[index].Word is >= VbaWord.DefBool and <= VbaWord.DefVar;
    }

    string NameOf(VbaToken token) => module.Text.Substring(token.Start, token.Length - (token.Suffix == '\0' ? 0 : 1));

    void Sign(VbaToken token)
    {
        switch (token.Suffix)
        {
            case '(':
                Append("(", !takesParenthesis);
                (isTight, wantsOperand, takesParenthesis) = (true, true, false);
                break;
            case ')':
                Append(")");
                (wantsOperand, takesParenthesis) = (false, true);
                break;
            case ',' or ';':
                Append(token.Suffix.ToString(), line.Length > 0 && line[^1] is ',' or ';' || marks.Arguments.Contains(token.Start));
                (wantsOperand, takesParenthesis) = (true, false);
                break;
            case '.' or '!':
                Append(token.Suffix.ToString(), token.Spaced || wantsOperand);
                isTight = true;
                break;
            case '#':
                Append("#", true);
                isTight = true;
                break;
            case '←':
                Append(":=");
                (isTight, wantsOperand, takesParenthesis) = (true, true, false);
                break;
            case '-' when isDef || marks.Joins.Contains(token.Start) && !marks.Arguments.Contains(token.Start):
                Append("-");
                isTight = true;
                break;
            case '+' when wantsOperand:
                break;
            case '-' when wantsOperand:
                Append("-", true);
                (isTight, takesParenthesis) = (true, false);
                break;
            default:
                Append(token.Suffix switch { '≠' => "<>", '≤' => "<=", '≥' => ">=", '?' => "Print", var sign => sign.ToString() }, true);
                (wantsOperand, takesParenthesis) = (true, false);
                break;
        }
    }

    // ---- Numbers

    string Whole(VbaToken token)
    {
        var digits = module.Text.AsSpan(token.Start, token.Length).TrimStart('0');
        return digits.Length == 0 ? "0" : digits.ToString();
    }

    /// <summary>
    /// A number with fifteen digits as programs show it, and the sign of its type where it would be read as another without: "1#" for 1.0 and 1E+2, "3000000000#", "0.1!", "5&amp;"; an Integer
    /// has none, and a Long only where it could be one.
    /// </summary>
    string Number(VbaToken token)
    {
        var typed = module.Text.AsSpan(token.Start, token.Length);
        var value = (VbaValue)token.Value!;
        var sign = typed[^1];
        if (typed[0] == '&')
        {
            var digits = typed[(typed[1] is 'h' or 'H' or 'o' or 'O' ? 2 : 1)..].TrimEnd("%&^").TrimStart('0').ToString().ToUpperInvariant();
            // Sixteen digits of two are an Integer without a sign, more are a Long anyway.
            return (typed[1] is 'h' or 'H' ? "&H" : "&O") + (digits.Length == 0 ? "0" : digits) + (sign == '^' || sign == '&' && value.bits is >= 0 and <= 0xFFFF ? sign : "");
        }
        var text = VbaRegion.English.ToText(value);
        return value.Kind switch
        {
            VbaKind.Integer => text,
            VbaKind.Long => sign == '&' && value.bits < 32768 ? text + "&" : text,
            VbaKind.LongLong => text + "^",
            VbaKind.Single => text + "!",
            VbaKind.Currency => text + "@",
            _ => text.AsSpan().IndexOfAny('.', 'E') < 0 ? text + "#" : text,
        };
    }

    /// <summary>A date: month, day and year, the time with AM or PM where there is one, and the time alone for the day 0.</summary>
    static string Date(double number)
    {
        var (day, second) = VbaDates.Split(number);
        var time = TimeSpan.FromSeconds(second);
        var hours = string.Create(CultureInfo.InvariantCulture, $"{(time.Hours + 11) % 12 + 1}:{time.Minutes:00}:{time.Seconds:00} {(time.Hours < 12 ? "AM" : "PM")}");
        if (day == 0)
            return "#" + hours + "#";
        var date = VbaDates.ToDateTime(day);
        var text = string.Create(CultureInfo.InvariantCulture, $"{date.Month}/{date.Day}/{date.Year}");
        return second == 0 ? "#" + text + "#" : "#" + text + " " + hours + "#";
    }
}
