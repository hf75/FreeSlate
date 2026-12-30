using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// Reads a format code into its sections and their pieces, in the notation of files or in that of a user's language,
/// and says no to what Excel does not take as a format. The rules are measured from Excel 16.
/// </summary>
static class FormatLexer
{
    /// <summary>The sections of a code; null for a code Excel does not take.</summary>
    public static FormatSection[]? Read(string code, Notation notation)
    {
        var sections = new List<FormatSection>(4);
        var tokens = new List<FormatToken>(16);
        var section = new FormatSection();
        var i = 0;
        while (true)
        {
            if (i >= code.Length || code[i] == ';')
            {
                if (!Finish(section, tokens, notation))
                    return null;
                sections.Add(section);
                if (i >= code.Length)
                    break;
                if (sections.Count == 4)
                    return null;
                section = new FormatSection();
                tokens.Clear();
                i++;
                continue;
            }
            var c = code[i];
            switch (c)
            {
                case '"':
                {
                    var end = code.IndexOf('"', i + 1);
                    if (end < 0)
                        return null;
                    // The notation's currency sign between quotes is the currency sign still.
                    if (notation.Currency.Length > 0 && end - i - 1 == notation.Currency.Length && string.CompareOrdinal(code, i + 1, notation.Currency, 0, notation.Currency.Length) == 0)
                        tokens.Add(new FormatToken { Kind = TokenKind.Currency, Text = notation.Currency, Raw = notation.Currency });
                    else
                        tokens.Add(new FormatToken { Kind = TokenKind.Literal, Text = code[(i + 1)..end], Raw = code[i..(end + 1)] });
                    i = end + 1;
                    continue;
                }
                case '\\' or '_' or '*':
                {
                    if (i + 1 >= code.Length)
                        return null;
                    var length = char.IsHighSurrogate(code[i + 1]) && i + 2 < code.Length ? 2 : 1;
                    var text = code.Substring(i + 1, length);
                    tokens.Add(new FormatToken { Kind = c == '\\' ? TokenKind.Literal : c == '_' ? TokenKind.Blank : TokenKind.Fill, Text = text, Raw = code.Substring(i, length + 1) });
                    i += length + 1;
                    continue;
                }
                case '[':
                {
                    var end = code.IndexOf(']', i + 1);
                    if (end < 0 || !Bracket(code[(i + 1)..end], code[i..(end + 1)], section, tokens, notation))
                        return null;
                    i = end + 1;
                    continue;
                }
                case '0':
                    tokens.Add(new FormatToken { Kind = TokenKind.Zero, Raw = "0" });
                    break;
                case '#':
                    tokens.Add(new FormatToken { Kind = TokenKind.Hash, Raw = "#" });
                    break;
                case '?':
                    tokens.Add(new FormatToken { Kind = TokenKind.Question, Raw = "?" });
                    break;
                case '%':
                    tokens.Add(new FormatToken { Kind = TokenKind.Percent, Raw = "%" });
                    break;
                case '/':
                    // Where numbers have a slash before their decimals, as in Persian, one between places for digits or
                    // behind seconds is that one ("0/00", "ss/0") and one beside question marks a fraction's; not measured.
                    tokens.Add(new FormatToken { Kind = notation.Decimal == '/' && Decimals(code, i, notation) ? TokenKind.Point : TokenKind.Slash, Text = "/", Raw = "/" });
                    break;
                case '@':
                    tokens.Add(new FormatToken { Kind = TokenKind.At, Raw = "@" });
                    break;
                default:
                    if (c == notation.Decimal)
                        tokens.Add(new FormatToken { Kind = TokenKind.Point, Text = c.ToString(), Raw = c.ToString() });
                    else if (c == notation.Group || notation.BlankGroups && Culture.IsBlank(c) && Groups(code, i, tokens))
                        tokens.Add(new FormatToken { Kind = TokenKind.Comma, Text = c.ToString(), Raw = c.ToString() });
                    else if (notation.Currency.Length > 0 && string.CompareOrdinal(code, i, notation.Currency, 0, notation.Currency.Length) == 0)
                    {
                        // The notation's currency sign stands for the user's currency; any other is the sign it is.
                        tokens.Add(new FormatToken { Kind = TokenKind.Currency, Text = notation.Currency, Raw = notation.Currency });
                        i += notation.Currency.Length;
                        continue;
                    }
                    else if (c == HalfOfDay[0] && string.CompareOrdinal(code, i, HalfOfDay, 0, HalfOfDay.Length) == 0)
                    {
                        // The Chinese words for the halves of a day are known in every language (measured).
                        tokens.Add(new FormatToken { Kind = TokenKind.AmPm, Text = HalfOfDay, Raw = HalfOfDay });
                        i += HalfOfDay.Length;
                        continue;
                    }
                    else if (char.IsAsciiLetter(c) || c > 0x7F && (Meant(c, notation) != c || notation.IsDateLetter(c) || notation.GeneralAt(code.AsSpan(i)) > 0))
                    {
                        var taken = Letters(code, i, tokens, notation);
                        if (taken == 0)
                            return null;
                        i += taken;
                        continue;
                    }
                    else
                    {
                        var length = char.IsHighSurrogate(c) && i + 1 < code.Length ? 2 : 1;
                        var text = code.Substring(i, length);
                        tokens.Add(new FormatToken { Kind = TokenKind.Literal, Text = text, Raw = text });
                        i += length;
                        continue;
                    }
                    break;
            }
            i++;
        }
        return sections.ToArray();
    }

    const string HalfOfDay = "上午/下午";

    /// <summary>Whether a separator stands where decimals begin: between places for digits that are no question marks, or behind seconds.</summary>
    static bool Decimals(string code, int at, Notation notation) =>
        at > 0 && at + 1 < code.Length && code[at + 1] is '0' or '#' && (code[at - 1] is '0' or '#' || char.ToLowerInvariant(code[at - 1]) == notation.Second);

    /// <summary>
    /// Whether a blank typed in a notation that groups thousands by a blank that does not break stands for that one:
    /// right behind a place for a digit, with another place behind it, the end of the section or a text in quotes
    /// ("# ##0", and "0 " or "0 \"k€\"", which divide by a thousand); before anything else it is a blank ("# ##0,00 €").
    /// After Microsoft's French and Portuguese articles on TEXT; not measured.
    /// </summary>
    static bool Groups(string code, int at, List<FormatToken> tokens)
    {
        if (tokens.Count == 0 || !tokens[^1].IsDigit && tokens[^1].Kind != TokenKind.Comma)
            return false;
        var next = at + 1;
        while (next < code.Length && Culture.IsBlank(code[next]))
            next++;
        return next == code.Length || code[next] is '0' or '#' or '?' or ';' or '"';
    }

    /// <summary>
    /// The letter a sign stands for: one with an accent or in a circle for the capital letter it is made of, unless it is one
    /// of the language's own (measured in German: in TEXT, åååå is the day's name as AAAA is, šš the seconds, ḿḿḿḿ the month
    /// as MMMM is and not the minutes as mmmm, É+00 an exponent that shows the accent, and "0 é" is refused as "0 E" is; one
    /// that stands for nothing shows as it is written).
    /// </summary>
    internal static char Meant(char c, Notation notation)
    {
        if (c < 0xC0 || notation.IsDateLetter(c))
            return c;
        if (c is >= '\u24B6' and <= '\u24E9')
            return (char)('A' + (c - '\u24B6') % 26);
        if (!char.IsLetter(c))
            return c;
        var apart = c.ToString().Normalize(NormalizationForm.FormD);
        return apart.Length > 1 && char.IsAsciiLetter(apart[0]) ? char.ToUpperInvariant(apart[0]) : c;
    }

    /// <summary>Reads what begins with a letter: a word, a date token, or a letter that shows as it is. The count of characters taken; 0 where Excel refuses the letter.</summary>
    static int Letters(string code, int at, List<FormatToken> tokens, Notation notation)
    {
        var written = code[at];
        var c = Meant(written, notation);
        var lower = char.ToLowerInvariant(c);
        var rest = code.AsSpan(at);
        if (notation.GeneralAt(rest) is > 0 and var word)
        {
            tokens.Add(new FormatToken { Kind = TokenKind.General, Raw = notation.General });
            return word;
        }
        if (lower == 'a')
        {
            if (rest.StartsWith("AM/PM", StringComparison.OrdinalIgnoreCase))
            {
                tokens.Add(new FormatToken { Kind = TokenKind.AmPm, Text = rest[..5].ToString(), Raw = rest[..5].ToString() });
                return 5;
            }
            if (rest.StartsWith("A/P", StringComparison.OrdinalIgnoreCase))
            {
                tokens.Add(new FormatToken { Kind = TokenKind.AmPm, Text = rest[..3].ToString(), Raw = rest[..3].ToString() });
                return 3;
            }
        }
        // A run of the same letter; where capital and small letter mean different things, of the same case. One with an accent
        // counts with the others (TŤ is the day in two places), but not among the letters of the day in East Asia (AÅaä).
        var run = 1;
        while (at + run < code.Length && (notation.MonthIsUpper && lower == notation.Month ? Meant(code[at + run], notation) == c
                   : notation.IsDateLetter(lower) ? char.ToLowerInvariant(Meant(code[at + run], notation)) == lower : char.ToLowerInvariant(code[at + run]) == char.ToLowerInvariant(written)))
            run++;
        var raw = code.Substring(at, run);
        TokenKind kind;
        if (lower == notation.Month && lower == notation.Minute)
            kind = notation.MonthIsUpper && c == lower ? TokenKind.Minute : TokenKind.MonthOrMinute;
        else if (lower == notation.Month)
            kind = TokenKind.MonthOrMinute;
        else if (lower == notation.Minute)
            kind = TokenKind.Minute;
        else if (lower == notation.Day)
            kind = TokenKind.Day;
        else if (lower == notation.Year)
            kind = TokenKind.Year;
        else if (lower == notation.Hour)
            kind = TokenKind.Hour;
        else if (lower == notation.Second)
            kind = TokenKind.Second;
        else
        {
            switch (c)
            {
                case 'E':
                    // An exponent has a sign behind the letter; the letter alone is nothing.
                    if (at + 1 < code.Length && code[at + 1] is '+' or '-')
                    {
                        tokens.Add(new FormatToken { Kind = TokenKind.Exponent, Text = code.Substring(at, 2), Raw = code.Substring(at, 2) });
                        return 2;
                    }
                    return 0;
                case 'e':
                    kind = TokenKind.EraYear;
                    break;
                case 'g' or 'G':
                    kind = TokenKind.Era;
                    break;
                case 'b' or 'B' when run == 1 && at + 1 < code.Length && code[at + 1] is '1' or '2':
                    // Nothing but brackets stands before it.
                    if (tokens.Exists(t => t.Kind != TokenKind.CalendarSwitch && t.Raw[0] != '['))
                        return 0;
                    tokens.Add(new FormatToken { Kind = TokenKind.CalendarSwitch, Raw = "B" + code[at + 1] });
                    return 2;
                case 'b':
                    kind = TokenKind.Buddhist;
                    break;
                case 'B':
                    if (run == 1)
                        return 0;
                    kind = TokenKind.Buddhist;
                    break;
                case 'n' or 'N':
                    return 0;
                case 'a' or 'A' when run >= 3:
                    // The day's name once more: aaa as ddd, aaaa as dddd.
                    tokens.Add(new FormatToken { Kind = TokenKind.Day, Count = Math.Min(run, 4), Raw = raw });
                    return run;
                default:
                    tokens.Add(new FormatToken { Kind = TokenKind.Literal, Text = written.ToString(), Raw = written.ToString() });
                    return 1;
            }
        }
        tokens.Add(new FormatToken { Kind = kind, Count = run, Raw = raw });
        return run;
    }

    /// <summary>What stands in brackets: a color, a condition, a time counted on, a currency and language.</summary>
    static bool Bracket(string content, string raw, FormatSection section, List<FormatToken> tokens, Notation notation)
    {
        if (content.Length == 0)
            return false;
        if (content[0] == '$')
        {
            var dash = content.IndexOf('-', 1);
            var text = dash < 0 ? content[1..] : content[1..dash];
            // A language given by its name is written by its number.
            if (dash >= 0 && Language(content[(dash + 1)..], section) is { } number)
                raw = "[$" + text + "-" + number.ToString("X", CultureInfo.InvariantCulture) + "]";
            if (dash == 1)
                section.OwnLanguage = section.Language;
            section.Tags++;
            tokens.Add(new FormatToken { Kind = TokenKind.Literal, Text = text, Raw = raw });
            return true;
        }
        var first = char.ToLowerInvariant(content[0]);
        if (content[0] > 0x7F)
            first = char.ToLowerInvariant(Meant(content[0], notation));
        if ((first == notation.Hour || first == notation.Minute || first == notation.Second) && content.All(c => char.ToLowerInvariant(c > 0x7F ? Meant(c, notation) : c) == first))
        {
            tokens.Add(new FormatToken
            {
                Kind = first == notation.Hour ? TokenKind.ElapsedHours : first == notation.Minute ? TokenKind.ElapsedMinutes : TokenKind.ElapsedSeconds,
                Count = content.Length, Raw = raw,
            });
            return true;
        }
        if (first is '<' or '>' or '=')
        {
            var length = content.Length > 1 && content[1] is '=' or '>' && first != '=' ? 2 : 1;
            var op = content[..length] switch
            {
                "<" => ConditionOperator.Less,
                "<=" => ConditionOperator.LessOrEqual,
                ">" => ConditionOperator.Greater,
                ">=" => ConditionOperator.GreaterOrEqual,
                "=" => ConditionOperator.Equal,
                "<>" => ConditionOperator.NotEqual,
                _ => ConditionOperator.None,
            };
            if (op == ConditionOperator.None || section.HasCondition)
                return false;
            // The number to compare with: blanks may stand before it, what follows it is passed over, and where
            // there is none it is zero.
            var number = content.AsSpan(length).TrimStart(' ');
            var end = 0;
            if (end < number.Length && number[end] == '-')
                end++;
            var digits = 0;
            while (end < number.Length && (char.IsAsciiDigit(number[end]) || number[end] == notation.Decimal))
            {
                if (char.IsAsciiDigit(number[end]))
                    digits++;
                end++;
            }
            if (digits > 0 && end + 1 < number.Length && number[end] is 'E' or 'e')
            {
                var exponent = end + 1;
                if (number[exponent] is '+' or '-')
                    exponent++;
                if (exponent < number.Length && char.IsAsciiDigit(number[exponent]))
                {
                    while (exponent < number.Length && char.IsAsciiDigit(number[exponent]))
                        exponent++;
                    end = exponent;
                }
            }
            var operand = 0.0;
            if (digits > 0 && !double.TryParse(number[..end].ToString().Replace(notation.Decimal, '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out operand))
                operand = 0;
            (section.Operator, section.Operand) = (op, operand);
            return true;
        }
        var color = 0;
        for (var i = 0; i < notation.Colors.Length; i++)
        {
            if (content.Equals(notation.Colors[i], StringComparison.OrdinalIgnoreCase))
                color = i + 1;
        }
        var numbered = false;
        if (color == 0 && content.StartsWith(notation.ColorWord, StringComparison.OrdinalIgnoreCase)
                       && int.TryParse(content.AsSpan(notation.ColorWord.Length).Trim(' '), NumberStyles.None, CultureInfo.InvariantCulture, out var number2)
                       && number2 is >= 1 and <= 56)
            (color, numbered) = (number2, true);
        if (color != 0)
        {
            if (section.Color != 0)
                return false;
            (section.Color, section.ColorNumbered) = (color, numbered);
            return true;
        }
        // How numbers are spelled in East Asian languages.
        if (content.Length == 6 && content.StartsWith("DBNum", StringComparison.OrdinalIgnoreCase) && content[5] is >= '1' and <= '4')
        {
            // Once in a section (measured).
            if (section.Spelling != 0)
                return false;
            section.Spelling = content[5] - '0';
            tokens.Add(new FormatToken { Kind = TokenKind.Literal, Text = "", Raw = "[DBNum" + content[5] + "]" });
            return true;
        }
        return false;
    }

    /// <summary>
    /// Takes the language of a tag: a number in hexadecimal, or a name as newer files write it, which may have the digits
    /// and the calendar behind a comma ("ar-SA,206" is 2060401, ",D00" D000000; of a longer number the last four digits
    /// count; measured). The number of a tag that was a name; null for a tag that was a number already or a name the
    /// engine does not know.
    /// </summary>
    static uint? Language(string tag, FormatSection section)
    {
        if (tag.Equals("x-sysdate", StringComparison.OrdinalIgnoreCase))
        {
            section.SystemDate = true;
            return 0xF800;
        }
        if (tag.Equals("x-systime", StringComparison.OrdinalIgnoreCase))
        {
            section.SystemTime = true;
            return 0xF400;
        }
        if (uint.TryParse(tag, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var number))
        {
            if (number == 0xF800)
                section.SystemDate = true;
            else if (number == 0xF400)
                section.SystemTime = true;
            else
                Take(number);
            return null;
        }
        // The form of dates in which the first year of an era has its own sign; what follows the comma there does nothing.
        if (tag.StartsWith("ja-JP-x-gannen", StringComparison.OrdinalIgnoreCase))
        {
            (section.Language, section.FirstYearNamed) = (0x411, true);
            return null;
        }
        var comma = tag.IndexOf(',');
        var language = LanguageDates.Number(comma < 0 ? tag : tag[..comma]);
        if (comma >= 0 && tag.Length - comma is > 1 and <= 9 && uint.TryParse(tag.AsSpan(comma + 1), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var upper) && (comma == 0 || language != 0))
            number = (upper & 0xFFFF) << 16 | (uint)language;
        else
            number = (uint)language;
        Take(number);
        return number == 0 ? null : number;

        void Take(uint number)
        {
            section.Language = (int)(number & 0xFFFF);
            (section.Calendar, section.Digits) = ((int)(number >> 16 & 0x7F), (int)(number >> 24));
        }
    }

    /// <summary>Says what a section is and prepares it for showing values; false for a section Excel does not take.</summary>
    static bool Finish(FormatSection section, List<FormatToken> tokens, Notation notation)
    {
        var (hasAt, hasGeneral, hasDate, hasDigit, hasExponent) = (false, false, false, false, false);
        foreach (var token in tokens)
        {
            hasAt |= token.Kind == TokenKind.At;
            hasGeneral |= token.Kind == TokenKind.General;
            hasDate |= token.IsDate;
            hasDigit |= token.IsDigit;
            hasExponent |= token.Kind == TokenKind.Exponent;
        }
        // A section that is nothing but a color or a condition shows numbers as General does.
        if (tokens.Count == 0 && (section.Color != 0 || section.HasCondition))
        {
            tokens.Add(new FormatToken { Kind = TokenKind.General, Raw = notation.General });
            hasGeneral = true;
        }
        if (section.SystemDate || section.SystemTime)
        {
            // The system's long date or its time, whatever else the section says.
            section.Kind = SectionKind.Date;
            if (!hasDate || hasAt || hasGeneral || hasDigit || hasExponent || !FinishDate(section, tokens, notation))
                section.Tokens = tokens.ToArray();
            return true;
        }
        if (hasAt || hasGeneral)
        {
            if (hasAt && hasGeneral || hasDigit || hasDate || hasExponent || tokens.Count(t => t.Kind == TokenKind.General) > 1)
                return false;
            section.Kind = hasAt ? SectionKind.Text : SectionKind.General;
            for (var i = 0; i < tokens.Count; i++)
            {
                if (tokens[i].Kind is TokenKind.Point or TokenKind.Comma or TokenKind.Slash or TokenKind.Percent)
                    tokens[i] = tokens[i] with { Kind = TokenKind.Literal, Text = tokens[i].Raw };
            }
            section.Tokens = tokens.ToArray();
            return true;
        }
        if (hasDate)
        {
            if (hasExponent)
                return false;
            section.Kind = SectionKind.Date;
            return FinishDate(section, tokens, notation);
        }
        section.Kind = SectionKind.Number;
        return FinishNumber(section, tokens, notation);
    }

    static bool FinishDate(FormatSection section, List<FormatToken> tokens, Notation notation)
    {
        // Is an m a month or minutes? After hours it is minutes, however far; before seconds with nothing but literals
        // between, too; and after seconds unless minutes stood before them.
        var (afterHour, afterSecond, minutesBefore) = (false, false, false);
        for (var i = 0; i < tokens.Count; i++)
        {
            var token = tokens[i];
            switch (token.Kind)
            {
                case TokenKind.Hour or TokenKind.ElapsedHours:
                    afterHour = true;
                    break;
                case TokenKind.Minute or TokenKind.ElapsedMinutes:
                    (afterHour, minutesBefore) = (false, true);
                    break;
                case TokenKind.Second or TokenKind.ElapsedSeconds:
                    afterSecond = !minutesBefore;
                    break;
                case TokenKind.MonthOrMinute:
                    var minutes = false;
                    if (token.Count <= 2)
                    {
                        if (afterHour || afterSecond)
                            minutes = true;
                        else
                        {
                            var next = i + 1;
                            while (next < tokens.Count && !tokens[next].IsDate)
                                next++;
                            // Seconds counted on are no seconds here (measured: "mm [ss]" is "MM [ss]" in German).
                            minutes = next < tokens.Count && tokens[next].Kind == TokenKind.Second;
                        }
                    }
                    if (minutes)
                        (afterHour, afterSecond, minutesBefore) = (false, false, true);
                    tokens[i] = token with { Kind = minutes ? TokenKind.Minute : TokenKind.Month };
                    break;
            }
        }
        var result = new List<FormatToken>(tokens.Count);
        var (elapsed, others) = (0, 0);
        for (var i = 0; i < tokens.Count; i++)
        {
            var token = tokens[i];
            // Before the first piece of a date a decimal point or a slash belongs to a number, and Excel refuses the
            // mix; a thousands separator there is just its character.
            if (elapsed + others == 0)
            {
                if (token.Kind is TokenKind.Point or TokenKind.Slash)
                    return false;
                if (token.Kind == TokenKind.Comma)
                {
                    result.Add(token with { Kind = TokenKind.Literal, Text = token.Raw });
                    continue;
                }
            }
            switch (token.Kind)
            {
                case TokenKind.Point:
                    var zeros = 0;
                    while (i + 1 + zeros < tokens.Count && tokens[i + 1 + zeros].Kind == TokenKind.Zero)
                        zeros++;
                    if (zeros > 0)
                    {
                        // A second's fraction: three digits at most, and zeros only.
                        if (zeros > 3 || i + 1 + zeros < tokens.Count && tokens[i + 1 + zeros].IsDigit)
                            return false;
                        result.Add(new FormatToken { Kind = TokenKind.SubSecond, Count = zeros, Raw = token.Raw + new string('0', zeros) });
                        section.SubSeconds = Math.Max(section.SubSeconds, zeros);
                        i += zeros;
                        others++;
                        break;
                    }
                    result.Add(Separator(token, tokens, result, i, notation));
                    break;
                case TokenKind.Comma or TokenKind.Slash:
                    result.Add(Separator(token, tokens, result, i, notation));
                    break;
                case TokenKind.Literal when token.Raw.Length == 1 && (token.Raw[0] == ':' || elapsed + others > 0 && (token.Raw[0] == notation.DateSeparator || token.Raw[0] == notation.TimeSeparator)):
                    result.Add(Separator(token, tokens, result, i, notation));
                    break;
                case TokenKind.Zero or TokenKind.Hash or TokenKind.Question:
                    return false;
                case TokenKind.Percent:
                    result.Add(token with { Kind = TokenKind.Literal, Text = "%" });
                    break;
                default:
                    if (token.Kind is TokenKind.ElapsedHours or TokenKind.ElapsedMinutes or TokenKind.ElapsedSeconds)
                        elapsed++;
                    else if (token.IsDate)
                        others++;
                    section.TwelveHours |= token.Kind == TokenKind.AmPm;
                    result.Add(token);
                    break;
            }
        }
        // One count of time beyond its unit at most, and none with the half of the day.
        if (elapsed > 1 || elapsed == 1 && section.TwelveHours || elapsed == 1 && !Elapse(result, ref others))
            return false;
        section.Hijri = result.Find(t => t.Kind == TokenKind.CalendarSwitch || t.Raw.StartsWith("[$", StringComparison.Ordinal)).Raw is "B2";
        section.HasElapsed = elapsed == 1;
        section.ElapsedOnly = elapsed == 1 && others == 0;
        section.Tokens = result.ToArray();
        return true;
    }

    /// <summary>
    /// Which times count on beyond their unit, given the one in brackets. Times of its unit or a larger one may not
    /// stand before it (measured: "h [m]" and "s [s]" are refused). Behind it the largest unit counts on, in brackets or
    /// not: "[h] h" shows 2:03:04 as "2 2", and "[mm] h" counts the hours on and shows the minutes within the hour.
    /// </summary>
    static bool Elapse(List<FormatToken> tokens, ref int others)
    {
        var at = tokens.FindIndex(t => t.Kind is TokenKind.ElapsedHours or TokenKind.ElapsedMinutes or TokenKind.ElapsedSeconds);
        var unit = Unit(tokens[at].Kind);
        var largest = unit;
        for (var i = 0; i < tokens.Count; i++)
        {
            if (i < at && Unit(tokens[i].Kind) >= unit)
                return false;
            if (i > at)
                largest = Math.Max(largest, Unit(tokens[i].Kind));
        }
        if (largest > unit)
        {
            tokens[at] = tokens[at] with { Kind = unit == 3 ? TokenKind.Hour : unit == 2 ? TokenKind.Minute : TokenKind.Second };
            others++;
        }
        for (var i = at + 1; i < tokens.Count; i++)
        {
            if (Unit(tokens[i].Kind) == largest && tokens[i].Kind is TokenKind.Hour or TokenKind.Minute or TokenKind.Second)
            {
                tokens[i] = tokens[i] with { Kind = largest == 3 ? TokenKind.ElapsedHours : largest == 2 ? TokenKind.ElapsedMinutes : TokenKind.ElapsedSeconds };
                others--;
            }
        }
        return true;

        static int Unit(TokenKind kind) => kind switch
        {
            TokenKind.Hour or TokenKind.ElapsedHours => 3,
            TokenKind.Minute or TokenKind.ElapsedMinutes => 2,
            TokenKind.Second or TokenKind.ElapsedSeconds => 1,
            _ => 0,
        };
    }

    /// <summary>
    /// A sign of a date code that may stand for one of the separators: a colon, and between two parts of a time the
    /// notation's own sign for it, is the time separator, the notation's sign for the date separator is that one, and any
    /// other shows as it is.
    /// </summary>
    static FormatToken Separator(FormatToken token, List<FormatToken> tokens, List<FormatToken> before, int i, Notation notation)
    {
        var sign = token.Raw[0];
        if (sign == ':' || sign == notation.TimeSeparator && before.Count > 0 && IsTime(before[^1].Kind) && i + 1 < tokens.Count && IsTime(tokens[i + 1].Kind))
            return token with { Kind = TokenKind.TimeSeparator };
        return sign == notation.DateSeparator ? token with { Kind = TokenKind.DateSeparator } : token with { Kind = TokenKind.Literal, Text = token.Raw };

        static bool IsTime(TokenKind kind) => kind is TokenKind.Hour or TokenKind.Minute or TokenKind.Second or TokenKind.ElapsedHours or TokenKind.ElapsedMinutes or TokenKind.ElapsedSeconds;
    }

    static bool FinishNumber(FormatSection section, List<FormatToken> tokens, Notation notation)
    {
        var (point, exponent, slash, exponentPoint) = (-1, -1, -1, -1);
        var colon = false;
        for (var i = 0; i < tokens.Count; i++)
        {
            // A colon belongs to times: places for digits behind one are refused.
            if (colon && tokens[i].IsDigit)
                return false;
            switch (tokens[i].Kind)
            {
                case TokenKind.Point when point < 0 && exponent < 0:
                    point = i;
                    break;
                case TokenKind.Point when exponent >= 0 && exponentPoint < 0:
                    exponentPoint = i;
                    break;
                case TokenKind.Exponent when exponent < 0:
                    exponent = i;
                    break;
                case TokenKind.Exponent:
                    return false;
                case TokenKind.Slash when slash < 0:
                    slash = i;
                    break;
                case TokenKind.Slash:
                    // One fraction at most.
                    return false;
                case TokenKind.Literal when tokens[i].Raw == ":":
                    colon = true;
                    break;
            }
            section.HasDigits |= tokens[i].IsDigit;
        }
        if (section.HasDigits && tokens.Exists(t => t.Kind == TokenKind.CalendarSwitch))
            return false;
        // A fraction has no decimals and no exponent.
        if (slash >= 0 && (point >= 0 || exponent >= 0))
            return false;
        if (exponent >= 0)
        {
            // An exponent has digits before it and behind it.
            if (!tokens.Take(exponent).Any(t => t.IsDigit) || !tokens.Skip(exponent + 1).Any(t => t.IsDigit))
                return false;
            section.Scientific = true;
        }
        var (numeratorFrom, denominatorTo) = (-1, -1);
        if (slash >= 0)
        {
            // A fraction: the digits right before the slash are the numerator, and behind it come digits or a
            // denominator written out; literals, blanks and texts may stand between them and the slash (measured:
            // "# ?=/=?" shows 3/4 as " 3=/=4", "#_#/#" 3.75 as "15 /4"). The digits before the numerator are the whole
            // number's, with whatever stands between them ("#\:? ?/?" shows 23.75 as "2:3 3/4").
            var numeratorTo = slash;
            while (numeratorTo > 0 && !tokens[numeratorTo - 1].IsDigit)
                numeratorTo--;
            numeratorFrom = numeratorTo;
            while (numeratorFrom > 0 && tokens[numeratorFrom - 1].IsDigit)
                numeratorFrom--;
            var denominatorFrom = slash + 1;
            while (denominatorFrom < tokens.Count && !tokens[denominatorFrom].IsDigit && !IsWrittenDigit(tokens[denominatorFrom]))
                denominatorFrom++;
            denominatorTo = denominatorFrom;
            // Zeros before a digit written out belong to a denominator the code names (measured: "# ?/08" shows 3/4
            // as " 6/0 ").
            var zeros = 0;
            while (denominatorTo + zeros < tokens.Count && tokens[denominatorTo + zeros].Kind == TokenKind.Zero)
                zeros++;
            if (denominatorTo + zeros < tokens.Count && IsWrittenDigit(tokens[denominatorTo + zeros]))
            {
                var value = 0L;
                while (denominatorTo < tokens.Count && (IsWrittenDigit(tokens[denominatorTo]) || tokens[denominatorTo].Kind == TokenKind.Zero))
                {
                    value = value * 10 + (tokens[denominatorTo].Kind == TokenKind.Zero ? 0 : tokens[denominatorTo].Text![0] - '0');
                    tokens[denominatorTo] = tokens[denominatorTo] with { Role = TokenRole.FixedDenominator, Count = denominatorTo - denominatorFrom };
                    denominatorTo++;
                    if (value > 99999)
                        return false;
                }
                section.FixedDenominator = (int)value;
                (section.FixedLength, section.FixedZeros) = (denominatorTo - denominatorFrom, zeros);
            }
            else
            {
                while (denominatorTo < tokens.Count && tokens[denominatorTo].IsDigit)
                    denominatorTo++;
            }
            if (numeratorFrom == numeratorTo || denominatorTo == denominatorFrom)
                return false;
            section.Fraction = true;
            var lastInteger = numeratorFrom - 1;
            while (lastInteger >= 0 && !tokens[lastInteger].IsDigit)
                lastInteger--;
            // A comma alone does not part a whole number from the numerator (measured: "0,0/0" is refused).
            if (lastInteger >= 0 && tokens[lastInteger + 1].Kind == TokenKind.Comma && lastInteger + 2 == numeratorFrom)
                return false;
            section.JointFrom = lastInteger >= 0 ? lastInteger + 1 : numeratorFrom;
            section.NumeratorFrom = numeratorFrom;
            section.DenominatorTo = denominatorTo;
            section.TrailingTo = denominatorTo;
            for (var i = denominatorTo; i < tokens.Count; i++)
            {
                if (tokens[i].IsDigit)
                {
                    section.TrailingTo = i + 1;
                    section.TrailingBlanks |= tokens[i].Kind == TokenKind.Question;
                }
            }
            section.LastIntegerKind = lastInteger >= 0 ? tokens[lastInteger].Kind : TokenKind.Hash;
            section.FirstNumeratorKind = tokens[numeratorFrom].Kind;
            section.FractionBlanks = section.LastIntegerKind == TokenKind.Question;
            for (var i = numeratorFrom; i < denominatorTo; i++)
            {
                section.NumeratorZero |= i < numeratorTo && tokens[i].Kind == TokenKind.Zero;
                section.NumeratorQuestion |= i < numeratorTo && tokens[i].Kind == TokenKind.Question;
                section.FractionBlanks |= tokens[i].Kind == TokenKind.Question;
            }
        }
        section.HasPoint = point >= 0;

        // What each digit is a digit of, and its place among those of its part.
        for (var i = 0; i < tokens.Count; i++)
        {
            var token = tokens[i];
            if (token.Kind == TokenKind.Point && i != point)
                tokens[i] = token with { Role = TokenRole.ExtraPoint };
            if (token.Kind == TokenKind.Percent && !section.Scientific)
                section.Percents++;
            if (!token.IsDigit || token.Role == TokenRole.FixedDenominator)
                continue;
            if (section.Fraction)
            {
                if (i < numeratorFrom)
                    tokens[i] = token with { Role = TokenRole.Integer, Count = section.IntegerDigits++ };
                else if (i < slash)
                    tokens[i] = token with { Role = TokenRole.Numerator, Count = section.NumeratorDigits++ };
                else if (i < denominatorTo)
                    tokens[i] = token with { Role = TokenRole.Denominator, Count = section.DenominatorDigits++ };
                else
                    tokens[i] = token with { Role = TokenRole.Trailing };
            }
            else if (exponentPoint >= 0 && i > exponentPoint)
                tokens[i] = token with { Role = TokenRole.ExponentDecimal };
            else if (exponent >= 0 && i > exponent)
                tokens[i] = token with { Role = TokenRole.ExponentDigit, Count = section.ExponentDigits++ };
            else if (point >= 0 && i > point)
                tokens[i] = token with { Role = TokenRole.Decimal, Count = section.DecimalDigits++ };
            else
                tokens[i] = token with { Role = TokenRole.Integer, Count = section.IntegerDigits++ };
        }

        // Commas: between digits of the whole part they group thousands, right behind the last digit each divides by a
        // thousand, and so they do right behind the point where no decimals follow (measured: "0,.." shows 1234567 as
        // "1,", "0,.0" 1.1 as "1,1"); without a digit or the point before them a run of them is one comma ("..0" shows
        // 1.1 as ".1" in the user's notation, ",,0" ",1" in a file's). An exponent leaves the number as it is ("0.E+0"
        // shows 12345.6789 as "1E+4"); between its digits a notation whose separator is the date's too refuses them,
        // where another passes over them (measured: German "0E+0.0" is refused, American "0.0E+0,0" shows 41000.75 as
        // "4,1E+04").
        for (var i = 0; i < tokens.Count; i++)
        {
            if (tokens[i].Kind != TokenKind.Comma)
                continue;
            var last = i;
            while (last + 1 < tokens.Count && tokens[last + 1].Kind == TokenKind.Comma)
                last++;
            var before = i > 0 && tokens[i - 1].IsDigit ? tokens[i - 1].Role : i > 0 && i - 1 == point ? TokenRole.Decimal : TokenRole.None;
            var after = last + 1 < tokens.Count && tokens[last + 1].IsDigit ? tokens[last + 1].Role : TokenRole.None;
            TokenRole role;
            if (before == TokenRole.None)
                role = TokenRole.None;
            else if (before == TokenRole.Integer && after == TokenRole.Integer)
            {
                role = TokenRole.Grouping;
                section.Grouping = true;
            }
            else if (before == TokenRole.ExponentDigit && after == TokenRole.ExponentDigit && notation.Group == notation.DateSeparator)
                return false;
            else if (before is TokenRole.Integer or TokenRole.Decimal && after == TokenRole.None && !section.Fraction && !section.Scientific
                     && !tokens.Skip(last + 1).Any(t => t.IsDigit && t.Role == before))
                role = TokenRole.Scaling;
            else
                role = TokenRole.Dropped;
            for (var k = i; k <= last; k++)
            {
                tokens[k] = role == TokenRole.None ? tokens[k] with { Kind = TokenKind.Literal, Text = k == i ? tokens[k].Raw : "" } : tokens[k] with { Role = role };
                if (role == TokenRole.Scaling)
                    section.Scaling++;
            }
            i = last;
        }
        section.Tokens = tokens.ToArray();
        return true;
    }

    /// <summary>A digit other than zero written as it is: it begins a denominator the code names (?/8).</summary>
    static bool IsWrittenDigit(in FormatToken token) => token is { Kind: TokenKind.Literal, Text: [>= '1' and <= '9'], Raw.Length: 1 };
}
