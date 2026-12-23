using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Formats;

/// <summary>
/// Writes a format code that was read in one notation in another: the separators, the letters of days, months and
/// years, the words for General and the colors change, and a letter that shows as it is gets a backslash where the
/// other notation would read it as something else.
/// </summary>
static class FormatTranslator
{
    /// <param name="filed">Every sign that shows as it is gets a backslash, as Excel writes codes into files.</param>
    public static string Write(FormatSection[] sections, Notation from, Notation to, bool filed = false)
    {
        var code = new StringBuilder();
        for (var s = 0; s < sections.Length; s++)
        {
            var section = sections[s];
            if (s > 0)
                code.Append(';');
            if (section.Color != 0)
                code.Append('[').Append(section.ColorNumbered ? to.ColorWord + section.Color.ToString(CultureInfo.InvariantCulture) : to.Colors[section.Color - 1]).Append(']');
            if (section.HasCondition)
            {
                code.Append('[').Append(section.Operator switch
                {
                    ConditionOperator.Less => "<",
                    ConditionOperator.LessOrEqual => "<=",
                    ConditionOperator.Greater => ">",
                    ConditionOperator.GreaterOrEqual => ">=",
                    ConditionOperator.Equal => "=",
                    _ => "<>",
                }).Append(section.Operand.ToString("R", CultureInfo.InvariantCulture).Replace('.', to.Decimal)).Append(']');
            }
            var date = section.Kind == SectionKind.Date;
            var begun = false;
            for (var t = 0; t < section.Tokens.Length; t++)
            {
                ref readonly var token = ref section.Tokens[t];
                switch (token.Kind)
                {
                    case TokenKind.Literal:
                        // A file's currency sign that is the user's stands without quotes in the user's notation.
                        if (ReferenceEquals(from, Notation.File) && to.Currency.Length > 0 && token.Text == to.Currency && token.Raw.Length > 0 && token.Raw[0] == '"')
                            code.Append(to.Currency);
                        else if (token.Raw.Length > 0 && token.Raw[0] is '"' or '[')
                            code.Append(token.Raw);
                        else if (filed && token.Raw is "\\$")
                            code.Append(token.Raw);
                        else if (ReferenceEquals(to, Notation.File) && !ReferenceEquals(from, Notation.File) && token.Text == "$")
                        {
                            // A dollar sign that is no currency sign, as Excel writes it into files: a file's dollar sign
                            // without a backslash is the currency sign to CELL (measured).
                            code.Append("\\$");
                        }
                        else
                            Literal(code, token.Text!, to, date, begun, filed, to.BlankGroups && !date && Counts(section, t, to));
                        break;
                    case TokenKind.Currency:
                        // Files have the sign itself, between quotes.
                        if (to.Currency.Length > 0)
                            code.Append(to.Currency);
                        else
                            code.Append('"').Append(from.Currency).Append('"');
                        break;
                    case TokenKind.Point:
                        code.Append(to.Decimal);
                        break;
                    case TokenKind.Comma:
                        code.Append(to.Group);
                        break;
                    case TokenKind.SubSecond:
                        code.Append(to.Decimal).Append('0', token.Count);
                        break;
                    case TokenKind.DateSeparator:
                        code.Append(to.DateBetween);
                        break;
                    case TokenKind.TimeSeparator:
                        code.Append(to.TimeSeparator);
                        break;
                    case TokenKind.ElapsedHours when from.Hour != to.Hour:
                        code.Append('[').Append(to.Hour, token.Count).Append(']');
                        break;
                    case TokenKind.ElapsedMinutes when from.Minute != to.Minute:
                        code.Append('[').Append(to.Minute, token.Count).Append(']');
                        break;
                    case TokenKind.ElapsedSeconds when from.Second != to.Second:
                        code.Append('[').Append(to.Second, token.Count).Append(']');
                        break;
                    case TokenKind.General:
                        code.Append(to.General);
                        break;
                    case TokenKind.Year:
                        code.Append(Letter(to.Year, to), token.Count <= 2 ? 2 : 4);
                        break;
                    case TokenKind.Month or TokenKind.MonthOrMinute:
                        code.Append(Letter(to.Month, to), token.Count > 5 ? 4 : token.Count);
                        break;
                    case TokenKind.Buddhist:
                        code.Append('b', token.Count <= 2 ? 2 : 4);
                        break;
                    case TokenKind.Era:
                        code.Append('g', token.Count);
                        break;
                    case TokenKind.AmPm:
                        code.Append(token.Raw.Length == 5 && char.IsAscii(token.Raw[0]) ? "AM/PM" : token.Raw);
                        break;
                    // The letter of the days in East Asia (aaa, aaaa) is taken over where the notation has no other use for it.
                    case TokenKind.Day when token.Raw[0] is not ('a' or 'A') || to.IsDateLetter('a'):
                        code.Append(Letter(to.Day, to), Math.Min(token.Count, 4));
                        break;
                    case TokenKind.Hour:
                        code.Append(to.Hour, Math.Min(token.Count, 2));
                        break;
                    case TokenKind.Minute:
                        code.Append(to.Minute, Math.Min(token.Count, 2));
                        break;
                    case TokenKind.Second:
                        code.Append(to.Second, Math.Min(token.Count, 2));
                        break;
                    default:
                        code.Append(token.Raw);
                        break;
                }
                begun |= token.IsDate;
            }
        }
        return code.ToString();
    }

    /// <summary>The letter of a day, month or year as the notation writes it: capital where capital and small letters differ in meaning.</summary>
    static char Letter(char letter, Notation notation) => notation.MonthIsUpper ? char.ToUpperInvariant(letter) : letter;

    /// <summary>
    /// Whether a blank that shows as one would count for the separator of thousands where it stands (see <see
    /// cref="FormatLexer"/>): right behind a place for a digit, and before the section's end, another place or a text in quotes.
    /// </summary>
    static bool Counts(FormatSection section, int at, Notation to)
    {
        if (at == 0 || !section.Tokens[at - 1].IsDigit)
            return false;
        for (var next = at + 1; next < section.Tokens.Length; next++)
        {
            ref readonly var token = ref section.Tokens[next];
            if (token.Kind == TokenKind.Literal && token.Text == " ")
                continue;
            return token.IsDigit || token.Raw.Length > 0 && token.Raw[0] == '"' && token.Text != to.Currency;
        }
        return true;
    }

    /// <summary>A character that shows as it is, with a backslash where the notation would read it as something else.</summary>
    /// <param name="counts">A blank would be read as the separator of thousands here.</param>
    static void Literal(StringBuilder code, string text, Notation to, bool date, bool begun, bool filed, bool counts)
    {
        foreach (var c in text)
        {
            if (NeedsEscape(c, to, date, begun) || counts && c == ' ' || filed && c is not ('$' or '²' or '³') && !(date && c == ':') && !(char.IsAsciiDigit(c) && Denominator(code)))
                code.Append('\\');
            code.Append(c);
        }
    }

    /// <summary>Whether a digit written next is one of a fraction's given denominator (# ?/16).</summary>
    static bool Denominator(StringBuilder code)
    {
        var at = code.Length - 1;
        while (at > 0 && char.IsAsciiDigit(code[at]) && code[at - 1] != '\\')
            at--;
        return at > 0 && code[at] == '/' && code[at - 1] != '\\';
    }

    /// <param name="date">The character stands in a section of a date.</param>
    /// <param name="begun">A piece of the date stands before it.</param>
    static bool NeedsEscape(char c, Notation notation, bool date, bool begun)
    {
        if (char.IsAsciiLetter(c))
            return notation.IsDateLetter(c) || char.ToLowerInvariant(c) is 'e' or 'g' or 'b' or 'n' or 'a' or 'r';
        if (c > 0x7F && char.IsLetter(c))
            return notation.IsDateLetter(c) || char.ToLowerInvariant(c) == char.ToLowerInvariant(notation.General[0]);
        // Within a date a point and a comma are written as they are, as Excel writes them: a point between the pieces
        // of a German date reads as the date separator then, which shows as a point.
        if (date && c is '.' or ',')
            return !begun && c == notation.Decimal;
        if (date && c == '/')
            return !begun || notation.DateSeparator == '/';
        // A sign other than the point that the notation has between the parts of a date (the hyphen in Dutch).
        if (date && c == notation.DateSeparator)
            return begun;
        if (date && c == ':')
            return notation.TimeSeparator != ':';
        return c is '0' or '#' or '?' or '%' or '/' or '@' or '*' or '_' or '\\' or '"' or '[' or ']' or ';' || c == ':' && !date
               || c == notation.Decimal || c == notation.Group || notation.Currency.Length == 1 && c == notation.Currency[0];
    }
}
