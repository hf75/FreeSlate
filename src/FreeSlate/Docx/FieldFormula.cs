using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;

namespace FreeSlate.Docx;

/// <summary>
/// The formulas of Word's fields ({ = SUM(ABOVE) \# "#,##0.00" }), read, calculated and shown as Word does when it updates them (measured
/// with Word 365 under German regional settings, with 400 formulas in and out of tables). Numbers, the list separator and the pictures of
/// results are in the notation of the regional settings; a cell or bookmark counts with what the numbers in its text add up to.
/// </summary>
static partial class FieldFormula
{
    // The terms of a formula.

    public abstract record Term;

    public sealed record Literal(Amount Value) : Term;

    /// <summary>Cells of a table: "B2", "A1:B2", "C:C", "2:2" or ABOVE, BELOW, LEFT, RIGHT; of the table round the formula, or of a bookmark's.</summary>
    public sealed record Area(string? Table, string Cells) : Term;

    /// <summary>A bookmark, which counts with the numbers in its text.</summary>
    public sealed record Name(string Text) : Term;

    public sealed record Negated(Term Of) : Term;

    public sealed record Pair(string Sign, Term Left, Term Right) : Term;

    public sealed record Call(string Function, IReadOnlyList<Term> Arguments) : Term;

    /// <summary>
    /// A number and what the numbers it came of looked like, which its result takes over: the most decimal places, separators between
    /// the thousands, a currency, parentheses round those below nought.
    /// </summary>
    public readonly record struct Amount(double Value, int Decimals = 0, bool Grouped = false, bool Money = false, bool Bracketed = false)
    {
        public Amount With(Amount other, double value, int? decimals = null) =>
            new(value, decimals ?? Math.Max(Decimals, other.Decimals), Grouped || other.Grouped, Money || other.Money, Bracketed || other.Bracketed);
    }

    /// <summary>What a formula can look up: the texts of bookmarks, and the cells of the table round it and of those bookmarks stand round.</summary>
    public interface IPlace
    {
        /// <summary>A bookmark's text; null where the document has none of that name.</summary>
        string? Bookmark(string name);

        /// <summary>The table a bookmark stands round, or for null the one the formula stands in; null where there is none.</summary>
        ICells? Table(string? bookmark);

        /// <summary>The row and cell the formula stands in, counted from 0.</summary>
        (int Row, int Cell) At { get; }
    }

    /// <summary>The cells of a table: each row's in their order, however many columns they take.</summary>
    public interface ICells
    {
        int Rows { get; }

        int Count(int row);

        string Text(int row, int cell);

        /// <summary>The cell of a row that stands in the column another cell of the table begins in; -1 where none does.</summary>
        int Across(int row, (int Row, int Cell) other);
    }

    /// <summary>The formula of an instruction, without its "=" and its switches; null for another field's.</summary>
    public static string? Of(string instruction)
    {
        var text = instruction.TrimStart();
        if (!text.StartsWith('='))
            return null;
        var end = text.IndexOf('\\', StringComparison.Ordinal);
        return (end < 0 ? text[1..] : text[1..end]).Trim();
    }

    [GeneratedRegex("""\\([#*])\s*(?:"([^"]*)"|([^\s"\\]\S*))""")]
    private static partial Regex Switches();

    /// <summary>A formula's terms; null where it is none Word can read.</summary>
    public static Term? Read(string formula, CultureInfo culture)
    {
        var reader = new Reader(formula, culture, false);
        var term = reader.Whole();
        return reader.Wrong ? null : term;
    }

    /// <summary>What a formula field shows once it is calculated; null where Word shows an error, and for a field that is no formula.</summary>
    public static string? Result(string instruction, CultureInfo culture, string? language, IPlace place) =>
        Of(instruction) is { } formula && Read(formula, culture) is { } term && Value(term, culture, place) is { } value ? Shown(value, instruction, culture, language) : null;

    // Numbers in texts.

    /// <summary>What the numbers in a text add up to; null where it has none.</summary>
    public static Amount? Sum(string text, CultureInfo culture) => new Reader(text, culture, true).Numbers();

    /// <summary>The most parts a formula may have.</summary>
    const int MostParts = 2000;

    /// <summary>
    /// Whether a formula may go on behind so many parts. One after the other or in brackets, they lie as deep within each other; formulas come from files, and one that uses up the
    /// stack would end the program.
    /// </summary>
    public static bool GoesOn(int parts) => parts <= MostParts && RuntimeHelpers.TryEnsureSufficientExecutionStack();

    /// <summary>Whether a text is one number and nothing else, as ABOVE and the like go on for.</summary>
    static bool Alone(string text, CultureInfo culture)
    {
        text = text.Trim();
        var sign = text.StartsWith('-') || text.StartsWith('+');
        var (digits, money) = (false, culture.NumberFormat.CurrencySymbol);
        var body = (sign ? text[1..].TrimStart() : text).AsSpan();
        if (money.Length > 0 && culture.NumberFormat.CurrencyPositivePattern is 0 or 2 && body.StartsWith(money))
            body = body[money.Length..];
        else if (money.Length > 0 && body.EndsWith(money))
            body = body[..^money.Length];
        else if (body.EndsWith("%"))
            body = body[..^1];
        foreach (var c in body)
        {
            if (char.IsAsciiDigit(c))
                digits = true;
            else if (!culture.NumberFormat.NumberDecimalSeparator.Contains(c) && !culture.NumberFormat.NumberGroupSeparator.Contains(c))
                return false;
        }
        return digits;
    }

    sealed class Reader(string text, CultureInfo culture, bool plain)
    {
        int at, parts;

        public bool Wrong { get; private set; }

        readonly char point = culture.NumberFormat.NumberDecimalSeparator is { Length: > 0 } sign ? sign[0] : '.';
        readonly char group = culture.NumberFormat.NumberGroupSeparator is { Length: > 0 } between ? between[0] : '\0';
        readonly string money = culture.NumberFormat.CurrencySymbol;
        readonly bool before = culture.NumberFormat.CurrencyPositivePattern is 0 or 2;

        char Now => at < text.Length ? text[at] : '\0';

        bool Digit(int place) => place < text.Length && char.IsAsciiDigit(text[place]);

        void Blank()
        {
            while (at < text.Length && char.IsWhiteSpace(text[at]))
                at++;
        }

        Term Fail()
        {
            Wrong = true;
            return new Literal(default);
        }

        public Term Whole()
        {
            var term = Compared();
            Blank();
            return at < text.Length ? Fail() : term;
        }

        /// <summary>The numbers of a text: calculations of figures alone, all else between them passed over.</summary>
        public Amount? Numbers()
        {
            Amount? sum = null;
            while (true)
            {
                Blank();
                if (at >= text.Length)
                    return sum;
                if (char.IsLetter(Now) && !(before && Starts(money)))
                {
                    while (char.IsLetterOrDigit(Now))
                        at++;
                    continue;
                }
                var next = at + 1;
                while (next < text.Length && char.IsWhiteSpace(text[next]))
                    next++;
                var number = char.IsAsciiDigit(Now) || Now == point && Digit(at + 1) || before && Starts(money) || Now is '-' or '(' && (Digit(next) || next < text.Length && (text[next] == point || text[next] is '-' or '('));
                if (!number)
                {
                    // A sign on its own spoils the whole, as does a currency on the wrong side of its figure.
                    if (Now is '+' or '*' or '/' or '^' && Digit(next) || !before && money.Length > 0 && Starts(money))
                        return default(Amount);
                    at++;
                    continue;
                }
                parts = 0;
                var term = Added();
                if (Wrong || Now is ')' or '-' or '+' or '*' or '/' or '^' or '%' || char.ToLowerInvariant(Now) == 'e' && Digit(at + 1) || Value(term, culture, null) is not { } value)
                    return default(Amount);
                sum = sum is { } former ? former.With(value, former.Value + value.Value) : value;
            }
        }

        bool Starts(string word) => word.Length > 0 && string.CompareOrdinal(text, at, word, 0, word.Length) == 0;

        // From the loosest sign to the closest; the sign of a number binds closer than a power's.

        Term Compared()
        {
            var left = Added();
            while (!Wrong)
            {
                Blank();
                var sign = Now switch
                {
                    '=' => "=",
                    '<' when at + 1 < text.Length && text[at + 1] is '=' or '>' => text.Substring(at, 2),
                    '>' when at + 1 < text.Length && text[at + 1] == '=' => ">=",
                    '<' or '>' => Now.ToString(),
                    _ => null,
                };
                if (sign == null)
                    return left;
                at += sign.Length;
                left = new Pair(sign, left, Added());
            }
            return left;
        }

        Term Added()
        {
            var left = Times();
            while (!Wrong)
            {
                var start = at;
                Blank();
                if (Now is not ('+' or '-'))
                {
                    at = start;
                    return left;
                }
                var sign = text[at++].ToString();
                left = new Pair(sign, left, Times());
            }
            return left;
        }

        Term Times()
        {
            var left = Power();
            while (!Wrong)
            {
                var start = at;
                Blank();
                if (Now is not ('*' or '/'))
                {
                    at = start;
                    return left;
                }
                var sign = text[at++].ToString();
                left = new Pair(sign, left, Power());
            }
            return left;
        }

        Term Power()
        {
            var left = Signed();
            var start = at;
            Blank();
            if (Now != '^')
            {
                at = start;
                return left;
            }
            at++;
            return new Pair("^", left, Power());
        }

        Term Signed()
        {
            if (!GoesOn(++parts))
                return Fail();
            Blank();
            if (Now != '-')
                return Single();
            at++;
            return new Negated(Signed());
        }

        Term Single()
        {
            Blank();
            if (Now == '(')
            {
                // A figure alone in parentheses is one below nought, as bookkeepers write it.
                var start = ++at;
                Blank();
                if (Numeral() is { } figure)
                {
                    Blank();
                    if (Now == ')')
                    {
                        at++;
                        return new Literal(figure with { Value = -figure.Value, Bracketed = true });
                    }
                }
                at = start;
                var inner = plain ? Added() : Compared();
                Blank();
                if (Wrong || Now != ')')
                    return Fail();
                at++;
                return inner;
            }
            if (Numeral() is { } number)
                return new Literal(number);
            return !plain && (char.IsLetter(Now) || Now == '_') ? Word() : Fail();
        }

        Amount? Numeral()
        {
            var start = at;
            var paid = before && Starts(money);
            if (paid)
            {
                at += money.Length;
                Blank();
            }
            var digits = new StringBuilder();
            var (grouped, decimals) = (false, 0);
            for (; at < text.Length; at++)
            {
                if (char.IsAsciiDigit(text[at]))
                    digits.Append(text[at]);
                else if (text[at] == group && digits.Length > 0 && Digit(at + 1) && Digit(at + 2) && Digit(at + 3))
                    grouped = true;
                else
                    break;
            }
            if (Now == point && (digits.Length > 0 && (plain || Digit(at + 1)) || Digit(at + 1)))
            {
                at++;
                digits.Append(digits.Length == 0 ? "0." : ".");
                for (; Digit(at); at++, decimals++)
                    digits.Append(text[at]);
            }
            if (digits.Length == 0 || !double.TryParse(digits.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
            {
                at = start;
                return null;
            }
            var end = at;
            Blank();
            if (Now == '%')
            {
                at++;
                (value, decimals) = (value / 100, decimals + 2);
            }
            else if (!paid && !before && Starts(money))
            {
                at += money.Length;
                paid = true;
            }
            else
                at = end;
            return new Amount(value, decimals, grouped, paid);
        }

        /// <summary>A function, a cell or a bookmark.</summary>
        Term Word()
        {
            var start = at;
            while (char.IsLetterOrDigit(Now) || Now == '_')
                at++;
            var word = text[start..at];
            var upper = word.ToUpperInvariant();
            if (upper is "TRUE" or "FALSE")
                return new Literal(new Amount(upper == "TRUE" ? 1 : 0));
            var end = at;
            Blank();
            if (Now != '(' || !Functions.TryGetValue(upper, out var wanted))
            {
                at = end;
                return CellName().IsMatch(word) ? new Area(null, upper) : new Name(word);
            }
            at++;
            var arguments = new List<Term>();
            while (!Wrong)
            {
                arguments.Add(Argument());
                Blank();
                if (Now == ')')
                {
                    at++;
                    return wanted == 0 || arguments.Count == wanted ? new Call(upper, arguments) : Fail();
                }
                if (!Parts(Now))
                    return Fail();
                at++;
            }
            return Fail();
        }

        bool Parts(char sign) => sign == ';' || sign == ',' && point != ',' || culture.TextInfo.ListSeparator is { Length: > 0 } list && sign == list[0];

        /// <summary>An argument: cells too, of the table round the formula or, after a bookmark's name, of the one that stands round.</summary>
        Term Argument()
        {
            Blank();
            if (Cells().Match(text, at) is { Success: true } cells)
            {
                at += cells.Length;
                return new Area(cells.Groups[1] is { Success: true } table ? table.Value : null, cells.Groups[2].Value.Replace(" ", "", StringComparison.Ordinal).ToUpperInvariant());
            }
            return Compared();
        }
    }

    [GeneratedRegex("^[A-Za-z]{1,2}[0-9]{1,5}$")]
    private static partial Regex CellName();

    /// <summary>Several cells, or one of a table that has a name, up to what ends an argument.</summary>
    [GeneratedRegex(@"\G(?:([\p{L}_][\p{L}\p{N}_]*)[ \t]+)?((?:[A-Za-z]{1,2}[0-9]{1,5}(?:[ \t]*:[ \t]*[A-Za-z]{1,2}[0-9]{1,5})?|[A-Za-z]{1,2}[ \t]*:[ \t]*[A-Za-z]{1,2}|[0-9]{1,5}[ \t]*:[ \t]*[0-9]{1,5}|(?i:ABOVE|BELOW|LEFT|RIGHT)))(?=[ \t]*[),;])")]
    private static partial Regex Cells();

    /// <summary>Word's functions, and how many arguments each takes: 0 for any number.</summary>
    static readonly Dictionary<string, int> Functions = new(StringComparer.Ordinal)
    {
        ["ABS"] = 1, ["AND"] = 2, ["AVERAGE"] = 0, ["COUNT"] = 0, ["DEFINED"] = 1, ["IF"] = 3, ["INT"] = 1, ["MAX"] = 0, ["MIN"] = 0, ["MOD"] = 2, ["NOT"] = 1, ["OR"] = 2,
        ["PRODUCT"] = 0, ["ROUND"] = 2, ["SIGN"] = 1, ["SUM"] = 0,
    };

    // What they come to.

    /// <summary>What a formula comes to; null where Word shows an error.</summary>
    /// <param name="place">Where it stands; null for figures alone.</param>
    public static Amount? Value(Term term, CultureInfo culture, IPlace? place)
    {
        if (!GoesOn(0))
            return null;
        Amount? Of(Term t) => Value(t, culture, place);
        static Amount Truth(bool holds) => new(holds ? 1 : 0);
        switch (term)
        {
            case Literal literal:
                return literal.Value;
            case Name name:
                return place?.Bookmark(name.Text) is { } said ? Sum(said, culture) ?? default(Amount) : null;
            case Area area:
                if (Chosen(area, culture, place) is not { } cells)
                    return null;
                // Outside of tables a cell counts nothing.
                return cells.Aggregate(default(Amount), (sum, next) => next is { } value ? sum.With(value, sum.Value + value.Value) : sum);
            case Negated negated:
                return Of(negated.Of) is { } turned ? turned with { Value = -turned.Value } : null;
            case Pair pair:
                if (Of(pair.Left) is not { } a || Of(pair.Right) is not { } b)
                    return null;
                switch (pair.Sign)
                {
                    case "+":
                        return a.With(b, a.Value + b.Value);
                    case "-":
                        return a.With(b, a.Value - b.Value);
                    case "*":
                        return a.With(b, a.Value * b.Value);
                    case "/":
                        return b.Value == 0 ? null : a.With(b, a.Value / b.Value, Math.Max(2, Math.Max(a.Decimals, b.Decimals)));
                    case "^":
                        var power = Math.Pow(a.Value, b.Value);
                        return double.IsFinite(power) ? a.With(b, power, Math.Max(a.Decimals, b.Decimals) is > 0 and var places ? places : 8) : null;
                }
                var (left, right) = (Tidy(a.Value), Tidy(b.Value));
                return Truth(pair.Sign switch { "=" => left == right, "<>" => left != right, "<" => left < right, "<=" => left <= right, ">" => left > right, _ => left >= right });
            case Call { Function: "DEFINED", Arguments: [Name asked] }:
                return place == null ? null : Truth(place.Bookmark(asked.Text) != null);
            case Call { Function: "IF", Arguments: [var condition, var then, var otherwise] }:
                return Of(condition) is { } holds ? Of(holds.Value != 0 ? then : otherwise) : null;
            case Call call:
                var values = new List<Amount>();
                foreach (var argument in call.Arguments)
                {
                    if (argument is Area several)
                    {
                        if (Chosen(several, culture, place) is not { } chosen)
                            return null;
                        values.AddRange(chosen.Where(v => v != null).Select(v => v!.Value));
                    }
                    else if (Of(argument) is { } value)
                        values.Add(value);
                    else
                        return null;
                }
                var all = values.Aggregate(default(Amount), (sum, next) => sum.With(next, 0));
                double First() => values.Count > 0 ? values[0].Value : 0;
                double Second() => values.Count > 1 ? values[1].Value : 0;
                switch (call.Function)
                {
                    case "SUM":
                        return all with { Value = values.Sum(v => v.Value) };
                    case "PRODUCT":
                        return all with { Value = values.Count == 0 ? 0 : values.Aggregate(1.0, (product, next) => product * next.Value) };
                    case "AVERAGE":
                        return all with { Value = values.Count == 0 ? 0 : values.Average(v => v.Value), Decimals = Math.Max(2, all.Decimals) };
                    case "COUNT":
                        return new Amount(values.Count);
                    case "MAX":
                        return all with { Value = values.Select(v => v.Value).DefaultIfEmpty(0).Max() };
                    case "MIN":
                        return all with { Value = values.Select(v => v.Value).DefaultIfEmpty(0).Min() };
                    case "ABS":
                        return all with { Value = Math.Abs(First()) };
                    case "INT":
                        return all with { Value = Math.Truncate(Tidy(First())), Decimals = 0 };
                    case "SIGN":
                        return new Amount(Math.Sign(First()));
                    case "NOT":
                        return Truth(First() == 0);
                    case "AND":
                        return Truth(First() != 0 && Second() != 0);
                    case "OR":
                        return Truth(First() != 0 || Second() != 0);
                    case "MOD":
                        return Second() == 0 ? null : all with { Value = Tidy(First() % Second()) };
                    case "ROUND":
                        var digits = (int)Math.Clamp(Second(), -300, 15);
                        return values[0] with { Value = Rounded(First(), digits), Decimals = Math.Max(0, digits) };
                    case "DEFINED":
                        return Truth(true);
                    default:
                        return null;
                }
            default:
                return null;
        }
    }

    /// <summary>The cells an area names, each with its number (null for one without any); null where it names cells that are not there.</summary>
    static List<Amount?>? Chosen(Area area, CultureInfo culture, IPlace? place) =>
        place?.Table(area.Table) is { } table ? Named(area, culture, place)?.ConvertAll(c => Sum(table.Text(c.Row, c.Cell), culture))
            : place != null && area.Table == null && CellName().IsMatch(area.Cells) ? [] : null;

    /// <summary>The cells an area names, row by row, or from the formula's own on; null where it names cells that are not there.</summary>
    public static List<(int Row, int Cell)>? Named(Area area, CultureInfo culture, IPlace place)
    {
        if (place.Table(area.Table) is not { } table)
            return null;
        var found = new List<(int, int)>();
        void Take(int row, int cell) => found.Add((row, cell));
        // Towards one side: the next cell whatever it holds, then those that hold a number alone, up to the first that does not.
        if (area.Cells is "ABOVE" or "BELOW" or "LEFT" or "RIGHT")
        {
            if (area.Table != null)
                return null;
            var (own, step) = (place.At, area.Cells is "ABOVE" or "LEFT" ? -1 : 1);
            var upright = area.Cells is "ABOVE" or "BELOW";
            for (var k = (upright ? own.Row : own.Cell) + step; k >= 0 && k < (upright ? table.Rows : table.Count(own.Row)); k += step)
            {
                var (row, cell) = upright ? (k, table.Across(k, own)) : (own.Row, k);
                if (cell < 0 || k != (upright ? own.Row : own.Cell) + step && !Alone(table.Text(row, cell), culture))
                    break;
                Take(row, cell);
            }
            return found;
        }
        var ends = area.Cells.Split(':');
        var (from, to) = (Address(ends[0]), Address(ends[^1]));
        if (ends.Length == 1)
        {
            if (from.Row < 0 || from.Column < 0 || from.Row >= table.Rows || from.Column >= table.Count(from.Row))
                return null;
            Take(from.Row, from.Column);
            return found;
        }
        var (top, bottom) = from.Row < 0 || to.Row < 0 ? (0, table.Rows - 1) : (Math.Min(from.Row, to.Row), Math.Max(from.Row, to.Row));
        var (first, last) = from.Column < 0 || to.Column < 0 ? (0, int.MaxValue) : (Math.Min(from.Column, to.Column), Math.Max(from.Column, to.Column));
        if (top >= table.Rows)
            return null;
        for (var row = top; row <= Math.Min(bottom, table.Rows - 1); row++)
        {
            for (var cell = first; cell <= Math.Min(last, table.Count(row) - 1); cell++)
            {
                // What the formula's own cell shows does not count.
                if (area.Table != null || (row, cell) != place.At)
                    Take(row, cell);
            }
        }
        return found;
    }

    /// <summary>The row and column of a cell's name, from 0; -1 for what it does not name.</summary>
    public static (int Row, int Column) Address(string name)
    {
        var column = 0;
        var at = 0;
        for (; at < name.Length && char.IsAsciiLetter(name[at]); at++)
            column = column * 26 + (char.ToUpperInvariant(name[at]) - 'A' + 1);
        return (at < name.Length && int.TryParse(name.AsSpan(at), NumberStyles.None, CultureInfo.InvariantCulture, out var row) ? row - 1 : -1, column - 1);
    }

    /// <summary>A number without the last digits a computer's fractions add.</summary>
    static double Tidy(double value) => Math.Abs(value) < 1e15 ? (double)(decimal)value : value;

    /// <summary>Rounded to places behind the point, or before it where below nought; halves away from nought.</summary>
    static double Rounded(double value, int digits)
    {
        if (!double.IsFinite(value) || Math.Abs(value) >= 1e15)
            return value;
        if (digits >= 0)
            return (double)Math.Round((decimal)value, Math.Min(digits, 28), MidpointRounding.AwayFromZero);
        var step = Math.Pow(10, -digits);
        return step > 1e27 ? 0 : (double)Math.Round((decimal)value / (decimal)step, MidpointRounding.AwayFromZero) * step;
    }

    // How they show.

    /// <summary>A result as the field shows it: in its picture (\#), as words or other numerals (\*), else as the numbers it came of look.</summary>
    static string? Shown(Amount amount, string instruction, CultureInfo culture, string? language)
    {
        string? shown = null;
        foreach (Match said in Switches().Matches(instruction))
        {
            var word = said.Groups[2].Success ? said.Groups[2].Value : said.Groups[3].Value;
            if (said.Groups[1].Value == "#")
                shown = Pictured(amount.Value, word, culture);
            else if (word.Equals("DollarText", StringComparison.OrdinalIgnoreCase))
            {
                var cents = Rounded(Math.Abs(amount.Value), 2);
                if (cents >= int.MaxValue)
                    return null;
                shown = NumberText.Format((int)Math.Truncate(cents), "cardinalText", language).ToLower(culture) + " and " + ((int)Math.Round((cents - Math.Truncate(cents)) * 100)).ToString("00", CultureInfo.InvariantCulture) + "/100";
            }
            else if (NumberText.FieldFormat(word) is { } format)
            {
                var whole = Rounded(amount.Value, 0);
                if (Math.Abs(whole) >= int.MaxValue || whole < 0 && format != "decimal")
                    return null;
                shown = whole == 0 && format is "lowerRoman" or "upperRoman" or "lowerLetter" or "upperLetter" ? " " : NumberText.Format((int)whole, format, language);
                if (format is "cardinalText" or "ordinalText")
                    shown = shown.ToLower(culture);
            }
            else if (shown is { Length: > 0 })
            {
                shown = word.ToUpperInvariant() switch
                {
                    "UPPER" => shown.ToUpper(culture),
                    "LOWER" => shown.ToLower(culture),
                    "FIRSTCAP" => char.ToUpper(shown[0], culture) + shown[1..],
                    "CAPS" => culture.TextInfo.ToTitleCase(shown),
                    _ => shown,
                };
            }
        }
        return shown ?? Usual(amount, culture);
    }

    static string Usual(Amount amount, CultureInfo culture)
    {
        var format = culture.NumberFormat;
        var places = amount.Money ? format.CurrencyDecimalDigits : Math.Min(amount.Decimals, 15);
        // Fourteen digits at most.
        var size = amount.Value == 0 ? 0 : (int)Math.Floor(Math.Log10(Math.Abs(amount.Value))) + 1;
        var value = Rounded(amount.Value, Math.Min(places, 14 - size));
        if (Math.Abs(value) >= 1e15)
        {
            var step = Math.Pow(10, size - 14);
            value = Math.Round(value / step) * step;
        }
        var text = Math.Abs(value).ToString("F" + places.ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
        var (whole, fraction) = text.IndexOf('.') is >= 0 and var at ? (text[..at], text[(at + 1)..]) : (text, "");
        if (!amount.Money)
            fraction = fraction.TrimEnd('0') is { Length: > 0 } kept ? kept : value == 0 && places > 0 ? "0" : "";
        if (amount.Grouped || amount.Money)
            whole = Grouped(whole, format.NumberGroupSeparator);
        var shown = whole + (fraction.Length > 0 ? format.NumberDecimalSeparator + fraction : "");
        if (amount.Money)
            shown = format.CurrencyPositivePattern switch { 0 => format.CurrencySymbol + shown, 1 => shown + format.CurrencySymbol, 2 => format.CurrencySymbol + " " + shown, _ => shown + " " + format.CurrencySymbol };
        return value >= 0 ? shown : amount.Money || amount.Bracketed ? "(" + shown + ")" : "-" + shown;
    }

    static string Grouped(string digits, string separator)
    {
        var text = new StringBuilder();
        for (var i = 0; i < digits.Length; i++)
        {
            if (i > 0 && (digits.Length - i) % 3 == 0)
                text.Append(separator);
            text.Append(digits[i]);
        }
        return text.ToString();
    }

    /// <summary>
    /// A number in a picture (\# "#,##0.00;(#,##0.00)"): 0 for a digit, # for one or a blank, x for the last to be shown towards its side,
    /// signs, words in single quotes and all other letters as they are; up to three pictures, for numbers above, below and at nought.
    /// </summary>
    public static string Pictured(double value, string picture, CultureInfo culture)
    {
        var parts = new List<List<(char Kind, string Text)>> { new() };
        var (point, group) = (culture.NumberFormat.NumberDecimalSeparator, culture.NumberFormat.NumberGroupSeparator);
        for (var i = 0; i < picture.Length; i++)
        {
            var c = picture[i];
            if (c == '\'')
            {
                var end = picture.IndexOf('\'', i + 1);
                parts[^1].Add(('t', end < 0 ? picture[(i + 1)..] : picture[(i + 1)..end]));
                i = end < 0 ? picture.Length : end;
            }
            else if (c == ';')
                parts.Add([]);
            else
                parts[^1].Add((c is '0' or '#' or 'x' or 'X' ? char.ToLowerInvariant(c) : c is '+' or '-' ? c : point.Contains(c) ? '.' : group.Contains(c) ? ',' : 't', c.ToString()));
        }
        var part = value == 0 && parts.Count > 2 ? parts[2] : value < 0 && parts.Count > 1 ? parts[1] : parts[0];
        var signed = !(value < 0 && parts.Count > 1);
        var dot = part.FindIndex(p => p.Kind == '.');
        static bool Place((char Kind, string Text) p) => p.Kind is '0' or '#' or 'x';
        var before = part.Take(dot < 0 ? part.Count : dot).Count(Place);
        var behind = dot < 0 ? 0 : part.Skip(dot).Count(Place);
        // Where the places behind the point are all of the kind that may stay blank, the first shows its digit.
        var least = dot >= 0 && part.Skip(dot).Where(Place).All(p => p.Kind == '#') ? 1 : 0;
        if (before + behind == 0)
            return string.Concat(part.Select(p => p.Kind == '.' ? point : p.Text));
        var rounded = Rounded(Math.Abs(value), Math.Min(behind, 15));
        var text = rounded.ToString("F" + Math.Min(behind, 15).ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
        var (whole, fraction) = text.IndexOf('.') is >= 0 and var split ? (text[..split], text[(split + 1)..].PadRight(behind, '0')) : (text, new string('0', behind));
        whole = whole.TrimStart('0');
        var grouped = part.Take(dot < 0 ? part.Count : dot).Any(p => p.Kind == ',');
        // Digits before the first place stand there too, unless it is an x.
        var free = whole.Length - before;
        var cut = part.FirstOrDefault(Place).Kind == 'x';
        var result = new StringBuilder();
        var (place, digit, negative) = (0, 0, value < 0 && signed && rounded != 0);
        var said = part.Any(p => p.Kind is '+' or '-');
        void Sign()
        {
            if (negative && !said)
                result.Append('-');
            said = true;
        }
        for (var i = 0; i < part.Count; i++)
        {
            var (kind, letters) = part[i];
            if (kind is '+' or '-')
                result.Append(value < 0 && signed || value < 0 && kind == '-' ? '-' : kind == '+' && value > 0 ? '+' : ' ');
            else if (kind == '.')
            {
                Sign();
                result.Append(point);
                place = 0;
            }
            else if (dot >= 0 && i > dot && Place((kind, letters)))
            {
                var left = fraction[place..].TrimEnd('0').Length;
                result.Append(kind == '#' && left == 0 && place >= least ? ' ' : fraction[place]);
                place++;
            }
            else if (Place((kind, letters)))
            {
                var ahead = before - place;
                if (place == 0 && free > 0 && !cut)
                {
                    Sign();
                    for (; digit < free; digit++)
                    {
                        result.Append(whole[digit]);
                        if (grouped && (whole.Length - digit - 1) % 3 == 0 && whole.Length - digit - 1 > 0)
                            result.Append(group);
                    }
                }
                var index = whole.Length - ahead;
                if (index >= 0)
                {
                    Sign();
                    result.Append(whole[index]);
                }
                else if (kind == '0')
                {
                    Sign();
                    result.Append('0');
                }
                else
                    result.Append(' ');
                if (grouped && ahead > 1 && (ahead - 1) % 3 == 0 && (index >= 0 || kind == '0'))
                    result.Append(group);
                place++;
            }
            else if (kind != ',')
                result.Append(letters);
        }
        return result.ToString();
    }
}
