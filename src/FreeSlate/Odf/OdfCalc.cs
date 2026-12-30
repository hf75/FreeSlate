using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Docx;
using static FreeSlate.Docx.FieldFormula;

namespace FreeSlate.Odf;

/// <summary>
/// The formulas OpenOffice and its successors calculate in the cells of a text's tables and in its fields ("ooow:sum &lt;A1:B2&gt;|10"), and Word's
/// for them ("=SUM(A1:B2;10)"): the standard leaves their notation to the program, this is the one files have (measured with LibreOffice Writer).
/// Comparisons, AND, OR and ROUND stand there between their arguments and bind as close as "*"; a fraction is written with the author's
/// decimal separator, which this reads either way.
/// </summary>
static partial class OdfCalc
{
    /// <summary>A formula's terms; null where it is none or says what Word has no word for.</summary>
    /// <param name="named">The bookmark that stands round a table of the text by the table's name; null where the text has none.</param>
    public static Term? Read(string? formula, Func<string, string?> named)
    {
        if (formula == null)
            return null;
        var at = formula.IndexOf(':', StringComparison.Ordinal);
        if (at > 0 && formula[..at] is not ("ooow" or "oooc" or "of"))
            return null;
        var reader = new Reader(at > 0 ? formula[(at + 1)..] : formula, named);
        return reader.Whole();
    }

    /// <summary>The tables of the text a formula names.</summary>
    public static IEnumerable<string> Tables(string formula) => Cell().Matches(formula).Where(m => m.Groups[1].Success).Select(m => m.Groups[1].Value).Distinct();

    sealed class Reader(string text, Func<string, string?> named)
    {
        int at, parts;
        bool wrong;

        void Blank()
        {
            while (at < text.Length && char.IsWhiteSpace(text[at]))
                at++;
        }

        Term Fail()
        {
            wrong = true;
            return new Literal(default);
        }

        public Term? Whole()
        {
            var term = Sum();
            Blank();
            return wrong || at < text.Length ? null : term;
        }

        /// <summary>The sign or word between two terms that stands next, if it is one of these; the reader stands behind it then.</summary>
        string? Sign(params ReadOnlySpan<(string Said, string Means)> signs)
        {
            var start = at;
            Blank();
            foreach (var (said, means) in signs)
            {
                if (string.Compare(text, at, said, 0, said.Length, StringComparison.OrdinalIgnoreCase) != 0)
                    continue;
                var end = at + said.Length;
                if (char.IsLetter(said[0]) && end < text.Length && (char.IsLetterOrDigit(text[end]) || text[end] == '_'))
                    continue;
                at = end;
                return means;
            }
            at = start;
            return null;
        }

        Term Sum()
        {
            var left = Product();
            while (!wrong && Sign(("+", "+"), ("-", "-")) is { } sign)
                left = new Pair(sign, left, Product());
            return left;
        }

        Term Product()
        {
            var left = Power();
            while (!wrong)
            {
                switch (Sign(("*", "*"), ("MUL", "*"), ("/", "/"), ("DIV", "/"), ("==", "="), ("EQ", "="), ("!=", "<>"), ("NEQ", "<>"), ("<=", "<="), ("LEQ", "<="), (">=", ">="), ("GEQ", ">="),
                    ("AND", "AND"), ("OR", "OR"), ("ROUND", "ROUND"), ("L", "<"), ("G", ">")) ?? Less())
                {
                    case null:
                        return left;
                    case ("AND" or "OR" or "ROUND") and var function:
                        left = new Call(function, [left, Power()]);
                        break;
                    case var sign:
                        left = new Pair(sign, left, Power());
                        break;
                }
            }
            return left;
        }

        /// <summary>"&lt;" and "&gt;" between two terms, where the first does not begin a cell.</summary>
        string? Less()
        {
            var start = at;
            Blank();
            if (at < text.Length && text[at] is '<' or '>' && CellAt(text, at) == null)
                return text[at++].ToString();
            at = start;
            return null;
        }

        Term Power()
        {
            if (!GoesOn(++parts))
                return Fail();
            if (Sign(("-", "-")) != null)
                return new Negated(Power());
            var left = Single();
            return !wrong && Sign(("POW", "^"), ("^", "^")) != null ? new Pair("^", left, Power()) : left;
        }

        Term Single()
        {
            Blank();
            if (at >= text.Length || !GoesOn(++parts))
                return Fail();
            if (CellAt(text, at) is { } cells)
            {
                at += cells.Length;
                var table = cells.Groups[1].Success ? named(cells.Groups[1].Value) : null;
                if (cells.Groups[1].Success && table == null)
                    return Fail();
                var area = new Area(table, cells.Groups[2].Value.ToUpperInvariant() + (cells.Groups[3].Success ? ":" + cells.Groups[3].Value.ToUpperInvariant() : ""));
                return area.Table != null || cells.Groups[3].Success ? new Call("SUM", [area]) : area;
            }
            if (Figure().Match(text, at) is { Success: true } figure)
            {
                at += figure.Length;
                var digits = figure.Value.Replace(',', '.');
                var places = digits.IndexOf('.') is >= 0 and var point ? digits.Length - point - 1 : 0;
                var value = double.Parse(digits, NumberStyles.Float, CultureInfo.InvariantCulture);
                return Sign(("%", "%"), ("PHD", "%")) != null ? new Literal(new Amount(value / 100, places + 2)) : new Literal(new Amount(value, places));
            }
            if (text[at] == '(')
            {
                at++;
                var inner = Sum();
                if (Sign(("|", "|")) != null)
                {
                    var several = new List<Term> { inner };
                    do
                        several.Add(Sum());
                    while (!wrong && Sign(("|", "|")) != null);
                    inner = new Call("SUM", several);
                }
                return Sign((")", ")")) != null ? inner : Fail();
            }
            if (Sign(("NOT", "NOT"), ("!", "NOT")) != null)
                return new Call("NOT", [Single()]);
            if (Sign(("TRUE", "1"), ("FALSE", "0")) is { } truth)
                return new Literal(new Amount(truth == "1" ? 1 : 0));
            if (Sign(("SQRT", "")) != null)
                return new Pair("^", Single(), new Pair("/", new Literal(new Amount(1)), new Literal(new Amount(2))));
            if (Sign(("SUM", "SUM"), ("MEAN", "AVERAGE"), ("AVERAGE", "AVERAGE"), ("MIN", "MIN"), ("MAX", "MAX"), ("PRODUCT", "PRODUCT"), ("COUNT", "COUNT"), ("ABS", "ABS"), ("SIGN", "SIGN")) is not { } name)
                return Fail();
            Blank();
            var arguments = new List<Term>();
            var closed = at < text.Length && text[at] == '(';
            if (closed)
                at++;
            do
                arguments.Add(closed ? Sum() : Single());
            while (!wrong && Sign(("|", "|")) != null);
            if (closed && Sign((")", ")")) == null)
                return Fail();
            // An area is a sum by itself, and the cells it names where a function asks for them.
            return name is "ABS" or "SIGN" && arguments.Count != 1 ? Fail() : new Call(name, [.. arguments.Select(a => a is Call { Function: "SUM", Arguments: [Area area] } ? area : a)]);
        }
    }

    [GeneratedRegex(@"<(?:([^<>]+)\.)?([A-Za-z]{1,2}[0-9]{1,5})(?::(?:[^<>:]+\.)?([A-Za-z]{1,2}[0-9]{1,5}))?>")]
    private static partial Regex Cell();

    [GeneratedRegex(@"\G<(?:([^<>]+)\.)?([A-Za-z]{1,2}[0-9]{1,5})(?::(?:[^<>:]+\.)?([A-Za-z]{1,2}[0-9]{1,5}))?>")]
    private static partial Regex Here();

    /// <summary>The cells named at a place of a formula, if it names any there.</summary>
    static Match? CellAt(string text, int at) => Here().Match(text, at) is { Success: true } found ? found : null;

    [GeneratedRegex(@"\G[0-9]+(?:[.,][0-9]+)?")]
    private static partial Regex Figure();

    // Word's words for it.

    /// <summary>How close a term's own sign binds in Word: 0 compared, 1 added, 2 multiplied, 3 a power, 4 the sign of a number, 5 a whole.</summary>
    static int Closeness(Term term) => term switch
    {
        Pair { Sign: "+" or "-" } => 1,
        Pair { Sign: "*" or "/" } => 2,
        Pair { Sign: "^" } => 3,
        Pair => 0,
        Negated => 4,
        _ => 5,
    };

    /// <summary>A formula as Word writes it, without its "=": figures and the signs between arguments as the regional settings have them.</summary>
    public static string Word(Term term, CultureInfo culture)
    {
        string Within(Term inner, int least) => Closeness(inner) < least ? "(" + Word(inner, culture) + ")" : Word(inner, culture);
        var parts = culture.NumberFormat.NumberDecimalSeparator == "," ? ";" : ",";
        switch (term)
        {
            case Literal literal:
                return Math.Round(literal.Value.Value, 15).ToString("0.###############", CultureInfo.InvariantCulture).Replace(".", culture.NumberFormat.NumberDecimalSeparator, StringComparison.Ordinal);
            case Area area:
                return area.Table != null ? area.Table + " " + area.Cells : area.Cells;
            case Name name:
                return name.Text;
            case Negated negated:
                return "-" + Within(negated.Of, 4);
            case Pair pair:
                var own = Closeness(pair);
                // Of a power the right one is closer already; of all others the left one.
                return Within(pair.Left, pair.Sign == "^" ? 4 : own) + pair.Sign + Within(pair.Right, pair.Sign == "^" ? 3 : own + 1);
            case Call call:
                return call.Function + "(" + string.Join(parts, call.Arguments.Select(a => Word(a, culture))) + ")";
            default:
                return "";
        }
    }

    // And back.

    /// <summary>A formula of Word's in the notation of these files; null where they have no word for a part of it.</summary>
    /// <param name="cells">The names of the cells an area stands for ("A1:A3", "A1&gt;|&lt;C1"); null where there are none.</param>
    public static string? Write(Term term, Func<Area, string?> cells)
    {
        var known = true;
        string None()
        {
            known = false;
            return "";
        }
        // Everything made of parts stands in parentheses: the signs bind otherwise there.
        string Whole(Term t) => t is Literal { Value.Value: >= 0 } or Area ? Said(t) : "(" + Said(t) + ")";
        string Cells(Area area) => cells(area) is { } names ? "<" + names + ">" : None();
        // A fraction as one: the decimal separator these files have is their author's.
        string Number(Amount amount)
        {
            var value = Math.Abs(amount.Value);
            var places = 0;
            while (places < 12 && Math.Abs(value - Math.Round(value)) > 1e-9 * Math.Max(1, value))
            {
                value *= 10;
                places++;
            }
            var digits = Math.Round(value).ToString("0", CultureInfo.InvariantCulture);
            var figure = places == 0 ? digits : "(" + digits + "/1" + new string('0', places) + ")";
            return amount.Value < 0 ? "-" + figure : figure;
        }
        string Said(Term t)
        {
            switch (t)
            {
                case Literal literal:
                    return Number(literal.Value);
                case Area area:
                    return Cells(area);
                case Negated negated:
                    return "-" + Whole(negated.Of);
                case Pair pair:
                    var sign = pair.Sign switch { "^" => " pow ", "=" => " eq ", "<>" => " neq ", "<" => " l ", "<=" => " leq ", ">" => " g ", ">=" => " geq ", var usual => usual };
                    // Sums and products one after the other need none.
                    var left = pair.Left is Pair inner && (pair.Sign is "+" or "-" ? inner.Sign is "+" or "-" or "*" or "/" : pair.Sign is "*" or "/" && inner.Sign is "*" or "/") ? Said(pair.Left) : Whole(pair.Left);
                    return left + sign + (pair.Sign is "+" or "-" && pair.Right is Pair { Sign: "*" or "/" } ? Said(pair.Right) : Whole(pair.Right));
                case Call { Function: "AND" or "OR" or "ROUND", Arguments: [var first, var second] } both:
                    return Whole(first) + " " + both.Function.ToLowerInvariant() + " " + Whole(second);
                case Call { Function: "NOT", Arguments: [var not] }:
                    return "not " + Whole(not);
                case Call { Function: "SUM" or "AVERAGE" or "MIN" or "MAX" or "PRODUCT" or "COUNT" or "ABS" or "SIGN" } call:
                    var name = call.Function == "AVERAGE" ? "mean" : call.Function.ToLowerInvariant();
                    return name + "(" + string.Join('|', call.Arguments.Select(Said)) + ")";
                default:
                    return None();
            }
        }
        var written = Said(term);
        return known ? "ooow:" + written : null;
    }

    // How results look.

    /// <summary>The picture Word shows a number in as a data style does (\# "#,##0.00 €"); null for a style that is none of a plain number, and for the usual one.</summary>
    public static string? Picture(XElement? style, CultureInfo culture)
    {
        if (style == null || style.Name.Namespace != OdfNs.Number || style.Name.LocalName is not ("number-style" or "currency-style" or "percentage-style") || style.Elements(OdfNs.Style + "map").Any())
            return null;
        var text = new StringBuilder();
        var said = false;
        foreach (var part in style.Elements())
        {
            if (part.Name == OdfNs.Number + "number")
            {
                // The usual format says no places: as many as there are.
                if ((string?)part.Attribute(OdfNs.Number + "decimal-places") is not { } places || part.Attribute(OdfNs.Number + "display-factor") != null)
                    return null;
                var least = Math.Clamp(OdfUnits.Whole((string?)part.Attribute(OdfNs.Number + "min-integer-digits")) ?? 1, 0, 15);
                var whole = new string('0', least);
                if ((string?)part.Attribute(OdfNs.Number + "grouping") == "true")
                {
                    whole = whole.PadLeft(4, '#');
                    for (var i = whole.Length - 3; i > 0; i -= 3)
                        whole = whole.Insert(i, culture.NumberFormat.NumberGroupSeparator);
                }
                else if (least == 0)
                    whole = "#";
                text.Append(whole);
                if (OdfUnits.Whole(places) is > 0 and <= 15 and var count)
                    text.Append(culture.NumberFormat.NumberDecimalSeparator).Append('0', count);
                said = true;
            }
            else if (part.Name == OdfNs.Number + "text" || part.Name == OdfNs.Number + "currency-symbol")
            {
                // Letters and signs with a meaning of their own stand in single quotes.
                foreach (var run in Letters().Matches(part.Value).Select(m => m.Value))
                    text.Append(run.Any(c => char.IsLetterOrDigit(c) || c is '#' or '+' or ';' or '.' or ',' or '\\' or '"') ? "'" + run.Replace("\"", "", StringComparison.Ordinal).Replace("'", "", StringComparison.Ordinal) + "'" : run.Replace("'", "", StringComparison.Ordinal));
            }
            else if (part.Name.Namespace == OdfNs.Number)
                return null;
        }
        return said ? text.ToString() : null;
    }

    [GeneratedRegex(@"[\p{L}\p{N}#+;.,\\""]+|[^\p{L}\p{N}#+;.,\\""]+")]
    private static partial Regex Letters();

    /// <summary>The data style in which a number shows as this text; null where none does.</summary>
    /// <param name="share">Whether it is one of shares, which show a hundred times their number.</param>
    public static XElement? Look(string shown, double number, CultureInfo culture, out bool share)
    {
        share = false;
        var (point, group) = (culture.NumberFormat.NumberDecimalSeparator, culture.NumberFormat.NumberGroupSeparator);
        var first = shown.AsSpan().IndexOfAnyInRange('0', '9');
        if (first < 0)
            return null;
        var last = shown.AsSpan().LastIndexOfAnyInRange('0', '9');
        if (point.Length > 0 && shown[..first].EndsWith(point, StringComparison.Ordinal))
            first -= point.Length;
        var (before, figure, behind) = (shown[..first], shown[first..(last + 1)], shown[(last + 1)..]);
        if (Plain(figure, culture) is not { } value)
            return null;
        if (before.StartsWith('-'))
            (before, value) = (before[1..], -value);
        if ((before + behind).AsSpan().ContainsAny("-−()+"))
            return null;
        var at = point.Length > 0 ? figure.IndexOf(point, StringComparison.Ordinal) : -1;
        var (places, whole) = (at < 0 ? 0 : figure.Length - at - point.Length, at < 0 ? figure : figure[..at]);
        var grouped = group.Length > 0 && whole.Contains(group, StringComparison.Ordinal);
        bool Shows(double shows) => Math.Abs(shows) < 1e15 && Math.Abs((double)Math.Round((decimal)shows, Math.Min(places, 15), MidpointRounding.AwayFromZero) - value) < 1e-9 * Math.Max(1, Math.Abs(value));
        share = !Shows(number) && behind.TrimStart().StartsWith('%') && Shows(number * 100);
        // What is grouped is so throughout; noughts before the first figure are as many as there have to be.
        if (!share && !Shows(number) || Math.Abs(value).ToString((grouped ? "N" : "F") + places.ToString(CultureInfo.InvariantCulture), culture) is var usual && usual != figure && (grouped || !figure.StartsWith('0') || figure.TrimStart('0') != usual.TrimStart('0')))
            return null;
        XElement? Words(string text) => text.Length > 0 ? new XElement(OdfNs.Number + "text", text) : null;
        var spoken = culture.Name.Split('-');
        return new XElement(OdfNs.Number + (share ? "percentage-style" : "number-style"), new XAttribute(OdfNs.Number + "language", spoken[0].Length > 0 ? spoken[0] : "en"),
            spoken is [_, .., { Length: 2 } country] ? new XAttribute(OdfNs.Number + "country", country) : spoken[0].Length == 0 ? new XAttribute(OdfNs.Number + "country", "US") : null, Words(before),
            new XElement(OdfNs.Number + "number", new XAttribute(OdfNs.Number + "decimal-places", places), new XAttribute(OdfNs.Number + "min-decimal-places", places),
                new XAttribute(OdfNs.Number + "min-integer-digits", grouped ? 1 : Math.Max(whole.StartsWith('0') ? whole.Length : 1, whole.Length == 0 ? 0 : 1)), grouped ? new XAttribute(OdfNs.Number + "grouping", "true") : null), Words(behind));
    }

    /// <summary>A figure without a sign ("1.234,50"); null for any other text.</summary>
    public static double? Plain(string figure, CultureInfo culture)
    {
        var (point, group) = (culture.NumberFormat.NumberDecimalSeparator, culture.NumberFormat.NumberGroupSeparator);
        var at = point.Length > 0 ? figure.IndexOf(point, StringComparison.Ordinal) : -1;
        var whole = at < 0 ? figure : figure[..at];
        if (group.Length > 0 && whole.Contains(group, StringComparison.Ordinal))
        {
            var groups = whole.Split(group);
            if (groups[0].Length is < 1 or > 3 || groups.Skip(1).Any(g => g.Length != 3))
                return null;
            whole = string.Concat(groups);
        }
        var bare = at < 0 ? whole : whole + "." + figure[(at + point.Length)..];
        return bare.Length > 0 && bare.All(c => char.IsAsciiDigit(c) || c == '.') && double.TryParse(bare, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var value) ? value : null;
    }

    /// <summary>A number as attributes hold it.</summary>
    public static string Text(double value) => value.ToString("R", CultureInfo.InvariantCulture);
}
