using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using FreeSlate.Xlsx;

namespace FreeSlate.Odf;

/// <summary>What an expression of a report is worked out with: the row the report stands at, and what is known of the report.</summary>
sealed class OdfReportState
{
    /// <summary>The value of a field or of one of the report's functions by its name; null for one there is not, too.</summary>
    public required Func<string, object?> Field { get; init; }

    /// <summary>Whether a field or function has another value than in the row before.</summary>
    public Func<string, bool> Changed { get; init; } = _ => true;

    /// <summary>The language numbers and days are written in where they become texts.</summary>
    public required Culture Culture { get; init; }

    public string Title { get; init; } = "";

    /// <summary>The moment the report is made.</summary>
    public DateTime Now { get; init; } = DateTime.Now;
}

/// <summary>
/// An expression of a report, in the notation of OpenFormula ("rpt:[Price] * 2"): the names of fields and of the report's functions stand in
/// brackets, parameters are parted by semicolons. What each means was measured with LibreOffice's report builder, which is a little of its own:
/// a sign binds closer than a power, a field without a value makes all it stands in one, and a day in a sum counts as its number.
/// </summary>
sealed partial class OdfReportFormula
{
    /// <summary>What stands in texts for the number of the page and for that of all pages, until the text is laid out: two characters no text has.</summary>
    public const char PageNumber = '\uFDD0', PageCount = '\uFDD1';

    abstract record Node;
    sealed record Constant(object? Value) : Node;
    sealed record Reference(string Name) : Node;
    sealed record Signed(bool Minus, Node Of) : Node;
    sealed record Percent(Node Of) : Node;
    sealed record Pair(string Sign, Node Left, Node Right) : Node;
    sealed record Call(string Name, List<Node?> Arguments) : Node;
    sealed record Several(List<Node> Values) : Node;

    readonly Node root;

    OdfReportFormula(Node root) => this.root = root;

    /// <summary>Reads an expression: "rpt:..." or "field:[Name]"; null for one that can not be read, whose value is none.</summary>
    public static OdfReportFormula? Parse(string? text)
    {
        if (text == null)
            return null;
        var start = text.StartsWith("field:", StringComparison.Ordinal) ? 6 : text.IndexOf(':', StringComparison.Ordinal) is > 0 and < 12 and var colon && text.AsSpan(0, colon).ContainsAnyExceptInRange('a', 'z') is false ? colon + 1 : 0;
        if (start < text.Length && text[start] == '=')
            start++;
        var reader = new Reader(text, start);
        try
        {
            var node = reader.Expression(0);
            return reader.Over ? new(node) : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>The name of the only field the expression is; null for any other.</summary>
    public string? Field => (root as Reference)?.Name;

    /// <summary>The name in an expression that asks whether a field has changed (HASCHANGED("Region")), as groups have it.</summary>
    public string? Watched => root is Call { Name: "HASCHANGED", Arguments: [{ } asked] } ? asked is Constant { Value: string name } ? name : (asked as Reference)?.Name : null;

    /// <summary>The value for a row: a text, a number (decimal or double), a logical value, a day or time, bytes; null for none.</summary>
    public object? Value(OdfReportState state) => Plain(new Worker(state).Value(root));

    /// <summary>Whether the expression holds: only what is worked out to be true does.</summary>
    public bool Holds(OdfReportState state) => Value(state) is true;

    static object? Plain(object? value) => value is Missing or object?[] ? null : value;

    /// <summary>In place of a value there is none of: one that is missing, or one that can not be worked out.</summary>
    sealed class Missing;

    static readonly Missing Absent = new(), Bad = new();

    // ---------------------------------------------------------------- reading

    sealed class Reader(string text, int at)
    {
        const int Deepest = 200;

        FormatException Refused() => new($"The expression can not be read at {at + 1}.");

        void Pass()
        {
            while (at < text.Length && char.IsWhiteSpace(text[at]))
                at++;
        }

        public bool Over
        {
            get
            {
                Pass();
                return at >= text.Length;
            }
        }

        bool Take(string sign)
        {
            Pass();
            if (string.CompareOrdinal(text, at, sign, 0, sign.Length) != 0)
                return false;
            at += sign.Length;
            return true;
        }

        /// <summary>The signs between two values, those that bind least first.</summary>
        static readonly string[][] Signs = [["<>", "<=", ">=", "=", "<", ">"], ["&"], ["+", "-"], ["*", "/"], ["^"]];

        public Node Expression(int depth) => Joined(0, depth);

        Node Joined(int level, int depth)
        {
            if (level == Signs.Length)
                return One(depth);
            var left = Joined(level + 1, depth);
            for (var count = 0; ; count++)
            {
                if (Array.Find(Signs[level], Take) is not { } sign)
                    return left;
                // A sum of very many parts lies as deep as it has parts.
                if (count > 2000)
                    throw Refused();
                left = new Pair(sign, left, Joined(level + 1, depth));
            }
        }

        Node One(int depth)
        {
            if (depth > Deepest || !RuntimeHelpers.TryEnsureSufficientExecutionStack())
                throw Refused();
            if (Take("-"))
                return new Signed(true, One(depth + 1));
            if (Take("+"))
                return new Signed(false, One(depth + 1));
            var node = Bare(depth);
            while (Take("%"))
                node = new Percent(node);
            return node;
        }

        Node Bare(int depth)
        {
            Pass();
            if (at >= text.Length)
                throw Refused();
            var c = text[at];
            if (Take("("))
            {
                var within = Expression(depth + 1);
                return Take(")") ? within : throw Refused();
            }
            if (Take("{"))
            {
                var values = new List<Node>();
                do
                    values.Add(Expression(depth + 1));
                while (Take(";") || Take("|"));
                return Take("}") ? new Several(values) : throw Refused();
            }
            if (c is '"' or '[')
            {
                var (made, close) = (new StringBuilder(), c == '[' ? ']' : '"');
                for (at++; ; at++)
                {
                    if (at >= text.Length)
                        throw Refused();
                    if (c == '[' && text[at] == '\\' && at + 1 < text.Length)
                        made.Append(text[++at]);
                    else if (text[at] != close)
                        made.Append(text[at]);
                    else if (c == '"' && at + 1 < text.Length && text[at + 1] == '"')
                        made.Append(text[at++]);
                    else
                        break;
                }
                at++;
                return c == '[' ? new Reference(made.ToString()) : new Constant(made.ToString());
            }
            if (char.IsAsciiDigit(c) || c == '.')
            {
                var start = at;
                while (at < text.Length && (char.IsAsciiDigit(text[at]) || text[at] == '.'))
                    at++;
                if (at < text.Length && text[at] is 'e' or 'E')
                {
                    var power = at + 1 < text.Length && text[at + 1] is '+' or '-' ? at + 2 : at + 1;
                    if (power < text.Length && char.IsAsciiDigit(text[power]))
                    {
                        for (at = power; at < text.Length && char.IsAsciiDigit(text[at]);)
                            at++;
                    }
                }
                var written = text.AsSpan(start, at - start);
                return decimal.TryParse(written, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && (number != 0 || written.ContainsAnyInRange('1', '9') is false) ? new Constant(number)
                    : double.TryParse(written, NumberStyles.Float, CultureInfo.InvariantCulture, out var real) && double.IsFinite(real) ? new Constant(real) : throw Refused();
            }
            if (!char.IsLetter(c) && c != '_')
                throw Refused();
            var begun = at;
            while (at < text.Length && (char.IsLetterOrDigit(text[at]) || text[at] is '_' or '.'))
                at++;
            var name = text[begun..at].ToUpperInvariant();
            if (!Take("("))
                throw Refused();
            var arguments = new List<Node?>();
            if (Take(")"))
                return new Call(name, arguments);
            while (true)
            {
                Pass();
                arguments.Add(at < text.Length && text[at] is ';' or ')' ? null : Expression(depth + 1));
                if (Take(")"))
                    return new Call(name, arguments);
                if (!Take(";"))
                    throw Refused();
            }
        }
    }

    // ---------------------------------------------------------------- working out

    /// <summary>The day the numbers of days are counted from.</summary>
    static readonly DateTime FirstDay = new(1899, 12, 30);

    /// <summary>A day as the number of days since the first one, a time as a part of one.</summary>
    public static double Serial(DateTime moment) => (moment - FirstDay).TotalDays;

    static bool IsNumber(object? value) => value is decimal or double or DateTime or TimeSpan;

    static object Bounded(double number) => double.IsFinite(number) ? number : Bad;

    static double Real(object number) => number is decimal exact ? (double)exact : (double)number;

    sealed partial class Worker(OdfReportState state)
    {
        public object? Value(Node node)
        {
            // Formulas come from files: one that uses up the stack would end the program.
            if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
                return Bad;
            switch (node)
            {
                case Constant constant:
                    return constant.Value;
                case Reference field:
                    return state.Field(field.Name);
                case Several several:
                    return several.Values.Select(Value).ToArray();
                case Signed signed:
                    return Number(Value(signed.Of)) switch { null => Absent, decimal exact => signed.Minus ? -exact : exact, double real => signed.Minus ? -real : real, var other => other };
                case Percent percent:
                    return Worked("/", Value(percent.Of), 100m);
                case Pair { Sign: "&" } pair:
                    var (before, after) = (Value(pair.Left), Value(pair.Right));
                    return Text(before, pair.Left is Reference) is { } first && Text(after, pair.Right is Reference) is { } second ? first + second : before is Missing ? before : after is Missing ? after : Absent;
                case Pair { Sign: "+" or "-" or "*" or "/" or "^" } pair:
                    return Worked(pair.Sign, Value(pair.Left), Value(pair.Right));
                case Pair pair:
                    var (left, right) = (Value(pair.Left), Value(pair.Right));
                    if (left is null or Missing || right is null or Missing || IsPage(left) || IsPage(right))
                        return left is Missing ? left : right is Missing ? right : Absent;
                    // What is true is no number, though a number may be true; it comes before those over one all the same (measured).
                    if (left is bool && right is not (bool or string) && pair.Sign is "=" or "<>")
                        return pair.Sign == "<>";
                    var order = Compared(left, right);
                    return pair.Sign switch { "=" => order == 0, "<>" => order != 0, "<" => order < 0, "<=" => order <= 0, ">" => order > 0, _ => order >= 0 };
                default:
                    return Called((Call)node);
            }
        }

        /// <summary>Whether a value holds the number of a page, which nobody knows before the pages are made: no condition can go by it (nor does one in LibreOffice).</summary>
        static bool IsPage(object? value) => value is string text && text.AsSpan().ContainsAny(PageNumber, PageCount);

        /// <summary>A value as a number: a decimal or a double; a text that is none counts nothing. Null and what is missing stay that.</summary>
        public object? Number(object? value) => value switch
        {
            _ when IsPage(value) => Absent,
            null => null, Missing or decimal or double => value, bool logical => logical ? 1m : 0m, DateTime moment => Serial(moment), TimeSpan time => time.TotalDays,
            string text => decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : Day(text) is { } day ? Serial(day) : 0m, _ => Bad,
        };

        public object? Worked(string sign, object? one, object? other)
        {
            var (left, right) = (Number(one), Number(other));
            if (left is null or Missing || right is null or Missing)
                return left is Missing ? left : right is Missing ? right : Absent;
            if (left is string or object?[] || right is string or object?[])
                return Bad;
            if (sign == "/" && Real(right) == 0)
                return Bad;
            if (left is decimal a && right is decimal b && sign != "^")
            {
                try
                {
                    return sign switch { "+" => a + b, "-" => a - b, "*" => a * b, _ => a / b };
                }
                catch (OverflowException)
                {
                    // The number of all sizes takes over.
                }
            }
            var (x, y) = (Real(left), Real(right));
            return Bounded(sign switch { "+" => x + y, "-" => x - y, "*" => x * y, "/" => x / y, _ => Math.Pow(x, y) });
        }

        /// <summary>The order of two values: texts by the numbers of their letters; a number beside a text is one where the text is a number or a day.</summary>
        int Compared(object left, object right)
        {
            if (left is string one && right is string other)
                return string.CompareOrdinal(one, other);
            if (left is string text && right is not string || right is string && left is not string)
            {
                var (said, number) = left is string words ? (words, right) : ((string)right, left);
                if (!decimal.TryParse(said, NumberStyles.Float, CultureInfo.InvariantCulture, out _) && Day(said) == null)
                    return string.CompareOrdinal(Text(left, false), Text(right, false));
            }
            var (x, y) = (Number(left), Number(right));
            return x is decimal exact && y is decimal same ? exact.CompareTo(same) : x is decimal or double && y is decimal or double ? Real(x!).CompareTo(Real(y!)) : -1;
        }

        /// <summary>A value as a text: numbers with the decimal sign of the language and at most nine places, days as its long date; null for none.</summary>
        /// <param name="own">Whether the value is that of a field as it stands.</param>
        public string? Text(object? value, bool own) => value switch
        {
            string text => text, bool logical => own ? logical ? "true" : "false" : logical ? "TRUE" : "FALSE",
            decimal number => Said(number), double real => Said(real),
            DateTime moment => LongDate(moment) + (moment.TimeOfDay == TimeSpan.Zero ? "" : ", " + LongTime(moment.TimeOfDay)), TimeSpan time => LongTime(time),
            _ => null,
        };

        string Said(IFormattable number) => number.ToString("0.#########", CultureInfo.InvariantCulture).Replace('.', state.Culture.DecimalSeparator);

        string LongDate(DateTime day) => OdfReportValues.Shown(day, "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", state.Culture);

        /// <summary>A time as the language writes it with its seconds, "13:45:10" and "1:45:10 PM"; parts of a second are left out.</summary>
        string LongTime(TimeSpan time) => OdfReportValues.Shown(TimeSpan.FromSeconds(Math.Floor(time.TotalSeconds)), "[$-F400]h:mm:ss AM/PM", state.Culture);

        /// <summary>A day of a value: one, the number of one, or a text that writes one, as files do or as the language does.</summary>
        DateTime? Day(object? value)
        {
            switch (value)
            {
                case DateTime moment:
                    return moment;
                case TimeSpan time:
                    return FirstDay + time;
                case decimal or double:
                    return Real(value) is > -657_000 and < 2_958_466 and var days ? FirstDay.AddDays(Math.Floor(days)).AddSeconds(Math.Round((days - Math.Floor(days)) * 86_400)) : null;
                case string { Length: >= 6 and <= 40 } text:
                    var sign = $"'{state.Culture.Words.DateSeparator}'";
                    string[] forms = ["yyyy-MM-dd", "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd HH:mm:ss", state.Culture.DayFirst ? $"d{sign}M{sign}yyyy" : $"M{sign}d{sign}yyyy"];
                    return DateTime.TryParseExact(text.Trim(), forms, CultureInfo.InvariantCulture, DateTimeStyles.None, out var day) ? day : null;
                default:
                    return null;
            }
        }
    }
}
