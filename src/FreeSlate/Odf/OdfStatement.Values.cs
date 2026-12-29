using System.Globalization;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

// What the expressions of a statement come to. Values are nothing, texts, decimal numbers (whole ones too), doubles, logical values, days and moments, times and bytes.
sealed partial class OdfStatement
{
    /// <summary>A text as a value of another type, as the databases take it from a statement; nothing where it is none.</summary>
    static object? Converted(string text, DatabaseType type)
    {
        text = text.Trim();
        switch (type)
        {
            case DatabaseType.Date or DatabaseType.Moment:
                if (!DateTime.TryParse(text.Length > 27 ? text[..27] : text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var moment))
                    return null;
                return type == DatabaseType.Date ? moment.Date : moment;
            case DatabaseType.Time:
                return TimeSpan.TryParse(text.Length > 16 ? text[..16] : text, CultureInfo.InvariantCulture, out var time) ? time : DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var both) ? both.TimeOfDay : null;
            case DatabaseType.Whole or DatabaseType.Decimal or DatabaseType.Real:
                if (type != DatabaseType.Real && decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
                    return number;
                return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var real) ? real : null;
            case DatabaseType.Logical:
                return text.ToUpperInvariant() switch { "TRUE" or "1" => true, "FALSE" or "0" => false, _ => null };
            default:
                return text;
        }
    }

    /// <summary>A number with so many digits after its point, zeros if it has fewer.</summary>
    public static decimal Scaled(decimal number, int digits)
    {
        if (number.Scale >= digits)
            return number;
        try
        {
            return number + new decimal(0, 0, 0, false, (byte)Math.Min(28, digits));
        }
        catch (OverflowException)
        {
            return number;
        }
    }

    static double ToDouble(object number) => number is decimal value ? (double)value : (double)number;

    /// <summary>The type two values have together.</summary>
    static DatabaseType Wider(DatabaseType one, DatabaseType other)
    {
        static int Rank(DatabaseType type) => type switch { DatabaseType.Whole => 1, DatabaseType.Decimal => 2, DatabaseType.Real => 3, _ => 0 };
        return one == other ? one : Rank(one) > 0 && Rank(other) > 0 ? Rank(one) > Rank(other) ? one : other
            : one is DatabaseType.Date or DatabaseType.Moment && other is DatabaseType.Date or DatabaseType.Moment ? DatabaseType.Moment : DatabaseType.Text;
    }

    sealed partial class Worker
    {
        // ------------------------------------------------ columns and types

        /// <summary>The column a name means: of the statement itself, else of one around it.</summary>
        (int Depth, int Index, DatabaseColumn Column)? Found(Named name, Scope scope)
        {
            if (!ReferenceEquals(name.Head, scope.Head))
            {
                var (depth, index) = (0, -1);
                for (var anywhere = 0; anywhere < 2 && index < 0; anywhere++)
                {
                    depth = 0;
                    for (var at = scope; at != null && (index = at.Head.Find(name, anywhere == 1)) < 0; at = at.Outer)
                        depth++;
                }
                if (index < 0)
                    return null;
                (name.Head, name.Depth, name.Index) = (scope.Head, depth, index);
            }
            var of = scope;
            for (var i = 0; i < name.Depth; i++)
                of = of.Outer!;
            lowest = Math.Min(lowest, of.Level);
            return (name.Depth, name.Index, of.Head.Columns[name.Index].Column);
        }

        /// <summary>What the values of an expression are.</summary>
        (DatabaseType Type, int Digits, int Length, string Kind) Described(Node? node, Scope scope)
        {
            static (DatabaseType, int, int, string) Plain(DatabaseType type, int digits = 0) => (type, digits, 0, "");
            switch (node)
            {
                case Constant constant:
                    return Plain(constant.Type, constant.Digits);
                case Named name:
                    return Found(name, scope) is var (_, _, column) ? (column.Type, column.Digits, column.Length, column.Kind) : throw new FormatException($"There is no column \"{name.Name}\".");
                case Signed { Sign: "-" } signed:
                    return Described(signed.Of, scope);
                case Pair { Sign: "+" or "-" or "*" or "/" } pair:
                    var (left, right) = (Described(pair.Left, scope), Described(pair.Right, scope));
                    var dated = left.Type is DatabaseType.Date or DatabaseType.Moment or DatabaseType.Time;
                    if (dated && pair.Sign == "-" && right.Type is DatabaseType.Date or DatabaseType.Moment or DatabaseType.Time)
                        return left.Type == DatabaseType.Date && right.Type == DatabaseType.Date ? Plain(DatabaseType.Whole) : Plain(DatabaseType.Decimal, 9);
                    if (dated)
                        return Plain(left.Type);
                    if (right.Type is DatabaseType.Date or DatabaseType.Moment)
                        return Plain(right.Type);
                    if (pair.Sign == "+" && !Fire && (left.Type == DatabaseType.Text || right.Type == DatabaseType.Text))
                        return Plain(DatabaseType.Text);
                    var (one, other) = (left.Type == DatabaseType.Text ? DatabaseType.Decimal : left.Type, right.Type == DatabaseType.Text ? DatabaseType.Decimal : right.Type);
                    if (one == DatabaseType.Real || other == DatabaseType.Real)
                        return Plain(DatabaseType.Real);
                    if (one == DatabaseType.Whole && other == DatabaseType.Whole)
                        return Plain(DatabaseType.Whole);
                    return Plain(DatabaseType.Decimal, pair.Sign == "*" || pair.Sign == "/" && Fire ? left.Digits + right.Digits : Math.Max(left.Digits, right.Digits));
                case Pair { Sign: "||" }:
                    return Plain(DatabaseType.Text);
                case Case cased:
                    return Together([.. cased.Parts.Select(p => p.Then), cased.Else], scope);
                case Cast cast:
                    return (cast.Type, cast.Digits, cast.Length, "");
                case Within { What: "VALUE" } within:
                    return Answer(within.Asked, scope).Columns is [var first, ..] ? (first.Type, first.Digits, first.Length, first.Kind) : Plain(DatabaseType.Text);
                case Call call:
                    return Described(call, scope);
                case Parameter parameter:
                    return Plain(asking.Parameter(parameter.Name) switch { decimal or int or long or short => DatabaseType.Decimal, double or float => DatabaseType.Real, bool => DatabaseType.Logical, DateTime => DatabaseType.Moment, TimeSpan => DatabaseType.Time, _ => DatabaseType.Text });
                default:
                    return Plain(DatabaseType.Logical);
            }
        }

        /// <summary>The type several expressions have together; those that are nothing have no say.</summary>
        (DatabaseType Type, int Digits, int Length, string Kind) Together(IEnumerable<Node?> nodes, Scope scope)
        {
            (DatabaseType Type, int Digits, int Length, string Kind)? result = null;
            foreach (var node in nodes)
            {
                if (node is null or Constant { Value: null })
                    continue;
                var next = Described(node, scope);
                result = result is { } known ? (Wider(known.Type, next.Type), Math.Max(known.Digits, next.Digits), Math.Max(known.Length, next.Length), known.Kind == next.Kind ? known.Kind : "") : next;
            }
            return result ?? (DatabaseType.Text, 0, 0, "");
        }

        bool IgnoresSize(Node node, Scope scope) => node is Named name && !Fire && Found(name, scope) is var (_, _, column) && IgnoresSize(column.Kind);

        // ------------------------------------------------ comparing

        /// <summary>How two values stand to each other: below zero, zero, above; nothing where they can not be compared.</summary>
        public int? Compared(object a, object b, bool ignoring = false)
        {
            switch (a, b)
            {
                case (string one, string other):
                    if (Fire)
                        return Math.Sign(string.CompareOrdinal(one.TrimEnd(' '), other.TrimEnd(' ')));
                    if (ignoring)
                        (one, other) = (one.ToUpperInvariant(), other.ToUpperInvariant());
                    return asking.Dialect == OdfDialect.Hsql ? OdfCollation.Compare(one, other) : Math.Sign(string.CompareOrdinal(one, other));
                case (decimal one, decimal other):
                    return one.CompareTo(other);
                case (decimal or double, decimal or double):
                    return ToDouble(a).CompareTo(ToDouble(b));
                case (bool one, bool other):
                    return one.CompareTo(other);
                case (bool one, decimal or double):
                    return one.CompareTo(ToDouble(b) != 0);
                case (DateTime one, DateTime other):
                    return one.CompareTo(other);
                case (TimeSpan one, TimeSpan other):
                    return one.CompareTo(other);
                case (byte[] one, byte[] other):
                    return Math.Sign(one.AsSpan().SequenceCompareTo(other));
                case (string text, not byte[]):
                    return Converted(text, b switch { DateTime => DatabaseType.Moment, TimeSpan => DatabaseType.Time, bool => DatabaseType.Logical, _ => DatabaseType.Decimal }) is { } made ? Compared(made, b) : null;
                case (DateTime moment, TimeSpan time):
                    return moment.TimeOfDay.CompareTo(time);
                case (not byte[], string) or (decimal or double, bool) or (TimeSpan, DateTime):
                    return -Compared(b, a);
                default:
                    return null;
            }
        }

        static bool? Meets(int? order, string sign) => order is not { } result ? null : sign switch { "=" => result == 0, "<>" => result != 0, "<" => result < 0, ">" => result > 0, "<=" => result <= 0, _ => result >= 0 };

        /// <summary>A value as a condition takes it: yes, no, or neither.</summary>
        public bool? Truth(Node node, Scope scope) => Value(node, scope) switch
        {
            bool logical => logical, decimal number => number != 0, double real => real != 0, string text => Converted(text, DatabaseType.Logical) as bool?, _ => null,
        };

        static object? Not(bool? truth, bool not) => truth is { } known ? known != not : null;

        // ------------------------------------------------ values

        public object? Value(Node node, Scope scope)
        {
            switch (node)
            {
                case Constant constant:
                    return constant.Value;
                case Placing place:
                    return scope.Row[place.Index];
                case Named name:
                    // Texts of a fixed length are filled up with blanks in Firebird.
                    return Bare(name, scope) is var own && Fire && own is string filled && Found(name, scope)!.Value.Column is { Kind: "CHAR", Length: > 0 and < 10_000 and var full } ? filled.PadRight(full) : own;
                case Parameter parameter:
                    return asking.Parameter(parameter.Name) switch
                    {
                        null or DBNull => null, int or long or short or byte or uint or ulong or ushort or sbyte => Convert.ToDecimal(asking.Parameter(parameter.Name), CultureInfo.InvariantCulture), float real => (double)real,
                        DateOnly day => day.ToDateTime(TimeOnly.MinValue), TimeOnly time => time.ToTimeSpan(), var given and (string or decimal or double or bool or DateTime or TimeSpan or byte[]) => given, var other => other.ToString(),
                    };
                case Signed { Sign: "NOT" } signed:
                    return Not(Truth(signed.Of, scope), true);
                case Signed signed:
                    return Number(Value(signed.Of, scope)) switch { decimal number => -number, double real => -real, _ => null };
                case Pair pair:
                    return Paired(pair, scope);
                case Case cased:
                    var of = cased.Of != null ? Value(cased.Of, scope) : null;
                    foreach (var (when, then) in cased.Parts)
                    {
                        if (cased.Of == null ? Truth(when, scope) == true : of != null && Value(when, scope) is { } wanted && Compared(of, wanted) == 0)
                            return Value(then, scope);
                    }
                    return cased.Else != null ? Value(cased.Else, scope) : null;
                case Cast cast:
                    var kept = Value(cast.Of, scope);
                    return Made(kept is DateTime && cast.Type == DatabaseType.Text ? Text(kept, cast.Of, scope) : kept, cast.Type, cast.Length, cast.Digits);
                case Being being:
                    var known = Value(being.Of, scope);
                    if (being.What == "ALIKE")
                        return (known == null ? Value(being.Other!, scope) == null : Value(being.Other!, scope) is { } other && Compared(known, other) == 0) != being.Not;
                    return (being.What == "NULL" ? known == null : Truth(being.Of, scope) == (being.What == "TRUE")) != being.Not;
                case Between between:
                    var (value, from, to) = (Value(between.Of, scope), Value(between.From, scope), Value(between.To, scope));
                    var ignoring = IgnoresSize(between.Of, scope);
                    return Not(Both(value == null || from == null ? null : Meets(Compared(value, from, ignoring), ">="), value == null || to == null ? null : Meets(Compared(value, to, ignoring), "<=")), between.Not);
                case Among among:
                    return Not(Listed(among, scope), among.Not);
                case Like like:
                    return Value(like.Of, scope) is { } text && Value(like.Pattern, scope) is { } pattern
                        ? Matches(Text(text), Text(pattern), like.Escape != null && Value(like.Escape, scope) is string { Length: > 0 } escape ? escape[0] : null, IgnoresSize(like.Of, scope) || IgnoresSize(like.Pattern, scope)) != like.Not : null;
                case Within within:
                    return Inner(within, scope);
                case Call { IsAggregate: true } call:
                    return Aggregated(call, scope);
                case Call call:
                    return Called(call, scope);
                default:
                    throw new FormatException("The statement can not be worked out.");
            }
        }

        /// <summary>The value of a column as its table has it, or of any other expression.</summary>
        object? Bare(Node node, Scope scope)
        {
            if (node is not Named name)
                return Value(node, scope);
            if (Found(name, scope) is not var (depth, index, _))
                throw new FormatException($"There is no column \"{name.Name}\".");
            for (; depth > 0; depth--)
                scope = scope.Outer!;
            return index < scope.Row.Length ? scope.Row[index] : null;
        }

        static bool? Both(bool? a, bool? b) => a == false || b == false ? false : a == null || b == null ? null : true;

        object? Paired(Pair pair, Scope scope)
        {
            if (pair.Sign == "AND")
            {
                var left = Truth(pair.Left, scope);
                return left == false ? false : Both(left, Truth(pair.Right, scope));
            }
            if (pair.Sign == "OR")
            {
                var left = Truth(pair.Left, scope);
                if (left == true)
                    return true;
                var right = Truth(pair.Right, scope);
                return right == true ? true : left == null || right == null ? null : false;
            }
            var (a, b) = (Value(pair.Left, scope), Value(pair.Right, scope));
            if (a == null || b == null)
                return null;
            if (pair.Sign is "=" or "<>" or "<" or ">" or "<=" or ">=")
                return Meets(Compared(a, b, IgnoresSize(pair.Left, scope) || IgnoresSize(pair.Right, scope)), pair.Sign);
            if (pair.Sign == "||" || pair.Sign == "+" && !Fire && (a is string || b is string))
                return Text(a, pair.Left, scope) + Text(b, pair.Right, scope);
            return Worked(pair.Sign, a, b);
        }

        /// <summary>A number of any value; nothing where it is none.</summary>
        static object? Number(object? value) => value switch { decimal or double => value, bool logical => logical ? 1m : 0m, string text => Converted(text, DatabaseType.Decimal), _ => null };

        object? Worked(string sign, object a, object b)
        {
            // Days and numbers of them.
            if (a is DateTime or TimeSpan || b is DateTime or TimeSpan)
            {
                static double Days(object value) => value switch { DateTime moment => (moment - DateTime.UnixEpoch).TotalDays, TimeSpan time => time.TotalDays, _ => Number(value) is { } number ? ToDouble(number) : 0 };
                try
                {
                    return (sign, a, b) switch
                    {
                        ("-", DateTime later, DateTime earlier) => (decimal)(later - earlier).TotalDays,
                        ("-", TimeSpan later, TimeSpan earlier) => (decimal)(later - earlier).TotalSeconds,
                        ("+" or "-", DateTime moment, _) => moment.AddDays(sign == "+" ? Days(b) : -Days(b)),
                        ("+", _, DateTime moment) => moment.AddDays(Days(a)),
                        ("+" or "-", TimeSpan time, _) when Number(b) is { } seconds => time + TimeSpan.FromSeconds(sign == "+" ? ToDouble(seconds) : -ToDouble(seconds)),
                        _ => null,
                    };
                }
                catch (Exception e) when (e is ArgumentOutOfRangeException or OverflowException)
                {
                    return null;
                }
            }
            if (Number(a) is not { } left || Number(b) is not { } right)
                return null;
            if (left is decimal one && right is decimal two)
            {
                try
                {
                    switch (sign)
                    {
                        case "+":
                            return one + two;
                        case "-":
                            return one - two;
                        case "*":
                            return one * two;
                        default:
                            if (two == 0)
                                throw new FormatException("The statement divides by zero.");
                            // As many digits as the one of the two with more of them, halves toward zero; Firebird: as many as both, the rest cut off. Whole numbers stay whole.
                            var digits = Math.Min(28, Fire ? one.Scale + two.Scale : Math.Max(one.Scale, two.Scale));
                            var result = one / two;
                            result = Fire || digits == 0 ? Cut(result, digits) : Halves(result, digits);
                            return Scaled(result, digits);
                    }
                }
                catch (OverflowException)
                {
                    (left, right) = ((double)one, (double)two);
                }
            }
            var (x, y) = (ToDouble(left), ToDouble(right));
            if (Fire && sign == "/" && y == 0)
                throw new FormatException("The statement divides by zero.");
            return sign switch { "+" => x + y, "-" => x - y, "*" => x * y, _ => x / y };
        }

        static decimal Cut(decimal number, int digits) => Math.Round(number, digits, MidpointRounding.ToZero);

        /// <summary>Rounds to so many digits, a half toward zero.</summary>
        static decimal Halves(decimal number, int digits)
        {
            var nearest = Math.Round(number, digits, MidpointRounding.AwayFromZero);
            var cut = Cut(number, digits);
            return nearest != cut && Math.Abs(number - cut) == Math.Abs(nearest - number) ? cut : nearest;
        }

        bool? Listed(Among among, Scope scope)
        {
            if (Value(among.Of, scope) is not { } value)
                return null;
            var (unknown, ignoring) = (false, IgnoresSize(among.Of, scope));
            if (among.Asked != null)
            {
                var rows = Answer(among.Asked, scope).Rows;
                asking.Step(rows.Count);
                foreach (var row in rows)
                {
                    if (row.Count == 0 || row[0] is not { } other)
                        // HSQLDB passes over what is nothing; the standard, and Firebird, do not know then.
                        unknown |= Fire;
                    else if (Compared(value, other, ignoring) == 0)
                        return true;
                }
                return unknown ? null : false;
            }
            foreach (var node in among.List!)
            {
                if (Value(node, scope) is not { } other)
                    unknown = true;
                else if (Compared(value, other, ignoring) == 0)
                    return true;
            }
            return unknown ? null : false;
        }

        object? Inner(Within within, Scope scope)
        {
            var rows = Answer(within.Asked, scope).Rows;
            if (within.What == "EXISTS")
                return rows.Count > 0;
            if (within.What == "VALUE")
                return rows.Count > 1 ? throw new FormatException("A statement in the place of a value gives more than one row.") : rows.Count == 1 && rows[0].Count > 0 ? rows[0][0] : null;
            if (Value(within.Of!, scope) is not { } value)
                return null;
            var (all, unknown) = (within.What == "ALL", false);
            asking.Step(rows.Count);
            foreach (var row in rows)
            {
                var met = row[0] is { } other ? Meets(Compared(value, other), within.Sign) : null;
                if (met == !all)
                    return !all;
                unknown |= met == null;
            }
            return unknown ? null : all;
        }

        /// <summary>Whether a text is as a pattern says: % stands for any letters, _ for one.</summary>
        bool Matches(string text, string pattern, char? escape, bool ignoring)
        {
            if (ignoring)
                (text, pattern) = (text.ToUpperInvariant(), pattern.ToUpperInvariant());
            // The pattern's letters, and which of them are wild.
            var parts = new List<(char Letter, bool Wild)>();
            for (var i = 0; i < pattern.Length; i++)
            {
                if (pattern[i] == escape && i + 1 < pattern.Length)
                    parts.Add((pattern[++i], false));
                else
                    parts.Add((pattern[i], pattern[i] is '%' or '_'));
            }
            var (at, place, star, from) = (0, 0, -1, 0);
            while (at < text.Length)
            {
                if (place < parts.Count && parts[place] is ('%', true))
                    (star, from) = (place++, at);
                else if (place < parts.Count && (parts[place] is ('_', true) || !parts[place].Wild && parts[place].Letter == text[at]))
                    (at, place) = (at + 1, place + 1);
                else if (star >= 0)
                    (place, at) = (star + 1, ++from);
                else
                    return false;
            }
            while (place < parts.Count && parts[place] is ('%', true))
                place++;
            return place == parts.Count;
        }

        /// <summary>A value as a text, as the database writes it.</summary>
        public string Text(object value) => value switch
        {
            string text => text,
            decimal number => number.ToString(CultureInfo.InvariantCulture),
            double real => Fire ? Sixteen(real) : Java(real),
            bool logical => Fire ? logical ? "TRUE" : "FALSE" : logical ? "true" : "false",
            DateTime moment => moment.ToString(moment.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : Fire ? "yyyy-MM-dd HH:mm:ss.ffff" : "yyyy-MM-dd HH:mm:ss.fffffff00", CultureInfo.InvariantCulture),
            TimeSpan time => time.ToString(Fire ? "hh\\:mm\\:ss\\.ffff" : "hh\\:mm\\:ss", CultureInfo.InvariantCulture),
            byte[] bytes => Convert.ToHexStringLower(bytes),
            _ => "",
        };

        /// <summary>The value of an expression as a text: a moment at midnight has its time, a day has none.</summary>
        string Text(object value, Node of, Scope scope) => value is DateTime { TimeOfDay: { Ticks: 0 } } midnight && Described(of, scope).Type == DatabaseType.Moment
            ? midnight.ToString(Fire ? "yyyy-MM-dd HH:mm:ss.ffff" : "yyyy-MM-dd HH:mm:ss.fffffff00", CultureInfo.InvariantCulture) : Text(value);

        /// <summary>A double as Java writes it, which HSQLDB is made in: with a digit behind the point, and from ten million on with a power of ten.</summary>
        static string Java(double real)
        {
            if (!double.IsFinite(real))
                return double.IsNaN(real) ? "NaN" : real > 0 ? "Infinity" : "-Infinity";
            var size = Math.Abs(real);
            if (size == 0 || size is >= 1e-3 and < 1e7)
            {
                var plain = real.ToString("0.0###################", CultureInfo.InvariantCulture);
                return double.Parse(plain, CultureInfo.InvariantCulture) == real ? plain : real.ToString("R", CultureInfo.InvariantCulture);
            }
            var digits = real.ToString("E16", CultureInfo.InvariantCulture);
            var shortest = real.ToString("R", CultureInfo.InvariantCulture);
            var (power, letters) = (int.Parse(digits[(digits.IndexOf('E', StringComparison.Ordinal) + 1)..], CultureInfo.InvariantCulture), string.Concat(shortest.Split('E')[0].Where(char.IsAsciiDigit)).TrimStart('0').TrimEnd('0'));
            return $"{(real < 0 ? "-" : "")}{letters[..1]}.{(letters.Length > 1 ? letters[1..] : "0")}E{power.ToString(CultureInfo.InvariantCulture)}";
        }

        /// <summary>A double as Firebird writes it: with sixteen digits.</summary>
        static string Sixteen(double real)
        {
            var size = Math.Abs(real);
            if (size != 0 && size is < 1e-4 or >= 1e16)
                return real.ToString("0.000000000000000e+00", CultureInfo.InvariantCulture);
            var before = size < 1 ? size == 0 ? 1 : 1 + (int)Math.Floor(Math.Log10(size)) : 1 + (int)Math.Floor(Math.Log10(size));
            return real.ToString("F" + Math.Clamp(16 - before, 0, 20).ToString(CultureInfo.InvariantCulture), CultureInfo.InvariantCulture);
        }

        /// <summary>A value as one of another type.</summary>
        object? Made(object? value, DatabaseType type, int length, int digits)
        {
            if (value == null)
                return null;
            switch (type)
            {
                case DatabaseType.Text:
                    var text = Text(value);
                    return length > 0 && text.Length > length ? text[..length] : text;
                case DatabaseType.Whole:
                    return Number(value) switch
                    {
                        // Firebird rounds, HSQLDB cuts off.
                        decimal number => Fire ? Math.Round(number, MidpointRounding.AwayFromZero) : decimal.Truncate(number),
                        double real when Math.Abs(real) < 1e28 => (decimal)(Fire ? Math.Round(real, MidpointRounding.AwayFromZero) : Math.Truncate(real)),
                        _ => null,
                    };
                case DatabaseType.Decimal:
                    return Number(value) switch
                    {
                        decimal number => length > 0 ? Scaled(Fire ? Math.Round(number, Math.Min(28, digits), MidpointRounding.AwayFromZero) : Halves(number, Math.Min(28, digits)), digits) : number,
                        double real when Math.Abs(real) < 1e28 => length > 0 ? Scaled(Math.Round((decimal)real, Math.Min(28, digits), MidpointRounding.AwayFromZero), digits) : (decimal)real,
                        _ => null,
                    };
                case DatabaseType.Real:
                    return Number(value) is { } known ? ToDouble(known) : null;
                case DatabaseType.Logical:
                    return value switch { bool => value, string said => Converted(said, type), _ => Number(value) is { } counted ? ToDouble(counted) != 0 : null };
                case DatabaseType.Date:
                    return value switch { DateTime moment => moment.Date, string said => Converted(said, type), _ => null };
                case DatabaseType.Moment:
                    return value switch { DateTime => value, string said => Converted(said, type), TimeSpan time => asking.Now.Date + time, _ => null };
                case DatabaseType.Time:
                    return value switch { TimeSpan => value, DateTime moment => moment.TimeOfDay, string said => Converted(said, type), _ => null };
                default:
                    return value as byte[];
            }
        }
    }
}
