using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Model.Dax;

// Texts: parts of them, looking in them, numbers and dates as texts (measured, tests/corpus/xlsx/questions/dax/22 and 23). Places and lengths count
// UTF-16 units, so that a character beyond the first 65536 is two.
static partial class DaxFunctions
{
    /// <summary>The longest text a function makes.</summary>
    public const int LongestText = 100_000_000;

    static void AddTexts(Dictionary<string, DaxFunction> all)
    {
        all.Plain("LEFT", "s text, [i characters]", DaxType.Text, (a, _) => Part(a, (text, count) => text[..Math.Min(count, text.Length)]));
        all.Plain("RIGHT", "s text, [i characters]", DaxType.Text, (a, _) => Part(a, (text, count) => text[Math.Max(text.Length - count, 0)..]));
        all.Plain("MID", "s text, i start, i characters", DaxType.Text, (a, _) =>
        {
            var (start, count) = (Place(a[1], "MID"), Count(a[2], "MID"));
            var text = a[0].Text;
            return a[0].IsBlank ? default : ModelValue.Of(start > text.Length ? "" : text.Substring(start - 1, Math.Min(count, text.Length - start + 1)));
        });
        all.Plain("LEN", "s text", DaxType.Whole, (a, _) => a[0].IsBlank ? default : ModelValue.Of((long)a[0].Text.Length));
        all.Plain("UPPER", "s text", DaxType.Text, (a, _) => Changed(a[0], text => Each(text, Casing.Upper)));
        all.Plain("LOWER", "s text", DaxType.Text, (a, _) => Changed(a[0], text => Each(text, c => c == 'Σ' ? 'σ' : Casing.Lower(c))));
        all.Plain("TRIM", "s text", DaxType.Text, (a, _) => Changed(a[0], Trimmed));
        all.Plain("REPT", "s text, i times", DaxType.Text, (a, _) =>
        {
            var times = Count(a[1], "REPT");
            if ((long)times * a[0].Text.Length > LongestText)
                throw new DaxException(DaxError.Limit, "The text would be too long.");
            return Changed(a[0], text => new StringBuilder(text.Length * times).Insert(0, text, times).ToString());
        });
        all.Plain("REPLACE", "s old_text, i start, i characters, s new_text", DaxType.Text, (a, _) =>
        {
            var (start, count) = (Place(a[1], "REPLACE"), Count(a[2], "REPLACE"));
            var text = a[0].Text;
            var from = Math.Min(start - 1, text.Length);
            return ModelValue.Of(string.Concat(text.AsSpan(0, from), a[3].Text, text.AsSpan(from + Math.Min(count, text.Length - from))));
        });
        all.Plain("SUBSTITUTE", "s text, s old_text, s new_text, [i instance]", DaxType.Text, (a, run) => a[0].IsBlank ? default : ModelValue.Of(Substituted(a, run.Collation)));
        all.Plain("CONCATENATE", "s text, s other", DaxType.Text, (a, _) => a[0].IsBlank && a[1].IsBlank ? default : ModelValue.Of(a[0].Text + a[1].Text));
        all.Plain("COMBINEVALUES", "s delimiter, s value, s other, ...", DaxType.Text, (a, _) =>
        {
            var text = new StringBuilder();
            for (var i = 1; i < a.Length; i++)
                text.Append(i > 1 ? a[0].Text : "").Append(a[i].Text);
            return ModelValue.Of(text.ToString());
        }, true);
        all.Plain("EXACT", "s text, s other", DaxType.Logical, (a, _) => ModelValue.Of(string.Equals(a[0].Text, a[1].Text, StringComparison.Ordinal)));
        all.Plain("UNICODE", "s text", DaxType.Whole, (a, _) => a[0].Text is { Length: > 0 } text ? ModelValue.Of((long)(char.IsSurrogatePair(text, 0) ? char.ConvertToUtf32(text, 0) : text[0])) : default);
        all.Plain("UNICHAR", "i number", DaxType.Text, (a, _) => a[0].Whole is > 0 and < 0x110000 and not (>= 0xD800 and < 0xE000) and var code
            ? ModelValue.Of(char.ConvertFromUtf32((int)code)) : throw new DaxException(DaxError.Value, "There is no character of this number."), true);

        Find("FIND", false);
        Find("SEARCH", true);
        void Find(string name, bool loose) => all.Special(name, "s find_text, s within_text, [i start], [i not_found]", (b, call) => new FindNode(b, call, loose), leavesOut: true);
        all.Plain("CONTAINSSTRING", "s within_text, s find_text", DaxType.Logical, (a, run) => ModelValue.Of(FindNode.At(a[0].Text, a[1].Text, 0, true, run.Collation) >= 0), true);
        all.Plain("CONTAINSSTRINGEXACT", "s within_text, s find_text", DaxType.Logical, (a, run) => ModelValue.Of(FindNode.At(a[0].Text, a[1].Text, 0, false, run.Collation) >= 0), true);

        all.Plain("FIXED", "d number, [i decimals], [b no_separators]", DaxType.Text, (a, run) =>
        {
            var places = a.Length > 1 ? a[1].Whole : 2;
            if (places > 127)
                throw new DaxException(DaxError.Value, "FIXED writes 127 decimals at the most.");
            var number = ModelValue.Of(Rounded(Finite(a[0].Number), places, Rounding.Nearest));
            var format = (a.Length > 2 && a[2].Logical ? "0" : "#,##0") + (places > 0 ? "." + new string('0', (int)places) : "");
            return ModelValue.Of(DaxFormat.Write(number, format, run.Culture));
        });
        all.Plain("FORMAT", "a value, s format, [s culture]", DaxType.Text, (a, run) => ModelValue.Of(DaxFormat.Write(a[0], a[1].Text, a.Length > 2 && !a[2].IsBlank ? Named(a[2].Text) : run.Culture)), 2);
        all.Plain("VALUE", "s text", DaxType.Decimal, (a, run) => a[0].IsBlank ? default : ModelValue.Of(Conversion.Number(a[0], run)));

        all.Special("TOCSV", "a table, [i rows], [s delimiter], [b headers]", (b, call) => new TableTextNode(b, call, false), true);
        all.Special("TOJSON", "a table, [i rows]", (b, call) => new TableTextNode(b, call, true), true);
    }

    /// <summary>The culture FORMAT is asked for by its name: "fr-CA", "fr".</summary>
    static Culture Named(string name) =>
        Region.Nearest(name) is { } region ? Culture.Get(region.Name) : throw new DaxException(DaxError.Value, $"FORMAT does not know the language \"{name}\".");

    static ModelValue Changed(in ModelValue text, Func<string, string> change) => text.IsBlank ? default : ModelValue.Of(change(text.Text));

    static ModelValue Part(ReadOnlySpan<ModelValue> a, Func<string, int, string> cut)
    {
        var count = a.Length > 1 ? Count(a[1], "The number of characters") : 1;
        return a[0].IsBlank ? default : ModelValue.Of(cut(a[0].Text, count));
    }

    static int Count(in ModelValue value, string what) => value.Whole >= 0 ? (int)Math.Min(value.Whole, int.MaxValue) : throw new DaxException(DaxError.Value, $"{what} cannot be below zero.");

    static int Place(in ModelValue value, string function) =>
        value.Whole > 0 ? (int)Math.Min(value.Whole, int.MaxValue) : throw new DaxException(DaxError.Value, $"{function} counts places from 1 on.");

    static string Each(string text, Func<char, char> change)
    {
        for (var i = 0; i < text.Length; i++)
        {
            if (change(text[i]) != text[i])
                return string.Create(text.Length, (text, change), static (span, state) =>
                {
                    for (var k = 0; k < span.Length; k++)
                        span[k] = state.change(state.text[k]);
                });
        }
        return text;
    }

    /// <summary>A text without blanks before and behind it, and with one where there are several.</summary>
    static string Trimmed(string text)
    {
        var trimmed = new StringBuilder(text.Length);
        foreach (var c in text)
        {
            if (c != ' ' || trimmed.Length > 0 && trimmed[^1] != ' ')
                trimmed.Append(c);
        }
        if (trimmed.Length > 0 && trimmed[^1] == ' ')
            trimmed.Length--;
        return trimmed.ToString();
    }

    static string Substituted(ReadOnlySpan<ModelValue> a, Collation collation)
    {
        var (text, old, by) = (a[0].Text, a[1].Text, a[2].Text);
        if (a.Length > 3 && a[3].Whole < 1)
            throw new DaxException(DaxError.Value, "SUBSTITUTE counts from 1 on which one is replaced.");
        if (old.Length == 0)
            return text;
        if (Ascii.IsValid(text) && Ascii.IsValid(old) && a.Length < 4)
            return text.Replace(old, by, StringComparison.Ordinal);
        // As many characters go as the old text has, also where fewer or more of them say the same (measured: "Straße" without "ss" is "Stra",
        // "strasse" without "ß" is "strase").
        if (a.Length > 3)
        {
            // Places are counted that lie over one another too (measured: SUBSTITUTE("aaaa", "aa", "b", 2) is "aba").
            var place = -1;
            for (var n = 0L; n < a[3].Whole; n++)
            {
                if (place + 1 > text.Length || (place = FindNode.At(text, old, place + 1, false, collation)) < 0)
                    return text;
            }
            return string.Concat(text.AsSpan(0, place), by, text.AsSpan(Math.Min(place + old.Length, text.Length)));
        }
        var (made, from) = (new StringBuilder(), 0);
        while (true)
        {
            var at = FindNode.At(text, old, from, false, collation);
            if (at < 0)
                return made.Append(text, from, text.Length - from).ToString();
            made.Append(text, from, at - from).Append(by);
            from = Math.Min(at + old.Length, text.Length);
        }
    }
}

/// <summary>FIND, which minds the case of letters, and SEARCH, which does not and knows ?, * and ~.</summary>
sealed class FindNode : ScalarNode
{
    readonly ScalarNode what, within;
    readonly ScalarNode? start, missing;
    readonly bool loose;

    public FindNode(Binder binder, CallSyntax call, bool loose) : base(DaxType.Whole)
    {
        this.loose = loose;
        what = Uses(binder.Scalar(Given(0, "the text to find"), DaxType.Text));
        within = Uses(binder.Scalar(Given(1, "the text to look in"), DaxType.Text));
        // The start may be left out between commas, the other arguments not (measured: FIND("l","hello",,7)).
        start = Uses(call.Arguments.Length > 2 && call.Arguments[2] is { } from ? binder.Scalar(from, DaxType.Whole) : null);
        missing = Uses(call.Arguments.Length > 3 ? binder.Scalar(Given(3, "what stands for a text that is not found"), DaxType.Whole) : null);

        Syntax Given(int place, string called) => call.Arguments[place] ?? throw new DaxException(DaxError.Meaning, $"{call.Name} needs {called}.", call.Start, call.Length);
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var (sought, text) = (what.Evaluate(frame, filters).Text, within.Evaluate(frame, filters).Text);
        var from = start?.Evaluate(frame, filters).Whole ?? 1;
        // A start below 1 is an error even where a value stands for a text not found (measured).
        if (from < 1)
            throw new DaxException(DaxError.Value, "The search starts at 1 or later.");
        var at = from > Math.Max(text.Length, 1) ? -1 : At(text, sought, (int)from - 1, loose, frame.Run.Collation);
        if (at >= 0)
            return ModelValue.Of(at + 1L);
        return missing != null ? missing.Evaluate(frame, filters) : throw new DaxException(DaxError.Value, "The text is not found.");
    }

    /// <summary>The first place from a start on where a text stands in another; below zero for none.</summary>
    public static int At(string text, string what, int start, bool loose, Collation collation)
    {
        if (what.Length == 0)
            // The empty text is found anywhere, but by SEARCH not in the empty one (measured).
            return loose && text.Length == 0 ? -1 : start;
        if (loose && what.AsSpan().IndexOfAny('?', '*', '~') >= 0)
        {
            for (var i = start; i <= text.Length; i++)
            {
                if (Fits(text, i, what, 0, collation))
                    return i;
            }
            return -1;
        }
        var plain = text.IndexOf(what, start, loose ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
        // FIND finds nothing in a text with fewer characters (measured: "ss" is in "aß", not in "ß").
        if (Ascii.IsValid(text) && Ascii.IsValid(what) || !loose && what.Length > text.Length)
            return plain;
        // Letters that stand for two are found by the two and the other way round (measured: "ss" in "Straße").
        var last = plain < 0 ? text.Length : plain;
        for (var i = start; i < last; i++)
        {
            for (var end = i + 1; end <= text.Length && end - i <= what.Length * 3; end++)
            {
                var part = text[i..end];
                if (loose ? collation.Alike(part, what) : collation.Same(part, what))
                    return i;
            }
        }
        return plain;
    }

    /// <summary>Whether a pattern fits a text from a place on; what follows it does not matter.</summary>
    static bool Fits(string text, int at, string pattern, int from, Collation collation)
    {
        for (var i = from; i < pattern.Length; i++)
        {
            var c = pattern[i];
            if (c == '*')
            {
                while (i + 1 < pattern.Length && pattern[i + 1] == '*')
                    i++;
                if (i + 1 == pattern.Length)
                    return true;
                Run.EnoughStack();
                for (var next = at; next <= text.Length; next++)
                {
                    if (Fits(text, next, pattern, i + 1, collation))
                        return true;
                }
                return false;
            }
            if (at >= text.Length)
                return false;
            if (c == '?')
            {
                at++;
                continue;
            }
            if (c == '~' && i + 1 < pattern.Length && pattern[i + 1] is '?' or '*' or '~')
                c = pattern[++i];
            var other = text[at++];
            if (c != other && !(char.IsAscii(c) && char.IsAscii(other) ? char.ToUpperInvariant(c) == char.ToUpperInvariant(other) : collation.Alike(c.ToString(), other.ToString())))
                return false;
        }
        return true;
    }
}

/// <summary>TOCSV and TOJSON: a table written as a text. From the documentation of newer engines.</summary>
sealed class TableTextNode : ScalarNode
{
    readonly TableNode table;
    readonly ScalarNode? rows, delimiter, headers;
    readonly bool json;

    public TableTextNode(Binder binder, CallSyntax call, bool json) : base(DaxType.Text)
    {
        this.json = json;
        table = Uses(binder.Table(call.Arguments[0]!));
        rows = Uses(Given(1, DaxType.Whole));
        delimiter = Uses(Given(2, DaxType.Text));
        headers = Uses(Given(3, DaxType.Logical));

        ScalarNode? Given(int place, DaxType type) => call.Arguments.Length > place ? binder.Scalar(call.Arguments[place]!, type) : null;
    }

    public override ModelValue Evaluate(Frame frame, FilterContext filters)
    {
        var values = table.Evaluate(frame, filters);
        var most = (int)Math.Clamp(rows?.Evaluate(frame, filters).Whole ?? 10, 0, int.MaxValue);
        var columns = table.Schema.Columns;
        var text = new StringBuilder();
        var count = Math.Min(most, values.Count);
        if (json)
        {
            text.Append("{\n  \"header\": [").AppendJoin(", ", columns.Select(c => Quoted(Title(c)))).Append("],\n  \"rowCount\": ").Append(values.Count).Append(",\n  \"data\": [");
            for (var row = 0; row < count; row++)
            {
                text.Append(row > 0 ? ",\n    [" : "\n    [");
                for (var i = 0; i < columns.Length; i++)
                    text.Append(i > 0 ? ", " : "").Append(Json(values.Columns[i][row]));
                text.Append(']');
                Fits(text);
            }
            return ModelValue.Of(text.Append(count > 0 ? "\n  ]\n}" : "]\n}").ToString());
        }
        var between = delimiter?.Evaluate(frame, filters).Text ?? ",";
        if (headers == null || headers.Evaluate(frame, filters).Logical)
            text.AppendJoin(between, columns.Select(Title)).Append('\n');
        for (var row = 0; row < count; row++)
        {
            for (var i = 0; i < columns.Length; i++)
            {
                var cell = Invariant(values.Columns[i][row]);
                if (i > 0)
                    text.Append(between);
                text.Append(cell.AsSpan().IndexOfAny("\"\r\n") >= 0 || between.Length > 0 && cell.Contains(between, StringComparison.Ordinal) ? "\"" + cell.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"" : cell);
            }
            if (row < count - 1)
                text.Append('\n');
            Fits(text);
        }
        return ModelValue.Of(text.ToString());

        static void Fits(StringBuilder text)
        {
            if (text.Length > 100_000_000)
                throw new DaxException(DaxError.Limit, "The text would be too long.");
        }
    }

    static string Title(ColumnInfo column) => column.Table is { Length: > 0 } table ? DaxLexer.Table(table) + "[" + column.Name + "]" : "[" + column.Name + "]";

    /// <summary>A value as programs write it, whatever the language.</summary>
    static string Invariant(in ModelValue value) => value.Kind switch
    {
        ModelValue.DateKind => DaxDates.Date(value.Number).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + "T" + TimeSpan.FromSeconds(DaxDates.Parts(value.Number).Seconds).ToString("c", CultureInfo.InvariantCulture),
        ModelValue.MoneyKind => (value.Whole / 10000m).ToString(CultureInfo.InvariantCulture),
        ModelValue.DecimalKind => value.Number.ToString("R", CultureInfo.InvariantCulture),
        ModelValue.LogicalKind => value.Logical ? "true" : "false",
        _ => value.ToString(),
    };

    static string Json(in ModelValue value) => value.IsBlank ? "null" : value.Kind is ModelValue.TextKind or ModelValue.DateKind or ModelValue.BinaryKind ? Quoted(Invariant(value)) : Invariant(value);

    static string Quoted(string text)
    {
        var quoted = new StringBuilder("\"");
        foreach (var c in text)
        {
            if (c is '"' or '\\')
                quoted.Append('\\').Append(c);
            else if (c < ' ')
                quoted.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
            else
                quoted.Append(c);
        }
        return quoted.Append('"').ToString();
    }
}
