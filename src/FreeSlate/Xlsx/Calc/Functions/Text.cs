using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Calc;

// Working with texts. A text's characters are counted as the workbook has it (Workbook.CompatibilityVersion): in
// workbooks of the newer kind a character beyond the basic plane is one character, in older ones the two units of
// UTF-16 it is written with; LEFT and RIGHT alone take it as one in both (measured with every count,
// edges/02-planes). The longest text is counted in units always.
static partial class Functions
{
    /// <summary>Whether a text's characters are to be counted apart from its units: the workbook counts pairs as one, and the text has some.</summary>
    static bool Pairs(ref Args a, string text) => a.E.Book.CountsPairs && HasPairs(text);

    /// <summary>Whether a text has characters beyond the basic plane.</summary>
    static bool HasPairs(string text) => text.AsSpan().IndexOfAnyInRange('\uD800', '\uDBFF') >= 0;

    /// <summary>The number of characters of a text.</summary>
    static int Characters(ReadOnlySpan<char> text, bool pairs)
    {
        if (!pairs)
            return text.Length;
        var count = 0;
        for (var i = 0; i < text.Length; i++, count++)
        {
            if (char.IsHighSurrogate(text[i]) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                i++;
        }
        return count;
    }

    /// <summary>The place in a text, counted in units, a number of characters behind another place; the text's end where it has no more.</summary>
    static int Forward(string text, int from, double characters, bool pairs)
    {
        if (!pairs)
            return (int)Math.Min(text.Length, from + characters);
        var at = from;
        for (var n = 0; n < characters && at < text.Length; n++)
            at += char.IsHighSurrogate(text[at]) && at + 1 < text.Length && char.IsLowSurrogate(text[at + 1]) ? 2 : 1;
        return at;
    }

    static void RegisterText()
    {
        Set("LEN", static (ref Args a) =>
        {
            var text = a.Text(0);
            var pairs = Pairs(ref a, text);
            // The first half of a pair is not counted where the text ends with it, but anywhere else (measured).
            return Characters(text, pairs) - (pairs && char.IsHighSurrogate(text[^1]) ? 1 : 0);
        });
        Set("LEFT", static (ref Args a) =>
        {
            var (text, count) = (a.Text(0), a.Number(1, 1));
            return count < 0 ? Value.BadValue : text[..Forward(text, 0, Arithmetic.Near(count), HasPairs(text))];
        });
        Set("RIGHT", static (ref Args a) =>
        {
            var (text, count) = (a.Text(0), a.Number(1, 1));
            if (count < 0)
                return Value.BadValue;
            var pairs = HasPairs(text);
            var before = Characters(text, pairs) - Arithmetic.Near(count);
            return before <= 0 ? text : text[Forward(text, 0, before, pairs)..];
        });
        Set("MID", static (ref Args a) =>
        {
            // Where to start and how many, each below two to the power of 31 (the start may just be that).
            var (text, start, count) = (a.Text(0), a.Number(1), a.Number(2));
            if (start < 1 || count < 0 || start >= 2147483649.0 || count >= 2147483648.0)
                return Value.BadValue;
            var pairs = Pairs(ref a, text);
            var from = Forward(text, 0, Math.Floor(start) - 1, pairs);
            return from >= text.Length ? Value.NoText : text[from..Forward(text, from, Math.Floor(count), pairs)];
        });
        Set("UPPER", static (ref Args a) => Casing.Upper(a.Text(0)));
        Set("LOWER", static (ref Args a) => Casing.Lower(a.Text(0)));
        Set("PROPER", static (ref Args a) =>
        {
            var text = a.Text(0);
            var result = new StringBuilder(text.Length);
            // A letter after a letter is small, every other letter a capital ("3Rd", "O'Neil").
            var inside = false;
            for (var i = 0; i < text.Length; i++)
            {
                result.Append(inside ? Casing.LowerAt(text, i) : Casing.Upper(text[i]));
                inside = char.IsLetter(text[i]);
            }
            return result.ToString();
        });
        Set("TRIM", static (ref Args a) =>
        {
            // Blanks at both ends go, runs of blanks between words become one; only the blank itself counts.
            var text = a.Text(0);
            if (!text.Contains(' '))
                return text;
            var result = new StringBuilder(text.Length);
            var pending = false;
            foreach (var c in text)
            {
                if (c == ' ')
                {
                    pending = result.Length > 0;
                    continue;
                }
                if (pending)
                    result.Append(' ');
                pending = false;
                result.Append(c);
            }
            return result.ToString();
        });
        Set("CLEAN", static (ref Args a) =>
        {
            // The control characters of both kinds go, U+0001 to U+001F and U+0080 to U+009F, and nothing else (measured
            // with every character).
            var text = a.Text(0);
            var result = new StringBuilder(text.Length);
            foreach (var c in text)
            {
                if (c >= 32 && c is < '\u0080' or > '\u009F')
                    result.Append(c);
            }
            return result.ToString();
        });
        Set("CONCATENATE", static (ref Args a) =>
        {
            // Like the ampersand: what is longer than a cell holds is cut off.
            var result = new StringBuilder();
            for (var i = 0; i < a.Count; i++)
                result.Append(a.Text(i));
            return result.Length > Operators.LongestText ? result.ToString(0, Operators.LongestText) : result.ToString();
        });
        Set("CONCAT", static (ref Args a) =>
        {
            var joined = new Joining { Result = new StringBuilder(), Culture = a.E.Culture };
            for (var i = 0; i < a.Count; i++)
            {
                if (!Each(a.E, a[i], ref joined, static (ref Joining j, in Value item) => j.Add(item)))
                    return joined.Failure;
            }
            return joined.Result.Length > Operators.LongestText ? Value.BadCalculation : joined.Result.ToString();
        });
        Set("TEXTJOIN", static (ref Args a) =>
        {
            // The delimiters, one after the other and around again; an empty one where none is given.
            var delimiters = new List<string>();
            var gathered = (List: delimiters, Culture: a.E.Culture, Failure: default(Value));
            if (!Each(a.E, a[0], ref gathered, static (ref (List<string> List, Culture Culture, Value Failure) g, in Value item) =>
                {
                    if (!Operators.ToText(item, g.Culture, out var text, out g.Failure))
                        return false;
                    g.List.Add(text);
                    return true;
                }, empties: true))
                return gathered.Failure;
            // Whether empty items are left out: left empty itself, they are.
            var skip = !a.Has(1) || a.Bool(1);
            if (a.Failed)
                return a.Failure;
            var joined = new Joining { Result = new StringBuilder(), Culture = a.E.Culture, Delimiters = delimiters, SkipEmpty = skip };
            for (var i = 2; i < a.Count; i++)
            {
                if (!Each(a.E, a[i], ref joined, static (ref Joining j, in Value item) => j.Add(item), empties: true))
                    return joined.Failure;
            }
            return joined.Result.Length > Operators.LongestText ? Value.BadCalculation : joined.Result.ToString();
        });
        // An entity or a picture has no text to compare: #CALC! (measured).
        Set("EXACT", static (ref Args a) => a[0].IsRich || a[1].IsRich ? Value.BadCalculation : string.Equals(a.Text(0), a.Text(1), StringComparison.Ordinal));
        Set("REPT", static (ref Args a) =>
        {
            var (text, times) = (a.Text(0), a.Number(1));
            if (times < 0 || times >= 2147483648.0 || text.Length * Math.Floor(times) > Operators.LongestText)
                return Value.BadValue;
            return times < 1 || text.Length == 0 ? Value.NoText : new StringBuilder().Insert(0, text, (int)times).ToString();
        });
        Set("FIND", static (ref Args a) => Position(ref a, wildcards: false));
        Set("SEARCH", static (ref Args a) => Position(ref a, wildcards: true));
        Set("SUBSTITUTE", static (ref Args a) =>
        {
            var (text, old, by) = (a.Text(0), a.Text(1), a.Text(2));
            if (a.Absent(3))
                return old.Length == 0 ? text : Limited(text.Replace(old, by, StringComparison.Ordinal));
            // Which one: a number from 1 on, no logical value and nothing empty (measured: both are #VALUE!).
            if (a[3].Kind is Kind.Logical or Kind.Missing or Kind.Empty)
                return Value.BadValue;
            var which = Arithmetic.Near(a.Number(3));
            if (which < 1 || which >= 2147483647.0)
                return Value.BadValue;
            if (old.Length == 0)
                return text;
            var at = -1;
            for (var n = 0; n < (int)which; n++)
            {
                at = text.IndexOf(old, at + 1, StringComparison.Ordinal);
                if (at < 0)
                    return text;
            }
            return Limited(string.Concat(text.AsSpan(0, at), by, text.AsSpan(at + old.Length)));
        });
        Set("REPLACE", static (ref Args a) =>
        {
            // Neither the start nor the count may be more than the longest text has characters.
            var (text, start, count, by) = (a.Text(0), Arithmetic.Near(a.Number(1)), Arithmetic.Near(a.Number(2)), a.Text(3));
            if (start < 1 || count < 0 || start > Operators.LongestText || count > Operators.LongestText)
                return Value.BadValue;
            var pairs = Pairs(ref a, text);
            var from = Forward(text, 0, start - 1, pairs);
            var to = Forward(text, from, count, pairs);
            return Limited(string.Concat(text.AsSpan(0, from), by, text.AsSpan(to)));
        });
        Set("VALUE", static (ref Args a) =>
        {
            ref readonly var value = ref a[0];
            return value.Kind switch
            {
                Kind.Number => value,
                Kind.Empty or Kind.Missing => Value.Zero,
                Kind.Logical when a.E.Lotus => Value.Raw(value.Number),
                Kind.Text when a.E.Lotus && value.Text.AsSpan().Trim(' ').IsEmpty => Value.Zero,
                // Blanks around the text do not count here, not even before a date.
                Kind.Text => a.E.Calc.TryNumber(value.Text.Trim(' '), out var number) ? Value.Raw(number) : Value.BadValue,
                _ => Value.BadValue,
            };
        });
        Set("CHAR", static (ref Args a) =>
        {
            var code = Arithmetic.Near(a.Number(0));
            if (code < 1 || code >= 256)
                return Value.BadValue;
            return ((char)(code is >= 128 and < 160 ? Windows1252[(int)code - 128] : (int)code)).ToString();
        });
        Set("CODE", static (ref Args a) =>
        {
            var text = a.Text(0);
            if (text.Length == 0)
                return Value.BadValue;
            var c = text[0];
            if (c < 128 || c is >= (char)160 and < (char)256)
                return (int)c;
            var index = System.Array.IndexOf(Windows1252, c);
            // A character the Windows code page does not have is a question mark there.
            return index >= 0 ? index + 128 : 63;
        });
        Set("UNICHAR", static (ref Args a) =>
        {
            var code = a.Number(0);
            if (code < 1 || code >= 0x110000)
                return Value.BadValue;
            // The halves of a pair and the numbers Unicode keeps free of characters are not available.
            var point = (int)code;
            if (point is >= 0xD800 and < 0xE000 or >= 0xFDD0 and <= 0xFDEF || (point & 0xFFFE) == 0xFFFE)
                return Value.NA;
            return char.ConvertFromUtf32(point);
        });
        Set("UNICODE", static (ref Args a) =>
        {
            var text = a.Text(0);
            if (text.Length == 0)
                return Value.BadValue;
            if (char.IsHighSurrogate(text[0]) && text.Length > 1 && char.IsLowSurrogate(text[1]))
                return char.ConvertToUtf32(text[0], text[1]);
            // measured: the first half of a pair alone is no character (UNICODE(MIDB("a😀b",2,1)) is #VALUE!), the
            // second half alone is its code.
            return char.IsHighSurrogate(text[0]) ? Value.BadValue : text[0];
        });
    }

    /// <summary>The characters 128 to 159 of the Windows code page for Western languages, which CHAR and CODE count by.</summary>
    static readonly char[] Windows1252 =
    [
        '\u20AC', '\u0081', '\u201A', '\u0192', '\u201E', '\u2026', '\u2020', '\u2021', '\u02C6', '\u2030', '\u0160', '\u2039', '\u0152', '\u008D', '\u017D', '\u008F',
        '\u0090', '\u2018', '\u2019', '\u201C', '\u201D', '\u2022', '\u2013', '\u2014', '\u02DC', '\u2122', '\u0161', '\u203A', '\u0153', '\u009D', '\u017E', '\u0178',
    ];

    /// <summary>A text as a result: one longer than a cell holds is no value.</summary>
    static Value Limited(string text) => text.Length > Operators.LongestText ? Value.BadValue : text;

    /// <summary>What is done with each value of an argument that may be a range or an array; false ends it.</summary>
    delegate bool ItemVisitor<T>(ref T state, in Value item);

    /// <summary>
    /// Goes through the values of an argument row by row: the cells of a range, the items of an array, or the one
    /// value. Empty cells are passed over unless asked for.
    /// </summary>
    static bool Each<T>(Evaluator e, in Value value, ref T state, ItemVisitor<T> visit, bool empties = false)
    {
        switch (value.Kind)
        {
            case Kind.Reference:
                {
                    // Several rectangles are no text to join.
                    if (value.Reference.Next != null)
                        return visit(ref state, Value.BadValue) && false;
                    if (!empties)
                    {
                        var walk = (State: state, Visit: visit);
                        var whole = e.Scan(value.Reference, ref walk, static (ref (T State, ItemVisitor<T> Visit) w, in Value cell) => w.Visit(ref w.State, cell));
                        state = walk.State;
                        return whole;
                    }
                    var made = e.ToArray(value.Reference);
                    return Each(e, made, ref state, visit, empties);
                }
            case Kind.Array:
                {
                    var array = value.Array;
                    if (array.IsDense)
                    {
                        foreach (ref readonly var item in array.Held)
                        {
                            // A range among the items of an array is no text to join.
                            if ((empties || !item.IsEmpty) && !visit(ref state, item.IsReference ? Value.BadValue : item))
                                return false;
                        }
                        return true;
                    }
                    if (!array.Rest.IsEmpty && array.Count > ArrayValue.Largest)
                        return visit(ref state, Value.BadNumber) && false;
                    // Row by row through the items held; the rest is empty or one value many times.
                    var rows = array.Rest.IsEmpty && !empties ? array.HeldRows : array.Rows;
                    var columns = array.Rest.IsEmpty && !empties ? array.HeldColumns : array.Columns;
                    if ((long)rows * columns > ArrayValue.Largest)
                        (rows, columns) = (array.HeldRows, array.HeldColumns);
                    for (var r = 0; r < rows; r++)
                    {
                        for (var c = 0; c < columns; c++)
                        {
                            var item = array[r, c];
                            if ((empties || !item.IsEmpty) && !visit(ref state, item.IsReference ? e.One(item) : item))
                                return false;
                        }
                    }
                    return true;
                }
            case Kind.Empty when !empties:
                return true;
            default:
                return visit(ref state, value.IsMissing ? Value.Empty : value);
        }
    }

    struct Joining
    {
        public StringBuilder Result;
        public Culture Culture;
        public List<string>? Delimiters;
        public bool SkipEmpty;
        public int Count;
        public Value Failure;

        public bool Add(in Value item)
        {
            if (!Operators.ToText(item, Culture, out var text, out Failure))
                return false;
            if (Delimiters != null)
            {
                if (text.Length == 0 && SkipEmpty)
                    return true;
                if (Count > 0 && Delimiters.Count > 0)
                    Result.Append(Delimiters[(Count - 1) % Delimiters.Count]);
            }
            Count++;
            Result.Append(text);
            if (Result.Length <= Operators.LongestText)
                return true;
            // More than a cell holds.
            Failure = Value.BadCalculation;
            return false;
        }
    }

    /// <summary>FIND and SEARCH: where a text begins in another, counted from one; SEARCH takes letters in either case and wildcards.</summary>
    static Value Position(ref Args a, bool wildcards)
    {
        var (find, within, start) = (a.Text(0), a.Text(1), Arithmetic.Near(a.Number(2, 1)));
        if (a.Failed)
            return a.Failure;
        if (wildcards && find.Length > 255)
            return Value.BadValue;
        // The start is a character of the text; FIND may start right behind the last (and finds nothing but the empty text there).
        var pairs = Pairs(ref a, within);
        if (start < 1 || start > Characters(within, pairs) + (wildcards ? 0 : 1))
            return Value.BadValue;
        var from = Forward(within, 0, start - 1, pairs);
        var found = -1;
        if (!wildcards)
            found = within.IndexOf(find, from, StringComparison.Ordinal);
        else if (!Wildcards.Has(find))
            found = a.E.Culture.IndexOf(within, find, from);
        else
        {
            // With wildcards: the first place from which the pattern fits the beginning of what follows. Each ? is one
            // unit of UTF-16 even where characters are counted, and a place within a pair is none (measured:
            // SEARCH("?y","x😀y") is #VALUE!, SEARCH("??y","x😀y") 2, SEARCH("?y","x😀yay") 4).
            var pattern = new Wildcards(find, open: true);
            for (var at = from; at <= within.Length && found < 0; at++)
            {
                if (pairs && at > 0 && at < within.Length && char.IsSurrogatePair(within[at - 1], within[at]))
                    continue;
                if (pattern.Match(within.AsSpan(at), a.E.Culture))
                    found = at;
            }
        }
        return found < 0 ? Value.BadValue : Characters(within.AsSpan(0, found), pairs) + 1;
    }
}
