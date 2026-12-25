using System.Text;
using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Calc;

// Texts taken apart and values written as text: TEXTBEFORE, TEXTAFTER and TEXTSPLIT cut a text at delimiters,
// VALUETOTEXT and ARRAYTOTEXT write values as a formula shows them, NUMBERVALUE reads a number with the separators it
// is given. Measured from Excel 16 in German (tests/corpus/xlsx/questions/text).
static partial class Functions
{
    static void RegisterTextParts()
    {
        // TEXTBEFORE(text, delimiter, instance_num, match_mode, match_end, if_not_found) and TEXTAFTER: the text before
        // the start or after the end of a delimiter's n-th match. if_not_found is read only where nothing is found, so
        // an error there counts only then: the functions take errors and read their arguments themselves, in order.
        Set("TEXTBEFORE", static (ref Args a) => TextPart(ref a, before: true), FunctionFlags.TakesErrors);
        Set("TEXTAFTER", static (ref Args a) => TextPart(ref a, before: false), FunctionFlags.TakesErrors);
        // TEXTSPLIT(text, col_delimiter, row_delimiter, ignore_empty, match_mode, pad_with): pad_with is a value like
        // any other, an error too (measured: TEXTSPLIT("a,b;c", ",", ";",,, 1/0) pads with #DIV/0!).
        Set("TEXTSPLIT", static (ref Args a) => SplitText(ref a), FunctionFlags.TakesErrors);
        // VALUETOTEXT(value, format): an error is written as its name, so the function takes errors; the format's
        // error comes first (measured: VALUETOTEXT(1/0, "x") is #VALUE!).
        Set("VALUETOTEXT", static (ref Args a) =>
        {
            var strict = TextFormatArgument(ref a, 1);
            if (a.Failed)
                return a.Failure;
            if (strict < 0)
                return Value.BadValue;
            var value = a[0].IsReference ? a.E.One(a[0]) : a[0];
            var text = ValueAsText(a.E.Culture, a.E.Calc.Date1904, value, strict == 1);
            return text.Length > Operators.LongestText ? Value.BadCalculation : text;
        }, FunctionFlags.TakesErrors);
        Set("ARRAYTOTEXT", static (ref Args a) => ArrayAsText(ref a));
        Set("NUMBERVALUE", static (ref Args a) => NumberWithSeparators(ref a));
    }

    // ------------------------------------------------------------------------------------------------------------
    // TEXTBEFORE and TEXTAFTER

    /// <summary>
    /// TEXTBEFORE and TEXTAFTER. The arguments up to match_end are read first, in order, an error or a value of the
    /// wrong kind in the first of them deciding; then what stands among several delimiters, then the instance, the mode
    /// and match_end are checked (measured: TEXTBEFORE("abc", "b", 0, , 1/0) is #DIV/0!, and so is TEXTBEFORE("a b",
    /// {"a",#N/A}, 1/0)). An empty delimiter among the delimiters matches at once, before the instance is held against
    /// the text's length.
    /// </summary>
    static Value TextPart(ref Args a, bool before)
    {
        var text = a.Text(0);
        var several = GivenDelimiters(ref a, 1);
        // The instance: the next lower whole number, one just below being that one (1.9999998 is 2, -0.5 is -1); the
        // mode and match_end are cut toward zero without that (0.99999999999 is 0). Left empty between commas, the
        // instance is the first one and not held against the text's length.
        var given = a.Has(2);
        var instance = given ? a.Near(2) : 1;
        var mode = a.Int(3);
        var end = a.Int(4);
        if (a.Failed)
            return a.Failure;
        if (!PartDelimiters(a.E, several, false, out var delimiters, out var empty, out var failure))
            return failure;
        // One left empty between commas is an empty delimiter too (measured: TEXTBEFORE("abc",) is "", TEXTAFTER("abc",) "abc").
        empty |= several == null;
        if (mode is not (0 or 1) || end is not (0 or 1) || instance == 0)
            return Value.BadValue;
        // An empty delimiter matches before the first character, or after the last one counting from the end.
        if (empty)
            return before == instance > 0 ? Value.NoText : text;
        // Given, the instance may count no further than the shortest delimiter could stand (measured:
        // TEXTBEFORE("aaaa", "aa", 3) is #N/A, 4 is #VALUE!, with {"aa","a"} 4 is #N/A), match_end or not.
        if (given && Math.Abs((long)instance) > text.Length - ShortestDelimiter(delimiters) + 1)
            return Value.BadValue;
        var haystack = text;
        if (mode == 1)
            LowerAll(ref haystack, delimiters);
        var (start, length) = instance > 0
            ? PartForward(haystack, delimiters, instance, end == 1)
            : PartBackward(haystack, delimiters, -instance, end == 1);
        if (start < 0)
        {
            // What if_not_found says is the result, as a text (measured: 5 gives "5", an empty cell the empty text);
            // left empty between commas it is not given.
            return a.Absent(5) || a[5].IsMissing ? Value.NA : a.Text(5);
        }
        return before ? text[..start] : text[(start + length)..];
    }

    /// <summary>
    /// Letters in either case: the text and the delimiters made small as LOWER makes them and compared as they are
    /// then (measured: the Kelvin sign, which LOWER leaves, finds no "k"; "Σ" finds "ς" at the end of a word).
    /// </summary>
    static void LowerAll(ref string text, List<string> delimiters)
    {
        text = Casing.Lower(text);
        for (var i = 0; i < delimiters.Count; i++)
            delimiters[i] = Casing.Lower(delimiters[i]);
    }

    /// <summary>
    /// The n-th match from the start: at each place the longest delimiter found there, the search going on behind
    /// it. With match_end the text's end is one more match, after all others, where the text has any characters.
    /// </summary>
    static (int Start, int Length) PartForward(string text, List<string> delimiters, int instance, bool end)
    {
        var count = 0;
        for (var i = 0; i < text.Length;)
        {
            var length = LongestDelimiter(text, i, delimiters);
            if (length == 0)
            {
                i++;
                continue;
            }
            if (++count == instance)
                return (i, length);
            i += length;
        }
        return end && text.Length > 0 && ++count == instance ? (text.Length, 0) : (-1, 0);
    }

    /// <summary>
    /// The n-th match from the end: places are tried from the last character back, at each the longest delimiter
    /// that fits there, and the search goes on as many characters before it as the match is long, so matches may
    /// overlap (measured: TEXTBEFORE("abab", {"ab","b"}, -2) is "ab", -3 is ""). With match_end the text's start is
    /// one more match, after all others.
    /// </summary>
    static (int Start, int Length) PartBackward(string text, List<string> delimiters, int instance, bool end)
    {
        var count = 0;
        for (var i = text.Length - 1; i >= 0;)
        {
            var length = LongestDelimiter(text, i, delimiters);
            if (length == 0)
            {
                i--;
                continue;
            }
            if (++count == instance)
                return (i, length);
            i -= length;
        }
        return end && text.Length > 0 && ++count == instance ? (0, 0) : (-1, 0);
    }

    /// <summary>The length of the shortest of several delimiters, none of them empty.</summary>
    static int ShortestDelimiter(List<string> delimiters)
    {
        var shortest = int.MaxValue;
        foreach (var delimiter in delimiters)
            shortest = Math.Min(shortest, delimiter.Length);
        return delimiters.Count > 0 ? shortest : 1;
    }

    /// <summary>The length of the longest delimiter that stands in a text at a place; 0 where none does.</summary>
    static int LongestDelimiter(string text, int at, List<string> delimiters)
    {
        var longest = 0;
        var rest = text.AsSpan(at);
        foreach (var delimiter in delimiters)
        {
            if (delimiter.Length > longest && rest.StartsWith(delimiter, StringComparison.Ordinal))
                longest = delimiter.Length;
        }
        return longest;
    }

    /// <summary>
    /// The delimiters an argument gives: one value or the values of an array or range; none where it is left out or no
    /// good, with that noted: several areas are #VALUE!, an error given alone is that error.
    /// </summary>
    static ArrayValue? GivenDelimiters(ref Args a, int index)
    {
        if (a.Absent(index) || a[index].IsMissing)
            return null;
        var value = a[index];
        // By the rules of Lotus 1-2-3 a number is no text.
        if (a.E.Lotus && value.Kind is Kind.Number or Kind.Logical)
            a.Fail(Value.BadValue, index);
        else if (!a.E.ToArray(value, out var array, out var failure))
            a.Fail(failure, index);
        else if (!value.IsArray && array is { Rows: 1, Columns: 1 } && array[0, 0].IsError)
            a.Fail(array[0, 0], index);
        else
            return array;
        return null;
    }

    /// <summary>
    /// The texts of the delimiters given (a number as a formula writes it, an empty cell the empty text). The first error
    /// among them is the result, wherever it stands; to TEXTSPLIT an empty one is #VALUE!, and what comes first of the two
    /// decides (measured: TEXTSPLIT("a b",{"",#N/A}) is #VALUE!, with {#N/A,""} #N/A, TEXTBEFORE #N/A for both).
    /// </summary>
    static bool PartDelimiters(Evaluator e, ArrayValue? given, bool splits, out List<string> delimiters, out bool empty, out Value failure)
    {
        (delimiters, empty, failure) = ([], false, default);
        for (var r = 0; r < (given?.Rows ?? 0); r++)
        {
            for (var c = 0; c < given!.Columns; c++)
            {
                var item = given[r, c];
                if (item.IsReference || item.IsArray)
                    item = e.One(item);
                if (!Operators.ToText(item, e.Culture, out var text, out failure))
                    return false;
                if (text.Length > 0)
                    delimiters.Add(text);
                else if (splits)
                {
                    failure = Value.BadValue;
                    return false;
                }
                else
                    empty = true;
            }
        }
        return true;
    }

    // ------------------------------------------------------------------------------------------------------------
    // TEXTSPLIT

    /// <summary>
    /// TEXTSPLIT: the text cut into rows at the row delimiters and each row into columns at the column delimiters,
    /// the rows padded to the longest. Measured: at each place the column delimiters are tried before the row
    /// delimiters, the longest of them that stands there wins (TEXTSPLIT("abcd", "b", "bc") is "a" and "cd"); an
    /// empty delimiter anywhere, no delimiter at all and an empty text are #VALUE!, after the arguments up to
    /// match_mode are read in order and before match_mode is checked; ignore_empty leaves out empty parts and rows with
    /// none left, and a result with nothing left is #CALC!.
    /// </summary>
    static Value SplitText(ref Args a)
    {
        var text = a.Text(0);
        // A delimiter left empty between commas is none.
        var (across, down) = (GivenDelimiters(ref a, 1), GivenDelimiters(ref a, 2));
        var ignore = a.Bool(3);
        var mode = a.Int(4);
        if (a.Failed)
            return a.Failure;
        if (!PartDelimiters(a.E, across, true, out var columns, out _, out var failure) || !PartDelimiters(a.E, down, true, out var rows, out _, out failure))
            return failure;
        // pad_with given as an array is #VALUE!, whether or not anything is padded, even an array of one value
        // (measured: TEXTSPLIT("a,b", ",", , , , {"x"}) and the same with Z98:Z99; a single cell pads).
        if (!a.Absent(5) && a[5].IsArray)
            return Value.BadValue;
        if (mode is not (0 or 1) || text.Length == 0 || across == null && down == null)
            return Value.BadValue;
        var haystack = text;
        if (mode == 1)
        {
            LowerAll(ref haystack, columns);
            LowerAll(ref haystack, rows);
        }

        var lines = new List<List<string>>();
        var line = new List<string>();
        var start = 0;
        for (var i = 0; i < haystack.Length;)
        {
            var length = LongestDelimiter(haystack, i, columns);
            var newLine = false;
            if (length == 0)
            {
                length = LongestDelimiter(haystack, i, rows);
                newLine = length > 0;
            }
            if (length == 0)
            {
                i++;
                continue;
            }
            SplitPart(line, text[start..i], ignore);
            if (newLine)
            {
                SplitLine(lines, line, ignore);
                line = [];
            }
            i += length;
            start = i;
        }
        SplitPart(line, text[start..], ignore);
        SplitLine(lines, line, ignore);
        if (lines.Count == 0)
            return Value.BadCalculation;

        var width = 0;
        foreach (var parts in lines)
            width = Math.Max(width, parts.Count);
        if ((long)lines.Count * width > ArrayValue.Largest)
            return Value.BadNumber;
        var result = new ArrayValue(lines.Count, width);
        var padded = false;
        Value pad = default;
        for (var r = 0; r < lines.Count; r++)
        {
            for (var c = 0; c < width; c++)
            {
                if (c < lines[r].Count)
                {
                    result[r, c] = lines[r][c];
                    continue;
                }
                if (!padded)
                {
                    padded = true;
                    pad = SplitPad(ref a);
                    if (a.Failed)
                        return a.Failure;
                }
                result[r, c] = pad;
            }
        }
        return result;
    }

    static void SplitPart(List<string> line, string part, bool ignore)
    {
        if (!ignore || part.Length > 0)
            line.Add(part);
    }

    static void SplitLine(List<List<string>> lines, List<string> line, bool ignore)
    {
        if (!ignore || line.Count > 0)
            lines.Add(line);
    }

    /// <summary>
    /// What fills the places a row has no part for: #N/A unless pad_with is given; given empty between commas or as
    /// an empty cell it is 0, else the value as it is (measured); several values are #VALUE!.
    /// </summary>
    static Value SplitPad(ref Args a)
    {
        if (a.Absent(5))
            return Value.NA;
        var pad = a[5];
        if (pad.IsReference || pad.IsArray)
        {
            if (Evaluator.Shape(pad) != (1, 1))
                return a.Fail(CellError.Value);
            pad = a.E.One(pad);
        }
        return pad.Kind is Kind.Empty or Kind.Missing ? Value.Zero : pad;
    }

    // ------------------------------------------------------------------------------------------------------------
    // VALUETOTEXT and ARRAYTOTEXT

    /// <summary>
    /// The format VALUETOTEXT and ARRAYTOTEXT take: 0 concise, 1 strict, read as the next lower whole number with one
    /// just below a whole one being that one (measured: 0.9999999 is strict, -0.5 is #VALUE!); -1 for any other.
    /// </summary>
    static int TextFormatArgument(ref Args a, int index)
    {
        var format = a.Near(index, 0);
        return format is 0 or 1 ? format : -1;
    }

    /// <summary>
    /// A value written as text: a number as a formula writes it, a logical value and an error by their names in the
    /// workbook's language, an empty cell as nothing; strictly, a text in quotation marks with those inside doubled. A
    /// rich value is the text a cell shows for it, a number with its own format in that format, a picture its alternative
    /// text; strictly that text stands in quotation marks whatever it is of (measured: "42" for 42 with a field).
    /// </summary>
    static string ValueAsText(Culture culture, bool date1904, in Value value, bool strict) => value.Rich is { } rich
        ? RichShown.Text(rich, culture, date1904) is var shown && strict ? "\"" + shown.Replace("\"", "\"\"") + "\"" : shown : value.Kind switch
    {
        Kind.Number => culture.General(value.Number),
        Kind.Logical => culture.Logical(value.Logical),
        Kind.Error => culture.ErrorText(value.Error),
        Kind.Text => strict ? "\"" + value.Text.Replace("\"", "\"\"") + "\"" : value.Text,
        _ => "",
    };

    /// <summary>
    /// ARRAYTOTEXT(array, format): the values row by row, concise with the list separator and a blank between them
    /// ("1; 2; 3" in German), strict as an array constant is written ("{1;2;3}"). A single value is an array of one,
    /// but a single empty cell and an argument left empty are #VALUE!, an error value given alone is that error
    /// (measured). A result longer than a cell holds is #CALC!.
    /// </summary>
    static Value ArrayAsText(ref Args a)
    {
        var value = a[0];
        if (value.IsError)
            return value;
        var strict = TextFormatArgument(ref a, 1);
        if (a.Failed)
            return a.Failure;
        if (strict < 0 || value.IsMissing)
            return Value.BadValue;
        if (value.IsReference && value.Reference.IsSingleCell)
        {
            value = a.E.One(value);
            if (value.IsEmpty)
                return Value.BadValue;
        }
        if (!a.E.ToArray(value, out var array, out var failure))
            return failure;
        var culture = a.E.Culture;
        // What stands between two values and around them.
        var between = strict == 1 ? culture.ArrayColumnSeparator.ToString() : culture.ListSeparator + " ";
        var nextRow = strict == 1 ? culture.ArrayRowSeparator.ToString() : between;
        // Long before its values are written, a result may be known too long: whole columns are.
        if (array.Count * between.Length > Operators.LongestText)
            return Value.BadCalculation;
        var result = new StringBuilder();
        if (strict == 1)
            result.Append('{');
        for (var r = 0; r < array.Rows; r++)
        {
            for (var c = 0; c < array.Columns; c++)
            {
                if (c > 0)
                    result.Append(between);
                else if (r > 0)
                    result.Append(nextRow);
                var item = array[r, c];
                if (item.IsReference || item.IsArray)
                    return Value.BadCalculation;
                result.Append(ValueAsText(culture, a.E.Calc.Date1904, item, strict == 1));
                if (result.Length > Operators.LongestText)
                    return Value.BadCalculation;
            }
        }
        if (strict == 1)
            result.Append('}');
        return result.Length > Operators.LongestText ? Value.BadCalculation : result.ToString();
    }

    // ------------------------------------------------------------------------------------------------------------
    // NUMBERVALUE

    /// <summary>The longest text NUMBERVALUE reads (measured: 255 characters are read, 256 are #VALUE!, blanks counted).</summary>
    const int LongestNumberText = 255;

    /// <summary>
    /// NUMBERVALUE(text, decimal_separator, group_separator), measured in German. Blanks, tabs and line breaks go
    /// first, wherever they stand. Before the first decimal separator every group separator goes; what follows it is
    /// kept as it is, and the decimal separator becomes the workbook's. What is left is read as a formula reads a
    /// number, a date or a time in the workbook's language ("1.5" with ";" as group separator is the 1st of May),
    /// after percent signs at the end are taken off, each a hundredth ("10%%" is 0.001). Of a separator only the first
    /// character counts; one given empty is #VALUE!, so is the same character for both; a decimal separator that is
    /// the workbook's group separator makes the workbook's decimal separator the group separator (measured:
    /// NUMBERVALUE("1,234", ".") is 1234).
    /// </summary>
    static Value NumberWithSeparators(ref Args a)
    {
        ref readonly var value = ref a[0];
        var culture = a.E.Culture;
        var (point, group) = (culture.DecimalSeparator, culture.GroupSeparator);
        if (!a.Absent(1))
        {
            var given = a.Text(1);
            if (a.Failed)
                return a.Failure;
            if (given.Length == 0 || given.Length > LongestNumberText)
                return Value.BadValue;
            point = given[0];
            if (point == group)
                group = culture.DecimalSeparator;
        }
        if (!a.Absent(2))
        {
            var given = a.Text(2);
            if (a.Failed)
                return a.Failure;
            if (given.Length == 0 || given.Length > LongestNumberText)
                return Value.BadValue;
            group = given[0];
        }
        if (point == group)
            return Value.BadValue;
        var one = value.IsReference ? a.E.One(value) : value;
        string text;
        switch (one.Kind)
        {
            case Kind.Number or Kind.Empty when a.E.Lotus:
                return Value.BadValue;
            case Kind.Number:
                // A number is read as the text a formula makes of it, fifteen digits and the workbook's separators
                // (measured: NUMBERVALUE(1/3) is 0.333333333333333, NUMBERVALUE(1.5, ".") 15, NUMBERVALUE(15, ",", "5") 1).
                text = culture.General(one.Number);
                break;
            case Kind.Empty:
            case Kind.Missing:
                return Value.Zero;
            case Kind.Error:
                return one;
            case Kind.Text:
                text = one.Text;
                break;
            default:
                // A logical value is no text to read (measured: NUMBERVALUE(TRUE) is #VALUE!).
                return Value.BadValue;
        }
        if (text.Length > LongestNumberText)
            return Value.BadValue;
        var written = new StringBuilder(text.Length);
        var pointSeen = false;
        foreach (var c in text)
        {
            if (c is ' ' or '\t' or '\n' or '\r')
                continue;
            if (pointSeen)
                written.Append(c);
            else if (c == point)
            {
                pointSeen = true;
                written.Append(culture.DecimalSeparator);
            }
            else if (c != group)
                written.Append(c);
        }
        var percents = 0;
        while (written.Length > 0 && written[^1] == '%')
        {
            written.Length--;
            percents++;
        }
        if (written.Length == 0)
            return Value.Zero;
        var read = written.ToString();
        double number;
        switch (DigitsAsNumber(read, culture.DecimalSeparator, out number))
        {
            case < 0:
                return Value.BadValue;
            case 0:
                // A percent sign and the currency together are no number (measured: NUMBERVALUE("%5 €") and
                // VALUE("%5€") are #VALUE!, while NUMBERVALUE("5 €%") is 0.05, its percent sign taken off first).
                if (read.Contains('%') && (read.Contains(culture.CurrencySymbol, StringComparison.Ordinal) || read.Contains('€')))
                    return Value.BadValue;
                if (!a.E.Calc.TryNumber(read, out number))
                    return Value.BadValue;
                break;
        }
        for (var i = 0; i < percents; i++)
            number /= 100;
        return number;
    }

    /// <summary>
    /// Digits with a decimal separator and an exponent, a sign before them, read as Excel reads them: the first
    /// fifteen digits kept, the rest zeros; any number of digits, up to the 255 characters NUMBERVALUE takes; the
    /// exponent with as many digits as it has (measured: "1E0000003" is 1000). The number written as d.ddd may have
    /// an exponent from -309 to 307, a zero too, and less than Excel keeps is zero (measured: "1E-309" and
    /// "0,0000001E-302" are 0, "1E-310", "10E307", "0E309" and "0E-400" are #VALUE!). 1 for a number, -1 where the
    /// text has this form but is no number, 0 where it has another form (currency, parentheses, a date).
    /// </summary>
    static int DigitsAsNumber(ReadOnlySpan<char> text, char point, out double number)
    {
        number = 0;
        var i = 0;
        var negative = false;
        if (text.Length > 0 && text[0] is '+' or '-')
            (negative, i) = (text[0] == '-', 1);
        Span<char> kept = stackalloc char[24];
        var (count, shift, digits, seenPoint) = (0, 0, 0, false);
        for (; i < text.Length; i++)
        {
            var c = text[i];
            if (char.IsAsciiDigit(c))
            {
                digits++;
                if (count == 0 && c == '0')
                {
                    if (seenPoint)
                        shift--;
                }
                else if (count < 15)
                {
                    kept[count++] = c;
                    if (seenPoint)
                        shift--;
                }
                else if (!seenPoint)
                    shift++;
            }
            else if (c == point && !seenPoint)
                seenPoint = true;
            else
                break;
        }
        if (digits == 0)
            return 0;
        var exponent = 0;
        if (i < text.Length)
        {
            if (text[i] is not ('E' or 'e'))
                return 0;
            var minus = ++i < text.Length && text[i] == '-';
            if (i < text.Length && text[i] is '+' or '-')
                i++;
            if (i == text.Length)
                return 0;
            for (; i < text.Length; i++)
            {
                if (!char.IsAsciiDigit(text[i]))
                    return 0;
                exponent = Math.Min(exponent * 10 + (text[i] - '0'), 100_000);
            }
            if (minus)
                exponent = -exponent;
        }
        shift += exponent;
        if (count - 1 + shift is > 307 or < -309)
            return -1;
        if (count == 0)
            return 1;
        kept[count++] = 'E';
        shift.TryFormat(kept[count..], out var written, default, System.Globalization.CultureInfo.InvariantCulture);
        number = double.Parse(kept[..(count + written)], System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture);
        if (Arithmetic.TooSmall(number))
            number = 0;
        else if (negative)
            number = -number;
        return 1;
    }
}
