using System.Globalization;
using System.Runtime.InteropServices;
using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// The values of a rule's cells counted as Excel's rules for duplicates and uniques count them (measured against Excel 16,
/// tests/corpus/xlsx/questions/conditions/01-duplicates), which is how COUNTIF finds a cell's value among them:
/// <list type="bullet">
/// <item>Numbers count by their first fifteen digits, and with them the texts that read as a number in the workbook's
/// language: in German "1" and 1, "4,0" and 4, "50%" and 0.5, "15.03.2023" and 45000 are duplicates.</item>
/// <item>Other texts count as formulas compare them, letters in either case alike ("ß" is "ss", "é" is no "e"), blanks,
/// hyphens and all ("a" is not "a "). A text with *, ? or ~ is a pattern: a* is a duplicate beside abc, abc is none
/// beside a*, and "~*" fits "*" alone. A text of more than 255 characters is held against others whole. Signs of
/// comparison in front mean nothing ("&lt;6").</item>
/// <item>Errors count by their kind, logical values by their value and never as the texts that name them, a text of no signs
/// with the others and with the empty cells of the ranges (06-empty), which are neither duplicates nor uniques themselves.
/// Entities, links and pictures count with those that are the same.</item>
/// </list>
/// </summary>
sealed class CountedValues(Workbook book)
{
    /// <summary>The longest text that is read as a number or a pattern.</summary>
    const int LongestPattern = 255;

    readonly Dictionary<double, int> numbers = [];
    readonly Dictionary<string, int> texts = new(StringComparer.Ordinal);
    readonly Dictionary<CellError, int> errors = [];
    readonly Dictionary<RichValue, int> things = [];
    int yes, no, filled;

    /// <summary>How many cells the ranges have, the empty ones too.</summary>
    public long Cells { get; init; }

    /// <summary>All the texts, those that read as numbers too: what patterns are held against.</summary>
    readonly List<string> written = [];
    readonly Dictionary<string, int> patterns = new(StringComparer.Ordinal);
    (string Key, string Text, int Times)[]? forward, backward;

    public void Add(in CellValue value)
    {
        if (!value.IsEmpty)
            filled++;
        switch (value.Kind)
        {
            case ValueKind.Number:
                Count(numbers, Fifteen(value.Number));
                break;
            case ValueKind.Text:
                var text = value.Text;
                written.Add(text);
                if (Reads(text, out var number))
                    Count(numbers, Fifteen(number));
                else
                    Count(texts, Key(text));
                break;
            case ValueKind.Logical when value.Logical:
                yes++;
                break;
            case ValueKind.Logical:
                no++;
                break;
            case ValueKind.Error when value.Rich is { Kind: not RichKind.Error } thing:
                Count(things, thing);
                break;
            case ValueKind.Error:
                Count(errors, value.Error);
                break;
        }

        static void Count<T>(Dictionary<T, int> counts, T key) where T : notnull => CollectionsMarshal.GetValueRefOrAddDefault(counts, key, out _)++;
    }

    /// <summary>How many of the cells a value counts with, itself among them; a pattern may fit none, and is told as two where it fits more.</summary>
    public int Times(in CellValue value) => value.Kind switch
    {
        ValueKind.Number => numbers.GetValueOrDefault(Fifteen(value.Number)),
        ValueKind.Text => Times(value.Text),
        ValueKind.Logical => value.Logical ? yes : no,
        ValueKind.Error when value.Rich is { Kind: not RichKind.Error } thing => things.GetValueOrDefault(thing),
        ValueKind.Error => errors.GetValueOrDefault(value.Error),
        _ => 0,
    };

    int Times(string text)
    {
        if (Reads(text, out var number))
            return numbers.GetValueOrDefault(Fifteen(number));
        if (text.Length > LongestPattern || !Wildcards.Has(text))
            return texts.GetValueOrDefault(Key(text)) + (text.Length == 0 && Cells > filled ? 1 : 0);
        if (patterns.TryGetValue(text, out var known))
            return known;
        // The texts that begin with what the pattern has before its first sign, or end with what it has behind its last,
        // whichever is longer: in a column of questions each is held against a few alone.
        var signs = text.AsSpan();
        var (head, tail) = (text[..signs.IndexOfAny('*', '?', '~')], text[(signs.LastIndexOfAny('*', '?', '~') + 1)..]);
        var ends = tail.Length > head.Length && !text.Contains('~', StringComparison.Ordinal);
        var index = ends ? backward ??= Index(Reversed) : forward ??= Index(Key);
        var key = ends ? Reversed(tail) : Key(head);
        var pattern = new Wildcards(text);
        var times = 0;
        for (var i = First(index, key); i < index.Length && times < 2 && index[i].Key.StartsWith(key, StringComparison.Ordinal); i++)
        {
            if (pattern.Match(index[i].Text, book.Culture))
                times += index[i].Times;
        }
        return patterns[text] = times;
    }

    bool Reads(string text, out double number)
    {
        number = 0;
        return text.Length is > 0 and <= LongestPattern && book.Culture.TryParseNumber(text, book.Date1904, (book.Clock?.Invoke() ?? DateTime.Now).Year, out number);
    }

    /// <summary>One text for all that count as the same. The dotted capital I is another letter than i (measured), its small letter elsewhere.</summary>
    static string Key(string text) => Culture.Alike(text.Replace('\u0130', '\uF8FF'));

    static string Reversed(string text)
    {
        var letters = Key(text).ToCharArray();
        Array.Reverse(letters);
        return new string(letters);
    }

    (string, string, int)[] Index(Func<string, string> key)
    {
        var times = new Dictionary<string, int>(written.Count, StringComparer.Ordinal);
        foreach (var text in written)
            CollectionsMarshal.GetValueRefOrAddDefault(times, text, out _)++;
        var index = new (string, string, int)[times.Count];
        var keys = new string[times.Count];
        var at = 0;
        foreach (var (text, count) in times)
        {
            keys[at] = key(text);
            index[at] = (keys[at], text, count);
            at++;
        }
        Array.Sort(keys, index, StringComparer.Ordinal);
        return index;
    }

    static int First((string Key, string Text, int Times)[] index, string key)
    {
        var (low, high) = (0, index.Length);
        while (low < high)
        {
            var middle = (low + high) / 2;
            if (string.CompareOrdinal(index[middle].Key, key) < 0)
                low = middle + 1;
            else
                high = middle;
        }
        return low;
    }

    static readonly double[] Powers = [1, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15, 1e16, 1e17, 1e18, 1e19, 1e20, 1e21, 1e22];

    /// <summary>A number to fifteen digits, as Excel compares them.</summary>
    internal static double Fifteen(double number)
    {
        if (!double.IsFinite(number) || Math.Abs(number) < 1e15 && Math.Floor(number) == number)
            return number;
        // With a power of ten that is a number itself the product is off by less than a tenth: where it lies near a whole
        // number, the fifteen digits are that number's.
        var size = Math.Abs(number);
        var places = 14 - (int)Math.Floor(Math.Log10(size));
        if (places is >= 0 and <= 22)
        {
            var whole = Math.Round(size * Powers[places]);
            if (whole is >= 1e14 and < 1e15 && Math.Abs(size * Powers[places] - whole) < 0.4)
                return Math.CopySign(whole / Powers[places], number);
        }
        Span<char> digits = stackalloc char[32];
        number.TryFormat(digits, out var length, "E14", CultureInfo.InvariantCulture);
        return double.Parse(digits[..length], NumberStyles.Float, CultureInfo.InvariantCulture);
    }
}
