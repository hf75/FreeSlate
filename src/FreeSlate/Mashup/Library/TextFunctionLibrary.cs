using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>
/// The functions that make functions of texts: those that split them (<c>Splitter</c>), put them together
/// (<c>Combiner</c>), and those that compare and replace (<c>Comparer</c>, <c>Replacer</c>). What they do was read off
/// Excel's answers (questions/m/records.txt).
/// </summary>
static class TextFunctionLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Choices("QuoteStyle", "None", "Csv");
        to.Choices("CsvStyle", "QuoteAfterDelimiter", "QuoteAlways");
        Splitters(to);
        Combiners(to);
        Comparers(to);
        to.Function("Replacer.ReplaceText", "(text as nullable text, old as text, new as text) as nullable text",
            c => c.Has(0) && c.Text(1).Length > 0 ? MText.Of(c.Text(0).Replace(c.Text(1), c.Text(2), StringComparison.Ordinal)) : c[0]);
        to.Function("Replacer.ReplaceValue", "(value as any, old as any, new as any) as any", c => MOperators.Equal(c[0], c[1]) ? c[2] : c[0]);
    }

    // --- Lines of a CSV file --------------------------------------------------------------------------------------

    /// <summary>The parts of a line of a CSV file, null for none: what tables do with lists where nobody says how to split.</summary>
    internal static MReference[] Line(MValue line) => line switch
    {
        MNull => [],
        MText text => [.. Split(text.Text, true, false, (place, _) => Fits(text.Text, place, ",")).Select(MText.Of)],
        _ => throw MException.NotOfType(line, MType.Text),
    };

    /// <summary>The line of a CSV file that holds some texts.</summary>
    internal static MText Line(MReference[] parts) => MText.Of(TextLibrary.Together(parts.Select(p => p.Value switch
    {
        MText text => Quoted(text.Text, ","),
        MNull => "",
        var other => throw MException.NotOfType(other, MType.Text),
    }), ","));

    // --- Apart ----------------------------------------------------------------------------------------------------

    /// <summary>
    /// A splitter: a function that makes a list of the parts of a text. Null has no parts. The mark Text.ToText tells
    /// those who split a column that values of other kinds are to be given as texts.
    /// </summary>
    static MFunction Splitter(Call maker, Func<string, IEnumerable<string>> parts) => Splitter(maker, Splitting, parts);

    static MFunction Splitter(Call maker, MFunctionType signature, Func<string, IEnumerable<string>> parts) =>
        (MFunction)MFunction.Made(maker, signature, arguments => arguments[0] switch
        {
            MNull => MList.Empty,
            MText text => MList.OfTexts(parts(text.Text)),
            var other => throw MException.NotOfType(other, MType.Text),
        }).WithMetadata(new MRecord(("Text.ToText", MLogical.True)));

    // Those that split at places say more of what they take than those that look for delimiters.
    static readonly MFunctionType Splitting = LibraryBuilder.Signature("(line as any) as any"), Cutting = LibraryBuilder.Signature("(list as nullable text) as list");

    static void Splitters(LibraryBuilder to)
    {
        to.Function("Splitter.SplitByNothing", "() as function", c => MFunction.Made(c, Splitting, arguments => MList.Of(arguments)));
        to.Function("Splitter.SplitTextByDelimiter", "(delimiter as text, optional quoteStyle as nullable number, optional csvStyle as nullable number) as function", c =>
        {
            var delimiter = Delimiter(c[0]);
            var (quoting, afterDelimiter) = (BinaryLibrary.IsQuoting(c[1], true), IsQuotedAfterDelimiter(c, 2));
            if (!quoting && c.Has(2))
                throw MException.Expression("Where quotes do not count, nothing says how they do.");
            return Splitter(c, text => Split(text, quoting, afterDelimiter, (place, _) => Fits(text, place, delimiter)));
        });
        to.Function("Splitter.SplitTextByAnyDelimiter", "(delimiters as list, optional quoteStyle as nullable number, optional startAtEnd as nullable logical) as function", c =>
        {
            var (delimiters, quoting, fromEnd) = (Delimiters(c, 0, 2), BinaryLibrary.IsQuoting(c[1], true), c.Logical(2));
            return Splitter(c, text => Directed(text, fromEnd, line => Split(line, quoting, false, (place, _) =>
            {
                // The first of the list that fits, not the longest.
                foreach (var delimiter in delimiters)
                {
                    if (Fits(line, place, delimiter) is var length && length > 0)
                        return length;
                }
                return 0;
            })));
        });
        to.Function("Splitter.SplitTextByEachDelimiter", "(delimiters as list, optional quoteStyle as nullable number, optional startAtEnd as nullable logical) as function", c =>
        {
            var (delimiters, quoting, fromEnd) = (Delimiters(c, 0, 2), BinaryLibrary.IsQuoting(c[1], true), c.Logical(2));
            return Splitter(c, text => Directed(text, fromEnd, line => Split(line, quoting, false, (place, cuts) => cuts < delimiters.Length ? Fits(line, place, delimiters[cuts]) : 0)));
        });
        to.Function("Splitter.SplitTextByWhitespace", "(optional quoteStyle as nullable number) as function", c =>
        {
            var quoting = BinaryLibrary.IsQuoting(c[0], true);
            return Splitter(c, text => Split(text, quoting, false, (place, _) =>
            {
                var end = place;
                while (end < text.Length && char.IsWhiteSpace(text[end]))
                    end++;
                return end - place;
            }));
        });
        to.Function("Splitter.SplitTextByLengths", "(lengths as list, optional startAtEnd as nullable logical) as function", c =>
        {
            var (lengths, fromEnd) = (Places(c.List(0)), c.Logical(1));
            return Splitter(c, Cutting, text => Directed(text, fromEnd, line =>
            {
                long at = 0;
                return [.. lengths.Select(length => Part(line, (at += length) - length, length))];
            }));
        });
        to.Function("Splitter.SplitTextByRepeatedLengths", "(length as number, optional startAtEnd as nullable logical) as function", c =>
        {
            var (length, fromEnd) = (Place(c[0]), c.Logical(1));
            return Splitter(c, Cutting, text => Directed(text, fromEnd, line => length == 0 ? [""] : [.. line.Chunk(length).Select(part => new string(part))]));
        });
        to.Function("Splitter.SplitTextByPositions", "(positions as list, optional startAtEnd as nullable logical) as function", c =>
        {
            var (positions, fromEnd) = (Rising(c.List(0)), c.Logical(1));
            return Splitter(c, Cutting, text => Directed(text, fromEnd, line =>
                [.. positions.Select((at, i) => Part(line, at, i + 1 < positions.Length ? positions[i + 1] - at : int.MaxValue))]));
        });
        to.Function("Splitter.SplitTextByRanges", "(ranges as list, optional startAtEnd as nullable logical) as function", c =>
        {
            var (ranges, fromEnd) = (Ranges(c.List(0)), c.Logical(1));
            return Splitter(c, Cutting, text => Directed(text, fromEnd, line => [.. ranges.Select(r => Part(line, r.At, r.Length))]));
        });
        to.Function("Splitter.SplitTextByCharacterTransition", "(before as anynonnull, after as anynonnull) as function", c =>
        {
            var (before, after) = (Test(c[0]), Test(c[1]));
            return Splitter(c, text =>
            {
                var parts = new List<string>();
                var start = 0;
                for (var i = 1; i < text.Length; i++)
                {
                    if (before(text[i - 1]) && after(text[i]))
                    {
                        parts.Add(text[start..i]);
                        start = i;
                    }
                }
                parts.Add(text[start..]);
                return parts;
            });
        });
    }

    /// <summary>Characters a list names, or those a function says yes to.</summary>
    static Func<char, bool> Test(MValue value)
    {
        if (value is MFunction function)
            return c => function.Invoke(MText.Of(c.ToString())) is var said && said is MLogical yes ? yes.IsTrue : throw MException.NotOfType(said, MType.Logical);
        var characters = TextLibrary.Characters(value as MList ?? throw MException.NotOfType(value, MType.Function));
        return characters.Contains;
    }

    /// <summary>
    /// A text split from its beginning, or from its end: that is the same with the text and all delimiters read
    /// backwards, quotes too (measured: <c>a,"b;c,d</c> split from the end is a,b and c and d).
    /// </summary>
    static List<string> Directed(string text, bool fromEnd, Func<string, List<string>> split)
    {
        if (!fromEnd)
            return split(text);
        var parts = split(Backwards(text)).ConvertAll(Backwards);
        parts.Reverse();
        return parts;
    }

    static string Backwards(string text) => string.Create(text.Length, text, static (span, from) =>
    {
        from.CopyTo(span);
        span.Reverse();
    });

    /// <summary>The length of a delimiter where it stands at a place of a text, otherwise 0.</summary>
    static int Fits(string text, int place, string delimiter) => string.CompareOrdinal(text, place, delimiter, 0, delimiter.Length) == 0 ? delimiter.Length : 0;

    /// <summary>
    /// Splits a text at delimiters. Where quotes count they are left out, wherever they stand, two of them in quotes are
    /// one, and delimiters between them are text; one that does not end goes on to the end.
    /// </summary>
    /// <param name="text">The text.</param>
    /// <param name="quoting">Whether quotes count.</param>
    /// <param name="afterDelimiter">Whether quotes count only at the beginning of a part.</param>
    /// <param name="delimiter">The length of the delimiter at a place, 0 where there is none; it is told how often the text was cut before.</param>
    internal static List<string> Split(string text, bool quoting, bool afterDelimiter, Func<int, int, int> delimiter)
    {
        var parts = new List<string>();
        var part = new StringBuilder();
        var (quoted, start) = (false, 0);
        for (var i = 0; i < text.Length;)
        {
            // A delimiter comes before a quote: the quote itself may be one (measured).
            if (!quoted && delimiter(i, parts.Count) is var length && length > 0)
            {
                parts.Add(part.ToString());
                part.Clear();
                start = i += length;
            }
            else if (quoting && text[i] == '"' && (quoted || !afterDelimiter || i == start))
            {
                if (quoted && i + 1 < text.Length && text[i + 1] == '"')
                {
                    part.Append('"');
                    i += 2;
                    continue;
                }
                quoted = !quoted;
                i++;
            }
            else
            {
                part.Append(text[i++]);
            }
        }
        parts.Add(part.ToString());
        return parts;
    }

    static bool IsQuotedAfterDelimiter(Call call, int parameter) => call.Whole(parameter, 1) switch
    {
        0 => true,
        1 => false,
        _ => throw MException.Expression("The number stands for nothing here: CsvStyle.QuoteAfterDelimiter and CsvStyle.QuoteAlways do.", call[parameter]),
    };

    static string Delimiter(MValue value) => (value as MText ?? throw MException.NotOfType(value, MType.Text)).Text is { Length: > 0 } text ? text
        : throw MException.Expression("The delimiter is empty.", value);

    static string[] Delimiters(Call call, int parameter, int backwards) =>
        [.. call.List(parameter).Values.Select(d => d is not MText { Text: { Length: > 0 } text } ? throw NoDelimiters(call.List(parameter)) : call.Logical(backwards) ? Backwards(text) : text)];

    static MException NoDelimiters(MList list) => MException.Expression("The list holds something that is no delimiter.", list);

    static string Part(string text, long at, int length) => at >= text.Length ? "" : text.Substring((int)at, Math.Min(length, text.Length - (int)at));

    /// <summary>A place in a text or a length: whole and not negative.</summary>
    static int Place(MValue value) => PlaceOrNull(value) ?? throw MException.Expression("A number is asked for that is whole and not negative.", value);

    static int? PlaceOrNull(MValue value) => value is MNumber number && number.TryWhole(out var place) && place is >= 0 and <= int.MaxValue ? (int)place : null;

    static int[] Places(MList list) => [.. list.Values.Select(Place)];

    /// <summary>Places in a text, none before the one in front of it.</summary>
    static int[] Rising(MList list)
    {
        var places = Places(list);
        for (var i = 1; i < places.Length; i++)
        {
            if (places[i] < places[i - 1])
                throw MException.Expression("The positions are not in order.", MNumber.Of(places[i]));
        }
        return places;
    }

    /// <summary>Pieces of a text: a list of a position and a length each, null for all that is left.</summary>
    static (int At, int Length)[] Ranges(MList list) => [.. list.Values.Select(range =>
        range is not MList parts || parts.Values.Take(3).ToArray() is not [var at, var length] ? throw NoRange(range)
            : at.IsNull ? throw MException.NotOfType(at, MType.Number)
            : PlaceOrNull(at) is { } start && (length.IsNull ? int.MaxValue : PlaceOrNull(length)) is { } count ? (start, count) : throw NoRange(range))];

    static MException NoRange(MValue range) => MException.Expression("A range is a list of a position and a length.", range);

    // --- Together -------------------------------------------------------------------------------------------------

    static readonly MFunctionType Combining = LibraryBuilder.Signature("(list as list) as text"), Laying = LibraryBuilder.Signature("(fields as list) as text");

    // Two of these are never the same function, unlike two splitters or two that lay texts at places (measured).
    static MFunction Combiner(Func<IEnumerable<string>, string> combine) => MFunction.Of(Combining, arguments => Combined(combine, arguments));

    static MText Combined(Func<IEnumerable<string>, string> combine, MValue[] arguments) => MText.Of(combine(((MList)arguments[0]).Values.Select(item => item switch
    {
        MText text => text.Text,
        MNull => "",
        _ => throw MException.NotOfType(item, MType.Text),
    })));

    static void Combiners(LibraryBuilder to)
    {
        to.Function("Combiner.CombineTextByDelimiter", "(delimiter as text, optional quoteStyle as nullable number) as function", c =>
        {
            var (delimiter, quoting) = (c.Text(0), BinaryLibrary.IsQuoting(c[1], true));
            return Combiner(items => TextLibrary.Together(items.Select(item => quoting ? Quoted(item, delimiter) : item), delimiter));
        });
        to.Function("Combiner.CombineTextByEachDelimiter", "(delimiters as list, optional quoteStyle as nullable number) as function", c =>
        {
            var quoting = BinaryLibrary.IsQuoting(c[1], true);
            string[] delimiters = [.. c.List(0).Values.Select(d => (d as MText ?? throw NoDelimiters(c.List(0))).Text)];
            return Combiner(items =>
            {
                var text = new StringBuilder();
                var i = 0;
                foreach (var item in items)
                {
                    // Behind the last delimiter the items stand one beside the other.
                    if (i > 0 && i <= delimiters.Length)
                        text.Append(delimiters[i - 1]);
                    text.Append(quoting ? Quoted(item, i < delimiters.Length ? delimiters[i] : "") : item);
                    i++;
                    if (text.Length > TextLibrary.Longest)
                        throw TextLibrary.TooLong();
                }
                return text.ToString();
            });
        });
        to.Function("Combiner.CombineTextByLengths", "(lengths as list, optional template as nullable text) as function", c =>
        {
            long at = 0;
            return Laid(c, [.. Places(c.List(0)).Select(length => (At: (at += length) - length, length))], c.TextOrNull(1));
        });
        to.Function("Combiner.CombineTextByPositions", "(positions as list, optional template as nullable text) as function", c =>
        {
            var positions = Rising(c.List(0));
            return Laid(c, [.. positions.Select((at, i) => ((long)at, i + 1 < positions.Length ? positions[i + 1] - at : int.MaxValue))], c.TextOrNull(1));
        });
        to.Function("Combiner.CombineTextByRanges", "(ranges as list, optional template as nullable text) as function",
            c => Laid(c, [.. Ranges(c.List(0)).Select(r => ((long)r.At, r.Length))], c.TextOrNull(1)));
    }

    /// <summary>An item in quotes where it could not be told apart otherwise: with a delimiter, a quote or the end of a line in it.</summary>
    static string Quoted(string item, string delimiter) =>
        item.AsSpan().IndexOfAny("\"\r\n") >= 0 || delimiter.Length > 0 && item.Contains(delimiter, StringComparison.Ordinal) ? $"\"{item.Replace("\"", "\"\"")}\"" : item;

    /// <summary>
    /// Texts laid over a template, or over blanks, each at its place and no longer than it may be. A place without a text
    /// takes an empty one, so that the result reaches up to it; texts without a place are left out.
    /// </summary>
    static MFunction Laid(Call maker, (long At, int Length)[] places, string? template) => MFunction.Made(maker, Laying, arguments => Combined(items =>
    {
        var text = new StringBuilder(template);
        using var next = items.GetEnumerator();
        foreach (var (at, length) in places)
        {
            var item = next.MoveNext() ? next.Current : "";
            if (at + Math.Min(item.Length, length) > TextLibrary.Longest)
                throw TextLibrary.TooLong();
            if (text.Length < at)
                text.Append(' ', (int)at - text.Length);
            for (var i = 0; i < Math.Min(item.Length, length); i++)
            {
                if (at + i < text.Length)
                    text[(int)at + i] = item[i];
                else
                    text.Append(item[i]);
            }
        }
        return text.ToString();
    }, arguments));

    // --- In order -------------------------------------------------------------------------------------------------

    static readonly MFunctionType Comparing = LibraryBuilder.Signature("(x as any, y as any) as number");

    static void Comparers(LibraryBuilder to)
    {
        to.Function("Comparer.Ordinal", "(x as any, y as any) as number", c => MNumber.Of(Math.Sign(Like(c[0], c[1]))));
        to.Function("Comparer.OrdinalIgnoreCase", "(x as any, y as any) as number",
            c => MNumber.Of(Math.Sign(c[0] is MText a && c[1] is MText b ? string.Compare(a.Text, b.Text, StringComparison.OrdinalIgnoreCase) : Like(c[0], c[1]))));
        to.Function("Comparer.FromCulture", "(culture as text, optional ignoreCase as nullable logical) as function", c =>
            new CultureComparer(Comparing, c.Culture(0).Words, c.Logical(1)));
        to.Function("Comparer.Equals", "(comparer as function, x as any, y as any) as logical", c => MLogical.Of(new ComparerEquality(c.Callback(0)).Same(c[1], c[2])));
    }

    /// <summary>The order of two values of one kind; those of two kinds have none here, unlike where lists are sorted (measured).</summary>
    static int Like(MValue a, MValue b) => a.Kind == b.Kind ? Order.Compare(a, b) : throw MException.Operator("<", a, b);
}
