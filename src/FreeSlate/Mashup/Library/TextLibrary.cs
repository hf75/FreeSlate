using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>The functions of texts and characters.</summary>
static class TextLibrary
{
    /// <summary>Which of several places is meant (<c>Occurrence.Type</c>).</summary>
    public enum Occurrence { First, Last, All }

    public static Occurrence OccurrenceOf(Call call, int parameter) => call.Whole(parameter, 0) switch
    {
        0 => Occurrence.First,
        1 => Occurrence.Last,
        2 => Occurrence.All,
        _ => throw MException.Expression("The number stands for nothing here: Occurrence.First, Occurrence.Last and Occurrence.All do.", call[parameter]),
    };

    public static void Add(LibraryBuilder to)
    {
        to.Choices("RelativePosition", "FromStart", "FromEnd");
        to.Function("Text.Length", "(text as nullable text) as nullable number", c => c[0] is MText text ? MNumber.Of(text.Text.Length) : MNull.Value);

        // --- Parts.
        to.Function("Text.At", "(text as nullable text, index as number) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var at = c.Whole(1);
            return at >= 0 && at < c.Text(0).Length ? MText.Of(c.Text(0)[at].ToString()) : throw Outside(c, 1);
        });
        to.Function("Text.Start", "(text as nullable text, count as number) as nullable text", c => c.Has(0) ? MText.Of(c.Text(0)[..Math.Min(Count(c, 1), c.Text(0).Length)]) : MNull.Value);
        to.Function("Text.End", "(text as nullable text, count as number) as nullable text", c => c.Has(0) ? MText.Of(c.Text(0)[^Math.Min(Count(c, 1), c.Text(0).Length)..]) : MNull.Value);
        to.Function("Text.Range", "(text as nullable text, offset as number, optional count as nullable number) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var (start, count) = Range(c, 1, 2);
            return MText.Of(c.Text(0).Substring(start, count));
        });
        to.Function("Text.Middle", "(text as nullable text, start as number, optional count as nullable number) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var text = c.Text(0);
            var start = Math.Min(Count(c, 1), text.Length);
            return MText.Of(text.Substring(start, c.Has(2) ? Math.Min(Count(c, 2), text.Length - start) : text.Length - start));
        });

        // --- Making and changing.
        to.Function("Text.Repeat", "(text as nullable text, count as number) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var (text, count) = (c.Text(0), Count(c, 1));
            return (long)text.Length * count <= Longest ? MText.Of(new StringBuilder(text.Length * count).Insert(0, text, count).ToString()) : throw TooLong();
        });
        to.Function("Text.Insert", "(text as nullable text, offset as number, newText as text) as nullable text", c =>
            !c.Has(0) ? MNull.Value : c.Whole(1) is var at && at >= 0 && at <= c.Text(0).Length ? MText.Of(c.Text(0).Insert(at, c.Text(2))) : throw Outside(c, 1));
        to.Function("Text.Remove", "(text as nullable text, removeChars as any) as nullable text", c => Filter(c, false));
        to.Function("Text.Select", "(text as nullable text, selectChars as any) as nullable text", c => Filter(c, true));
        to.Function("Text.RemoveRange", "(text as nullable text, offset as number, optional count as nullable number) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var (start, count) = Range(c, 1, 2, 1);
            return MText.Of(c.Text(0).Remove(start, count));
        });
        to.Function("Text.Replace", "(text as nullable text, old as text, new as text) as nullable text",
            c => !c.Has(0) ? MNull.Value : c.Text(1).Length == 0 ? c[0] : MText.Of(c.Text(0).Replace(c.Text(1), c.Text(2), StringComparison.Ordinal)));
        to.Function("Text.ReplaceRange", "(text as nullable text, offset as number, count as number, newText as text) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var (start, count) = Range(c, 1, 2);
            return MText.Of(string.Concat(c.Text(0).AsSpan(0, start), c.Text(3), c.Text(0).AsSpan(start + count)));
        });
        to.Function("Text.Reverse", "(text as nullable text) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var characters = c.Text(0).ToCharArray();
            Array.Reverse(characters);
            return MText.Of(new string(characters));
        });
        to.Function("Text.PadStart", "(text as nullable text, count as number, optional character as nullable text) as nullable text", c => c.Has(0) ? MText.Of(c.Text(0).PadLeft(Width(c), Filling(c))) : MNull.Value);
        to.Function("Text.PadEnd", "(text as nullable text, count as number, optional character as nullable text) as nullable text", c => c.Has(0) ? MText.Of(c.Text(0).PadRight(Width(c), Filling(c))) : MNull.Value);
        to.Function("Text.Trim", "(text as nullable text, optional trim as any) as nullable text", c => Trim(c, true, true));
        to.Function("Text.TrimStart", "(text as nullable text, optional trim as any) as nullable text", c => Trim(c, true, false));
        to.Function("Text.TrimEnd", "(text as nullable text, optional trim as any) as nullable text", c => Trim(c, false, true));
        to.Function("Text.Clean", "(text as nullable text) as nullable text", c => c.Has(0) ? MText.Of(string.Concat(c.Text(0).Where(x => !char.IsControl(x)))) : MNull.Value);
        to.Function("Text.Upper", "(text as nullable text, optional culture as nullable text) as nullable text", c => c.Has(0) ? MText.Of(c.Culture(1).Upper(c.Text(0))) : MNull.Value);
        to.Function("Text.Lower", "(text as nullable text, optional culture as nullable text) as nullable text", c => c.Has(0) ? MText.Of(c.Culture(1).Lower(c.Text(0))) : MNull.Value);
        to.Function("Text.Proper", "(text as nullable text, optional culture as nullable text) as nullable text", c => c.Has(0) ? MText.Of(Proper(c.Text(0), c.Culture(1))) : MNull.Value);

        // --- Looking into texts.
        to.Function("Text.Contains", "(text as nullable text, substring as text, optional comparer as nullable function) as nullable logical",
            c => c.Has(0) ? MLogical.Of(TextSearch.Of(c, 2).First(c.Text(0), c.Text(1), 0).Start >= 0) : MNull.Value);
        to.Function("Text.StartsWith", "(text as nullable text, substring as text, optional comparer as nullable function) as nullable logical",
            c => c.Has(0) ? MLogical.Of(TextSearch.Of(c, 2).Starts(c.Text(0), c.Text(1))) : MNull.Value);
        to.Function("Text.EndsWith", "(text as nullable text, substring as text, optional comparer as nullable function) as nullable logical",
            c => c.Has(0) ? MLogical.Of(TextSearch.Of(c, 2).Ends(c.Text(0), c.Text(1))) : MNull.Value);
        to.Function("Text.PositionOf", "(text as text, substring as text, optional occurrence as nullable number, optional comparer as nullable function) as any", c =>
        {
            var places = TextSearch.Of(c, 3).All(c.Text(0), c.Text(1));
            return Places(places, OccurrenceOf(c, 2));
        });
        to.Function("Text.PositionOfAny", "(text as text, characters as list, optional occurrence as nullable number) as any", c =>
        {
            var characters = Characters(c[1]);
            var text = c.Text(0);
            return Places(Enumerable.Range(0, text.Length).Where(i => characters.Contains(text[i])), OccurrenceOf(c, 2));
        });
        to.Function("Text.BeforeDelimiter", "(text as nullable text, delimiter as text, optional index as any) as any", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var at = Delimiter(c.Text(0), c.Text(1), c[2], 0);
            return MText.Of(at < 0 ? c.Text(0) : c.Text(0)[..at]);
        });
        to.Function("Text.AfterDelimiter", "(text as nullable text, delimiter as text, optional index as any) as any", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var at = Delimiter(c.Text(0), c.Text(1), c[2], 0);
            return MText.Of(at < 0 ? "" : c.Text(0)[(at + c.Text(1).Length)..]);
        });
        to.Function("Text.BetweenDelimiters", "(text as nullable text, startDelimiter as text, endDelimiter as text, optional startIndex as any, optional endIndex as any) as any", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var start = Delimiter(c.Text(0), c.Text(1), c[3], 0);
            if (start < 0)
                return MText.Empty;
            start += c.Text(1).Length;
            var end = Delimiter(c.Text(0), c.Text(2), c[4], start);
            return MText.Of(end < 0 ? "" : c.Text(0)[start..end]);
        });

        // --- Apart and together.
        to.Function("Text.ToList", "(text as text) as list", c =>
        {
            var text = c.Text(0);
            return MList.Of([.. text.Select(x => MText.Of(x.ToString()))]);
        });
        to.Function("Text.Split", "(text as text, separator as text) as list", c => c.Text(1).Length == 0 ? MList.Of(c[0]) : MList.OfTexts(c.Text(0).Split(c.Text(1))));
        to.Function("Text.SplitAny", "(text as text, separators as text) as list", c => MList.OfTexts(c.Text(0).Split(c.Text(1).ToCharArray())));
        to.Function("Text.Combine", "(texts as list, optional separator as nullable text) as text", c =>
        {
            var text = new StringBuilder();
            var separator = c.TextOrNull(1) ?? "";
            var first = true;
            foreach (var part in c.List(0).Values)
            {
                if (part.IsNull)
                    continue;
                if (!first)
                    text.Append(separator);
                first = false;
                text.Append(part is MText next ? next.Text : throw MException.NotOfType(part, MType.Text));
                if (text.Length > Longest)
                    throw TooLong();
            }
            return MText.Of(text.ToString());
        });
        to.Function("Text.Format", "(formatString as text, arguments as any, optional culture as nullable text) as text", c => MText.Of(Format(c)));

        // --- Values as texts.
        to.Function("Text.From", "(value as any, optional culture as nullable text) as nullable text", c => From(c[0], c.Culture(1)));
        to.Function("Text.NewGuid", "() as text", _ => MText.Of(Guid.NewGuid().ToString()).WithType(MType.Named["Guid.Type"]));

        to.Function("Character.FromNumber", "(number as nullable number) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var number = c.Whole(0);
            return number is >= 0 and <= 0xFFFF ? MText.Of(((char)number).ToString()) : Rune.IsValid(number) ? MText.Of(new Rune(number).ToString())
                : throw MException.Expression("No character has the number.", c[0]);
        });
        to.Function("Character.ToNumber", "(character as nullable text) as nullable number", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var text = c.Text(0);
            return text.Length == 1 && !char.IsSurrogate(text[0]) ? MNumber.Of(text[0]) : text.Length == 2 && Rune.TryGetRuneAt(text, 0, out var rune) ? MNumber.Of(rune.Value)
                : throw MException.Format("The text is no single character.", c[0]);
        });
        to.Function("Guid.From", "(value as nullable text) as nullable text", c =>
            !c.Has(0) ? MNull.Value : Guid.TryParse(c.Text(0), out var id) ? MText.Of(id.ToString()).WithType(MType.Named["Guid.Type"]) : throw MException.Format("The text is no identifier.", c[0]));
    }

    /// <summary>What a text may hold at most: a formula that asks for more has gone astray.</summary>
    const int Longest = 1 << 28;

    static MException TooLong() => MException.Expression("The text would be longer than texts can be.");

    static MException Outside(Call call, int parameter) => MException.Expression("The place lies outside of the text.", call[parameter]);

    /// <summary>A number of characters: whole and not negative.</summary>
    static int Count(Call call, int parameter) => call.Whole(parameter) is var count && count >= 0 ? count : throw MException.Expression("The number must not be negative.", call[parameter]);

    static int Width(Call call) => Count(call, 1) is var width && width <= Longest ? width : throw TooLong();

    static char Filling(Call call) => call.TextOrNull(2) is not { } text ? ' ' : text.Length == 1 ? text[0] : throw MException.Expression("A text is filled up with one character.", call[2]);

    /// <summary>A place in a text and a number of characters from there, all of which have to be there.</summary>
    static (int Start, int Count) Range(Call call, int offset, int count, int other = -1)
    {
        var length = call.Text(0).Length;
        var start = Count(call, offset);
        if (start > length)
            throw Outside(call, offset);
        var number = call.Has(count) ? Count(call, count) : other >= 0 ? other : length - start;
        return number <= length - start ? (start, number) : throw Outside(call, count);
    }

    /// <summary>Characters given as a text, or as a list of texts of one character.</summary>
    static HashSet<char> Characters(MValue value)
    {
        switch (value)
        {
            case MText text:
                return text.Text.Length == 1 ? [text.Text[0]] : throw MException.Expression("One character is asked for.", text);
            case MList list:
                var characters = new HashSet<char>();
                foreach (var item in list.Values)
                    characters.Add(item is MText { Text.Length: 1 } one ? one.Text[0] : item is MText ? throw MException.Expression("One character is asked for.", item) : throw MException.NotOfType(item, MType.Text));
                return characters;
            default:
                throw MException.NotOfType(value, MType.List);
        }
    }

    static MValue Filter(Call call, bool keep)
    {
        if (!call.Has(0))
            return MNull.Value;
        var characters = Characters(call[1]);
        return MText.Of(string.Concat(call.Text(0).Where(c => characters.Contains(c) == keep)));
    }

    static MValue Trim(Call call, bool start, bool end)
    {
        if (!call.Has(0))
            return MNull.Value;
        var text = call.Text(0);
        var characters = call.Has(1) ? Characters(call[1]) : null;
        var (from, to) = (0, text.Length);
        while (start && from < to && Goes(text[from]))
            from++;
        while (end && to > from && Goes(text[to - 1]))
            to--;
        return MText.Of(text[from..to]);

        bool Goes(char c) => characters?.Contains(c) ?? char.IsWhiteSpace(c);
    }

    static string Proper(string text, MCulture culture)
    {
        var proper = new StringBuilder(text.Length);
        var inWord = false;
        foreach (var c in text)
        {
            var letter = char.IsLetter(c);
            proper.Append(!letter ? c.ToString() : inWord ? culture.Lower(c.ToString()) : culture.Upper(c.ToString()));
            inWord = letter || inWord && c is '\'' or '’';
        }
        return proper.ToString();
    }

    static MValue Places(IEnumerable<int> places, Occurrence occurrence) => occurrence switch
    {
        Occurrence.All => MList.Of([.. places.Select(p => MNumber.Of(p))]),
        Occurrence.Last => MNumber.Of(places.LastOrDefault(-1)),
        _ => MNumber.Of(places.FirstOrDefault(-1)),
    };

    /// <summary>The place of a delimiter: the one of a number, counted from the start or from the end; -1 where there are fewer.</summary>
    static int Delimiter(string text, string delimiter, MValue index, int from)
    {
        var (number, backwards) = (0, false);
        switch (index)
        {
            case MNull:
                break;
            case MNumber:
                number = Call.Whole(index);
                break;
            case MList list:
                var parts = list.ToArray();
                if (parts.Length != 2)
                    throw MException.Expression("The place is a number and where to count from.", index);
                (number, backwards) = (Call.Whole(parts[0].Value), Call.Whole(parts[1].Value) == 1);
                break;
            default:
                throw MException.NotOfType(index, MType.Number);
        }
        if (number < 0)
            throw MException.Expression("The number must not be negative.", index);
        if (delimiter.Length == 0)
            return -1;
        if (backwards)
        {
            var end = text.Length;
            while (end > from && text.LastIndexOf(delimiter, end - 1, end - from, StringComparison.Ordinal) is var at && at >= 0)
            {
                if (number-- == 0)
                    return at;
                end = at;
            }
            return -1;
        }
        for (var at = text.IndexOf(delimiter, from, StringComparison.Ordinal); at >= 0; at = text.IndexOf(delimiter, at + delimiter.Length, StringComparison.Ordinal))
        {
            if (number-- == 0)
                return at;
        }
        return -1;
    }

    /// <summary>Text.Format: #{0} for an item of a list, #[name] for a field of a record.</summary>
    static string Format(Call call)
    {
        var (format, culture) = (call.Text(0), call.Culture(2));
        var text = new StringBuilder();
        for (var i = 0; i < format.Length; i++)
        {
            if (format[i] != '#' || i + 1 >= format.Length || format[i + 1] is not ('{' or '['))
            {
                text.Append(format[i]);
                continue;
            }
            var end = format.IndexOf(format[i + 1] == '{' ? '}' : ']', i);
            if (end < 0)
                throw MException.Expression("The place for a value does not end.", call[0]);
            var name = format[(i + 2)..end];
            MValue value;
            if (format[i + 1] == '[')
                value = MOperators.Field(call[1], name, false);
            else if (int.TryParse(name, NumberStyles.None, CultureInfo.InvariantCulture, out var place))
                value = MOperators.Item(call[1], MNumber.Of(place), false);
            else
                throw MException.Expression("The place for an item of the list is no number.", call[0]);
            text.Append((From(value, culture) as MText)?.Text);
            i = end;
        }
        return text.ToString();
    }

    /// <summary>A value as a text, as the region writes it (<c>Text.From</c>).</summary>
    public static MValue From(MValue value, MCulture culture) => value switch
    {
        MNull => MNull.Value,
        MText => value,
        MLogical logical => MText.Of(logical.IsTrue ? "true" : "false"),
        MNumber number => MText.Of(NumberWriter.Plain(number, culture.Numbers)),
        MDate date => MText.Of(MomentWriter.Write(date.Start, null, "d", culture)),
        MTime time => MText.Of(MomentWriter.Write(new DateTime(time.SinceMidnight.Ticks % TimeSpan.TicksPerDay), null, "t", culture)),
        MDateTime moment => MText.Of(MomentWriter.Write(moment.Moment, null, "G", culture)),
        MDateTimeZone moment => MText.Of(MomentWriter.Write(moment.Moment.DateTime, moment.Moment.Offset, culture.Dates.ShortDatePattern + " " + culture.Dates.LongTimePattern + " zzz", culture)),
        MDuration duration => MText.Of(duration.Length.ToString("c", CultureInfo.InvariantCulture)),
        MBinary binary => MText.Of(Convert.ToBase64String(binary.Bytes)),
        _ => throw MException.Expression("The value cannot be made a text.", value),
    };
}
