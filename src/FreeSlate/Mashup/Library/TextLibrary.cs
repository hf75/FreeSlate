using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>The functions of texts and characters.</summary>
static class TextLibrary
{
    /// <summary>Which of several places is meant (<c>Occurrence.Type</c>).</summary>
    public enum Occurrence { First, Last, All }

    /// <summary>Whatever number is neither the first nor the last means all (measured).</summary>
    public static Occurrence OccurrenceOf(Call call, int parameter) => call.Whole(parameter, 0) switch
    {
        0 => Occurrence.First,
        1 => Occurrence.Last,
        _ => Occurrence.All,
    };

    public static void Add(LibraryBuilder to)
    {
        to.Choices("RelativePosition", "FromStart", "FromEnd");
        to.Function("Text.Length", "(text as nullable text) as nullable Int32.Type", c => c[0] is MText text ? MNumber.Of(text.Text.Length) : MNull.Value);

        // --- Parts.
        to.Function("Text.At", "(text as nullable text, index as number) as nullable Character.Type", c =>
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
            // Unlike Text.RemoveRange it takes what there is where the count goes beyond the end (measured).
            var (text, start) = (c.Text(0), Count(c, 1));
            return start <= text.Length ? MText.Of(string.Concat(text.AsSpan(0, start), c.Text(3), text.AsSpan(start + Math.Min(Count(c, 2), text.Length - start)))) : throw Outside(c, 1);
        });
        to.Function("Text.Reverse", "(text as nullable text) as nullable text", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var characters = c.Text(0).ToCharArray();
            Array.Reverse(characters);
            return MText.Of(new string(characters));
        });
        to.Function("Text.PadStart", "(text as nullable text, count as number, optional character as nullable Character.Type) as nullable text", c => c.Has(0) ? MText.Of(c.Text(0).PadLeft(Width(c), Filling(c))) : MNull.Value);
        to.Function("Text.PadEnd", "(text as nullable text, count as number, optional character as nullable Character.Type) as nullable text", c => c.Has(0) ? MText.Of(c.Text(0).PadRight(Width(c), Filling(c))) : MNull.Value);
        to.Function("Text.Trim", "(text as nullable text, optional trim as any) as nullable text", c => Trim(c, true, true));
        to.Function("Text.TrimStart", "(text as nullable text, optional trim as any) as nullable text", c => Trim(c, true, false));
        to.Function("Text.TrimEnd", "(text as nullable text, optional trim as any) as nullable text", c => Trim(c, false, true));
        to.Function("Text.Clean", "(text as nullable text) as nullable text", c => c.Has(0) ? MText.Of(string.Concat(c.Text(0).Where(x => !char.IsControl(x)))) : MNull.Value);
        to.Function("Text.Upper", "(text as nullable text, optional culture as nullable text) as nullable text", c => c.Has(0) ? MText.Of(c.Culture(1).Upper(c.Text(0))) : MNull.Value);
        to.Function("Text.Lower", "(text as nullable text, optional culture as nullable text) as nullable text", c => c.Has(0) ? MText.Of(c.Culture(1).Lower(c.Text(0))) : MNull.Value);
        to.Function("Text.Proper", "(text as nullable text, optional culture as nullable text) as nullable text", c => c.Has(0) ? MText.Of(Proper(c.Text(0), c.Culture(1))) : MNull.Value);

        // --- Looking into texts.
        to.Function("Text.Contains", "(text as nullable text, substring as text, optional comparer as nullable function) as nullable logical",
            c => c.Has(0) ? MLogical.Of(TextSearch.Of(c, 2).First(c.Text(0), c.Text(1)) >= 0) : MNull.Value);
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
        // Where there are fewer delimiters than were counted, the place is the end of the text, or its beginning where they
        // were counted from the end; and a null is taken for an empty text (all measured).
        to.Function("Text.BeforeDelimiter", "(text as nullable text, delimiter as text, optional index as any) as any", c =>
        {
            var text = c.TextOrNull(0) ?? "";
            return MText.Of(text[..Delimiter(text, c, 1, 2).Start]);
        });
        to.Function("Text.AfterDelimiter", "(text as nullable text, delimiter as text, optional index as any) as any", c =>
        {
            var text = c.TextOrNull(0) ?? "";
            return MText.Of(text[Delimiter(text, c, 1, 2).End..]);
        });
        to.Function("Text.BetweenDelimiters", "(text as nullable text, startDelimiter as text, endDelimiter as text, optional startIndex as any, optional endIndex as any) as any", c =>
        {
            // The second delimiter is looked for from the first on, or from there back where it is to be counted from the end.
            var text = c.TextOrNull(0) ?? "";
            var (before, behind) = Delimiter(text, c, 1, 3);
            if (IndexOf(c[4]).Backwards)
                return MText.Of(text[Delimiter(text[..before], c, 2, 4).End..before]);
            text = text[behind..];
            return MText.Of(text[..Delimiter(text, c, 2, 4).Start]);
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
            MText.Of(Together(c.List(0).Values.Where(part => !part.IsNull).Select(part => (part as MText ?? throw MException.NotOfType(part, MType.Text)).Text), c.TextOrNull(1) ?? "")));
        to.Function("Text.Format", "(formatString as text, arguments as any, optional culture as nullable text) as text", c => MText.Of(Format(c.Text(0), c[1], c.Culture(2))));

        // --- Values as texts.
        to.Function("Text.From", "(value as any, optional culture as nullable text) as nullable text", c => From(c[0], c.Culture(1)));
        to.Function("Text.NewGuid", "() as Guid.Type", c => MText.Of(c.Engine.Answers.Noted(Guid.NewGuid).ToString()));

        to.Function("Character.FromNumber", "(number as nullable number) as nullable Character.Type", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var number = c.Whole(0);
            return Rune.IsValid(number) ? MText.Of(new Rune(number).ToString()) : throw MException.Expression("No character has the number.", c[0]);
        });
        to.Function("Character.ToNumber", "(character as nullable Character.Type) as nullable number", c =>
        {
            if (!c.Has(0))
                return MNull.Value;
            var text = c.Text(0);
            return text.Length == 1 && !char.IsSurrogate(text[0]) ? MNumber.Of(text[0]) : text.Length == 2 && Rune.TryGetRuneAt(text, 0, out var rune) ? MNumber.Of(rune.Value)
                : throw MException.Format("The text is no single character.", c[0]);
        });
        to.Function("Guid.From", "(value as nullable text) as nullable Guid.Type", c =>
            c.TextOrNull(0) is not { Length: > 0 } text ? MNull.Value : Guid.TryParse(text, out var id) ? MText.Of(id.ToString()) : throw MException.Format("The text is no identifier.", c[0]));
        to.Function("Text.InferNumberType", "(text as text, optional culture as nullable text) as type", c => NumberType(c.Text(0), c.Culture(1)));
    }

    /// <summary>The narrowest type for a number as a text writes it: a percentage, an amount of money, a whole number by its size, a double.</summary>
    static MType NumberType(string text, MCulture culture)
    {
        var number = NumberReader.Read(text, culture);
        return MType.Named[text.Contains(culture.Numbers.PercentSymbol, StringComparison.Ordinal) ? "Percentage.Type"
            : text.Contains(culture.Numbers.CurrencySymbol, StringComparison.Ordinal) ? "Currency.Type"
            : !number.TryWhole(out var whole) ? "Double.Type"
            : whole is >= sbyte.MinValue and <= sbyte.MaxValue ? "Int8.Type" : whole is >= short.MinValue and <= short.MaxValue ? "Int16.Type"
            : whole is >= int.MinValue and <= int.MaxValue ? "Int32.Type" : "Int64.Type"];
    }

    /// <summary>What a text may hold at most: a formula that asks for more has gone astray.</summary>
    internal const int Longest = 1 << 28;

    internal static MException TooLong() => MException.Expression("The text would be longer than texts can be.");

    /// <summary>Texts one behind the other with something between them.</summary>
    internal static string Together(IEnumerable<string> parts, string between)
    {
        var text = new StringBuilder();
        var first = true;
        foreach (var part in parts)
        {
            if (!first)
                text.Append(between);
            first = false;
            text.Append(part);
            if (text.Length > Longest)
                throw TooLong();
        }
        return text.ToString();
    }

    static MException Outside(Call call, int parameter) => MException.Expression("The place lies outside of the text.", call[parameter]);

    /// <summary>A number of characters: whole and not negative.</summary>
    static int Count(Call call, int parameter) => call.Whole(parameter) is var count && count >= 0 ? count : throw MException.Expression("The number must not be negative.", call[parameter]);

    static int Width(Call call) => Count(call, 1) is var width && width <= Longest ? width : throw TooLong();

    static char Filling(Call call) => call[2] is MText text ? Character(text) : ' ';

    /// <summary>The one character a text consists of.</summary>
    internal static char Character(MText text) => text.Text.Length == 1 ? text.Text[0] : throw MException.Expression("One character is asked for.", new MRecord(("Value", text)));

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
    internal static HashSet<char> Characters(MValue value) => value switch
    {
        MText text => [Character(text)],
        MList list => [.. list.Values.Select(item => Character(item as MText ?? throw MException.NotOfType(item, MType.Text)))],
        _ => throw MException.Expression("Characters are given as a text or a list of texts.", value),
    };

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
        // No characters are the same as none given: blanks (measured).
        var characters = call.Has(1) && Characters(call[1]) is { Count: > 0 } given ? given : null;
        var (from, to) = (0, text.Length);
        while (start && from < to && Goes(text[from]))
            from++;
        while (end && to > from && Goes(text[to - 1]))
            to--;
        return MText.Of(text[from..to]);

        bool Goes(char c) => characters?.Contains(c) ?? char.IsWhiteSpace(c);
    }

    /// <summary>Capitals behind everything that is no letter, small letters behind letters (measured: "it's 3rd" becomes "It'S 3Rd").</summary>
    static string Proper(string text, MCulture culture)
    {
        var proper = new StringBuilder(text.Length);
        var inWord = false;
        foreach (var c in text)
        {
            var letter = char.IsLetter(c);
            proper.Append(!letter ? c.ToString() : inWord ? culture.Lower(c.ToString()) : culture.Upper(c.ToString()));
            inWord = letter;
        }
        return proper.ToString();
    }

    static MValue Places(IEnumerable<int> places, Occurrence occurrence) => occurrence switch
    {
        Occurrence.All => MList.Of([.. places.Select(p => MNumber.Of(p))]),
        Occurrence.Last => MNumber.Of(places.LastOrDefault(-1)),
        _ => MNumber.Of(places.FirstOrDefault(-1)),
    };

    /// <summary>Which delimiter is meant: a number, or a list of one and from where to count (<c>RelativePosition.Type</c>).</summary>
    static (int Number, bool Backwards) IndexOf(MValue index)
    {
        switch (index)
        {
            case MNull:
                return (0, false);
            case MNumber:
                return (Call.Whole(index), false);
            case MList list:
                var parts = list.ToArray();
                return parts.Length == 2 ? (Call.Whole(parts[0].Value), Call.Whole(parts[1].Value) == 1) : throw MException.Expression("The place is a number and where to count from.", index);
            default:
                throw MException.NotOfType(index, MType.List);
        }
    }

    /// <summary>Where a delimiter begins and ends. Where there is none of the number, that is the end of the text the counting ends at.</summary>
    static (int Start, int End) Delimiter(string text, Call call, int parameter, int which)
    {
        var delimiter = call.Text(parameter);
        if (delimiter.Length == 0)
            throw MException.Expression("The delimiter is empty.", call[parameter]);
        var (number, backwards) = IndexOf(call[which]);
        if (number < 0)
            (number, backwards) = (int.MaxValue, !backwards);
        var place = backwards ? text.Length : 0;
        while (true)
        {
            var at = !backwards ? text.IndexOf(delimiter, place, StringComparison.Ordinal) : place == 0 ? -1 : text.LastIndexOf(delimiter, place - 1, place, StringComparison.Ordinal);
            if (at < 0)
                return backwards ? (0, 0) : (text.Length, text.Length);
            if (number-- == 0)
                return (at, at + delimiter.Length);
            place = backwards ? at : at + delimiter.Length;
        }
    }

    /// <summary>
    /// A text with values in its places (<c>Text.Format</c>): #{0} for an item of a list or a field of a record by its
    /// number, #[name] for a field. Null stands there as "null", a list as "list".
    /// </summary>
    internal static string Format(string format, MValue arguments, MCulture culture)
    {
        if (arguments is not (MList or MRecord))
            throw MException.Expression("The values are given as a list or a record.", arguments.Type);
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
                throw MException.Format("The place for a value does not end.", MNumber.Of(i));
            var name = format[(i + 2)..end];
            MReference? value;
            if (format[i + 1] == '[')
                value = arguments is MRecord named && named.Names.IndexOf(name) is var field && field >= 0 ? named[field] : null;
            else if (int.TryParse(name, NumberStyles.Integer, CultureInfo.InvariantCulture, out var place))
                value = place < 0 ? null : arguments is MList list ? list.At(place) : arguments is MRecord record && place < record.Count ? record[place] : null;
            else
                throw MException.Expression("The place for an item is no number.", MText.Of(name));
            text.Append(value?.Value switch
            {
                null => throw MException.Expression("There is no value for one of the places."),
                { Kind: MKind.Null or MKind.List or MKind.Record or MKind.Table or MKind.Function or MKind.Type } other => other.KindName.ToLowerInvariant(),
                var plain => ((MText)From(plain, culture)).Text,
            });
            if (text.Length > Longest)
                throw TooLong();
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
        _ => throw MException.NotOfType(value, MType.Text),
    };
}
