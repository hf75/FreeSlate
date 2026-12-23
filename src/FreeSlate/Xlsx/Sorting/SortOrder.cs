using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// The order Excel's sort gives lines by their keys (measured, tests/corpus/xlsx/questions/sort/01, 02, 07 and 11):
/// <list type="bullet">
/// <item>ascending: numbers by their value, exactly (0.3 before 0.30000000000000004, which formulas hold alike);
/// texts, the empty text first; FALSE before TRUE; error values, all alike; empty cells last;</item>
/// <item>descending the same backwards, empty cells still last;</item>
/// <item>texts in the order formulas compare them (letters in either case alike, accents and then hyphens and
/// apostrophes counting only between texts the same without them); with match case the case counts after the
/// accents and before the hyphens, the small letter first ("a", "'a", "-a", "A");</item>
/// <item>texts sorted as numbers: a text a formula reads as a number (in the workbook's language: "1,5", "5%",
/// "(5)", " 7", "1e2", and a date) counts as that number;</item>
/// <item>a custom list: the values that are one of its items (letters in either case alike) in the list's order before
/// all others, which follow in their own order; descending all of it backwards;</item>
/// <item>a color or an icon: the lines that have it first, the others after; descending the other way;</item>
/// <item>entities, pictures and links after the texts and before the logical values, in the order <see cref="RichShown.Compare"/>
/// says; errors that are rich values, as #FIELD! is, after the others;</item>
/// <item>a key by a field takes the field's value (see <see cref="RichValue.Listed"/>), its name in letters of either case; numbers with a format of their own, links
/// and pictures, which never have fields, stand among those values as themselves; what else has no such field, empty cells too, is
/// an error, before the errors in cells that are rich values;</item>
/// <item>with a custom list every rich value is the text it shows, a formatted number and an error, too;</item>
/// <item>lines alike by every key keep their order, also where the key is descending.</item>
/// </list>
/// </summary>
sealed class SortOrder : IComparer<int>
{
    /// <summary>What a cell gives a key: the kind's rank (number, text, entity or picture, logical, error, nothing) and the value.</summary>
    internal readonly struct Item(byte rank, double number, object? held)
    {
        public readonly byte Rank = rank;
        public readonly double Number = number;

        /// <summary>A text or a rich value.</summary>
        public readonly object? Held = held;
    }

    internal const byte NumberRank = 0, TextRank = 1, RichRank = 2, LogicalRank = 3, ErrorRank = 4, EmptyRank = 5;

    readonly Item[][] items;
    readonly SortField[] keys;
    readonly Culture culture;
    readonly bool matchCase;

    public SortOrder(SortField[] keys, Item[][] items, Culture culture, bool matchCase)
    {
        (this.keys, this.items, this.culture, this.matchCase) = (keys, items, culture, matchCase);
    }

    /// <summary>What a value gives a key that sorts by values: its kind's rank and the value; a text read as a number where the key says so.</summary>
    internal static Item Of(CellValue value, SortField key, Workbook book)
    {
        if (key.Field is { } field && value.Rich is not { Kind: RichKind.FormattedNumber or RichKind.Link or RichKind.Picture or RichKind.WebPicture or RichKind.Error })
        {
            if (value.Rich?.Listed(field, exact: false) is not { } held)
                return new Item(ErrorRank, 0, null);
            value = held;
        }
        if (value.Rich is { Kind: not RichKind.Error } rich && value.Kind == ValueKind.Error)
            return new Item(RichRank, 0, rich);
        switch (value.Kind)
        {
            case ValueKind.Number:
                return new Item(NumberRank, value.Number, null);
            case ValueKind.Text:
                if (key.TextAsNumbers && book.Calculator.TryNumber(value.Text, out var number))
                    return new Item(NumberRank, number, null);
                return new Item(TextRank, 0, value.Text);
            case ValueKind.Logical:
                return new Item(LogicalRank, value.Logical ? 1 : 0, null);
            case ValueKind.Error:
                return new Item(ErrorRank, value.IsRichError ? 1 : 0, null);
            default:
                return new Item(EmptyRank, 0, null);
        }
    }

    /// <summary>What a value gives a key with a custom list: the item's place in the list, or the value itself where it is none.</summary>
    internal static Item Listed(CellValue value, SortField key, Workbook book, Culture culture)
    {
        if (value.Rich is { } rich)
            value = CellValue.From(RichShown.Text(rich, culture, book.Date1904));
        if (value.Kind == ValueKind.Text)
        {
            var list = key.CustomOrder!;
            for (var i = 0; i < list.Count; i++)
            {
                if (culture.Compare(list[i], value.Text) == 0)
                    return new Item(NumberRank, i, null);
            }
        }
        // The other values after the items of the list, each kind a rank further on; the empty cells last still.
        var item = Of(value, key, book);
        return new Item((byte)(item.Rank + 1), item.Number, item.Held);
    }

    /// <summary>What a cell gives a key by color or icon: 0 where it has the key's, 1 where not.</summary>
    internal static Item Marked(bool has) => new(has ? (byte)0 : (byte)1, 0, null);

    public int Compare(int a, int b)
    {
        for (var k = 0; k < keys.Length; k++)
        {
            var order = Compare(items[k][a], items[k][b], keys[k]);
            if (order != 0)
                return order;
        }
        return a.CompareTo(b);
    }

    int Compare(in Item a, in Item b, SortField key)
    {
        // Values listed first: their rank is shifted by one, nothing stays last.
        var last = key.On != SortOn.Values ? byte.MaxValue : key.CustomOrder != null ? EmptyRank + 1 : EmptyRank;
        if (a.Rank == last || b.Rank == last)
            return a.Rank == b.Rank ? 0 : a.Rank == last ? 1 : -1;
        var order = a.Rank != b.Rank ? a.Rank.CompareTo(b.Rank) : Value(a, b);
        return key.Descending ? -order : order;
    }

    int Value(in Item a, in Item b)
    {
        if (a.Held is string text)
            return matchCase ? Cased(text, (string)b.Held!) : culture.Compare(text, (string)b.Held!);
        if (a.Held is RichValue rich)
            return RichShown.Compare(rich, (RichValue)b.Held!, culture);
        return a.Number.CompareTo(b.Number);
    }

    /// <summary>
    /// Two texts in the order a sort with match case gives them: as formulas compare them, but where the texts are the
    /// same without their hyphens and apostrophes the case counts first, the small letter before the capital one, the
    /// first letter that differs deciding.
    /// </summary>
    int Cased(string a, string b)
    {
        var order = culture.Compare(a, b);
        if (order == 0 && string.Equals(a, b, StringComparison.Ordinal))
            return 0;
        var (plainA, plainB) = (Culture.Plain(a), Culture.Plain(b));
        if (culture.Compare(plainA, plainB) != 0)
            return order;
        var length = Math.Min(plainA.Length, plainB.Length);
        for (var i = 0; i < length; i++)
        {
            var (x, y) = (plainA[i], plainB[i]);
            if (x != y && char.ToUpperInvariant(x) == char.ToUpperInvariant(y))
                return char.IsLower(x) ? -1 : 1;
        }
        return order;
    }
}
