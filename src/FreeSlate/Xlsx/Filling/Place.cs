namespace FreeSlate.Xlsx.Filling;

enum PlaceKind
{
    /// <summary>The beginning of the text.</summary>
    First,

    /// <summary>Its end.</summary>
    Last,

    /// <summary>So many characters from the beginning.</summary>
    FromLeft,

    /// <summary>So many characters from the end.</summary>
    FromRight,

    /// <summary>The beginning of the count-th run of a kind.</summary>
    RunStart,
    RunEnd,

    /// <summary>Before the count-th time a mark stands there.</summary>
    Before,
    After,

    /// <summary>So many characters behind where the part begins: for its end alone.</summary>
    Ahead,
}

/// <summary>
/// A way to say where in a text a part begins or ends: at its ends, so many characters from there, at a run of characters, at a mark.
/// A count above zero counts from the left, one below from the right.
/// </summary>
readonly record struct Place(PlaceKind Kind, int Count = 0, RunKind Run = 0, string? Mark = null)
{
    /// <summary>The place in a text, or -1 where the text has none like it.</summary>
    public int In(SourceText source, int start = 0)
    {
        var length = source.Text.Length;
        switch (Kind)
        {
            case PlaceKind.First:
                return 0;
            case PlaceKind.Last:
                return length;
            case PlaceKind.FromLeft:
                return Count <= length ? Count : -1;
            case PlaceKind.FromRight:
                return Count <= length ? length - Count : -1;
            case PlaceKind.RunStart:
            case PlaceKind.RunEnd:
                {
                    var runs = source.Runs(Run);
                    var index = Count > 0 ? Count - 1 : runs.Length + Count;
                    return index < 0 || index >= runs.Length ? -1 : Kind == PlaceKind.RunStart ? runs[index].Start : runs[index].End;
                }
            case PlaceKind.Before:
                return source.Mark(Mark!, Count);
            case PlaceKind.After:
                return source.Mark(Mark!, Count) is >= 0 and var at ? at + Mark!.Length : -1;
            default:
                return start + Count <= length ? start + Count : -1;
        }
    }

    /// <summary>All the ways to name a place of a text, for the beginning of a part or for its end.</summary>
    public static List<Place> At(SourceText source, int at, bool end)
    {
        var (text, places) = (source.Text, new List<Place>());
        if (at == 0)
            places.Add(new Place(PlaceKind.First));
        if (at == text.Length)
            places.Add(new Place(PlaceKind.Last));
        if (at > 0)
            places.Add(new Place(PlaceKind.FromLeft, at));
        if (at < text.Length)
            places.Add(new Place(PlaceKind.FromRight, text.Length - at));
        for (var kind = 0; kind < SourceText.Kinds; kind++)
        {
            var runs = source.Runs((RunKind)kind);
            for (var i = 0; i < runs.Length; i++)
            {
                if (runs[i].Start == at)
                    Both(PlaceKind.RunStart, i, runs.Length, (RunKind)kind, null);
                if (runs[i].End == at)
                    Both(PlaceKind.RunEnd, i, runs.Length, (RunKind)kind, null);
            }
        }
        for (var length = 1; length <= 2; length++)
        {
            if (at + length <= text.Length && IsMark(text.AsSpan(at, length)))
                Marks(PlaceKind.Before, text.Substring(at, length), at);
            if (at >= length && IsMark(text.AsSpan(at - length, length)))
                Marks(PlaceKind.After, text.Substring(at - length, length), at - length);
        }
        return places;

        void Both(PlaceKind kind, int index, int count, RunKind run, string? mark)
        {
            places.Add(new Place(kind, index + 1, run, mark));
            places.Add(new Place(kind, index - count, run, mark));
        }

        void Marks(PlaceKind kind, string mark, int place)
        {
            var (before, all) = (0, 0);
            for (var i = text.IndexOf(mark, StringComparison.Ordinal); i >= 0; i = i + 1 > text.Length ? -1 : text.IndexOf(mark, i + 1, StringComparison.Ordinal))
            {
                if (i < place)
                    before++;
                all++;
            }
            // Marks that overlap ("---" for "--") are counted alike from both sides only where they do not.
            if (source.Mark(mark, before + 1) == place)
                places.Add(new Place(kind, before + 1, 0, mark));
            if (source.Mark(mark, before - all) == place)
                places.Add(new Place(kind, before - all, 0, mark));
        }
    }

    /// <summary>A mark: a sign that is neither letter nor digit, alone or with a blank before or behind it.</summary>
    static bool IsMark(ReadOnlySpan<char> text)
    {
        var signs = 0;
        foreach (var c in text)
        {
            if (char.IsLetterOrDigit(c))
                return false;
            if (!char.IsWhiteSpace(c))
                signs++;
        }
        return text.Length == 1 || signs > 0;
    }
}
