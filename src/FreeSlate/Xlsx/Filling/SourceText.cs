namespace FreeSlate.Xlsx.Filling;

/// <summary>The runs of characters a place in a text may be named by.</summary>
enum RunKind
{
    /// <summary>Letters, with an apostrophe between them ("O'Neil").</summary>
    Letters,

    /// <summary>Letters, digits and underlines.</summary>
    Word,
    Digits,
    Capitals,
    Small,

    /// <summary>A capital and the small letters behind it.</summary>
    Capitalized,
}

/// <summary>A text Flash Fill takes parts of, with the runs of its characters.</summary>
sealed class SourceText(string text)
{
    public const int Kinds = 6;

    readonly (int Start, int End)[]?[] runs = new (int, int)[]?[Kinds];

    public string Text { get; } = text;

    /// <summary>The runs of a kind, from the left.</summary>
    public (int Start, int End)[] Runs(RunKind kind) => runs[(int)kind] ??= Find(kind);

    (int, int)[] Find(RunKind kind)
    {
        var found = new List<(int, int)>();
        for (var i = 0; i < Text.Length;)
        {
            var end = EndOf(kind, i);
            if (end > i)
                found.Add((i, end));
            i = Math.Max(end, i + 1);
        }
        return [.. found];
    }

    /// <summary>Where a run that begins at a place ends; the place itself where none begins.</summary>
    int EndOf(RunKind kind, int at)
    {
        var i = at;
        switch (kind)
        {
            case RunKind.Letters:
                while (i < Text.Length && (char.IsLetter(Text[i]) || Text[i] is '\'' or '\u2019' && i > at && i + 1 < Text.Length && char.IsLetter(Text[i + 1])))
                    i++;
                break;
            case RunKind.Word:
                while (i < Text.Length && (char.IsLetterOrDigit(Text[i]) || Text[i] == '_'))
                    i++;
                break;
            case RunKind.Digits:
                while (i < Text.Length && char.IsAsciiDigit(Text[i]))
                    i++;
                break;
            case RunKind.Capitals:
                while (i < Text.Length && char.IsUpper(Text[i]))
                    i++;
                break;
            case RunKind.Small:
                while (i < Text.Length && char.IsLower(Text[i]))
                    i++;
                break;
            case RunKind.Capitalized:
                if (char.IsUpper(Text[i]))
                {
                    i++;
                    while (i < Text.Length && char.IsLower(Text[i]))
                        i++;
                    if (i == at + 1)
                        i = at;
                }
                break;
            default:
                while (i < Text.Length && !char.IsWhiteSpace(Text[i]))
                    i++;
                break;
        }
        return i;
    }

    /// <summary>Where the mark stands for the count-th time, from the left, or from the right for a count below zero; -1 where it does not.</summary>
    public int Mark(string mark, int count)
    {
        var at = -1;
        if (count > 0)
        {
            for (; count > 0; count--)
            {
                at = at + 1 > Text.Length ? -1 : Text.IndexOf(mark, at + 1, StringComparison.Ordinal);
                if (at < 0)
                    return -1;
            }
            return at;
        }
        at = Text.Length;
        for (; count < 0; count++)
        {
            at = at <= 0 ? -1 : Text.LastIndexOf(mark, at - 1, StringComparison.Ordinal);
            if (at < 0)
                return -1;
        }
        return at;
    }
}

/// <summary>What is done to the letters of a part.</summary>
enum LetterCase
{
    AsIs,
    Capitals,
    Small,

    /// <summary>The first letter of each word a capital, the others small.</summary>
    Proper,
}

static class LetterCases
{
    /// <summary>A text with its letters changed, character by character: it stays as long as it was.</summary>
    public static string Change(string text, LetterCase kind)
    {
        if (kind == LetterCase.AsIs)
            return text;
        return string.Create(text.Length, (text, kind), static (into, given) =>
        {
            var (text, kind) = given;
            var inside = false;
            for (var i = 0; i < text.Length; i++)
            {
                var c = text[i];
                into[i] = kind == LetterCase.Capitals || kind == LetterCase.Proper && !inside ? char.ToUpperInvariant(c) : char.ToLowerInvariant(c);
                // An apostrophe does not begin a new word: "o'neil" becomes "O'neil" (measured).
                inside = char.IsLetter(c) || inside && c is '\'' or '\u2019';
            }
        });
    }
}
