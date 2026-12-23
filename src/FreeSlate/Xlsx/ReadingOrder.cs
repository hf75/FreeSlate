using FreeSlate.Text;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>
/// Which way the texts of cells read, as Excel 16 shows them (measured: tests/corpus/xlsx/view/r-order and r-orderwrap):
/// <list type="bullet">
/// <item>A cell's text is a paragraph from left to right or from right to left as its format says; where it says nothing
/// (0, by the context), what it begins with decides (<see cref="First"/>). Numbers follow the format too: -12 read from
/// right to left shows as "12-".</item>
/// <item>Within the paragraph characters stand as Windows sets them (<see cref="Levels"/>).</item>
/// <item>Texts in the general alignment, justified and distributed ones stand at the right where they begin so that the
/// context would have them read from right to left, whatever the format says and the sheet's direction is.</item>
/// </list>
/// </summary>
static class ReadingOrder
{
    /// <summary>
    /// Whether characters of a text read from right to left, join or combine, so that it is not enough to set them one
    /// after the other.
    /// </summary>
    public static bool Shapes(ReadOnlySpan<char> text)
    {
        var at = text.IndexOfAnyInRange('\u0590', '\uFFFF');
        if (at < 0)
            return false;
        foreach (var c in text[at..])
        {
            if (Joins(c))
                return true;
        }
        return false;
    }

    /// <summary>
    /// Whether a character belongs to a script whose letters read from right to left, join or combine: Hebrew to Thaana,
    /// the scripts of India, Thai to Burmese, Khmer and Mongolian; and half a character beyond the first 65536.
    /// </summary>
    static bool Joins(char c) => c is >= '\u0590' and <= '\u109F' or >= '\u1780' and <= '\u18AF' or '\u200D' or '\u200E' or '\u200F' or >= '\u202A' and <= '\u202E'
        or >= '\uD800' and <= '\uDFFF' or >= '\uFB1D' and <= '\uFDFF' or >= '\uFE70' and <= '\uFEFC';

    /// <summary>
    /// Whether a text begins so that it reads from right to left. In one line at the left or at the right of its cell its
    /// first letter decides, or before it one of the signs from ! to /, which stand for a text from left to right: "1 שלום"
    /// and "@שלום" go from right to left, "1. שלום" and "(שלום)" from left to right. Of a text that is centred, repeated or
    /// wraps only the first character after spaces counts, and all but Hebrew and Arabic letters go from left to right
    /// (r-order). Excel reads a text in the general alignment that begins with a digit by its first character too while it
    /// draws a row in which some cell wraps, whatever stands in that; this looks for its first letter there as anywhere.
    /// </summary>
    public static bool First(ReadOnlySpan<char> text, bool scan)
    {
        foreach (var rune in text.EnumerateRunes())
        {
            // The marks that begin a piece from right to left (U+202B and U+202E) count as its letters do.
            if (rune.Value is 0x202B or 0x202E || Bidi.Classify(rune.Value) is Bidi.Type.R or Bidi.Type.AL)
                return true;
            // Emoji and all else beyond the first 65536 characters count as letters.
            if (Bidi.Classify(rune.Value) == Bidi.Type.L || rune.Value > 0xFFFF)
                return false;
            if (scan ? rune.Value is >= '!' and <= '/' : rune.Value is not (' ' or '\n' or '\r'))
                return false;
        }
        return false;
    }

    /// <summary>Whether a text in a cell aligned so goes simply from left to right, each character right of the one before it.</summary>
    public static bool IsPlain(string text, CellAlignment alignment)
    {
        if (alignment.ReadingOrder == 2)
            return false;
        if (!text.AsSpan().ContainsAnyInRange('\u0590', '\uFFFF'))
            return true;
        return !Shapes(text) && (alignment.ReadingOrder != 0 || !First(text, Scans(alignment)));
    }

    /// <summary>Whether a text aligned so stands in one line at a side of its cell, so that its first letter says which way it reads.</summary>
    public static bool Scans(CellAlignment alignment) => !alignment.WrapText && alignment.Vertical is not (VerticalAlignment.Justify or VerticalAlignment.Distributed)
        && alignment.Horizontal is HorizontalAlignment.General or HorizontalAlignment.Left or HorizontalAlignment.Right;

    /// <summary>
    /// The level of every character of a line in a paragraph from left to right or from right to left; even ones read from
    /// left to right. Windows sets Excel's texts, and not quite as the Unicode algorithm (UAX #9) says: a number counts to
    /// the letters from left to right before it but keeps the level of a number, a mark counts to its script, and brackets
    /// go where the letters in them go if those before them go there too, else both to where the closing one belongs, by
    /// what stands beside it: "abc, def (12)." from right to left shows ".(12) abc, def", and a word in brackets before a
    /// Latin one stays with that. (Asked of Windows for all texts of up to five of six characters and 11,548 random ones:
    /// all with their brackets closed show alike but for brackets right after or in others, 99 of 100 of the random ones.)
    /// </summary>
    public static byte[] Levels(string line, bool fromRight)
    {
        var n = line.Length;
        var levels = new byte[n];
        var (types, blank, number) = (new Bidi.Type[n], new bool[n], new bool[n]);
        var own = fromRight ? Bidi.Type.R : Bidi.Type.L;
        for (var i = 0; i < n; i++)
        {
            var wide = char.IsHighSurrogate(line[i]) && i + 1 < n && char.IsLowSurrogate(line[i + 1]);
            types[i] = Bidi.Classify(wide ? char.ConvertToUtf32(line[i], line[i + 1]) : line[i]);
            if (types[i] == Bidi.Type.NSM)
                types[i] = line[i] is >= '\u0590' and <= '\u08FF' ? Bidi.Type.R : i > 0 ? types[i - 1] : own;
            blank[i] = types[i] is Bidi.Type.WS or Bidi.Type.BN;
            if (wide)
                types[++i] = types[i - 1];
        }
        // Numbers after Arabic letters are Arabic ones; what separates two numbers of a kind or stands beside one goes with them.
        var strong = own;
        for (var i = 0; i < n; i++)
        {
            if (types[i] is Bidi.Type.L or Bidi.Type.R or Bidi.Type.AL)
                strong = types[i];
            else if (types[i] == Bidi.Type.EN && strong == Bidi.Type.AL)
                types[i] = Bidi.Type.AN;
            if (types[i] == Bidi.Type.AL)
                types[i] = Bidi.Type.R;
        }
        for (var i = 1; i < n - 1; i++)
        {
            // A sign of these repeated counts as one: 1--1.
            var end = i + 1;
            while (end < n && line[i] is '+' or '-' or '/' && line[end] == line[i])
                end++;
            if (end < n && types[i - 1] == types[end] && (types[end] == Bidi.Type.EN && types[i] is Bidi.Type.ES or Bidi.Type.CS || types[end] == Bidi.Type.AN && types[i] == Bidi.Type.CS))
                types.AsSpan(i, end - i).Fill(types[end]);
            i = end - 1;
        }
        for (var i = 0; i < n; i++)
        {
            var end = i;
            while (end < n && types[end] == Bidi.Type.ET)
                end++;
            if (end == i)
                continue;
            if (i > 0 && types[i - 1] == Bidi.Type.EN || end < n && types[end] == Bidi.Type.EN)
                types.AsSpan(i, end - i).Fill(Bidi.Type.EN);
            i = end - 1;
        }
        strong = own;
        for (var i = 0; i < n; i++)
        {
            number[i] = types[i] is Bidi.Type.EN or Bidi.Type.AN;
            if (types[i] is Bidi.Type.L or Bidi.Type.R)
                strong = types[i];
            else if (strong == Bidi.Type.L && (types[i] == Bidi.Type.EN || types[i] == Bidi.Type.AN && !fromRight))
                types[i] = Bidi.Type.L;
        }
        Neutrals(line, types, number, own);
        for (var i = 0; i < n; i++)
            levels[i] = (byte)(number[i] ? 2 : types[i] == Bidi.Type.R ? 1 : fromRight ? 2 : 0);
        // Spaces at the end go with the paragraph.
        for (var i = n - 1; i >= 0 && blank[i]; i--)
            levels[i] = (byte)(fromRight ? 1 : 0);
        return levels;
    }

    /// <summary>Gives what is neither letter nor number the direction of what stands on both its sides, else the paragraph's, brackets together.</summary>
    static void Neutrals(string line, Bidi.Type[] types, bool[] number, Bidi.Type own)
    {
        static bool Neutral(Bidi.Type type) => type is not (Bidi.Type.L or Bidi.Type.R or Bidi.Type.EN or Bidi.Type.AN);
        Bidi.Type Side(int at) => (uint)at >= (uint)types.Length ? own : types[at] is Bidi.Type.EN or Bidi.Type.AN ? Bidi.Type.R : types[at];
        var closing = new Dictionary<int, int>();
        var open = new Stack<int>();
        for (var i = 0; i < line.Length; i++)
        {
            if (line[i] is '(' or '[' or '{')
            {
                // As deep as the Unicode algorithm looks for brackets in others.
                if (open.Count == 63)
                    break;
                open.Push(i);
            }
            else if (line[i] is ')' or ']' or '}' && open.Any(o => line[o] == (line[i] == ')' ? '(' : (char)(line[i] - 2))))
            {
                while (line[open.Peek()] != (line[i] == ')' ? '(' : (char)(line[i] - 2)))
                    open.Pop();
                closing.Add(open.Pop(), i);
            }
        }
        foreach (var (from, to) in closing.OrderBy(p => p.Key))
        {
            var (with, against) = (false, false);
            for (var i = from + 1; i < to; i++)
            {
                if (!number[i] && types[i] is Bidi.Type.L or Bidi.Type.R)
                    (with, against) = (with || types[i] == own, against || types[i] != own);
            }
            var before = from - 1;
            while (before >= 0 && Neutral(types[before]))
                before--;
            if (with)
                types[from] = types[to] = own;
            else if (against && Side(before) != own)
                types[from] = types[to] = Side(before);
        }
        // From the end, as an opening bracket goes with its closing one.
        for (var i = types.Length - 1; i >= 0; i--)
        {
            if (!Neutral(types[i]))
                continue;
            var start = i;
            while (start > 0 && Neutral(types[start - 1]))
                start--;
            var bracket = i;
            while (bracket >= start && !(closing.TryGetValue(bracket, out var partner) && partner > i))
                bracket--;
            if (bracket >= start)
                types[bracket] = types[closing[bracket]] == Bidi.Type.L ? Bidi.Type.L : Bidi.Type.R;
            var first = Math.Max(start, bracket + 1);
            if (first <= i)
                types.AsSpan(first, i - first + 1).Fill(Side(first - 1) == Side(i + 1) ? Side(i + 1) : own);
            i = Math.Max(start, bracket);
        }
    }
}
