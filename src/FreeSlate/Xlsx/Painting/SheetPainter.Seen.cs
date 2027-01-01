using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Painting;

// A text of thousands of letters in a cell that does not wrap flows over the empty cells beside it, on paper over page after page, and each page shows a hundred of them. What a page does not show it
// does not carry along: 12,000 such cells took 34 GB otherwise (POI's poc-shared-strings.xlsx, made to use up memory: 110 KB).
abstract partial class SheetPainter
{
    /// <summary>Texts of more letters are cut down to what is seen of them.</summary>
    const int LongText = 256;

    /// <summary>Between which places the line of a cell being drawn is seen; null where nothing is known of that.</summary>
    (double From, double To)? seen;

    /// <summary>Adds a text to what is drawn, a long one without the letters that lie out of sight.</summary>
    void Add(TextItem item, List<SceneItem> drawn)
    {
        if (seen is not { } between || item.Text.Length <= LongText)
            drawn.Add(item);
        else if (Within(item, between.From * Pt - 2 * item.Size, between.To * Pt + 2 * item.Size) is { } left)
            drawn.Add(left);
    }

    /// <summary>The part of a text whose letters reach into the room between two places, each of them where it was; null for none.</summary>
    static TextItem? Within(TextItem item, double from, double to)
    {
        var (text, positions, back) = (item.Text, item.Positions, item.RightToLeft);
        // From right to left a place is the left edge of its letter too, and the one behind the last the left edge of all.
        double Left(int i) => item.X + positions[i];
        double Right(int i) => item.X + (!back ? positions[i + 1] : i > 0 ? positions[i - 1] : item.Width);
        bool Out(int i) => Right(i) < from || Left(i) > to;
        var (first, end) = (0, text.Length);
        while (first < end && Out(first))
            first++;
        while (end > first && Out(end - 1))
            end--;
        if (first == end)
            return null;
        if (first > 0 && char.IsLowSurrogate(text[first]))
            first--;
        if (end < text.Length && char.IsLowSurrogate(text[end]))
            end++;
        if (end - first == text.Length)
            return item;
        var begin = back ? positions[end - 1] : positions[first];
        var places = new double[end - first + 1];
        for (var i = 0; i < places.Length; i++)
            places[i] = positions[first + i] - begin;
        if (back)
            places[^1] = 0;
        return item with { Text = text[first..end], X = item.X + begin, Positions = places, Width = back ? Right(first) - item.X - begin : places[^1] };
    }
}
