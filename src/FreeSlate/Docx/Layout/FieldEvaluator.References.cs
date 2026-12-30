using System.Text;

namespace FreeSlate.Docx.Layout;

/// <content>
/// What references of OpenDocument texts show where Word's fields show something else: the numbers of paragraphs and whether what they
/// refer to stands above or below (measured with LibreOffice 26.8).
/// </content>
public sealed partial class FieldEvaluator
{
    /// <summary>
    /// The number a reference shows of a paragraph: its own alone (\n), behind those of the levels it stands in as far as it does not show
    /// them itself (\w), or behind those only where the reference itself does not stand in the same (\r), which counts from the last
    /// paragraph of the list before it. A full stop at the end goes; with \t so does all that is no number, but for a few signs.
    /// </summary>
    string NumberOf(ParagraphBlock paragraph, ParagraphBlock? from, List<string> words)
    {
        if (paragraph.Label is not { } label)
            return "";
        var bare = words.Contains("\\t");
        var result = Shown(label, bare);
        if (!words.Contains("\\n") && label.List is { } list)
        {
            var known = from != null && words.Contains("\\r") ? Path(list, Order.GetValueOrDefault(from.Id)) : [];
            var first = FirstShown(paragraph);
            foreach (var above in Path(list, Order.GetValueOrDefault(paragraph.Id)).Skip(1).Where(p => (p.Format.NumberingLevel ?? 0) < first))
            {
                if (known.Contains(above))
                    break;
                result = Shown(above.Label!, bare) + result;
                first = FirstShown(above);
            }
        }
        return result.TrimEnd('.');
    }

    /// <summary>The last paragraph of a list up to a place in the text, before it those of the higher levels it stands in.</summary>
    List<ParagraphBlock> Path(string list, int at)
    {
        var result = new List<ParagraphBlock>();
        var level = int.MaxValue;
        for (var i = Math.Min(at, Paragraphs.Count - 1); i >= 0 && level > 0; i--)
        {
            if (Paragraphs[i] is not { Label: { } label } p || label.List != list || (p.Format.NumberingLevel ?? 0) >= level)
                continue;
            level = p.Format.NumberingLevel ?? 0;
            result.Add(p);
        }
        return result;
    }

    /// <summary>The highest level whose number a paragraph's label shows.</summary>
    static int FirstShown(ParagraphBlock paragraph)
    {
        var level = paragraph.Format.NumberingLevel ?? 0;
        var text = paragraph.Label!.Level.Text ?? "";
        for (var i = text.IndexOf('%'); i >= 0 && i + 1 < text.Length; i = text.IndexOf('%', i + 1))
        {
            if (text[i + 1] is >= '1' and <= '9')
                level = Math.Min(level, text[i + 1] - '1');
        }
        return level;
    }

    /// <summary>A label's text, that of a bullet none; or what stays of it where all that is no number is hidden: a few signs, no letters and no spaces.</summary>
    static string Shown(ListLabel label, bool bare)
    {
        if (label.Level.Format == "bullet")
            return "";
        if (!bare || label.Level.Text is not { } pattern)
            return label.Text;
        var result = new StringBuilder();
        var at = 0;
        for (var i = 0; i < pattern.Length;)
        {
            if (pattern[i] == '%' && i + 1 < pattern.Length && pattern[i + 1] is >= '1' and <= '9')
            {
                i += 2;
                // The number goes on to what the level writes behind it.
                var next = pattern.IndexOf('%', i) is >= 0 and var other ? other : pattern.Length;
                var end = next == i ? next == pattern.Length ? label.Text.Length : at + 1 : label.Text.IndexOf(pattern[i..next], Math.Min(at + 1, label.Text.Length), StringComparison.Ordinal);
                end = Math.Clamp(end < 0 ? label.Text.Length : end, at, label.Text.Length);
                result.Append(label.Text, at, end - at);
                at = end;
                continue;
            }
            if ("(),-./:;[\\]{|}".Contains(pattern[i]))
                result.Append(pattern[i]);
            i++;
            at++;
        }
        return result.ToString();
    }

    /// <summary>
    /// Whether what a reference names stands above or below it, in the language of its letters; null in one whose words are not known here,
    /// where the field keeps what it was saved with.
    /// </summary>
    string? Direction(FieldInline field, string bookmark, ParagraphBlock marked, ParagraphBlock? paragraph)
    {
        if (paragraph == null)
            return null;
        var (there, here) = (Order.GetValueOrDefault(marked.Id), Order.GetValueOrDefault(paragraph.Id));
        if (there == here)
        {
            there = paragraph.Content.FindIndex(i => i is BookmarkInline { Name: { } name } && name == bookmark);
            here = paragraph.Content.IndexOf(field);
        }
        var language = field.Format.Language ?? context.Culture.Name;
        return language.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? there < here ? "oben" : "unten"
            : language.StartsWith("en", StringComparison.OrdinalIgnoreCase) ? there < here ? "above" : "below" : null;
    }
}
