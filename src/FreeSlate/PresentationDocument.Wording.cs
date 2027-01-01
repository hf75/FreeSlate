using System.Text;
using System.Xml.Linq;
using FreeSlate.Pptx;

namespace FreeSlate;

/// <summary>How the letters of a text are written, as PowerPoint's Change Case has it.</summary>
public enum LetterCase
{
    /// <summary>The first letter of each sentence large, the others small; words all in capitals stay unless the whole text is.</summary>
    Sentence,

    /// <summary>All small.</summary>
    Lower,

    /// <summary>All large.</summary>
    Upper,

    /// <summary>The first letter of each word large, the others small; words all in capitals stay unless the whole text is.</summary>
    Words,

    /// <summary>Large ones small and small ones large.</summary>
    Toggled,
}

// Letters written large or small, and formats taken away (catalog: text.runs).
public sealed partial class PresentationDocument
{
    /// <summary>Writes letters of a paragraph large or small, as PowerPoint's Change Case does; each keeps its look.</summary>
    /// <param name="offset">Where they begin in the paragraph's text, which is taken for the beginning of a sentence and of a word, as PowerPoint does.</param>
    /// <param name="length">How many they are.</param>
    public void ChangeCase(int paragraph, int offset, int length, LetterCase wanted) => Worded(paragraph, element =>
    {
        var text = Within(element, offset, length);
        SlideEdits.Rewrite(element, offset, Cased(text, wanted));
    });

    /// <summary>
    /// Takes the formats letters have of their own away, so that they look as their place has them look, as PowerPoint's Clear All Formatting does (measured): links and the language stay, and so do the formats of the
    /// paragraph.
    /// </summary>
    /// <param name="offset">Where they begin in the paragraph's text.</param>
    /// <param name="length">How many they are.</param>
    public void ClearFormat(int paragraph, int offset, int length) => Worded(paragraph, element =>
    {
        Within(element, offset, length);
        SlideEdits.Clear(element, offset, length);
    });

    static string Within(XElement paragraph, int offset, int length)
    {
        var text = SlideText.Of(paragraph);
        return offset >= 0 && length >= 0 && offset <= text.Length - length ? text.Substring(offset, length)
            : throw new ArgumentOutOfRangeException(nameof(offset), offset, $"The paragraph has {text.Length} letters.");
    }

    /// <summary>Changes the text of a paragraph, whose shape fits it anew, and whose table gives its row the height it needs.</summary>
    void Worded(int paragraph, Action<XElement> change)
    {
        var slide = Find(paragraph).Slide;
        Edited(edit =>
        {
            edit.Root(slide.Part);
            var element = Paragraph(paragraph).Element;
            change(element);
            var holder = element.Ancestors().First(e => e.Name.LocalName is "sp" or "graphicFrame");
            if (holder.Name.LocalName == "sp")
                Fit(edit, slide.Id, holder);
            else
                new SlideShape(this, slide.Id, ShapeId(holder)).Table?.Settle();
        });
    }

    /// <summary>
    /// A text with its letters large or small. Measured with PowerPoint 365 (ChangeCase of eighteen texts): a word is what stands between spaces; in a text with small letters one all in capitals stays as it is. A sentence
    /// begins behind a stop, a question mark or an exclamation mark, with spaces or without, though not behind a stop that stands alone; quotation marks and brackets before its first letter do not count, a digit does, and
    /// a line break begins none. For the letters of words also a slash and those marks begin one, a hyphen, an apostrophe, a comma and brackets within a word none.
    /// </summary>
    internal static string Cased(string text, LetterCase wanted)
    {
        var all = !text.Any(char.IsLower);
        var made = new StringBuilder(text.Length);
        for (var at = 0; at < text.Length;)
        {
            // A word with all that stands at it, then the spaces behind it.
            var end = at;
            while (end < text.Length && !char.IsWhiteSpace(text[end]))
                end++;
            var word = text.AsSpan(at, end - at);
            var stays = !all && wanted is LetterCase.Sentence or LetterCase.Words && Capital(word);
            for (; at < end; at++)
            {
                var c = text[at];
                made.Append(wanted switch
                {
                    LetterCase.Lower => char.ToLowerInvariant(c),
                    LetterCase.Upper => char.ToUpperInvariant(c),
                    LetterCase.Toggled => char.IsUpper(c) ? char.ToLowerInvariant(c) : char.ToUpperInvariant(c),
                    _ => stays || Begins(made, wanted == LetterCase.Words) ? stays ? c : char.ToUpperInvariant(c) : char.ToLowerInvariant(c),
                });
            }
            for (; at < text.Length && char.IsWhiteSpace(text[at]); at++)
                made.Append(text[at]);
        }
        return made.ToString();

        static bool Capital(ReadOnlySpan<char> word)
        {
            var any = false;
            foreach (var c in word)
            {
                if (char.IsLower(c))
                    return false;
                any |= char.IsUpper(c);
            }
            return any;
        }

        // Whether a letter behind what is there already begins a word, or a sentence.
        static bool Begins(StringBuilder before, bool word)
        {
            var at = before.Length - 1;
            var spaces = false;
            for (; at >= 0; at--)
            {
                var c = before[at];
                if (char.IsLetterOrDigit(c))
                    return false;
                if (c is '\n' or '\r')
                    return true;
                if (c is '!' or '?')
                    return true;
                if (c == '.' && (word || !spaces || at > 0 && !char.IsWhiteSpace(before[at - 1])))
                    return true;
                if (word && (char.IsWhiteSpace(c) || c == '/'))
                    return true;
                // Within a word only these marks let another begin.
                if (!char.IsWhiteSpace(c) && at > 0 && char.IsLetterOrDigit(before[at - 1]))
                    return false;
                spaces |= char.IsWhiteSpace(c);
            }
            return true;
        }
    }
}

public sealed partial class SlideShape
{
    /// <summary>Writes the letters of the shape's text large or small, as PowerPoint's Change Case does; each keeps its look.</summary>
    public void ChangeCase(LetterCase wanted) => All((text, paragraphs) =>
    {
        text = PresentationDocument.Cased(text, wanted);
        var at = 0;
        foreach (var paragraph in paragraphs)
        {
            var length = SlideText.Of(paragraph).Length;
            SlideEdits.Rewrite(paragraph, 0, text.Substring(at, length));
            at += length + 1;
        }
    });

    /// <summary>Takes the formats the letters of the shape's text have of their own away (see <see cref="PresentationDocument.ClearFormat"/>).</summary>
    public void ClearFormat() => All((_, paragraphs) => paragraphs.ForEach(p => SlideEdits.Clear(p, 0, SlideText.Of(p).Length)));

    void All(Action<string, List<XElement>> change) => deck.Edited(edit =>
    {
        if (Element.Element(Ns.P + "txBody") is not { } body)
            throw new InvalidOperationException("The object holds no text.");
        var paragraphs = body.Elements(Ns.A + "p").ToList();
        change(string.Join('\n', paragraphs.Select(SlideText.Of)), paragraphs);
        deck.Fit(edit, Slide, Element);
    });
}
