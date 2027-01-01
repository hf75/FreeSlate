using System.Xml.Linq;
using FreeSlate.Pptx;

namespace FreeSlate;

/// <summary>A place where a text stands in a presentation: in a shape or a table's cell of a slide, or in its notes.</summary>
/// <param name="Slide">The slide's id.</param>
/// <param name="Shape">The id of the shape or table on the slide; null in the notes.</param>
/// <param name="Cell">The cell of a table.</param>
/// <param name="Paragraph">The paragraph by the id the members that change text take; null in the notes.</param>
/// <param name="Offset">Where it begins in the paragraph.</param>
/// <param name="Text">The text as it stands there.</param>
public sealed record DeckMatch(uint Slide, uint? Shape, (int Row, int Column)? Cell, int? Paragraph, int Offset, string Text);

// Texts found and replaced throughout a presentation, as PowerPoint's Find and Replace does it.
public sealed partial class PresentationDocument
{
    /// <summary>Where a text stands in another, none over the one before it.</summary>
    static List<int> Within(string all, string text, bool matchCase, bool wholeWords)
    {
        var result = new List<int>();
        // Found by the letters alone, so that what is found is as long as what was asked for.
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        for (var at = 0; at <= all.Length - text.Length;)
        {
            at = all.IndexOf(text, at, comparison);
            if (at < 0)
                break;
            static bool IsLetter(char c) => char.IsLetterOrDigit(c) || c == '_';
            var (end, whole) = (at + text.Length, true);
            if (wholeWords)
                whole = !(at > 0 && IsLetter(all[at - 1]) && IsLetter(text[0])) && !(end < all.Length && IsLetter(all[end]) && IsLetter(text[^1]));
            if (whole)
                result.Add(at);
            at = whole ? end : at + 1;
        }
        return result;
    }

    static void Asked(string text)
    {
        ArgumentException.ThrowIfNullOrEmpty(text);
        if (text.Contains('\n') || text.Contains('\r'))
            throw new ArgumentException("A text is found within a paragraph.", nameof(text));
    }

    /// <summary>
    /// Finds a text on all slides, in the order of the slides and of the objects on them, groups and tables among them, and in the notes: as PowerPoint finds it, wherever its letters stand in a paragraph,
    /// however they look. The texts of charts and SmartArt diagrams are not searched.
    /// </summary>
    /// <param name="matchCase">Whether capitals and small letters are told apart.</param>
    /// <param name="wholeWords">Whether it is found only as a word of its own.</param>
    /// <param name="notes">Whether the speaker's notes are searched, too.</param>
    public IReadOnlyList<DeckMatch> Find(string text, bool matchCase = false, bool wholeWords = false, bool notes = true)
    {
        Asked(text);
        var result = new List<DeckMatch>();
        foreach (var slide in slides)
        {
            foreach (var body in slide.Bodies)
            {
                foreach (var (paragraph, id) in body.Element.Elements(Ns.A + "p").Zip(body.Paragraphs))
                {
                    var all = SlideText.Of(paragraph);
                    result.AddRange(Within(all, text, matchCase, wholeWords).Select(at => new DeckMatch(slide.Id, body.Shape, body.Cell, id, at, all.Substring(at, text.Length))));
                }
            }
            if (!notes || NotesPartOf(slide.Id) is not { } part || NotesIn(RootOf(part))?.Element(Ns.P + "txBody") is not { } said)
                continue;
            foreach (var all in said.Elements(Ns.A + "p").Select(SlideText.Of))
                result.AddRange(Within(all, text, matchCase, wholeWords).Select(at => new DeckMatch(slide.Id, null, null, null, at, all.Substring(at, text.Length))));
        }
        return result;
    }

    /// <summary>
    /// Replaces a text by another wherever <see cref="Find(string, bool, bool, bool)"/> finds it, as one change; the new text looks as the first letter it takes the place of. Gives how often it was replaced.
    /// </summary>
    /// <param name="replacement">The new text; empty to take the text away. A line break is "\v".</param>
    public int ReplaceAll(string text, string replacement, bool matchCase = false, bool wholeWords = false, bool notes = true)
    {
        Asked(text);
        ArgumentNullException.ThrowIfNull(replacement);
        if (replacement.Contains('\n') || replacement.Contains('\r'))
            throw new ArgumentException("What takes the place of a text is no more than a paragraph.", nameof(replacement));
        return Edited(edit =>
        {
            var count = 0;
            int Changed(IEnumerable<XElement> paragraphs)
            {
                var here = 0;
                foreach (var paragraph in paragraphs.ToList())
                {
                    var all = SlideText.Of(paragraph);
                    foreach (var at in Within(all, text, matchCase, wholeWords).AsEnumerable().Reverse())
                    {
                        if (all.Substring(at, text.Length) == replacement)
                            continue;
                        SlideEdits.Replace(paragraph, at, text.Length, replacement);
                        here++;
                    }
                }
                count += here;
                return here;
            }
            foreach (var slide in slides)
            {
                // Only slides that hold the text are read to be changed.
                if (slide.Bodies.Any(b => b.Element.Elements(Ns.A + "p").Any(p => Within(SlideText.Of(p), text, matchCase, wholeWords).Count > 0)))
                {
                    foreach (var (shape, _, body) in Bodies(TreeOf(edit.Root(slide.Part))).ToList())
                    {
                        if (Changed(body.Elements(Ns.A + "p")) == 0 || Find(slide.Id, shape) is not { } element)
                            continue;
                        Fit(edit, slide.Id, element);
                        new SlideShape(this, slide.Id, shape).Table?.Settle();
                    }
                }
                if (notes && NotesPartOf(slide.Id) is { } part && NotesIn(edit.Root(part))?.Element(Ns.P + "txBody") is { } said)
                    Changed(said.Elements(Ns.A + "p"));
            }
            return count;
        });
    }

    /// <summary>
    /// Replaces a font by another in everything the slides, the layouts and masters, the notes and the presentation's own text styles name, as PowerPoint's Replace Fonts does; a font of the theme is named by the
    /// theme and replaced there. Gives how many times it was named.
    /// </summary>
    public int ReplaceFont(string font, string other)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(font);
        ArgumentException.ThrowIfNullOrWhiteSpace(other);
        return Edited(edit =>
        {
            var count = 0;
            var themes = MasterParts.Select(m => package.FirstRelationship(m, "theme")).Where(t => t is { External: false } && package.Exists(t.Target)).Select(t => t!.Target);
            var parts = slides.Select(s => s.Part).Concat(slides.Select(s => NotesPartOf(s.Id)).OfType<string>()).Concat(MastersAndLayouts()).Concat(themes).Append(context.PresentationPart).Distinct(StringComparer.OrdinalIgnoreCase);
            foreach (var part in parts)
            {
                if (!Fonts(context.Load(part).Root!).Any())
                    continue;
                foreach (var named in Fonts(edit.Root(part)).ToList())
                {
                    named.SetAttributeValue("typeface", other);
                    // What was said of the shape of the other font's letters.
                    named.Attributes().Where(a => a.Name.LocalName is "panose" or "pitchFamily" or "charset").Remove();
                    count++;
                }
            }
            return count;

            IEnumerable<XElement> Fonts(XElement root) => root.Descendants().Where(e => e.Name.LocalName is "latin" or "ea" or "cs" or "sym" or "buFont" && string.Equals(e.Str("typeface"), font, StringComparison.OrdinalIgnoreCase));
        });
    }
}
