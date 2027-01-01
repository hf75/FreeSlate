using System.Xml.Linq;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Shapes;
using ShapeLook = FreeSlate.Xlsx.ShapeLook;

namespace FreeSlate;

// Letters as WordArt: what fills them, their outline and their effects (catalog: text.fill, text.outline, text.effects), which the same elements say as of shapes (a:rPr, ECMA-376 Part 1, 21.1.2.3.9).
public sealed partial class PresentationDocument
{
    /// <summary>
    /// The fill, the outline and the effects of letters, as WordArt has them: gradients, pictures and patterns in them, a line round them, shadow, glow, reflection; <see cref="TextFormatting"/> has their plain
    /// color. What it says is what the first of the letters say themselves, what is set all of them get. Of a text in a place of a layout or a master it is that of its level.
    /// </summary>
    /// <param name="offset">Where they begin in the paragraph's text.</param>
    /// <param name="length">How many they are; at least one.</param>
    public ShapeLook LetterLook(int paragraph, int offset, int length)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(length);
        var (slide, body, index) = Find(paragraph);
        var text = SlideText.Of(Element(paragraph)).Length;
        if (offset < 0 || offset + length > text)
            throw new ArgumentOutOfRangeException(nameof(offset), offset, $"The paragraph has {text} letters.");
        if (PatternOf(paragraph) is var (page, shape, level))
            return LevelLook(page.Id, shape, [level]);
        return LetterLook(slide.Id, () => SlideEdits.LettersAt(Element(paragraph), offset), (edit, change) => SlideEdits.Letters(Bodies(TreeOf(edit.Root(slide.Part))).ElementAt(body).Body.Elements(Ns.A + "p").ElementAt(index), offset, length, change));
    }

    /// <param name="first">What the first letters say of themselves.</param>
    /// <param name="each">Changes what each of the letters say.</param>
    internal ShapeLook LetterLook(uint slide, Func<XElement?> first, Action<Edit, Action<XElement>> each)
    {
        XElement? now = null;
        return new ShapeLook(() => now ?? first(), () => now ?? throw new InvalidOperationException("Nothing is being changed."), change => Edited(edit => each(edit, letters =>
        {
            var (outer, filled) = (now, Fill(letters));
            now = letters;
            try { change(); }
            finally { now = outer; }
            if (Fill(letters) is var fill && !XNode.DeepEquals(filled, fill))
                SlideEdits.Colored(letters, fill != null);

            static XElement? Fill(XElement letters) => letters.Elements().Where(e => e.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill").Select(e => new XElement(e)).FirstOrDefault();
        }))) { Home = () => (new SlideHome(this, slide), PartOf(slide)), Below = () => (true, false) };
    }

    /// <summary>The look of the letters of some levels of a place of a layout or a master.</summary>
    internal ShapeLook LevelLook(uint page, uint shape, IReadOnlyList<int> levels) =>
        LetterLook(page, () => LevelSaid(AnyOf(page), Find(page, shape)!, levels[0])?.Element(Ns.A + "defRPr"), (_, change) => Leveled(page, shape, levels, (_, level, _) => change(Dml.Child(level, "defRPr", SlideEdits.ParagraphOrder))));

    /// <summary>What a place of a layout or a master says itself of a level (see LevelOf); null for nothing.</summary>
    XElement? LevelSaid(Slide page, XElement shape, int level) =>
        (page.Part == page.Master && Placeholders.TextStyle(Placeholders.Type(Placeholders.Ph(shape)!)) is ("title" or "body") and var kind
            ? RootOf(page.Part).Element(Ns.P + "txStyles")?.Element(Ns.P + kind + "Style") : shape.Element(Ns.P + "txBody")?.Element(Ns.A + "lstStyle"))?.Element(Ns.A + LevelOrder[level + 1]);
}

public sealed partial class SlideShape
{
    /// <summary>The fill, the outline and the effects of all letters of the shape, as WordArt has them (see <see cref="PresentationDocument.LetterLook(int, int, int)"/>).</summary>
    /// <exception cref="InvalidOperationException">The object holds no text.</exception>
    public ShapeLook LetterLook
    {
        get
        {
            if (Element.Element(Ns.P + "txBody") is not { } text || Element.Name.LocalName != "sp")
                throw new InvalidOperationException("The object holds no text.");
            if (deck.IsPattern(Slide, Element))
                return deck.LevelLook(Slide, Id, [.. PresentationDocument.LevelsOf(Element).DefaultIfEmpty(0)]);
            static bool IsRun(XElement piece) => piece.Name.LocalName is "r" or "fld" or "br";
            static IEnumerable<XElement> Runs(XElement text) => text.Elements(Ns.A + "p").Elements().Where(IsRun);
            return deck.LetterLook(Slide, () => Element.Element(Ns.P + "txBody") is not { } now ? null : Runs(now).FirstOrDefault() is { } run ? run.Element(Ns.A + "rPr") : now.Elements(Ns.A + "p").Elements(Ns.A + "endParaRPr").FirstOrDefault(), (_, change) =>
            {
                var now = Element.Element(Ns.P + "txBody")!;
                foreach (var run in Runs(now).ToList())
                    change(run.Element(Ns.A + "rPr") ?? Led(run));
                // The mark at the end of a paragraph looks as the letters, which those typed there then do.
                foreach (var paragraph in now.Elements(Ns.A + "p"))
                {
                    if (paragraph.Element(Ns.A + "endParaRPr") is { } end)
                        change(end);
                    else if (!paragraph.Elements().Any(IsRun))
                    {
                        paragraph.Add(end = new XElement(Ns.A + "endParaRPr"));
                        change(end);
                    }
                }
            });
        }
    }
}
