using System.Xml.Linq;
using FreeSlate.Pptx;

namespace FreeSlate;

// The text of a shape (catalog: text.runs, text.paragraphs).
public sealed partial class SlideShape
{
    /// <summary>
    /// The text of the shape: its paragraphs with "\n" between them, line breaks within one as "\v"; null for what holds no text (pictures, lines, tables). A text set anew looks throughout as the first paragraph
    /// and its first letters did, as in PowerPoint; <see cref="PresentationDocument.Replace"/> and the others of <see cref="Paragraphs"/> change it bit by bit.
    /// </summary>
    /// <exception cref="InvalidOperationException">The object holds no text.</exception>
    public string? Text
    {
        get => Element is { Name.LocalName: "sp" } shape ? SlideWords.Read(shape.Element(Ns.P + "txBody")) : null;
        set => deck.Edited(edit =>
        {
            if (Element.Name.LocalName != "sp")
                throw new InvalidOperationException("The object holds no text.");
            SlideWords.Write(Element, value ?? "");
            deck.Asks(Slide, Element);
            foreach (var letters in Element.Element(Ns.P + "txBody")!.Elements(Ns.A + "p").Elements().Select(e => e.Name.LocalName == "endParaRPr" ? e : e.Element(Ns.A + "rPr")).Where(e => e != null && e.Attribute("lang") == null))
                letters!.SetAttributeValue("lang", deck.LanguageOf(Slide));
            deck.Fit(edit, Slide, Element);
        });
    }

    /// <summary>The paragraphs of the shape's text by the ids the members of <see cref="PresentationDocument"/> that change text take; none for what holds no text of its own.</summary>
    public IReadOnlyList<int> Paragraphs => deck.ParagraphsOf(Slide, Id);

    /// <summary>Gives all letters of the shape a look (see <see cref="PresentationDocument.Format(int, int, int, TextFormatting)"/>).</summary>
    public void Format(TextFormatting format)
    {
        if (deck.IsPattern(Slide, Element))
            deck.Level(Slide, Id, PresentationDocument.LevelsOf(Element), format);
        else
            Texts(p => SlideEdits.Format(p, 0, SlideText.Of(p).Length, format));
    }

    /// <summary>Gives all paragraphs of the shape a form (see <see cref="PresentationDocument.Format(int, ParagraphFormatting)"/>).</summary>
    public void Format(ParagraphFormatting format)
    {
        if (format.ListLevel == null && deck.IsPattern(Slide, Element))
            deck.Level(Slide, Id, PresentationDocument.LevelsOf(Element), format);
        else
            Texts(p => PresentationDocument.Form(p, format, format.ListLevel == null ? null : deck.LooksOf(Slide, Element)));
    }

    void Texts(Action<XElement> change) => deck.Edited(edit =>
    {
        if (Element.Element(Ns.P + "txBody") is not { } body)
            throw new InvalidOperationException("The object holds no text.");
        foreach (var paragraph in body.Elements(Ns.A + "p").ToList())
            change(paragraph);
        deck.Fit(edit, Slide, Element);
    });
}
