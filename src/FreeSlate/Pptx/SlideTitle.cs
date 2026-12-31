using System.Text;
using System.Xml.Linq;
using FreeSlate.Rendering;

namespace FreeSlate.Pptx;

/// <summary>What a slide is called in the outline of a PDF: by its title, as in PowerPoint's.</summary>
static class SlideTitle
{
    /// <summary>The slide's entry in the outline: the text of its title in one line, else its number; that of a drawing's page by its number.</summary>
    public static OutlineEntry Entry(SlideContext slide) =>
        new(Of(slide.Slide) is { Length: > 0 } title ? title : $"{(slide.Presentation.Drawing ? "Page" : "Slide")} {slide.Number}", 1, 0, 0);

    /// <summary>The text of a slide's title placeholder in one line; empty for a slide without one.</summary>
    static string Of(XDocument slide)
    {
        var title = slide.Root?.Element(Ns.P + "cSld")?.Element(Ns.P + "spTree")?.Descendants(Ns.P + "sp")
            .FirstOrDefault(s => Placeholders.Ph(s) is { } ph && Placeholders.Type(ph) is "title" or "ctrTitle");
        var text = new StringBuilder();
        foreach (var paragraph in title?.Element(Ns.P + "txBody")?.Elements(Ns.A + "p") ?? [])
        {
            foreach (var run in paragraph.Elements())
                text.Append(run.Name.LocalName is "r" or "fld" ? run.Element(Ns.A + "t")?.Value : " ");
            text.Append(' ');
        }
        return string.Join(' ', text.ToString().Split([' ', '\t', '\r', '\n', '\v'], StringSplitOptions.RemoveEmptyEntries));
    }
}
