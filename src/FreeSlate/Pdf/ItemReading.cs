using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    ContentTags? contentTags;
    bool taggedContent;

    /// <summary>14.7. The tags of the content, if the document has some.</summary>
    internal ContentTags? Tags
    {
        get
        {
            if (taggedContent) return contentTags;
            taggedContent = true;
            return contentTags = ContentTags.Of(file,Pairs(file.Dictionary(file.Catalog.Get("StructTreeRoot"))?.Get("ParentTree"),"Nums",rawValues:true));
        }
    }

    /// <summary>A reader that goes through everything a page draws, also what lies on layers that are off. It takes note of the text
    /// that the page has at the moment and of what makes lines and paragraphs.</summary>
    /// <param name="forms">Whether it takes note of the shapes of paths, so that they can be compared.</param>
    /// <param name="paths">Whether it takes note of the paths themselves, so that they can be drawn again.</param>
    internal Interpreter ContentReader(PdfPage page,CancellationToken token,bool forms = false,bool paths = false)
    {
        var eyes = new Interpreter(file,fonts,hidden,page,_ => null) { LayerUsage = activeLayerUsage,ViewZoom = viewZoom };
        return new(file,fonts,new LayerVisibility { IgnoreAll = true },page,_ => null)
        {
            Trace = new(token) { Looks = true, Rules = [], Forms = forms, Paths = paths, Shown = eyes.Visible }, TraceToken = token,
            TextAreas = new(page.Width,page.Height) { Every = true }
        };
    }

    /// <param name="reader">One that has gone through the page.</param>
    /// <param name="tagged">Whether the tags of the document help to find paragraphs.</param>
    /// <param name="insets">Letters and lines that count as one.</param>
    internal PageReading ReadLines(Interpreter reader,PdfPage page,CancellationToken token,bool tagged = true,IReadOnlyList<PageReading.Inset>? insets = null,bool cells = false) =>
        new(reader.TextSoFar,reader.TextAreas!,reader.Trace!,page,tagged ? Tags : null,token,insets,cells);

    internal PageReading ReadLines(int number,CancellationToken token,bool tagged = true)
    {
        var page = Page(number);
        var reader = ContentReader(page,token);
        reader.TracePage();
        return ReadLines(reader,page,token,tagged);
    }
}
