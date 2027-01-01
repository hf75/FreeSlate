namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Give a document tags that has none. They say what its pages consist of and in which order it is read: headings, paragraphs,
    /// lists, tables, notes, links, fields and pictures. Programs read a document aloud by them, show it on small screens and copy its text.
    /// <para>A page only says where its letters stand, so all of this is concluded from its looks, as for <see cref="PdfConversion"/>. Whoever
    /// promises that everybody can read the document should have a look at the result. The pages look as before.</para></summary>
    /// <returns>What has been found, and the pictures of which nobody has said yet what they show (see
    /// <see cref="DescribePicture"/>).</returns>
    /// <exception cref="InvalidOperationException">The document has tags already.</exception>
    public PdfTagReport AddTags(PdfTagOptions? options = null)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        PdfTagReport? report = null;
        Step("Add tags",(pdf,plan) => report = pdf.BuildTags(plan,options ?? new(),CancellationToken));
        return report!;
    }
}
