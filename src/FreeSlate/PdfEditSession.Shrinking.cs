namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Make the document take less room. Pictures that have more pixels than anybody can see at the size at which the pages
    /// show them lose some, photos are compressed as far as the quality allows, and fonts are cut down to the letters in use. Text,
    /// drawings, forms and comments look exactly as they did. The rest is a matter of saving: <see cref="PdfSaveOptions.Smallest"/>
    /// packs everything else as small as it goes without a loss, and <see cref="RemoveHiddenData"/> takes out what nobody needs.
    /// <para>A picture that is shown in several places has enough pixels for the largest one. Those that belong to comments and
    /// fields, or to a repeated pattern, stay as they are. Undoing the step brings everything back as long as the session
    /// lasts.</para></summary>
    /// <param name="options">How small, and at what quality. Without them pictures are ready for the screen and the office printer.</param>
    /// <returns>How many bytes less the pictures and fonts take. Zero if there was nothing to gain.</returns>
    public long Shrink(PdfShrinkOptions? options = null)
    {
        options ??= new();
        options.Check(nameof(options));
        ObjectDisposedException.ThrowIf(disposed,this);
        long saved = 0;
        Step("Shrink",(pdf,plan) => saved = pdf.BuildShrunk(plan,options,CancellationToken),forget:true);
        document.Written.Clear();
        return saved;
    }
}
