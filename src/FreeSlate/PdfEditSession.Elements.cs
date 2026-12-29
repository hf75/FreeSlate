namespace FreeSlate;

public sealed partial class PdfEditSession
{
    int[] Chosen(IReadOnlyList<int> pages) => Checked(pages) is { Length:>0 } some ? some : Enumerable.Range(1,PageCount).ToArray();

    /// <summary>Put a text or a picture over the content of pages, or behind it. Whoever has the document read aloud does not
    /// hear it, and it can be taken away again (<see cref="RemovePageElements"/>). It hides nothing: what lies below it stays in
    /// the file.</summary>
    /// <param name="pages">The numbers of the pages, all of them without one.</param>
    public void AddWatermark(PdfWatermark watermark,params IReadOnlyList<int> pages)
    {
        ArgumentNullException.ThrowIfNull(watermark);
        var numbers = Chosen(pages);
        Step("Add watermark",(pdf,plan) => pdf.BuildWatermark(plan,watermark,numbers,CancellationToken));
    }

    /// <summary>Put a color or a picture behind the content of whole pages, for example the paper of a letter from another PDF file.
    /// It stands over what was put behind the pages before.</summary>
    /// <inheritdoc cref="AddWatermark"/>
    public void AddBackground(PdfPageBackground background,params IReadOnlyList<int> pages)
    {
        ArgumentNullException.ThrowIfNull(background);
        var numbers = Chosen(pages);
        Step("Add background",(pdf,plan) => pdf.BuildBackground(plan,background,numbers,CancellationToken));
    }

    /// <summary>Write texts at the upper and the lower edge of pages, for example <c>new PdfHeaderFooter { FooterCenter = "{page} / {pages}" }</c>.
    /// The content of the pages stays where it is, so the margins should have room for them.</summary>
    /// <inheritdoc cref="AddWatermark"/>
    public void AddHeaderFooter(PdfHeaderFooter texts,params IReadOnlyList<int> pages)
    {
        ArgumentNullException.ThrowIfNull(texts);
        var numbers = Chosen(pages);
        Step("Add header and footer",(pdf,plan) => pdf.BuildHeaderFooter(plan,texts,numbers,CancellationToken));
    }

    /// <summary>Give every page a number that no other page of a case has. The pages are numbered in the order in which they
    /// are named.</summary>
    /// <param name="pages">The numbers of the pages, all of them without one.</param>
    /// <returns>The number that comes next, for the first page of the next document.</returns>
    public long AddBatesNumbers(PdfBatesNumbers numbers,params IReadOnlyList<int> pages)
    {
        ArgumentNullException.ThrowIfNull(numbers);
        var chosen = Chosen(pages);
        Step("Add Bates numbers",(pdf,plan) => pdf.BuildBatesNumbers(plan,numbers,chosen,CancellationToken));
        return numbers.First+chosen.Length;
    }

    /// <summary>Take watermarks, backgrounds, headers, footers and numbers away from pages, also those that other programs have
    /// put there, as long as the file says what they are.</summary>
    /// <param name="which">Which of them go.</param>
    /// <param name="pages">The numbers of the pages, all of them without one.</param>
    /// <returns>How many there were.</returns>
    public int RemovePageElements(PdfPageElements which = PdfPageElements.All,params IReadOnlyList<int> pages)
    {
        if ((which & ~PdfPageElements.All) != 0) throw new ArgumentOutOfRangeException(nameof(which));
        var numbers = Chosen(pages);
        int count = 0;
        Step("Remove page elements",(pdf,plan) => count = pdf.BuildElementRemoval(plan,which,numbers,CancellationToken));
        return count;
    }
}
