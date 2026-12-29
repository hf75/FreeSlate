using System.Text.RegularExpressions;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Black out what the redaction marks of the document cover (<see cref="PdfRedactionMark"/>), also those that another
    /// program has made. In the areas nothing is left of the pages: letters, also invisible ones, parts of lines and
    /// surfaces, and the pixels of pictures are taken out of the file and not only covered, with the links, comments and
    /// fields that reach into them and with what tags say in place of the content. Then the areas get their color and their
    /// text, and the marks are gone.
    /// <para>What is said elsewhere stays: other pages, bookmarks, attachments and the properties of the document, for which
    /// there is <see cref="RemoveHiddenData"/>. How wide a gap in a line is can still be seen. Undoing the step brings everything
    /// back as long as the session lasts; the file that is saved does not have it.</para></summary>
    /// <param name="pages">The pages whose marks are meant, all of them without one.</param>
    /// <returns>How many marks there were.</returns>
    public int ApplyRedactions(params IReadOnlyList<int> pages)
    {
        ArgumentNullException.ThrowIfNull(pages);
        ObjectDisposedException.ThrowIf(disposed,this);
        var places = document.PendingBlackouts(pages.Count == 0 ? Enumerable.Range(1,PageCount) : Checked(pages).Distinct().Order());
        BlackOut("Apply redactions",places,true);
        return places.Count;
    }

    /// <summary>Black out areas of a page without marking them before. Marks that are already there stay, unless they lie in one
    /// of the areas.</summary>
    /// <param name="marks">The areas and how they look afterwards.</param>
    /// <inheritdoc cref="ApplyRedactions"/>
    public void Redact(int page,params IReadOnlyList<PdfRedactionMark> marks)
    {
        Checked([page]);
        ArgumentNullException.ThrowIfNull(marks);
        BlackOut("Redact",marks.Select(m => new PdfDocument.Blackout(page,Checked(m))).ToArray(),false);
    }

    /// <summary>Black out a text wherever it stands, regardless of line breaks.</summary>
    /// <param name="look">How the areas look afterwards, black without one. Its own areas are not regarded.</param>
    /// <param name="pages">The pages to look at, all of them without a list.</param>
    /// <returns>How many places there were.</returns>
    public int RedactText(string text,PdfRedactionMark? look = null,bool matchCase = false,IReadOnlyList<int>? pages = null) =>
        BlackOut(Places(text,matchCase,pages),look);

    /// <summary>Black out everything a pattern finds in the text of the pages, for example one of the <see cref="PdfTextPatterns"/>.</summary>
    /// <inheritdoc cref="RedactText(string, PdfRedactionMark?, bool, IReadOnlyList{int}?)"/>
    public int RedactText(Regex pattern,PdfRedactionMark? look = null,IReadOnlyList<int>? pages = null) =>
        BlackOut(Places(pattern,pages),look);

    int BlackOut(IEnumerable<(int Page,IReadOnlyList<PdfQuad> Areas)> found,PdfRedactionMark? look)
    {
        var places = found.Select(p => new PdfDocument.Blackout(p.Page,Checked((look ?? new([])) with { Areas = p.Areas }))).ToArray();
        BlackOut("Redact text",places,false);
        return places.Length;
    }

    static PdfRedactionMark Checked(PdfRedactionMark mark)
    {
        ArgumentNullException.ThrowIfNull(mark);
        if (mark.Areas == null || mark.Areas.Count == 0 || mark.Areas.Any(a => new[] { a.TopLeft,a.TopRight,a.BottomLeft,a.BottomRight }.Any(p => !(Math.Abs(p.X) <= 1e6 && Math.Abs(p.Y) <= 1e6))))
            throw new ArgumentException("Expected the areas that are to be blacked out.",nameof(mark));
        if (mark.Fill > 0xffffff || mark.Overlay == null || mark.Format == null) throw new ArgumentException("Invalid look of a redaction.",nameof(mark));
        mark.Format.Check(nameof(mark));
        return mark;
    }

    void BlackOut(string name,IReadOnlyList<PdfDocument.Blackout> places,bool marks)
    {
        if (places.Count == 0) return;
        document.RequireContentChange();
        Together(name,() =>
        {
            Step(name,(pdf,plan) => pdf.BuildReachedFields(plan,places,CancellationToken));
            Step(name,(pdf,plan) => pdf.BuildReachedAnnotations(plan,places,marks,CancellationToken));
            Step(name,(pdf,plan) => pdf.BuildBlackout(plan,places,CancellationToken),forget:true);
            document.CheckBlackout(places,CancellationToken);
            Step(name,(pdf,plan) => pdf.BuildCovers(plan,places,marks,CancellationToken));
        });
    }

    // Where a text stands, regardless of the lines it goes over.
    IEnumerable<(int Page,IReadOnlyList<PdfQuad> Areas)> Places(string text,bool matchCase,IReadOnlyList<int>? pages)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        var wanted = pages == null ? null : Checked(pages).ToHashSet();
        PdfPageText? page = null;
        var found = new List<(int,IReadOnlyList<PdfQuad>)>();
        foreach (var hit in document.FindText(text,matchCase,cancellationToken:CancellationToken))
        {
            if (wanted?.Contains(hit.Page) == false) continue;
            if (page?.Page != hit.Page) page = document.PageText(hit.Page);
            if (page.Areas(new(hit.Start,hit.Length)) is { Count:>0 } areas) found.Add((hit.Page,areas));
        }
        return found;
    }

    IEnumerable<(int Page,IReadOnlyList<PdfQuad> Areas)> Places(Regex pattern,IReadOnlyList<int>? pages)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(pattern);
        var found = new List<(int,IReadOnlyList<PdfQuad>)>();
        foreach (int number in pages == null ? Enumerable.Range(1,PageCount) : Checked(pages).Distinct().Order())
        {
            CancellationToken.ThrowIfCancellationRequested();
            var page = document.PageText(number);
            foreach (Match match in pattern.Matches(page.Text))
                if (match.Length != 0 && page.Areas(new(match.Index,match.Length)) is { Count:>0 } areas) found.Add((number,areas));
        }
        return found;
    }
}
