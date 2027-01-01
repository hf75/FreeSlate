using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A scanned page that has been turned straight.</summary>
/// <param name="Page">Its number, from 1 on.</param>
/// <param name="Angle">How far it has been turned, in degrees. Clockwise if it is positive.</param>
public sealed record PdfStraightenedPage(int Page,double Angle);

public sealed partial class PdfEditSession
{
    /// <summary>Turn scanned pages straight that lie askew, as it happens when paper goes through a scanner. How far they do is concluded from
    /// the lines of their text, so a page without lines stays as it is.
    /// <para>The pictures themselves do not change: they are drawn turned around the middle of the page, with the text that has been recognized
    /// in them and the links and marks on it. What the page has written or drawn itself, for example a page number that came later, stays where
    /// it is. Done before <see cref="RecognizeText"/> this also makes the text easier to read.</para></summary>
    /// <param name="pages">Page numbers from 1 on. All pages that are scans without it, also those with recognized text.</param>
    /// <param name="most">Lines that go up or down by more degrees than this are taken for something else, and by less than a twentieth
    /// of a degree for straight. At most 20.</param>
    /// <returns>The pages that have been turned.</returns>
    public IReadOnlyList<PdfStraightenedPage> StraightenScans(IReadOnlyList<int>? pages = null,double most = 10)
    {
        const double straight = .05;
        ObjectDisposedException.ThrowIf(disposed,this);
        if (!(most > straight && most <= 20)) throw new ArgumentOutOfRangeException(nameof(most),"Expected an angle of at most 20 degrees.");
        document.RequireContentChange();
        document.CheckExtraction();
        var found = new List<PdfStraightenedPage>();
        foreach (int page in document.PagesToRead(pages == null ? null : Checked(pages).Distinct().Order().ToArray(),true,CancellationToken))
            if (TextDirection.Of(document.Scan(page,TextDirection.Resolution,CancellationToken),most,CancellationToken) is double askew && Math.Abs(askew) >= straight) found.Add(new(page,-askew));
        if (found.Count != 0) Step("Straighten scans",(pdf,plan) => pdf.BuildStraightScans(plan,found.ToDictionary(f => f.Page,f => f.Angle),CancellationToken));
        return found.AsReadOnly();
    }
}
