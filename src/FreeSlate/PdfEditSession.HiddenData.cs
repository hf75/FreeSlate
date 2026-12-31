using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    // What the file that was opened holds of its past.
    (int Versions,int Objects)? past;

    /// <summary>Find what the document holds besides that which its pages show: its properties, attached files, comments, scripts,
    /// text that nobody sees, what lies under something else or beyond the edge of a page, hidden layers and fields, and what
    /// programs and earlier versions of the file have left behind. This only looks at the document, also at one that is signed
    /// or protected against changes.
    /// <para>Something counts as hidden if it can be seen neither on the screen nor on paper as long as nobody changes the settings
    /// of a viewer. Bookmarks, links and the fields of a form can be seen and are not part of it.</para></summary>
    /// <param name="which">What to look for, everything without it.</param>
    /// <returns>What there is, by kind and page. The same as <see cref="RemoveHiddenData"/> would take out.</returns>
    /// <exception cref="NotSupportedException">The pages come from the template of an XFA form.</exception>
    public IReadOnlyList<PdfHiddenItem> FindHiddenData(PdfHiddenData which = PdfHiddenData.All)
    {
        Check(which);
        document.CheckExtraction();
        document.RequireOwnPages();
        if (document.CanContinue) return Found(document);
        // The objects of a damaged file are put in order for this.
        using var copy = document.Next(document.Consolidated(null,CancellationToken));
        return Found(copy);

        IReadOnlyList<PdfHiddenItem> Found(PdfDocument pdf) => pdf.BuildHiddenData(pdf.Source.CreateWholePlan(),which,remove:false,Past(which),CancellationToken);
    }

    /// <summary>Take out of the document what its pages do not show, before it is given to others. Every page looks as it did, on the
    /// screen and on paper. With <c>PdfHiddenData.All &amp; ~PdfHiddenData.RecognizedText</c> the text of scanned pages can still be searched.
    /// <para>A form or a picture that several pages share loses only what is hidden on all of them. Lines and surfaces that reach
    /// into a page stay as a whole. Comments go even if they can be seen. What a document says in its visible text, in
    /// bookmarks and in the names of fields stays, and so do the letters that embedded fonts have.</para>
    /// <para>Undoing the step brings everything back as long as the session lasts; the file that is saved does not have it.</para></summary>
    /// <param name="which">What goes, everything without it.</param>
    /// <returns>What has been taken out, by kind and page.</returns>
    /// <exception cref="InvalidOperationException">Comments are to go, and among them are redaction marks that have not been applied
    /// (<see cref="ApplyRedactions"/>).</exception>
    public IReadOnlyList<PdfHiddenItem> RemoveHiddenData(PdfHiddenData which = PdfHiddenData.All)
    {
        Check(which);
        document.RequireContentChange();
        IReadOnlyList<PdfHiddenItem> gone = [];
        Step("Remove hidden data",(pdf,plan) => gone = pdf.BuildHiddenData(plan,which,remove:true,Past(which),CancellationToken),forget:true);
        return gone;
    }

    void Check(PdfHiddenData which)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        if ((which & ~PdfHiddenData.All) != 0) throw new ArgumentOutOfRangeException(nameof(which));
    }

    // Steps that continue the file leave it as it is at the beginning. One that writes it anew leaves nothing of the past.
    (int,int) Past(PdfHiddenData which)
    {
        if ((which & PdfHiddenData.Leftovers) == 0 || states[at].Bytes != source.Bytes) return default;
        if (past is { } known) return known;
        using var first = document.Next(source.Bytes.Until(source.Length));
        past = (Math.Max(0,first.Revisions.Count-1),first.Source.CountUnused(CancellationToken));
        return past.Value;
    }
}
