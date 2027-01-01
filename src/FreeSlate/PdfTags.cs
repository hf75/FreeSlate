namespace FreeSlate;

/// <summary>What is said about a document that gets tags.</summary>
public sealed record PdfTagOptions
{
    /// <summary>The language of the document, such as <c>de-DE</c>. Without it the one stays that the document names, and if it names none
    /// it is concluded from its words.</summary>
    public string? Language { get; init; }

    /// <summary>What a picture or a drawing shows, in the words that are read to somebody who does not see it. It is asked for all of them
    /// about which the document says nothing itself. Null if that is not known.</summary>
    public Func<PdfTaggedPicture,string?>? Describe { get; init; }
}

/// <summary>A picture or a drawing among the tags of a document.</summary>
/// <param name="Page">From 1 on.</param>
/// <param name="Area">In points of the page as it is shown.</param>
public sealed record PdfTaggedPicture(int Page,PdfViewBox Area);

/// <summary>What the pages of a document have been found to consist of.</summary>
/// <param name="Undescribed">The pictures and drawings of which nobody has said what they show.</param>
public sealed record PdfTagReport(int Headings,int Paragraphs,int Lists,int Tables,IReadOnlyList<PdfTaggedPicture> Undescribed)
{
    /// <summary>The language of the document, empty if it is not known.</summary>
    public string Language { get; init; } = "";
}
