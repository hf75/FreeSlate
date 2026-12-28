namespace FreeSlate;

/// <summary>What comes along with pages that are taken over from another document. The defaults keep everything that
/// works on its own in the new place.</summary>
public sealed record PdfImportOptions
{
    public static PdfImportOptions Default { get; } = new();

    /// <summary>The bookmarks that lead to the pages, with the headings above them.</summary>
    public bool Bookmarks { get; init; } = true;

    /// <summary>The title of a new bookmark for the first of the pages. The ones that come along stand below it.</summary>
    public string? Heading { get; init; }

    /// <summary>Notes, highlighted text and other comments. Links and form fields always come along.</summary>
    public bool Comments { get; init; } = true;

    /// <summary>The files attached to the other document, where all of its pages are taken over.</summary>
    public bool Attachments { get; init; } = true;

    /// <summary>What the scripts of form fields refer to in their document.</summary>
    public bool Scripts { get; init; } = true;
}
