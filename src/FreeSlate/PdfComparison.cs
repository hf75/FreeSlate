using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>What two versions of a document can differ in.</summary>
[Flags]
public enum PdfComparedContent
{
    None = 0,
    /// <summary>Pages that have been inserted, deleted or moved, or that have another size.</summary>
    Pages = 1,
    /// <summary>What the pages say. The end of a line or of a page is no difference.</summary>
    Text = 2,
    /// <summary>The font, the size, the style and the color of text that both versions have.</summary>
    Formatting = 4,
    Pictures = 8,
    /// <summary>Lines and surfaces. A table whose rows have become higher is the same one.</summary>
    Drawings = 16,
    /// <summary>Links by where they lead.</summary>
    Links = 32,
    Comments = 64,
    /// <summary>Fields of forms by their values.</summary>
    Fields = 128,
    All = 255
}

/// <summary>How two versions of a document are compared.</summary>
public sealed record PdfComparisonOptions
{
    public PdfComparedContent Content { get; init; } = PdfComparedContent.All;

    /// <summary>Whether capital and small letters are different.</summary>
    public bool MatchCase { get; init; } = true;

    /// <summary>The pages of the old version, all of them if there are none.</summary>
    public IReadOnlyList<int> PagesBefore { get; init; } = [];

    /// <summary>The pages of the new version, all of them if there are none.</summary>
    public IReadOnlyList<int> PagesAfter { get; init; } = [];

    /// <summary>Whether text, pictures and drawings count that nobody can see (<see cref="PdfPageItem.Hidden"/>). The text that has been
    /// recognized on a scanned page always does.</summary>
    public bool Hidden { get; init; }
}

public enum PdfDifferenceKind { Inserted, Deleted, Changed, Moved }

/// <summary>Where something stands in one of the two versions.</summary>
/// <param name="Areas">The places it fills. For something that this version does not have it is a line without a width where it would be.</param>
public sealed record PdfDifferencePlace(int Page,IReadOnlyList<PdfQuad> Areas)
{
    /// <summary>What the text says, where a link leads, what a comment says, the value of a field or the description of a picture.</summary>
    public string Text { get; init; } = "";

    /// <summary>How the text looks, if that is what differs.</summary>
    public PdfTextFormat? Format { get; init; }
}

/// <summary>Something that differs between two versions of a document.</summary>
/// <param name="Content">What it is. It is always only one of them.</param>
public sealed record PdfDifference(PdfDifferenceKind Kind,PdfComparedContent Content)
{
    /// <summary>Its place in the old version, or the one it would have there. None if the page is not there either.</summary>
    public PdfDifferencePlace? Before { get; init; }

    /// <summary>Its place in the new version, or the one it would have there.</summary>
    public PdfDifferencePlace? After { get; init; }

    /// <summary>The name of a field.</summary>
    public string? Name { get; init; }

    /// <summary>Whether it is the same difference in the header or the footer that an earlier page has already.</summary>
    public bool Repeated { get; init; }
}

/// <summary>A page of the old version and the one it has become.</summary>
/// <param name="Before">None for a page that is new.</param>
/// <param name="After">None for a page that is not there any more.</param>
public sealed record PdfPagePair(int? Before,int? After)
{
    /// <summary>Whether it stands at another place among the others.</summary>
    public bool Moved { get; init; }

    /// <summary>Whether something on it differs. A page that is new or gone always does.</summary>
    public bool Changed { get; init; }
}

/// <summary>What differs between two versions of a document. <see cref="PdfEditSession.MarkDifferences"/> shows it on the pages.</summary>
public sealed class PdfComparison
{
    PdfComparison(Comparing result) => (Pages,Differences) = (result.Pages,result.Differences);

    /// <summary>Compare two versions of a document. Both have to allow copying their text.</summary>
    /// <param name="before">The old version.</param>
    /// <param name="after">The new version.</param>
    public static PdfComparison Of(PdfDocument before,PdfDocument after,PdfComparisonOptions? options = null,CancellationToken token = default)
    {
        ArgumentNullException.ThrowIfNull(before);
        ArgumentNullException.ThrowIfNull(after);
        return new(new(before,after,options ?? new(),token));
    }

    /// <summary>The pages of both versions, in the order of the new one. Those that are gone stand where they have been.</summary>
    public IReadOnlyList<PdfPagePair> Pages { get; }

    /// <summary>In the order of the new version.</summary>
    public IReadOnlyList<PdfDifference> Differences { get; }

    /// <summary>Whether nothing differs.</summary>
    public bool Same => Differences.Count == 0;
}
