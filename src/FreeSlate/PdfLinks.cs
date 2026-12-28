namespace FreeSlate;

/// <summary>How a link shows that it has been pressed.</summary>
public enum PdfLinkEffect { Invert, None, Outline, Push }

/// <summary>An area of a page that leads somewhere when it is clicked. <see cref="PdfDocument.Links"/> reads them,
/// <see cref="PdfEditSession.AddLink"/> adds one, and one that was read can be changed with a <c>with</c> expression and
/// given to <see cref="PdfEditSession.ChangeLink"/>. Places are in points on the page as it is shown, from its upper left
/// corner.</summary>
/// <param name="Areas">What can be clicked: an upright box, or one quadrilateral for each line of a text.</param>
/// <param name="Target">Null for a link that leads nowhere, for example to a page that does not exist any more.</param>
public sealed record PdfLink(IReadOnlyList<PdfQuad> Areas,PdfTarget? Target)
{
    /// <summary>A link on an upright box.</summary>
    public PdfLink(PdfViewBox area,PdfTarget target) : this([PdfQuad.Of(area)],target) { }

    /// <summary>What it is about, for those who hear the page instead of seeing it. Many programs show it next to the
    /// pointer as well.</summary>
    public string Description { get; init; } = "";

    /// <summary>The width of a frame around the link. Usually there is none, and the text shows by itself that it leads
    /// somewhere.</summary>
    public double Width { get; init; }

    /// <summary>The color of the frame as 0xRRGGBB, black without one.</summary>
    public uint? Color { get; init; }

    /// <summary>The lengths of dashes and gaps of the frame, none for a solid line.</summary>
    public IReadOnlyList<double>? Dashes { get; init; }
    public PdfLinkEffect Effect { get; init; }

    /// <summary>The page it was read from, zero for a new one.</summary>
    public int Page { get; internal init; }

    /// <summary>Its place among everything that is laid over the page, from zero. It changes when something before it is
    /// deleted.</summary>
    public int Index { get; internal init; } = -1;

    /// <summary>The upright box around its areas.</summary>
    public PdfViewBox Bounds { get; internal init; } = new(0,0,0,0);
}
