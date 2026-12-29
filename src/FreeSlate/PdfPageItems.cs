using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>What changes in the look of a text. Everything that is not given stays as it is.</summary>
public sealed record PdfTextLook
{
    /// <summary>The family of an installed font.</summary>
    public string? Font { get; init; }
    /// <summary>The size of the letters on the page, in points.</summary>
    public double? Size { get; init; }
    public bool? Bold { get; init; }
    public bool? Italic { get; init; }
    public bool? Underline { get; init; }
    public bool? StrikeOut { get; init; }
    /// <summary>The color as 0xRRGGBB.</summary>
    public uint? Color { get; init; }

    internal void Check(string argument)
    {
        if (Font != null && string.IsNullOrWhiteSpace(Font) || Size is not (null or >= .1 and <= 10_000) || Color > 0xffffff) throw new ArgumentException("Invalid look of a text.",argument);
    }
}

/// <summary>Something that a page draws: a paragraph, a picture or a drawing. A page has them in the order in which it draws
/// them, so what comes later lies above it.</summary>
/// <param name="Area">The place it fills. The corners are its own ones, also if it is turned or mirrored.</param>
public abstract record PdfPageItem(PdfQuad Area)
{
    /// <summary>The number of its page.</summary>
    public int Page { get; internal init; }

    /// <summary>Its place among the items of the page, counted from zero.</summary>
    public int Index { get; internal init; }

    /// <summary>The part of its area that the page and its clip paths leave.</summary>
    public PdfViewBox Visible { get; init; }

    /// <summary>Why nobody can see it, for example because something lies above it, or because it is the text below a scanned page.
    /// <see cref="PdfHiddenData.None"/> if somebody can.</summary>
    public PdfHiddenData Hidden { get; internal init; }
}

/// <summary>A paragraph. A PDF file only knows where each letter stands, so what belongs together is concluded from their places, from
/// lines and boxes between them, and from the tags of the document.</summary>
/// <param name="Text">What it says, its lines one after the other. A word that is divided at the end of a line is whole.</param>
public sealed record PdfTextItem(PdfQuad Area,string Text) : PdfPageItem(Area)
{
    /// <summary>Parts with the same look, one after the other.</summary>
    public IReadOnlyList<PdfTextRun> Runs { get; init; } = [];

    /// <summary>The areas of its lines.</summary>
    public IReadOnlyList<PdfQuad> Lines { get; init; } = [];

    public PdfTextAlignment Alignment { get; init; }

    /// <summary>Where the characters of <see cref="Text"/> stand, for a cursor and for selecting some of them.</summary>
    public PdfPageText Places { get; internal init; } = null!;

    /// <summary>Which of the paragraphs of its page it is.</summary>
    internal int Order { get; init; }
}

/// <summary>A part of a text with the same look.</summary>
/// <param name="Format">The family, the size on the page, the style and the color.</param>
public sealed record PdfTextRun(PdfTextRange Range,PdfTextFormat Format);

/// <summary>A picture on a page.</summary>
/// <param name="Width">Its width in pixels.</param>
public sealed record PdfPictureItem(PdfQuad Area,int Width,int Height) : PdfPageItem(Area)
{
    /// <summary>What a reader says who cannot see it.</summary>
    public string? Description { get; init; }
}

/// <summary>Lines and surfaces that a page draws at once.</summary>
public sealed record PdfDrawingItem(PdfQuad Area) : PdfPageItem(Area)
{
    /// <summary>The color of its surfaces as 0xRRGGBB. None if it has none, or one with a pattern or a gradient.</summary>
    public uint? Fill { get; init; }
    /// <summary>The color of its lines.</summary>
    public uint? Line { get; init; }
    /// <summary>In points on the page.</summary>
    public double LineWidth { get; init; }
    /// <summary>Whether it has a pattern or a gradient.</summary>
    public bool Patterned { get; init; }
}

/// <summary>A picture out of a file.</summary>
/// <param name="MediaType">image/jpeg or image/png.</param>
public sealed record PdfPicture(byte[] Data,string MediaType);

/// <summary>How a picture comes to a page.</summary>
public sealed record PdfPictureOptions
{
    /// <summary>What a reader says who cannot see it. In a document with tags a picture without a description is only an ornament.</summary>
    public string? Description { get; init; }

    /// <summary>Whether the picture fills its area as a whole. Otherwise it keeps its proportions and stands in the middle.</summary>
    public bool Stretch { get; init; }

    /// <summary>From 0, which nobody sees, to 1.</summary>
    public double Opacity { get; init; } = 1;

    /// <summary>Whether it comes behind everything that the page has.</summary>
    public bool Behind { get; init; }

    /// <summary>The page to be taken if the picture is a PDF file.</summary>
    public int PicturePage { get; init; } = 1;

    internal void Check(string argument)
    {
        if (!(Opacity is > 0 and <= 1) || PicturePage < 1) throw new ArgumentException("Invalid options of a picture.",argument);
    }
}
