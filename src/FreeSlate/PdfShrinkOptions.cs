namespace FreeSlate;

/// <summary>What <see cref="PdfEditSession.Shrink"/> does to the pictures and fonts of a document.</summary>
public sealed record PdfShrinkOptions
{
    /// <summary>How many pixels an inch of the page gets, both ways, where a picture has more of them. 150 is enough for screens and
    /// office printers, a printing press needs 300.</summary>
    public double Resolution { get; init; } = 150;

    /// <summary>The same for pictures that are only black and white, like many scanned pages. They need more, because their
    /// edges cannot be smooth.</summary>
    public double LineResolution { get; init; } = 300;

    /// <summary>How many times as many pixels a picture must have before some of them go. Otherwise it would lose more than the
    /// file gains.</summary>
    public double Tolerance { get; init; } = 1.5;

    /// <summary>The quality of photos and of scans with colors or shades, which are stored as JPEG, from 1 to 100. Null leaves out
    /// everything but pixels that are too many. Drawings, screenshots and masks never lose anything else.</summary>
    public int? Quality { get; init; } = 75;

    /// <summary>Whether TrueType fonts in the document lose the letters that it does not show, and the tables that only serve to set
    /// new text. The pages look the same, but nobody can write on them with such a font any more. Fonts of fields stay as they
    /// are, and those of comments keep their letters.</summary>
    public bool Fonts { get; init; } = true;

    internal void Check(string argument)
    {
        if (!(Resolution is >= 1 and <= 10_000) || !(LineResolution is >= 1 and <= 10_000) || !(Tolerance is >= 1 and <= 1000) || Quality is < 1 or > 100)
            throw new ArgumentException("Invalid options for shrinking.",argument);
    }
}
