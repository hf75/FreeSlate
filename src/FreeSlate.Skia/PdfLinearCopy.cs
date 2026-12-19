namespace FreeSlate.Skia;

public static partial class SkiaScene
{
    /// <summary>Write a linearized visual copy using the same page rendering,
    /// extraction permissions and page selection as WriteStaticCopy. Text is
    /// painted as paths. Content from source scripts, forms, metadata, history
    /// and signatures is not copied. The optional opening page is numbered
    /// from one in the output order. The caller retains the empty writable
    /// destination and the source document.</summary>
    public static void WriteLinearizedStaticCopy(this PdfDocument source, Stream destination,
        string version = "1.7", IEnumerable<int>? pages = null, int openingPage = 1,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite || destination.CanSeek && (destination.Length != 0 || destination.Position != 0))
            throw new ArgumentException("Expected an empty, writable PDF output.",nameof(destination));
        if (openingPage < 1) throw new ArgumentOutOfRangeException(nameof(openingPage));
        using var staged = new MemoryStream();
        source.WriteStaticCopy(staged,version,pages,false,cancellationToken);
        global::FreeSlate.Pdf.PdfFile.LinearizeStatic(staged,destination,version,openingPage,cancellationToken);
    }
}
