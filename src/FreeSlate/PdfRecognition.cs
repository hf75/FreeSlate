namespace FreeSlate;

/// <summary>A page as a picture, for something that reads the text in it.</summary>
/// <param name="Width">How many pixels a row has.</param>
/// <param name="Height">How many rows there are.</param>
/// <param name="Pixels">Red, green and blue of each pixel, row by row from the top.</param>
public sealed record PdfScan(int Width,int Height,byte[] Pixels)
{
    /// <summary>How many pixels one inch of the page has.</summary>
    public double Resolution { get; init; } = 300;
    /// <summary>The languages of the text as far as somebody knows them, such as "de" or "en-US".</summary>
    public IReadOnlyList<string> Languages { get; init; } = [];
}

/// <summary>A word that has been read in a picture.</summary>
/// <param name="Area">Its place, turned like the text: from the beginning of its first letter to the end of its last one, and from the
/// top of high letters to the lower end of deep ones, whether it has such letters or not.</param>
public sealed record PdfRecognizedWord(string Text,PdfQuad Area)
{
    /// <summary>How sure it is, from 0 to 1.</summary>
    public double Confidence { get; init; } = 1;
}

/// <summary>Words that stand in one line, in the order in which they are read.</summary>
public sealed record PdfRecognizedLine(IReadOnlyList<PdfRecognizedWord> Words)
{
    /// <summary>The words with a space between them.</summary>
    public string Text => string.Join(' ',Words.Select(w => w.Text));
    /// <summary>How sure the line is as a whole, from 0 to 1.</summary>
    public double Confidence => Words.Count == 0 ? 0 : Words.Sum(w => w.Confidence*w.Text.Length)/Math.Max(1,Words.Sum(w => w.Text.Length));
}

/// <summary>The text that has been recognized on a page.</summary>
/// <param name="Page">From 1 on.</param>
/// <param name="Lines">In the order in which they are read. Their places are points of the page as it is shown.</param>
public sealed record PdfRecognizedPage(int Page,IReadOnlyList<PdfRecognizedLine> Lines)
{
    /// <summary>The lines below each other.</summary>
    public string Text => string.Join('\n',Lines.Select(l => l.Text));
}

/// <summary>How <see cref="PdfEditSession.RecognizeText"/> goes about it.</summary>
public sealed record PdfRecognitionOptions
{
    /// <summary>The pages to read. Without a list it is those that <see cref="PdfDocument.ScannedPages"/> finds.</summary>
    public IReadOnlyList<int> Pages { get; init; } = [];
    /// <summary>The languages of the text, such as "de" or "en-US". Without them the document says it, if it knows.</summary>
    public IReadOnlyList<string> Languages { get; init; } = [];
    /// <summary>How many pixels an inch of the picture gets. 0 leaves the pictures of the page as fine as they are.</summary>
    public double Resolution { get; init; }
    /// <summary>Read pages once more whose text has been recognized before. The new text comes in the place of the old one.
    /// Without this such pages stay as they are.</summary>
    public bool Again { get; init; }
    /// <summary>Makes the picture of a page from its number and the resolution above, instead of <see cref="PdfDocument.Scan(int, double)"/>.
    /// This is for pages whose letters are drawings: something has to draw them first.</summary>
    public Func<int,double,PdfScan>? Picture { get; init; }
    /// <summary>Hears of every page as soon as it has been read.</summary>
    public IProgress<PdfRecognizedPage>? Progress { get; init; }
}

/// <summary>Reads the text in pictures. FreeSlate.Ocr has one that needs nothing else; others can be programs or services that a
/// product already uses.</summary>
public interface IPdfTextRecognizer
{
    /// <summary>Read a picture.</summary>
    /// <returns>The lines in the order in which they are read. Their places are pixels of the picture from its upper left corner on.</returns>
    IReadOnlyList<PdfRecognizedLine> Recognize(PdfScan scan,CancellationToken token);
}
