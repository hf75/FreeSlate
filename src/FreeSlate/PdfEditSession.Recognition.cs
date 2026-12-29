using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Recognize the text on scanned pages and lay it over them. Nobody sees it, and the pages look as before, but it can be
    /// searched, selected, copied and read aloud, and blacking something out removes it as well. In a document with tags every
    /// paragraph gets one.
    /// <para>All pages together are one step. What is wrong in the result can be corrected with
    /// <see cref="SetRecognizedText"/>.</para></summary>
    /// <param name="recognizer">What reads the pictures, such as the one of FreeSlate.Ocr.</param>
    /// <returns>What has been read on each page.</returns>
    public IReadOnlyList<PdfRecognizedPage> RecognizeText(IPdfTextRecognizer recognizer,PdfRecognitionOptions? options = null)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(recognizer);
        options ??= new();
        document.RequireContentChange();
        document.CheckExtraction();
        var result = new List<PdfRecognizedPage>();
        foreach (int page in document.PagesToRead(options.Pages.Count == 0 ? null : Checked(options.Pages),options.Again,CancellationToken))
        {
            CancellationToken.ThrowIfCancellationRequested();
            var scan = options.Picture?.Invoke(page,options.Resolution) ?? document.Scan(page,options.Resolution,CancellationToken);
            if (options.Languages.Count != 0) scan = scan with { Languages = options.Languages };
            result.Add(document.Placed(page,scan,recognizer.Recognize(scan,CancellationToken),CancellationToken));
            options.Progress?.Report(result[^1]);
        }
        Write("Recognize text",result);
        return result.AsReadOnly();
    }

    /// <summary>Say what stands on a scanned page: to correct recognized text, or because another program has recognized it. It comes in
    /// the place of all text that has been recognized on this page before.</summary>
    /// <param name="page">From 1 on.</param>
    /// <param name="lines">In the order in which they are read, with places in points of the page as it is shown. Without any the page has
    /// no recognized text any more.</param>
    public void SetRecognizedText(int page,IReadOnlyList<PdfRecognizedLine> lines)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(lines);
        Checked([page]);
        foreach (var word in lines.SelectMany(l => l.Words))
            if (!string.IsNullOrWhiteSpace(word.Text)) PdfDocument.CheckArea(word.Area,nameof(lines),wide:true,high:true);
        document.RequireContentChange();
        Write("Change recognized text",[new(page,lines)]);
    }

    void Write(string name,IReadOnlyList<PdfRecognizedPage> read) => Together(name,() =>
    {
        // Recognized text of the past goes first.
        var old = read.SelectMany(r => document.RecognizedText(r.Page)).ToArray();
        if (old.Length != 0) Step(name,(pdf,plan) => pdf.BuildItemChange(plan,old,null,CancellationToken));
        if (read.Any(r => r.Lines.Count != 0)) Step(name,(pdf,plan) => pdf.BuildRecognizedText(plan,read,CancellationToken));
    });
}
