using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>What a page of a PDF document is in a document of Word.</summary>
public enum PdfWordLayout
{
    /// <summary>Text goes on from page to page, but slides of a presentation stay as they are.</summary>
    Automatic,
    /// <summary>Text goes on from page to page.</summary>
    Flowing,
    /// <summary>Everything keeps its place on its page. Texts, tables and pictures stand in boxes.</summary>
    Fixed
}

/// <summary>How a PDF document becomes one of Word.</summary>
public sealed record PdfWordOptions
{
    /// <summary>The pages to convert, in the order in which they are named. All of them if there are none.</summary>
    public IReadOnlyList<int> Pages { get; init; } = [];

    /// <summary>Whether the comments come along: notes and marked text as comments of Word, text boxes, stamps and drawings as what they show.</summary>
    public bool Comments { get; init; } = true;

    /// <summary>Whether text goes on from page to page, or everything keeps its place.</summary>
    public PdfWordLayout Layout { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Makes a document of Word out of the pages, in which the text goes on from page to page and can be edited: paragraphs,
    /// headings, lists, tables, headers and footers, notes, pictures and drawings. A PDF file does not know any of them. They are
    /// concluded from where everything stands, and from the tags of the document, if it has some.</summary>
    public WordDocument ToWord(PdfWordOptions? options = null,CancellationToken token = default)
    {
        options ??= new();
        CheckExtraction();
        if (options.Pages.Any(p => p < 1 || p > PageCount)) throw new ArgumentOutOfRangeException(nameof(options),"The document does not have this page.");
        if (options.Pages.Distinct().Count() != options.Pages.Count) throw new ArgumentException("A page is named twice.",nameof(options));
        var source = WithLooks(new() { Pages = options.Pages,Comments = options.Comments },token);
        WordDocument result;
        try { result = WordDocument.Open(WordWriter.Write(new(source,options.Pages.Count == 0 ? Enumerable.Range(1,PageCount) : options.Pages,options.Comments,options.Layout switch { PdfWordLayout.Flowing => false, PdfWordLayout.Fixed => true, _ => null },token),token)); }
        finally
        {
            if (source != this) source.Dispose();
        }
        result.SetProperties(new()
        {
            Title = Said(Title), Author = Said(Author), Subject = Said(Subject), Keywords = Said(Keywords),
            Created = PdfMetadataDate.Parse(CreationDate) is { UtcTicks:long ticks } && ticks > TimeSpan.TicksPerDay && ticks < DateTime.MaxValue.Ticks-TimeSpan.TicksPerDay ? new DateTime(ticks,DateTimeKind.Utc) : null
        });
        return result;

        static string? Said(string text) => string.IsNullOrWhiteSpace(text) ? null : text.Trim();
    }
}
