using System.Globalization;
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

    /// <summary>Whether the fields of a form can be filled out in Word as well, as content controls. Otherwise only what they say comes along, as text like
    /// any other.</summary>
    public bool Controls { get; init; } = true;

    /// <summary>Whether a formula with fractions, roots or sums becomes a formula of Word if there is no doubt what each of its signs means. It can be changed then, but looks a
    /// little different, because Word has a font of its own for them. Otherwise it is drawn as it is on the page.</summary>
    public bool Equations { get; init; } = true;
}

/// <summary>How a PDF document becomes a presentation.</summary>
public sealed record PdfPresentationOptions
{
    /// <summary>The pages to convert, in the order in which they are named. All of them if there are none.</summary>
    public IReadOnlyList<int> Pages { get; init; } = [];

    /// <summary>Whether the comments come along: notes and marked text as comments of PowerPoint, text boxes, stamps and drawings as what they show.</summary>
    public bool Comments { get; init; } = true;
}

/// <summary>What gets a sheet of its own in a workbook made of a PDF document.</summary>
public enum PdfWorkbookSheets
{
    /// <summary>Each page. Those that show parts of one printed sheet, and those over which a table goes on, share one.</summary>
    Pages,
    /// <summary>Each table, also one that goes on over several pages. Everything else is left out.</summary>
    Tables,
    /// <summary>Nothing: all pages stand on one sheet, one below the other.</summary>
    Document
}

/// <summary>How a PDF document becomes a workbook.</summary>
public sealed record PdfWorkbookOptions
{
    /// <summary>What gets a sheet of its own: each page, each table, or nothing.</summary>
    public PdfWorkbookSheets Sheets { get; init; }

    /// <summary>The pages to convert, in the order in which they are named. All of them if there are none.</summary>
    public IReadOnlyList<int> Pages { get; init; } = [];

    /// <summary>Whether texts become numbers, dates and times where they look like them. A number shows exactly what the page does.</summary>
    public bool Numbers { get; init; } = true;

    /// <summary>The country in whose way the numbers and dates of the document are written. If there is none, they and the language of the document tell it.</summary>
    public CultureInfo? Culture { get; init; }

    /// <summary>Whether the comments come along: notes and marked text as comments of their cells, stamps and drawings as pictures.</summary>
    public bool Comments { get; init; } = true;
}

public sealed partial class PdfDocument
{
    /// <summary>Makes a workbook out of the pages: with the rows, columns and merged cells of their tables, with numbers, dates and
    /// amounts that can be reckoned with, and with colors, lines, pictures, links, headers and footers. It prints like the document.
    /// Where a cell begins and ends is concluded from lines, colors and from where the texts stand, and from the tags of the
    /// document, if it has some.</summary>
    public Workbook ToWorkbook(PdfWorkbookOptions? options = null,CancellationToken token = default)
    {
        options ??= new();
        CheckExtraction();
        if (options.Pages.Any(p => p < 1 || p > PageCount)) throw new ArgumentOutOfRangeException(nameof(options),"The document does not have this page.");
        if (options.Pages.Distinct().Count() != options.Pages.Count) throw new ArgumentException("A page is named twice.",nameof(options));
        var source = WithLooks(new() { Pages = options.Pages,Comments = options.Comments },token);
        Workbook result;
        try { result = WorkbookWriter.Write(new(source,options.Pages.Count == 0 ? Enumerable.Range(1,PageCount) : options.Pages,options.Comments,token),options,token); }
        finally
        {
            if (source != this) source.Dispose();
        }
        result.SetProperties(Described());
        return result;
    }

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
        try { result = WordDocument.Open(WordWriter.Write(new(source,options.Pages.Count == 0 ? Enumerable.Range(1,PageCount) : options.Pages,options.Comments,options.Layout switch { PdfWordLayout.Flowing => false, PdfWordLayout.Fixed => true, _ => null },token,controls:options.Controls,word:true) { Equations = options.Equations },token)); }
        finally
        {
            if (source != this) source.Dispose();
        }
        result.SetProperties(Described());
        return result;
    }

    /// <summary>Makes a presentation out of the pages. Each of them becomes a slide that looks like it, on which everything can be edited: texts
    /// with their paragraphs and lists stand in boxes, tables are tables, and pictures and drawings are pictures and shapes. Most often
    /// the slides have the size of the pages. Pages of another size stand in their middle.</summary>
    public PresentationDocument ToPresentation(PdfPresentationOptions? options = null,CancellationToken token = default)
    {
        options ??= new();
        CheckExtraction();
        if (options.Pages.Any(p => p < 1 || p > PageCount)) throw new ArgumentOutOfRangeException(nameof(options),"The document does not have this page.");
        if (options.Pages.Distinct().Count() != options.Pages.Count) throw new ArgumentException("A page is named twice.",nameof(options));
        var source = WithLooks(new() { Pages = options.Pages,Comments = options.Comments },token);
        try
        {
            var flow = new FlowDocument(source,options.Pages.Count == 0 ? Enumerable.Range(1,PageCount) : options.Pages,options.Comments,null,token,placed:true,slides:true);
            return PresentationDocument.Open(SlideWriter.Write(flow,Described(),options.Comments,token));
        }
        finally
        {
            if (source != this) source.Dispose();
        }
    }

    // What a document says about itself, for another one made of it.
    DocumentProperties Described()
    {
        return new() { Title = Said(Title), Author = Said(Author), Subject = Said(Subject), Keywords = Said(Keywords), Created = Moment(CreationDate) };

        static string? Said(string text) => string.IsNullOrWhiteSpace(text) ? null : text.Trim();
    }

    /// <summary>A date of the document, if it is one that other formats can have as well.</summary>
    internal static DateTime? Moment(string date) =>
        PdfMetadataDate.Parse(date) is { UtcTicks:long ticks } && ticks > TimeSpan.TicksPerDay && ticks < DateTime.MaxValue.Ticks-TimeSpan.TicksPerDay ? new DateTime(ticks,DateTimeKind.Utc) : null;
}
