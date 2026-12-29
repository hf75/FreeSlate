using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>What <see cref="PdfEditSession.Flatten"/> makes a part of the pages.</summary>
public sealed record PdfFlattenOptions
{
    /// <summary>Whether it is the fields of forms.</summary>
    public bool Fields { get; init; } = true;

    /// <summary>Whether it is comments: notes, marked text, drawings, text boxes, stamps and attached files. Links and redaction
    /// marks are none of them.</summary>
    public bool Comments { get; init; } = true;

    /// <summary>The names of the fields or of groups of them. All of them without a name.</summary>
    public IReadOnlyList<string> Names { get; init; } = [];

    /// <summary>The numbers of the pages, beginning with one. All of them without a number.</summary>
    public IReadOnlyList<int> Pages { get; init; } = [];

    /// <summary>Whether the pages look afterwards as they were printed so far, and not as they were shown on the screen. Some
    /// buttons are only shown, and some fields only printed.</summary>
    public bool AsPrinted { get; init; }
}

public sealed partial class PdfEditSession
{
    /// <summary>Draw fields and comments into their pages. The pages look as before, but there is nothing left that could be filled
    /// in, moved or answered. What was hidden is gone, and so are the texts of notes, the answers to comments and the files that
    /// were attached to a place on a page: only their icons were to be seen.
    /// <para>The text of fields and text boxes can still be found and selected. In a document with tags it stays where it was in
    /// the order in which the document is read.</para></summary>
    /// <param name="options">What is meant, everything without them.</param>
    /// <returns>How many fields and comments there were.</returns>
    public int Flatten(PdfFlattenOptions? options = null)
    {
        options ??= new();
        if (options.Names == null || options.Names.Contains(null!) || options.Pages == null) throw new ArgumentException("Expected names and pages, or empty lists.",nameof(options));
        ObjectDisposedException.ThrowIf(disposed,this);
        Checked(options.Pages);
        int count = 0;
        Together("Flatten",() =>
        {
            // What has been typed into the document since the last step belongs to it.
            if (options.Fields) Step("Flatten",(pdf,plan) => pdf.BuildFieldValues(plan));
            Step("Flatten",(pdf,plan) => pdf.BuildFlatLooks(plan,options,CancellationToken));
            Step("Flatten",(pdf,plan) => count = pdf.BuildFlattening(plan,options,CancellationToken));
        });
        return count;
    }
}
