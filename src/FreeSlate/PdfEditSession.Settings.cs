namespace FreeSlate;

/// <summary>A file that a document is to carry.</summary>
/// <param name="Name">Its name. A path in front of it is left out.</param>
public sealed record PdfAttachedFile(string Name,byte[] Data)
{
    /// <summary>The kind of data, like text/plain. Without it the end of the name decides.</summary>
    public string? MediaType { get; init; }

    public string? Description { get; init; }

    /// <summary>When the file was changed last. Without it, now.</summary>
    public DateTimeOffset? Modified { get; init; }

    /// <summary>What the file is for the document: Source, Data, Alternative, Supplement, FormData, Schema or Unspecified. A file
    /// with a relationship is associated with the document, as electronic invoices and archives ask for it. Without one it only
    /// stands in the list of attachments.</summary>
    public string? Relationship { get; init; }
}

public sealed partial class PdfEditSession
{
    /// <summary>Change the title, the authors, the keywords and the like. What is not named stays. Both places where a file keeps
    /// its properties say the same afterwards.</summary>
    public void SetProperties(PdfMetadataEdit properties)
    {
        ArgumentNullException.ThrowIfNull(properties);
        ObjectDisposedException.ThrowIf(disposed,this);
        if (!properties.Empty) Step("Change properties",(pdf,plan) => pdf.BuildProperties(plan,properties));
    }

    /// <summary>Say what readers show when they open the document, usually a place on a page with a zoom factor. Null leaves it to
    /// them, and most then show the first page. <see cref="PdfDocument.Opening"/> tells what it is now.</summary>
    public void SetOpening(PdfTarget? target) => Step("Change opening",(pdf,plan) => pdf.BuildOpening(plan,target));

    /// <summary>Say how readers present the document: with bookmarks or on the whole screen, page by page or in columns, and with
    /// which choices the print dialog opens. Take <see cref="PdfDocument.ViewerPreferences"/> and change what is to be different.</summary>
    public void SetViewerPreferences(PdfViewerPreferences preferences)
    {
        ArgumentNullException.ThrowIfNull(preferences);
        Step("Change view",(pdf,plan) => pdf.BuildViewerPreferences(plan,preferences));
    }

    /// <summary>Let the document carry a file.</summary>
    /// <returns>The attachment as the document has it now.</returns>
    public PdfAttachment AddAttachment(PdfAttachedFile file) => AddAttachments(file)[0];

    /// <summary>Let the document carry files, in one step.</summary>
    /// <inheritdoc cref="AddAttachment"/>
    public IReadOnlyList<PdfAttachment> AddAttachments(params IReadOnlyList<PdfAttachedFile> files)
    {
        ArgumentNullException.ThrowIfNull(files);
        ObjectDisposedException.ThrowIf(disposed,this);
        if (files.Count == 0) return [];
        List<Pdf.Reference> added = [];
        Step(files.Count == 1 ? "Add attachment" : "Add attachments",(pdf,plan) => added = pdf.BuildAttachments(plan,files,CancellationToken));
        return added.Select(document.AttachmentOf).ToArray();
    }

    /// <summary>Take files out of the document. A comment that is there for one of them goes as well. Links that open the file stay
    /// and lead nowhere. A file that belongs to another one or to a film cannot be taken out alone.</summary>
    /// <param name="attachments">Their numbers in <see cref="PdfDocument.Attachments"/>.</param>
    public void DeleteAttachments(params IReadOnlyList<int> attachments)
    {
        ArgumentNullException.ThrowIfNull(attachments);
        ObjectDisposedException.ThrowIf(disposed,this);
        if (attachments.Count != 0) Step(attachments.Count == 1 ? "Delete attachment" : "Delete attachments",(pdf,plan) => pdf.BuildAttachmentRemoval(plan,attachments,CancellationToken));
    }

    /// <summary>Say what an attached file is about.</summary>
    /// <param name="attachment">Its number in <see cref="PdfDocument.Attachments"/>.</param>
    /// <param name="description">A few words, or null for none.</param>
    public void DescribeAttachment(int attachment,string? description) => Step("Change description",(pdf,plan) => pdf.BuildAttachmentText(plan,attachment,description));

    /// <summary>Take over the comments of a data file (FDF), which other programs write when somebody sends the comments of a
    /// document without the document.</summary>
    /// <returns>How many there are.</returns>
    public int ImportComments(PdfFdfDocument data)
    {
        ArgumentNullException.ThrowIfNull(data);
        int number = 0;
        Step("Import comments",(pdf,plan) => number = pdf.BuildFdfComments(plan,data,CancellationToken));
        return number;
    }

    /// <summary>Carry out anything that <see cref="PdfDocument.WriteIncrementalCopy"/> can write, as a step: changes of the tags, of
    /// layers, of the version or of a portfolio, for example. How a revision is to be stored does not matter here.</summary>
    /// <param name="name">What the step is called when it is undone.</param>
    public void Apply(string name,PdfRevisionEdit edit)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(edit);
        Step(name,(pdf,plan) => pdf.BuildRevision(plan,edit,CancellationToken));
    }
}
