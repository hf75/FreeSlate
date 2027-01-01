using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>How much a file for archives promises. Each one promises what those before it do.</summary>
public enum PdfArchiveLevel
{
    /// <summary>That the pages always look the same.</summary>
    B,

    /// <summary>That every letter can be searched and copied as well.</summary>
    U,

    /// <summary>That tags also say what the content is and in which order it is read.</summary>
    A
}

/// <summary>What a file for archives is to be like.</summary>
public sealed record PdfArchiveOptions
{
    /// <summary>The part of ISO 19005: 2 (PDF/A-2), or 3, which lets a document hold files of every kind. Without it a document with attached
    /// files that are no PDF/A files themselves becomes PDF/A-3, and every other one PDF/A-2.</summary>
    public int? Part { get; init; }

    /// <summary>What the file has to promise. Without it, it promises that its letters can be searched if all of them can, and nothing more
    /// than its looks otherwise. For <see cref="PdfArchiveLevel.A"/> a document without tags gets some.</summary>
    public PdfArchiveLevel? Level { get; init; }

    /// <summary>What the tags are like that a document without them gets for <see cref="PdfArchiveLevel.A"/>.</summary>
    public PdfTagOptions? Tags { get; init; }

    /// <summary>An ICC profile of the press that colors made of cyan, magenta, yellow and black are meant for. Without one the document's own is
    /// taken, or else one that shows them as most programs do on a screen.</summary>
    public byte[]? PressProfile { get; init; }
}

/// <summary>What something in the report of a conversion is about.</summary>
public enum PdfArchiveTopic { Protection, Script, Action, Comment, Field, Attachment, Font, Color, Picture, Layer, Metadata, Content, Page }

/// <summary>Something about a document that a file for archives cannot have.</summary>
/// <param name="Page">The page it belongs to, beginning with one. Null if it belongs to the document.</param>
/// <param name="Text">What it is, and what has been done about it.</param>
public sealed record PdfArchiveNote(PdfArchiveTopic Topic,int? Page,string Text);

/// <summary>What has become of a document that was written for archives.</summary>
/// <param name="Part">The part of ISO 19005 that the file is made for.</param>
/// <param name="Level">What the file promises.</param>
/// <param name="Changes">What is different from the document.</param>
/// <param name="Problems">What cannot be changed. A file that has some does not say that it is a PDF/A file.</param>
public sealed record PdfArchiveReport(int Part,PdfArchiveLevel Level,IReadOnlyList<PdfArchiveNote> Changes,IReadOnlyList<PdfArchiveNote> Problems)
{
    /// <summary>Whether the file is a PDF/A file and says so.</summary>
    public bool Conforms => Problems.Count == 0;
}

public sealed partial class PdfEditSession
{
    /// <summary>Write the document as a PDF/A file (ISO 19005-2 or -3), which needs nothing but itself to look the same on every computer and in
    /// many years. The fonts it uses come along, and where one is missing another with the same widths. All colors say what they look like. Scripts,
    /// films, links that start programs, passwords and everything else that such a file must not have are left out. The report tells what.
    /// <para>The session goes on with the document as it is. What is changed in the file afterwards can make it lose what it promises.</para>
    /// <para>The conversion keeps the rules that the looks of a file depend on. Whether the tags of a document are right, only a person can
    /// tell.</para></summary>
    /// <exception cref="UnauthorizedAccessException">The document is signed, or protected against changes.</exception>
    /// <exception cref="NotSupportedException">Its pages come from the template of an XFA form.</exception>
    public PdfArchiveReport SaveArchive(string path,PdfArchiveOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(path);
        var report = Archive(options ?? new(),out var bytes);
        PdfDocument.ReplaceFile(path,bytes);
        return report;
    }

    /// <summary>Write the document as a PDF/A file to an empty stream, which stays open.</summary>
    /// <inheritdoc cref="SaveArchive(string, PdfArchiveOptions?)"/>
    public PdfArchiveReport SaveArchive(Stream output,PdfArchiveOptions? options = null)
    {
        PdfDocument.CheckNewOutput(output);
        var report = Archive(options ?? new(),out var bytes);
        output.Write(bytes);
        return report;
    }

    PdfArchiveReport Archive(PdfArchiveOptions options,out byte[] bytes)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        if (options.Part is not (null or 2 or 3)) throw new ArgumentOutOfRangeException(nameof(options),"Expected part 2 or 3 of ISO 19005.");
        if (options.Level is { } level && !Enum.IsDefined(level)) throw new ArgumentOutOfRangeException(nameof(options));
        document.RequireContentChange();
        document.CheckExtraction();
        // The steps of it are taken with a copy.
        using var copy = new PdfEditSession(document.Next(states[at].Bytes.Until(states[at].Length))) { CancellationToken = CancellationToken };
        var notes = new ArchiveNotes();
        if (document.Source.IsEncrypted) notes.Changed(PdfArchiveTopic.Protection,null,"Passwords are left out.");
        var others = copy.document.OtherFiles(CancellationToken);
        int part = options.Part ?? (others.Count != 0 ? 3 : 2);
        if (part == 2 && others.Count != 0)
        {
            foreach (int index in others) notes.Changed(PdfArchiveTopic.Attachment,null,$"The attached file {copy.document.Attachments[index].Name} is left out. It is no PDF/A file itself.");
            copy.DeleteAttachments(others);
        }
        if (options.Level == PdfArchiveLevel.A && !copy.document.IsTagged)
        {
            copy.AddTags(options.Tags);
            notes.Changed(PdfArchiveTopic.Content,null,"The document has got tags.");
        }
        try { copy.Step("Looks",(pdf,plan) => pdf.BuildFlatLooks(plan,new(),CancellationToken)); }
        catch (Exception e) when (e is InvalidDataException or NotSupportedException) { notes.Problem(PdfArchiveTopic.Field,null,"What fields or comments look like cannot be told."); }
        copy.Step("Pages",(pdf,plan) => pdf.BuildArchivePages(plan,notes,CancellationToken));
        copy.Step("Objects",(pdf,plan) => pdf.BuildArchiveObjects(plan,part,notes,CancellationToken));
        copy.Step("Programs",(pdf,plan) => pdf.BuildArchivePrograms(plan,options,notes,CancellationToken));
        var reached = PdfArchiveLevel.A;
        copy.Step("Fonts",(pdf,plan) => reached = pdf.BuildArchiveFonts(plan,notes,CancellationToken));
        var promised = options.Level ?? (reached == PdfArchiveLevel.B ? PdfArchiveLevel.B : PdfArchiveLevel.U);
        if (promised > reached) notes.Problem(PdfArchiveTopic.Font,null,reached == PdfArchiveLevel.B ? "Not every letter tells which character it is." : "Some letters, for instance of symbol fonts, have a meaning of their own that nothing tells.");
        copy.Step("Metadata",(pdf,plan) => pdf.BuildArchiveMetadata(plan,part,promised,notes,CancellationToken));
        bytes = copy.document.Rewritten(new() { Protection = PdfProtection.None,CompressStreams = true,CompressObjects = true,Archive = true },true,CancellationToken);
        return new(part,promised,notes.Changes,notes.Problems);
    }
}
