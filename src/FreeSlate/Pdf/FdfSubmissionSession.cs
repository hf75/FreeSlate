using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A sequence of FDF submissions sharing one original PDF.
/// Apply edits to Current. A successful save advances that document and
/// retains the earlier revisions for the next Differences stream. The
/// caller owns the initial document and any explicit revision it supplies.
/// The session disposes documents it creates when superseded or closed.</summary>
public sealed class PdfFdfSubmissionSession : IDisposable
{
    readonly int start;
    PdfDocument? current;
    bool owned;

    internal PdfFdfSubmissionSession(PdfDocument document,int start) => (current,this.start)=(document,start);

    public PdfDocument Current => current ?? throw new ObjectDisposedException(nameof(PdfFdfSubmissionSession));

    /// <summary>Adopt a later save of this same PDF, for example an externally
    /// signed revision. The caller must commit pending field changes first.</summary>
    public void Advance(PdfDocument revision)
    {
        ArgumentNullException.ThrowIfNull(revision);
        Current.CheckFdfSuccessor(revision,acceptPending:false);
        Replace(revision,false);
    }

    /// <summary>Prepare fields and the entire suffix since the start of this
    /// session. Password or recipient credentials for reopening a protected
    /// copy are supplied for this call only. Nothing is transmitted.</summary>
    public PdfSubmission Prepare(PdfSubmissionOptions options,string? password=null,X509Certificate2? recipient=null)
    {
        ArgumentNullException.ThrowIfNull(options);
        var result=Current.PrepareFdfUpdate(options,start,password,recipient,out var saved);
        if (saved!=null) Replace(saved,true);
        return result;
    }

    public PdfSubmission Prepare(PdfActionRequest request,PdfSubmissionOptions? supplied=null,
        string? password=null,X509Certificate2? recipient=null) =>
        Prepare(PdfDocument.SubmissionOptions(request,supplied),password,recipient);

    void Replace(PdfDocument? next,bool own)
    {
        if (owned) current?.Dispose();
        current=next;
        owned=own;
    }
    public void Dispose() => Replace(null,false);
}

public sealed partial class PdfDocument
{
    /// <summary>Record this opened revision as the common origin of subsequent
    /// FDF submissions. Previously saved changes before this point are excluded.</summary>
    public PdfFdfSubmissionSession BeginFdfSubmissions()
    {
        CheckFdfOrigin();
        return new(this,file.Original.Length);
    }

    void CheckFdfOrigin()
    {
        CheckExtraction();
        if (Revisions.Count==0 || file.RevisionAt(file.Source.Length)!=Revisions.Count ||
            Revisions.Any(r=>!r.ByteLength.HasValue))
            throw new InvalidDataException("A complete PDF revision history is required.");
    }

    internal void CheckFdfSuccessor(PdfDocument later,bool acceptPending)
    {
        CheckFdfOrigin();
        later.CheckFdfOrigin();
        if (!acceptPending && fieldChanges.Count!=0)
            throw new InvalidOperationException("Commit pending field edits before adopting a later revision.");
        if (later.Revisions.Count<=Revisions.Count || later.HeaderByteOffset!=HeaderByteOffset ||
            !later.file.Original.Span.StartsWith(file.Original.Span) ||
            later.file.RevisionAt(file.Source.Length)!=Revisions.Count)
            throw new InvalidDataException("The update does not continue this PDF revision.");
        if (file.FileId().FirstOrDefault() is byte[] initial &&
            (later.file.FileId().FirstOrDefault() is not byte[] next || !initial.AsSpan().SequenceEqual(next)))
            throw new InvalidDataException("The permanent file identifier changed.");
        for (int i=0;i<Revisions.Count;i++)
            if (later.Revisions[i].CrossReferenceOffset!=Revisions[i].CrossReferenceOffset)
                throw new InvalidDataException("A previous PDF cross-reference changed.");
    }

    internal PdfSubmission PrepareFdfUpdate(PdfSubmissionOptions options,int start,string? password,
        X509Certificate2? recipient,out PdfDocument? saved)
    {
        saved=null;
        CheckFdfOrigin();
        const PdfSubmissionFlags binary=PdfSubmissionFlags.SubmitPdf|PdfSubmissionFlags.Html|PdfSubmissionFlags.Xfdf;
        if (!PdfFile.SubmitFlags((int)options.Flags) || (options.Flags&binary)!=0)
            throw new ArgumentException("Expected an FDF submission.",nameof(options));
        var fields=SubmittedFields(options,false);
        if (!options.Flags.HasFlag(PdfSubmissionFlags.IncludeAppendSaves))
            return FdfSubmission(FdfBytes(options,fields));
        var suffix=fieldChanges.Count==0 ? [] : FormSuffix();
        try
        {
            if (suffix.Length!=0) saved=UpdatedFromFdf(suffix,password,recipient);
            var active=saved ?? this;
            var bytes=active.file.Original;
            return FdfSubmission(FdfBytes(options,fields,bytes,bytes[start..],active.file.FileId()));
        }
        catch
        {
            saved?.Dispose();
            saved=null;
            throw;
        }
    }

    /// <summary>Inspect the incremental saves in a received Differences
    /// stream over these exact source bytes. Fields and Annots from the FDF
    /// are independent and are never overlaid on this copy. A matching chain
    /// does not establish trust. Check signature coverage and trust separately.</summary>
    public PdfDocument OpenFdfDifferences(PdfFdfDocument data,string? password=null,X509Certificate2? recipient=null)
    {
        ArgumentNullException.ThrowIfNull(data);
        CheckFdfOrigin();
        // A legacy source can acquire its first ID in the appended update.
        // Match it against the continuing document. An existing permanent
        // identifier must also be preserved across the update.
        var later=UpdatedFromFdf(data.ReadDifferences(),password,recipient);
        try
        {
            if (data.Identifiers.Count>0 && (later.file.FileId().FirstOrDefault() is not byte[] id ||
                data.Identifiers[0]!=Convert.ToHexString(id)))
                throw new InvalidDataException("The FDF refers to a different file identifier.");
            return later;
        }
        catch
        {
            later.Dispose();
            throw;
        }
    }

    PdfDocument UpdatedFromFdf(byte[] suffix,string? password,X509Certificate2? recipient)
    {
        if (suffix.Length>PdfFile.Limit) throw new InvalidDataException("Excessive FDF revision data.");
        byte[] copy=new byte[checked(file.Original.Length+suffix.Length)];
        file.Original.Span.CopyTo(copy);
        suffix.CopyTo(copy,file.Original.Length);
        var source = new PdfFile(copy, password, recipient, external: file.ExternalInputs);
        var later = PreparePolicyDocument(source, password, recipient, file.ReadingPolicy);
        try
        {
            if (suffix.Length!=0) CheckFdfSuccessor(later,acceptPending:true);
            else later.CheckFdfOrigin();
            return later;
        }
        catch
        {
            later.Dispose();
            throw;
        }
    }
}
