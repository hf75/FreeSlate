using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Public, untrusted metadata for a single clear attachment.
/// Treat FileName as a display value. It is never a destination path.</summary>
public sealed record PdfUnencryptedAttachment(string FileName,string MediaType,
    DateTimeOffset Modified,long Length,string Version);

public sealed partial class PdfDocument
{
    /// <summary>Write a new unencrypted PDF with one unfiltered public attachment.
    /// Input is read from the current position through EOF. It may be forward-only.
    /// The caller is responsible for permission to distribute the bytes and metadata.
    /// No source paths, existing documents or security handlers are consulted.
    /// Use a separate empty, seekable, truncatable destination. Both streams remain
    /// open. The modification date is stored as UTC to whole seconds.</summary>
    public static PdfUnencryptedAttachment WriteUnencryptedAttachmentPdf(Stream destination,Stream attachment,
        string fileName,DateTimeOffset modified,string mediaType="application/octet-stream",string version="2.0",
        long maximumBytes=long.MaxValue,CancellationToken cancellationToken=default) =>
        ClearAttachmentTransfer.Write(destination,attachment,fileName,modified,mediaType,version,
            maximumBytes,cancellationToken);

    /// <summary>Inspect the exact clear single-attachment format produced by
    /// WriteUnencryptedAttachmentPdf, starting at the current position of a stable,
    /// seekable source. No payload decoding, authentication or recovery is performed.
    /// Other document layouts require the ordinary PDF reader. The source position
    /// is restored and the stream remains open.</summary>
    public static PdfUnencryptedAttachment InspectUnencryptedAttachmentPdf(Stream source,
        CancellationToken cancellationToken=default) =>
        ClearAttachmentTransfer.Read(source,null,long.MaxValue,cancellationToken);

    /// <summary>Copy the opaque, unfiltered attachment of a PDF in the exact
    /// WriteUnencryptedAttachmentPdf format. Supply a stable, seekable source,
    /// an independent empty, seekable, truncatable destination and a size budget.
    /// The source position is restored and both streams remain open. No filename
    /// is resolved and no data are launched. Matching the layout says nothing
    /// about the safety or authenticity of the enclosed bytes.</summary>
    public static PdfUnencryptedAttachment CopyUnencryptedAttachment(Stream destination,Stream source,
        long maximumBytes,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        return ClearAttachmentTransfer.Read(source,destination,maximumBytes,cancellationToken);
    }
}
