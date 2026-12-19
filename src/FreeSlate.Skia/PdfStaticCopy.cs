using FreeSlate.Rendering;

namespace FreeSlate.Skia;

public static partial class SkiaScene
{
    // Four device units per point avoid a non-exact round trip when the
    // PDF backend translates an inverted coordinate system for patterns.
    // Fractional paper sizes are restored independently after drawing.
    static SkiaSharp.SKDocumentPdfMetadata StaticMetadata()
    {
        var options = PdfMetadata();
        options.RasterDpi = 288;
        return options;
    }

    /// <summary>Write a new password-protected visual copy. The default PDF 2.0 output
    /// uses AES-256 (R6). Explicit PDF 1.7 output uses AES-128 (R4). The owner password
    /// must be nonempty and distinct after preparation. An explicitly empty user
    /// password allows the file to open without a prompt. Permissions are advisory.
    /// No source signature, encryption policy or active content is transferred.</summary>
    public static void WriteProtectedStaticCopy(this PdfDocument source, Stream destination,
        string userPassword, string ownerPassword, PdfCopyPermissions permissions = PdfCopyPermissions.All,
        string version = "2.0", IEnumerable<int>? pages = null, bool includeLocalNavigation = false,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(userPassword);
        ArgumentNullException.ThrowIfNull(ownerPassword);
        if (!destination.CanWrite || destination.CanSeek && (destination.Length != 0 || destination.Position != 0))
            throw new ArgumentException("Expected an empty, writable PDF output.",nameof(destination));
        using var staged = new MemoryStream();
        try
        {
            source.WriteStaticCopy(staged,version,pages,includeLocalNavigation,cancellationToken);
            global::FreeSlate.Pdf.PdfFile.ProtectStatic(staged,destination,version,userPassword,
                ownerPassword,permissions,cancellationToken);
        }
        finally { System.Security.Cryptography.CryptographicOperations.ZeroMemory(staged.GetBuffer()); }
    }

    /// <summary>Make a new visual copy for explicitly selected certificate holders.
    /// The caller checks the identities and trust of the supplied certificates.
    /// Only their public keys are needed. Rights depend on a cooperating reader.
    /// Use the default PDF 2.0 for interoperability. Some readers apply the
    /// PDF 2.0 byte order even to PDF 1.7 and may grant additional rights.</summary>
    public static void WriteRecipientStaticCopy(this PdfDocument source,Stream destination,
        IReadOnlyList<PdfRecipientAccess> recipients,string version="2.0",IEnumerable<int>? pages=null,
        bool includeLocalNavigation=false,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destination);
        ArgumentNullException.ThrowIfNull(recipients);
        if (!destination.CanWrite || destination.CanSeek && (destination.Length!=0 || destination.Position!=0))
            throw new ArgumentException("Expected an empty, writable PDF output.",nameof(destination));
        if (recipients.Count is <=0 or >1024) throw new ArgumentOutOfRangeException(nameof(recipients));
        var selected=recipients.ToArray();
        using var staged=new MemoryStream();
        try
        {
            source.WriteStaticCopy(staged,version,pages,includeLocalNavigation,cancellationToken);
            global::FreeSlate.Pdf.PdfFile.ProtectStatic(staged,destination,version,selected,cancellationToken);
        }
        finally { System.Security.Cryptography.CryptographicOperations.ZeroMemory(staged.GetBuffer()); }
    }

    /// <summary>Write a new, unencrypted visual copy of the selected pages in the
    /// requested order. Page numbers start at one. Use an empty, writable destination.
    /// The caller retains the document and stream. Form values, visibility and
    /// appearances are drawn from the open document. No active content, source
    /// metadata, edit history or signatures are transferred. Text is painted as paths.
    /// The optional navigation mode requires distinct pages and reconstructs local links.</summary>
    public static void WriteStaticCopy(this PdfDocument source, Stream destination, string version = "1.7",
        IEnumerable<int>? pages = null, bool includeLocalNavigation = false,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        source.CheckExtraction();
        if (version is not ("1.7" or "2.0"))
            throw new ArgumentOutOfRangeException(nameof(version),"Expected PDF 1.7 or 2.0.");
        IEnumerable<PageScene> Read()
        {
            HashSet<int>? selected = includeLocalNavigation ? [] : null;
            foreach (int number in pages ?? Enumerable.Range(1,source.PageCount))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (number < 1 || number > source.PageCount)
                    throw new ArgumentOutOfRangeException(nameof(pages),"Page number outside document.");
                if (selected != null && !selected.Add(number))
                    throw new ArgumentException("Local navigation requires distinct source pages.",nameof(pages));
                yield return source.Scene(number);
            }
        }
        PdfPages(Read(),destination,StaticMetadata(),true,version,includeLocalNavigation ? source : null,
            token:cancellationToken);
    }
}
