using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

/// <summary>Local resources and the current revision's issue budget. Validation
/// never discovers a profile or font directory from a file specification.</summary>
public sealed class PdfValidationOptions
{
    /// <summary>Maximum retained findings, from 1 to 65536. Earlier revisions
    /// have their own bounded structural reports.</summary>
    public int IssueCapacity { get; init; } = PdfDiagnostics.IssueCapacity;
    /// <summary>Caller-selected CMYK proof device for page interpretation.
    /// This does not add or replace a PDF output intent.</summary>
    public PdfColorProfile? CmykProofProfile { get; init; }
    /// <summary>Local fonts to use for non-embedded text. Omit to use the host's
    /// inventory. See PdfValidationReport.LocalFonts for advance comparisons,
    /// substitutions and recovery with standard metrics.</summary>
    public FreeSlate.Fonts.FontLocator? Fonts { get; init; }
    /// <summary>Optional local registration evidence for this document and revision.</summary>
    public PdfNameRegistrations? Registrations { get; init; }
    /// <summary>Explicit encoded data for external streams, keyed by object number and
    /// generation. No path or URL in the document is opened.</summary>
    public IEnumerable<PdfExternalStream>? ExternalStreams { get; init; }
}

public sealed partial class PdfDocument
{
    /// <summary>Validate from the current stream position with explicit local
    /// resources. The caller retains the stream.</summary>
    public static PdfValidationReport ValidateWithOptions(Stream stream, PdfValidationOptions options,
        string? password = null, X509Certificate2? certificate = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentNullException.ThrowIfNull(options);
        cancellationToken.ThrowIfCancellationRequested();
        if (options.IssueCapacity is < 1 or > 65536)
            throw new ArgumentOutOfRangeException(nameof(options.IssueCapacity));
        if (options.CmykProofProfile is { } profile)
        {
            if (profile.ColorSpace != "CMYK")
                throw new ArgumentException("Expected a CMYK proof profile.", nameof(options.CmykProofProfile));
            // Validate both directions up front, before attributing any failures to the PDF.
            profile.Get("RelativeColorimetric", false, false);
            profile.Get("RelativeColorimetric", false, true);
        }
        var external = options.ExternalStreams == null ? null : ExternalInputs(options.ExternalStreams);
        return ValidateFile(checks =>
        {
            var file = ReadSource(stream, password, certificate, checks, external);
            options.Registrations?.ApplyTo(file, checks);
            return file;
        }, password, certificate, cancellationToken, true, null, options);
    }
}
