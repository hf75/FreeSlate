using System.Security.Cryptography;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One observed access to a font in the current PDF resource dictionary.
/// The key and BaseFont are decoded PDF names without the slash. Give a null
/// object number for a direct dictionary. Use a null lookup if no BaseFont
/// name was observed, for instance on a Type 3 font.</summary>
public sealed record PdfPostScriptFontUse(string ResourceKey, int? FontObjectNumber, string? BaseFont);

/// <summary>Out-of-band evidence from a trusted monitor of a single invocation.
/// Supply hex SHA-256 digests of the whole PDF and of the selected decoded program,
/// including external data. Complete means every use of a listed font in that
/// invocation was reported. Neither digest authenticates the monitor.</summary>
public sealed record PdfPostScriptFontLog(string DocumentSha256, string ProgramSha256,
    int Page, IReadOnlyList<string> ResourcePath, int LanguageLevel, int ProgramObjectNumber,
    bool Complete, IReadOnlyList<PdfPostScriptFontUse> Uses);

/// <summary>Counts for the reported invocation only. A complete log does not
/// attest to behaviour on different devices, paths or invocations and can
/// never authorise extraction. No font names or program bytes are returned.</summary>
public sealed record PdfPostScriptFontLogAudit(string StaticStatus, bool CompleteLog, int Eligible,
    int Prohibited, int Unresolved, bool ConflictingEvidence)
{
    public bool Completed => CompleteLog && Unresolved == 0 && !ConflictingEvidence;
    public string Outcome => Prohibited > 0 || StaticStatus == "OtherListedFont" ? "ViolationsFound" :
        Completed ? "NoProhibitedUseRecorded" : "Incomplete";
}

public sealed partial class PdfDocument
{
    /// <summary>Check an independent record of a particular print invocation
    /// against that invocation's PDF font bindings. Never reads a device or runs a
    /// fragment. The static document verdict and extraction policy are unchanged.</summary>
    public PdfPostScriptFontLogAudit AuditPostScriptFontLog(PdfPostScriptFontLog log,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        ArgumentNullException.ThrowIfNull(log);
        CheckExtraction();
        cancellationToken.ThrowIfCancellationRequested();
        static bool Matches(ReadOnlySpan<byte> data, string digest) =>
            digest is { Length: 64 } && Convert.ToHexString(SHA256.HashData(data)).Equals(digest, StringComparison.OrdinalIgnoreCase);
        int count = log.Uses?.Count ?? -1;
        if (log.Uses == null || count is < 0 or > 65536 || !Matches(file.Original.Span, log.DocumentSha256))
            throw new ArgumentException("Invalid font log or mismatched document.", nameof(log));

        var (report, fragment, scan) = ScanPostScript(log.Page, log.ResourcePath, log.LanguageLevel, cancellationToken);
        if (fragment.ProgramObjectNumber != log.ProgramObjectNumber || !Matches(fragment.Bytes.Span, log.ProgramSha256))
            throw new ArgumentException("The font log identifies a different program.", nameof(log));

        int eligible = 0, prohibited = 0, unresolved = 0, remaining = 4 << 20;
        bool Valid(string? name) => name is { Length: > 0 and <= 65536 } &&
            (remaining -= name.Length) >= 0 && name.AsSpan().IndexOfAnyExceptInRange((char)1, (char)255) < 0;
        for (int i = 0; i < count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var use = log.Uses[i];
            if (use == null || !Valid(use.ResourceKey) || use.FontObjectNumber is < 1 ||
                use.BaseFont != null && !Valid(use.BaseFont))
                throw new ArgumentException("Invalid recorded font binding.", nameof(log));
            switch (scan.ObservedFont(use))
            {
                case "AllowedBaseFont": eligible++; break;
                case "OtherListedFont": prohibited++; break;
                default: unresolved++; break;
            }
        }
        // A contradictory caller log cannot clear a statically established
        // access. Retain any positive observation even if the log is partial.
        string status = report.FontAssessment.Status;
        bool conflict = status == "OtherListedFont" && log.Complete && prohibited == 0 ||
            status is "Checked" or "NoOtherFontKinds" && prohibited != 0;
        return new(status, log.Complete, eligible, prohibited, unresolved, conflict);
    }
}
