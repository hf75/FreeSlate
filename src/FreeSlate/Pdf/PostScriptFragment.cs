using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One untrusted program, decoded but never interpreted. The selected
/// stream may differ from the XObject when a Level1 alternative was supplied.</summary>
public sealed record PdfPostScriptFragment(int ObjectNumber, int ProgramObjectNumber,
    bool UsesFormSubtype, bool UsesLevel1, ReadOnlyMemory<byte> Bytes);

public sealed partial class PdfDocument
{
    /// <summary>Read a legacy PostScript XObject from the active revision.
    /// The caller identifies the target language level (1, 2 or 3). The
    /// result contains arbitrary code. Reading it does not execute it, scan
    /// it for font references or insert it into a print job. Requires copy rights.</summary>
    public PdfPostScriptFragment ReadPostScriptXObject(int objectNumber, int languageLevel,
        CancellationToken cancellationToken = default)
    {
        CheckExtraction();
        cancellationToken.ThrowIfCancellationRequested();
        if (languageLevel is < 1 or > 3) throw new ArgumentOutOfRangeException(nameof(languageLevel));
        if (Version == "2.0") throw new NotSupportedException("PDF 2.0 does not define PostScript XObjects.");
        if (file.ActiveObject(objectNumber) is not Dict { Stream: not null } source ||
            file.Resolve(source.Get("Type")) is not (null or "XObject") || !file.PostScriptObject(source))
            throw new ArgumentException("Expected a PostScript XObject stream.", nameof(objectNumber));

        // ISO 32000-1 Table 88 selects the replacement only when the target
        // is known to support Level 1 alone. Do not decode both alternatives.
        Dict program = source;
        bool alternate = false;
        if (languageLevel == 1 && file.Resolve(source.Get("Level1")) is { } level)
        {
            if (level is not Dict { Stream: not null } replacement)
                throw new InvalidDataException("Level1 requires a PostScript stream.");
            program = replacement;
            alternate = true;
        }
        // The display fallback for an unavailable external stream is empty.
        // It must never pass for a successfully extracted or checked program.
        if (!file.DataAvailable(program))
            throw new InvalidDataException("The selected PostScript program data is unavailable.");
        byte[] decoded = file.Decode(program);
        cancellationToken.ThrowIfCancellationRequested();
        return new(objectNumber, program.Number ?? throw new InvalidDataException("Missing program object identity."),
            file.Name(source.Get("Subtype")) == "Form",
            alternate, decoded.AsSpan().ToArray());
    }
}
