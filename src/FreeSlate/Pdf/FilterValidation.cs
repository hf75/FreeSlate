namespace FreeSlate.Pdf;

// ZLibStream returns zero at physical EOF even if the decoder has not reached
// the zlib trailer. An extra input request at that point indicates truncation.
internal sealed class PdfCheckedZlibSource(byte[] bytes) : MemoryStream(bytes, writable: false)
{
    // Keep the last byte separate. A decoder which finishes without asking for
    // it leaves Position < Length, even when it reads ahead by a full buffer.
    int Split(int count) => Math.Min(count, (int)Math.Max(1, Length - Position - 1));
    public override int Read(byte[] buffer, int offset, int count) => Check(base.Read(buffer, offset, Split(count)), count);
    public override int Read(Span<byte> buffer) => Check(base.Read(buffer[..Split(buffer.Length)]), buffer.Length);

    static int Check(int read, int count) => read == 0 && count > 0
        ? throw new InvalidDataException("Truncated PDF zlib stream.") : read;
}

sealed partial class PdfFile
{
    readonly HashSet<Dict> checkedFilterData = [];

    InvalidDataException FilterError(string clause, string code, string message)
    {
        Violation(clause, code, message);
        return new InvalidDataException(message);
    }

    void CheckFilterEnd(string clause, string name, int at, int size, int length)
    {
        if (at < 0) Violation(clause, name + "EOD", $"Missing {name} end-of-data marker.");
        else if (at + size != length)
            Violation("7.3.8.2", "FilterTrailingData", $"Unexpected data after {name} end-of-data marker.");
    }

    void CheckPredictorParameters(string name, Dict p)
    {
        const string clause = "7.4.4.3";
        var predictor = Resolve(p.Get("Predictor")) ?? 1.0;
        if (!IntegerValue(predictor) || predictor is not (1.0 or 2.0 or 10.0 or 11.0 or 12.0 or 13.0 or 14.0 or 15.0))
            Violation(clause, "PredictorValue", "Predictor must be 1, 2 or an integer from 10 to 15.");
        if (Resolve(p.Get("EarlyChange")) is { } early &&
            (name is not ("LZWDecode" or "LZW") || !IntegerValue(early) || early is not (0.0 or 1.0)))
            Violation(clause, "EarlyChange", "EarlyChange must be 0 or 1 and applies only to LZWDecode.");
        var colors = Resolve(p.Get("Colors"));
        var columns = Resolve(p.Get("Columns"));
        var bits = Resolve(p.Get("BitsPerComponent"));
        if (predictor is 1.0 && (colors != null || columns != null || bits != null))
            Violation(clause, "PredictorParameters", "Colors, Columns and BitsPerComponent require a predictor greater than 1.");
        if (colors != null && (!IntegerValue(colors, 1) || Version is "1.0" or "1.1" or "1.2" && (double)colors > 4))
            Violation(clause, "PredictorColors", "Expected a positive integer Colors value, at most 4 before PDF 1.3.");
        if (columns != null && !IntegerValue(columns, 1))
            Violation(clause, "PredictorColumns", "Columns must be a positive integer.");
        if (bits != null && (!IntegerValue(bits) || bits is not (1.0 or 2.0 or 4.0 or 8.0 or 16.0)))
            Violation(clause, "PredictorBits", "Expected 1, 2, 4, 8 or 16 bits per component.");
        if (bits is 16.0 && Version is "1.0" or "1.1" or "1.2" or "1.3" or "1.4")
            Violation(clause, "PredictorBitsVersion", "Sixteen-bit predictors require PDF 1.5 or later.");
    }

    // Called after page interpretation. Validate hidden data through the same
    // decoder as visible streams. Do not retry failed codecs or streamed images.
    internal void CheckFilterData(CancellationToken token)
    {
        var report = diagnostics!;
        long remainingPixels = 160_000_000;
        foreach (var (id, location) in index)
        {
            token.ThrowIfCancellationRequested();
            if (DecodeBudgetExceeded) return;
            if (location.Offset < 0 || cache.GetValueOrDefault(id) is not Dict { Stream: not null } stream ||
                !stream.ContainsKey("Filter") && !stream.ContainsKey("FFilter") && !stream.ContainsKey("F")
                    && !stream.ContainsKey("Subtype")) continue;
            report.ObjectNumber = id;
            try
            {
                var filter = FilterNames(stream);
                object?[] filters = filter as object?[] ?? (filter == null ? [] : [filter]);
                if (filters.Length > 16) continue;
                if (Name(stream.Get("Subtype")) == "Image")
                {
                    InspectImageSamples(stream, Name(filters.LastOrDefault()), ref remainingPixels);
                    continue;
                }
                if (CheckedThumbnails.Contains(stream)) continue;
                if (Resolve(stream.Get("Subtype")) == null && stream.Get("Width") != null && stream.Get("Height") != null &&
                    filters.Any(x => Name(x) == "JPXDecode"))
                    Violation("7.4.9", "JpxFilterOwner", "JPXDecode requires an image XObject or a registered thumbnail.");
                if (!DataAvailable(stream) || WasStreamed(stream) || filters.Length == 0 && !ExternalData(stream)) continue;
                // Follow a decodable prefix even if a later stage is unknown.
                // For example, an invalid Flate envelope is independently
                // detectable before a vendor-specific final stage.
                if (!checkedFilterData.Contains(stream)) _ = Decode(stream);
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = null; }
        }
    }
}
