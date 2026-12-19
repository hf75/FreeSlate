namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Include JPEGs that use backend pass-through and XObjects not selected
    // by any page. Avoid decoding the image's sample planes a second time.
    internal void CheckDctImages(CancellationToken token)
    {
        var report = diagnostics!;
        foreach (var (id, location) in index)
        {
            token.ThrowIfCancellationRequested();
            if (location.Offset < 0 || cache.GetValueOrDefault(id) is not Dict { Stream: not null } image ||
                !image.ContainsKey("Filter") && !image.ContainsKey("FFilter")) continue;
            report.ObjectNumber = id;
            try
            {
                if (Name(image.Get("Subtype")) != "Image") continue;
                var filter = FilterNames(image);
                if (Name(filter is object?[] list ? list.LastOrDefault() : filter) is "DCTDecode" or "DCT")
                    CheckDctImage(image);
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = null; }
        }
    }

    internal void CheckDctImage(Dict image)
    {
        if (!DataAvailable(image)) return;
        if (Resolve(image.Get("BitsPerComponent")) is not 8.0)
            Violation("8.9.5", "DctSampleSize", "DCTDecode requires eight bits per component.");
        payloadGrids[image] = InspectDct(DecodeImage(image), image);
    }

    (int Width, int Height) InspectDct(byte[] bytes, Dict? image = null)
    {
        if (Dct.Describe(bytes) is not { } header)
        {
            Violation("7.4.8", "DctFrame", "Missing or malformed JPEG frame header.");
            return default;
        }
        if (header.Precision != 8)
            Violation("7.4.8", "DctPrecision", "Expected an eight-bit JPEG source.");
        if (header.Marker is 0xc2 or 0xca && Version is "1.0" or "1.1" or "1.2")
            Violation("7.4.8", "DctProgressiveVersion", "Progressive JPEG requires PDF 1.3 or later.");
        if (header.Marker is not (0xc0 or 0xc2 or 0xca))
            Violation("7.4.8", "DctProcess", "DCTDecode specifies baseline and progressive JPEG only.");
        if (header.Marker == 0xf7) return default; // JPEG-LS has a different scan syntax.
        // DNL can supply the number of lines after the first scan.
        if (!Dct.ScanMarkers(bytes, header.Height, out int height, out int end))
            Violation("7.4.8", "DctMarkers", "Incomplete JPEG scan or invalid end-of-image, conditioning, restart or line-count marker.");
        // Even a truncated or malformed scan can follow an intact frame
        // header. A height of zero remains unknown until a valid DNL.
        if (image != null && (header.Width == 0 || header.Width != Num(image.Get("Width")) ||
            height > 0 && height != Num(image.Get("Height"))))
            Violation("8.9.5", "DctDimensions", "JPEG frame dimensions disagree with the image dictionary.");
        if (end > 0 && end < bytes.Length)
            Violation("7.3.8.2", "FilterTrailingData", "Unexpected bytes following the JPEG end-of-image marker.");
        if (image == null)
        {
            if (header.Count is < 1 or > 4 || Version == "2.0" && header.Count == 2)
                Violation("7.4.8", "DctComponents", "JPEG component count is invalid.");
            return (header.Width,height);
        }
        object? space = Resolve(image.Get("ColorSpace"));
        var array = space as object?[] ?? [];
        int components = PaintFamily(space) switch
        {
            "DeviceGray" or "G" or "CalGray" or "Indexed" or "I" or "Separation" => 1,
            "DeviceRGB" or "RGB" or "CalRGB" or "Lab" => 3,
            "DeviceCMYK" or "CMYK" => 4,
            "ICCBased" when array.Length > 1 => (int)Num(Dictionary(array[1])?.Get("N")),
            "DeviceN" when array.Length > 1 => Array(array[1]).Length,
            _ => 0
        };
        if (header.Count is < 1 or > 4 || Version == "2.0" && header.Count == 2 ||
            components != 0 && components != header.Count)
            Violation("7.4.8", "DctComponents", "JPEG component count is invalid or disagrees with the colour space.");
        return (header.Width,height);
    }
}

internal sealed partial class Dct
{
    // T.81 B.2. Skip APP payloads by length, not by searching for EOI.
    // Entropy data contain byte-stuffed FF bytes and optional RST markers.
    internal static bool ScanMarkers(ReadOnlySpan<byte> data, int initialHeight, out int height, out int end)
    {
        height = initialHeight;
        end = -1;
        int pos = 2, scans = 0, restart = 0, interval = 0, frame = 0, scanStart = 0;
        var approximation = new Dictionary<byte, int[]>();
        bool entropy = false, hierarchy = false;
        int maximumLines = 0, currentLines = 0;
        while (pos < data.Length)
        {
            if (entropy)
            {
                int next = data[pos..].IndexOf((byte)0xff);
                if (next < 0) return false;
                pos += next;
            }
            int marker = pos;
            if (data[pos++] != 0xff) return false;
            while (pos < data.Length && data[pos] == 0xff) pos++;
            if (pos == data.Length) return false;
            int code = data[pos++];
            if (code == 0 && entropy) continue;
            if (entropy && frame is > 0 and < 0xc8 && marker == scanStart) return false;
            if (code is >= 0xd0 and <= 0xd7)
            {
                if (!entropy || interval == 0 || code != 0xd0 + (restart++ & 7)) return false;
                continue;
            }
            if (code == 0xd9)
            {
                end = pos;
                if (hierarchy && initialHeight == 0) height = Math.Max(maximumLines, currentLines);
                return scans > 0 && frame != 0 && height > 0 && approximation.Values.All(v => v[0] >= 0);
            }
            if (code is 0 or 0xd8 || pos + 2 > data.Length) return false;
            int length = Word(data, pos);
            if (length < 2 || length > data.Length - pos) return false;
            if (code == 0xde)
            {
                if (hierarchy || frame != 0) return false;
                hierarchy = true;
            }
            if (code is >= 0xc0 and <= 0xcf and not (0xc4 or 0xc8 or 0xcc))
            {
                if (length < 11 || length != 8 + 3 * data[pos+7] || data[pos+7] > 4 ||
                    !hierarchy && (frame != 0 || (code & 4) != 0)) return false;
                if (frame != 0 && (scans == 0 || !approximation.Values.All(v => v[0] >= 0))) return false;
                maximumLines = Math.Max(maximumLines, currentLines);
                currentLines = Word(data, pos+3);
                approximation.Clear();
                scans = 0;
                frame = code;
                for (int c = pos + 8; c < pos + length; c += 3)
                    if (!approximation.TryAdd(data[c], Enumerable.Repeat(-1, 64).ToArray())) return false;
            }
            if (code == 0xcc && !ReadConditioning(data.Slice(pos+2, length-2), Span<byte>.Empty)) return false;
            if (code == 0xdc)
            {
                if (!entropy || scans != 1 || length != 4) return false;
                currentLines = Word(data, pos+2);
                if (currentLines == 0) return false;
                if (!hierarchy) height = currentLines;
            }
            if (code == 0xdd)
            {
                if (length != 4) return false;
                interval = Word(data, pos+2);
            }
            entropy = code == 0xda;
            if (entropy)
            {
                if (frame == 0 || length < 8 || length != 6 + 2*data[pos+2]) return false;
                if (frame != 0)
                {
                    int first = data[pos+length-3], last = data[pos+length-2];
                    int high = data[pos+length-1] >> 4, low = data[pos+length-1] & 15;
                    if ((frame & 3) == 3)
                    {
                        if (((frame & 4) == 0 ? first is < 1 or > 7 : first != 0) || last != 0 || high != 0)
                            return false;
                        first = 0;
                    }
                    else if ((frame & 3) != 2)
                    {
                        if (first != 0 || last != 63 || high != 0 || low != 0) return false;
                    }
                    else if (first > last || last > 63 || (first == 0 ? last != 0 : data[pos+2] != 1) ||
                             low > 13 || high != 0 && high != low + 1) return false;
                    for (int i = 0; i < data[pos+2]; i++)
                    {
                        int selector = data[pos+4+2*i];
                        // T.81 Table B.3. An unused AC selector in a DC-only
                        // progressive scan may still name a table in 0..3.
                        int maxTable = frame == 0xc0 ? 1 : 3;
                        if (!approximation.TryGetValue(data[pos+3+2*i], out var bits) || first > 0 && bits[0] < 0 ||
                            selector >> 4 > maxTable || (selector & 15) > maxTable) return false;
                        for (int k = first; k <= last; k++)
                        {
                            if (bits[k] != (high == 0 ? -1 : high)) return false;
                            bits[k] = low;
                        }
                    }
                }
                scans++;
                restart = 0;
                scanStart = pos + length;
            }
            pos += length;
        }
        return false;
    }
}
