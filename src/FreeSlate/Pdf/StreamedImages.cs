using System.IO.Compression;

namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    long streamedPixels;

    // Avoid materialising multiple full-resolution sample planes for an image
    // whose decoded pixels are already in the output colour space. The regular
    // path still handles all transfer functions, mattes and independent grids.
    byte[]? TryStreamImage(Dict image, object? space, Dict? mask, int width, int height, bool interpolate)
    {
        long area = (long)width * height;
        if (area < 262144 || space is not ("DeviceRGB" or "DeviceGray") ||
            !PlainPlane(image) || image.ContainsKey("SMask") && mask == null) return null;
        int channels = space is "DeviceRGB" ? 3 : 1;
        if (mask != null && (!PlainPlane(mask) || mask.ContainsKey("SMask") ||
            file.Name(mask.Get("ColorSpace")) != "DeviceGray" ||
            (file.Resolve(mask.Get("Interpolate")) is true) != interpolate)) return null;
        if (PaintSpace(channels) != null || OutputProfile(channels) != null) return null;
        // Bound total work separately from the retained image data. A mask is
        // read in lockstep as a channel and never creates an additional raster.
        if ((streamedPixels += area) > 160_000_000)
            throw new InvalidDataException("Streamed PDF page pixel budget exceeded.");
        return file.StreamRows(image, mask, width, height, channels);

        bool PlainPlane(Dict d)
        {
            if (d.Number is not > 0 || d.Stream == null || d.ContainsKey("F") ||
                d.ContainsKey("Mask") || d.ContainsKey("Matte") || d.ContainsKey("Decode") ||
                d.ContainsKey("SMaskInData") || file.Resolve(d.Get("ImageMask")) is true ||
                file.Num(d.Get("Width")) != width || file.Num(d.Get("Height")) != height ||
                file.Num(d.Get("BitsPerComponent")) != 8) return false;
            var filter = file.Resolve(d.Get("Filter"));
            if (filter is object?[] list)
            {
                if (list.Length != 1) return false;
                filter = file.Resolve(list[0]);
            }
            var parameters = file.Resolve(d.Get("DecodeParms"));
            return filter is "FlateDecode" && (parameters == null || parameters is object?[] items && items is [null]);
        }
    }
}

sealed partial class PdfFile
{
    // This cache holds only compressed scene images. As with other decoded
    // objects the retained bytes count against the document's 512 MiB limit.
    readonly Dictionary<(Dict, Dict?, int), byte[]> streamedImages = [];
    readonly HashSet<Dict> streamedPlanes = [];
    readonly HashSet<Dict> completedPlanes = [];
    long streamingWork = 4L << 30;

    internal bool WasStreamed(Dict stream) => streamedPlanes.Contains(stream);

    internal byte[] StreamRows(Dict image, Dict? mask, int width, int height, int channels)
    {
        var key = (image, mask, channels);
        if (streamedImages.TryGetValue(key, out var cached)) return cached;
        int components = channels + (mask != null ? 1 : 0);
        long area = (long)width * height;
        if (area * channels > Limit || (streamingWork -= area * components) < 0)
            throw new InvalidDataException("Streamed PDF image decode budget exceeded.");

        using var source = new PdfCheckedZlibSource(image.Stream!);
        using var data = new ZLibStream(source, CompressionMode.Decompress);
        using var maskSource = mask == null ? null : new PdfCheckedZlibSource(mask.Stream!);
        using var alpha = maskSource == null ? null : new ZLibStream(maskSource, CompressionMode.Decompress);
        byte[] colors = mask == null ? [] : new byte[width * channels];
        byte[] opacity = mask == null ? [] : new byte[width];
        var token = diagnostics?.Cancellation ?? default;
        streamedPlanes.Add(image);
        if (mask != null) streamedPlanes.Add(mask);
        void Row(byte[] target)
        {
            token.ThrowIfCancellationRequested();
            if (alpha == null)
            {
                data.ReadExactly(target);
                return;
            }
            data.ReadExactly(colors);
            alpha.ReadExactly(opacity);
            if (channels == 1)
            {
                for (int i = 0; i < width; i++)
                {
                    target[i * 2] = colors[i];
                    target[i * 2 + 1] = opacity[i];
                }
                return;
            }
            for (int x = 0, c = 0, o = 0; x < width; x++)
            {
                target[o++] = colors[c++];
                target[o++] = colors[c++];
                target[o++] = colors[c++];
                target[o++] = opacity[x];
            }
        }
        try
        {
            var png = Metafiles.Png.EncodeRows(width, height, components, Row, (int)Math.Min(remaining, Limit));
            // An extra read both detects excess samples and forces zlib to
            // consume and verify the checksum even when a row filled exactly.
            if (data.ReadByte() != -1) Violation("8.9.5", "ImageDataLength", "Extra samples in the image stream.");
            if (alpha != null && alpha.ReadByte() != -1)
                Violation("11.6.5", "MaskDataLength", "Extra samples in the soft-mask stream.");
            if (source.Position < source.Length || maskSource != null && maskSource.Position < maskSource.Length)
                Violation("7.4.4", "ImageFlateTail", "Additional data after the zlib end marker in an image or its mask.");
            Charge(png.Length);
            completedPlanes.Add(image);
            if (mask != null) completedPlanes.Add(mask);
            return streamedImages[key] = png;
        }
        catch (EndOfStreamException ex)
        {
            throw new InvalidDataException("Short PDF image or mask data.", ex);
        }
    }
}
