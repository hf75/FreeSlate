using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>A stored thumbnail converted to an independent PNG. Its pixels need not match current page content.</summary>
    public sealed record PdfThumbnail(int Width, int Height, byte[] Png);

    public sealed partial class PdfDocument
    {
        long remainingThumbnailPixels = 64_000_000;
        public PdfThumbnail? PageThumbnail(int number)
        {
            var page = Page(number);
            return Thumbnail(page, page.Page.Get("Thumb"), checkScale:true);
        }

        public PdfThumbnail? AttachmentThumbnail(int index)
        {
            var item = Attachments[index];
            return Thumbnail(Page(item.Page ?? 1), item.ThumbnailReference);
        }

        // 32000-1, C.2. The example in 12.3.4 uses 76 x 99 for Letter.
        // Accept rounding either way and a quarter turn. Compare with the
        // physical sheet only if a crop does not make the basis ambiguous.
        void CheckThumbnailScale(PdfPage page, Dict image)
        {
            if (file.Version == "2.0" || !page.MediaBox.SequenceEqual(page.CropBox)) return;
            double small = Math.Min(page.Width, page.Height), large = Math.Max(page.Width, page.Height);
            bool letter = Math.Abs(small - 612) <= 1 && Math.Abs(large - 792) <= 1;
            bool a4 = Math.Abs(small - 210 * 72 / 25.4) <= 1 && Math.Abs(large - 297 * 72 / 25.4) <= 1;
            if (!letter && !a4) return;
            var w = file.Resolve(image.Get("Width"));
            var h = file.Resolve(image.Get("Height"));
            if (!file.IntegerValue(w, 1) || !file.IntegerValue(h, 1)) return;
            static bool Scaled(double pixels, double points) =>
                pixels >= Math.Floor(points / 8) && pixels <= Math.Ceiling(points / 8);
            if (!Scaled(Math.Min((double)w!, (double)h!), small) || !Scaled(Math.Max((double)w!, (double)h!), large))
                file.Advise("ThumbnailScale", "A Letter or A4 page thumbnail differs from one-eighth scale.", image.Number);
        }

        PdfThumbnail? Thumbnail(PdfPage page, object? reference, bool checkScale = false)
        {
            if (reference == null) return null;
            CheckExtraction();
            try
            {
                if (file.Dictionary(reference) is not { Stream: not null } image)
                {
                    file.Violation("12.3.4", "thumbnail-stream", "Thumb must refer to an image stream.");
                    return null;
                }
                if (file.Validating)
                {
                    // A shared image may have different page owners. Its
                    // dimensions must be compared before the decode cache.
                    if (checkScale) CheckThumbnailScale(page, image);
                    if (!file.CheckedThumbnails.Add(image)) return null;
                    double pixels = file.Num(image.Get("Width")) * file.Num(image.Get("Height"));
                    if (pixels > remainingThumbnailPixels)
                        throw new NotSupportedException("Thumbnail validation limit.");
                    if (pixels > 0) remainingThumbnailPixels -= (long)pixels;
                }
                // Do not bind a stored thumbnail's colours to DefaultRGB or
                // DefaultGray from whichever page happens to own the link.
                return new Interpreter(file, fonts, hidden, page with { Resources = new() }, _ => null).Thumbnail(image);
            }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or OverflowException)
            {
                if (ex is InvalidDataException && !ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase))
                    file.ContentViolation("12.3.4", "thumbnail-data", "Invalid thumbnail image samples.",
                        reference is Reference target ? target.Id : null);
                else file.ContentViolation("12.3.4", "thumbnail-limit", "Thumbnail processing is incomplete.",
                    reference is Reference source ? source.Id : null, "Limitation");
                file.Warnings.Add("Unreadable PDF thumbnail.");
                return null;
            }
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        // ISO 32000-1, 12.3.4. Use only thumbnail and ordinary stream entries.
        // In particular, mask, stencil, interpolation and page rotation do not apply.
        internal PdfThumbnail? Thumbnail(Dict d)
        {
            void Error(string code, string message) => file.ContentViolation("12.3.4", "thumbnail-" + code, message, d.Number);
            if (!file.DataAvailable(d))
            {
                file.Warnings.Add("External thumbnail data is unavailable.");
                return null;
            }
            if (file.Resolve(d.Get("Subtype")) is not (null or "Image"))
                Error("subtype", "The thumbnail Subtype must be Image.");
            int width = (int)file.Num(d.Get("Width")), height = (int)file.Num(d.Get("Height"));
            var bits = file.Resolve(d.Get("BitsPerComponent"));
            if (!file.IntegerValue(file.Resolve(d.Get("Width")), 1) || !file.IntegerValue(file.Resolve(d.Get("Height")), 1) ||
                !(bits == null && Codec(d) == "JPXDecode") && (!file.IsInteger(bits) || bits is not (1.0 or 2.0 or 4.0 or 8.0 or 16.0)))
            {
                Error("geometry", "Thumbnail requires positive integer dimensions and a valid sample precision.");
                return null;
            }
            if (file.Version != "2.0" && (width > 106 || height > 106))
                file.Advise("ThumbnailExtent", "A thumbnail dimension exceeds 106 samples.", d.Number);
            if ((long)width * height > 4_194_304) throw new NotSupportedException("Thumbnail pixel limit.");
            Validate(width, height);
            object? cs = file.Resolve(d.Get("ColorSpace"));
            if (SpaceName(cs) is not ("DeviceGray" or "DeviceRGB") &&
                !(SpaceName(cs) == "Indexed" && SpaceName(file.Array(cs).ElementAtOrDefault(1)) is "DeviceGray" or "DeviceRGB"))
            {
                Error("color", "Thumb requires DeviceGray, DeviceRGB or an indexed space based on them.");
                return null;
            }
            if (file.Resolve(d.Get("Decode")) is { } decode &&
                (decode is not object?[] values || values.Length != (SpaceName(cs) == "DeviceRGB" ? 6 : 2) ||
                 values.Any(value => file.Resolve(value) is not double)))
                Error("decode", "Thumbnail Decode requires one numeric pair per colour component.");
            if (SpaceName(cs) == "Indexed")
            {
                var palette = file.Array(cs);
                if (palette.Length != 4 || !file.IntegerValue(file.Resolve(palette[2])) || file.Num(palette[2]) > 255 ||
                    file.Resolve(palette[3]) is not (byte[] or Dict { Stream: not null }))
                {
                    Error("palette", "Indexed thumbnail requires a high index and a lookup string or stream.");
                    return null;
                }
                int size = (1 + (int)file.Num(palette[2])) * (SpaceName(palette[1]) == "DeviceRGB" ? 3 : 1);
                var lookup = file.Resolve(palette[3]);
                if ((lookup is Dict stream ? file.Decode(stream) : (byte[])lookup!).Length < size)
                {
                    Error("palette", "Indexed thumbnail lookup data is truncated.");
                    return null;
                }
            }
            var image = d;
            if (d.Get("Mask") != null || d.Get("ImageMask") != null || d.Get("SMaskInData") != null)
            {
                image = new Dict { Number = d.Number, Stream = d.Stream, CryptProcessed = d.CryptProcessed, OpenEmbedded = d.OpenEmbedded };
                foreach (string key in new[] { "Width", "Height", "ColorSpace", "BitsPerComponent", "Decode", "Filter", "DecodeParms", "F", "FFilter", "FDecodeParms" })
                    if (d.TryGetValue(key, out var item)) image[key] = item;
            }
            if (file.Validating && file.Resolve(d.Get("Subtype")) == null)
                file.CheckThumbnailSamples(image,cs,Codec(image));
            var pixels = Raster(image, cs, width, height, 0, null, false);
            return new(width, height, Metafiles.Png.Encode(width, height, pixels));
        }
    }
}
