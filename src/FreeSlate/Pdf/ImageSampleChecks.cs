namespace FreeSlate
{
    /// <summary>Inventory of indexed image XObjects. Payload counts are
    /// distinct objects, independent of how often the image is painted.
    /// Check Issues for failures, missing data and processing bounds.</summary>
    public sealed record PdfImageInspection(int Images, int Stencils, int ExplicitMasks, int ColorKeys,
        int SoftMasks, int Alternates, int InlineOccurrences, int InlineInspections,
        int Packed, int Streamed, int Jpeg, int Jpeg2000, int Jbig2, int Unverified, long PackedBytes);

    sealed class ImageStatistics
    {
        public int Images, Stencils, ExplicitMasks, ColorKeys, SoftMasks, Alternates, Inline, InlineInspections;
        public int Packed, Streamed, Jpeg, Jpeg2000, Jbig2;
        public long PackedBytes;

        public PdfImageInspection Summary() => new(Images,Stencils,ExplicitMasks,ColorKeys,SoftMasks,Alternates,
            Inline,InlineInspections,Packed,Streamed,Jpeg,Jpeg2000,Jbig2,
            Math.Max(0,Images-Packed-Streamed-Jpeg-Jpeg2000-Jbig2),PackedBytes);
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // 12.3.4 allows the thumbnail to omit Subtype. Registration by an
        // actual owner, not the mere presence of Width and Height, determines
        // when this exception applies.
        internal HashSet<Dict> CheckedThumbnails { get; } = [];

        internal void CheckThumbnailSamples(Dict image,object? space,string codec)
        {
            int? previous=diagnostics!.ObjectNumber;
            try
            {
                diagnostics.ObjectNumber=image.Number;
                CheckImageDepth(image,codec,Resolve(image.Get("BitsPerComponent")),false);
                switch (codec)
                {
                    case "DCTDecode" or "DCT":
                        CheckDctImage(image);
                        break;
                    case "JPXDecode":
                        Jpx.Inspect(DecodeImage(image),(int)Num(image.Get("Width")),(int)Num(image.Get("Height")),
                            false,false,diagnostics);
                        break;
                    case "JBIG2Decode":
                        CheckJbigImage(image,ref thumbnailJbigBudget);
                        break;
                    default:
                        CheckGrid(image,space,false,thumbnail:true);
                        break;
                }
            }
            finally { diagnostics.ObjectNumber=previous; }
        }

        long thumbnailJbigBudget = 128L << 20;

        // Compute the padded byte size from the source grid alone. A partial
        // final byte belongs to its own row, with the unused bits ignored.
        bool CheckGrid(Dict image, object? space, bool inline, bool thumbnail = false)
        {
            bool stencil = Resolve(image.Get("ImageMask")) is true;
            object? width = Resolve(image.Get("Width")), height = Resolve(image.Get("Height"));
            object? depth = Resolve(image.Get("BitsPerComponent")) ?? (stencil ? 1.0 : null);
            if (IntegerValue(width,1) && IntegerValue(height,1) &&
                ((double)width! > 100_000 || (double)height! > 100_000 ||
                 (double)width! * (double)height! > 40_000_000))
            {
                diagnostics!.Add(inline ? "8.9.7" : "8.9.3", "ImagePayloadLimit",
                    "Image dimensions exceed the single image size limit.", "Limitation");
                return false;
            }
            var bytes = Decode(image);
            if (!IntegerValue(width,1) || !IntegerValue(height,1) ||
                depth is not (1.0 or 2.0 or 4.0 or 8.0 or 16.0)) return false;
            int w = (int)(double)width!, h = (int)(double)height!, bits = (int)(double)depth;
            int channels = stencil ? 1 : DeclaredChannels(space);
            if (inline && channels == 0) channels = Name(space is object?[] a ? a.FirstOrDefault() : space) switch
            {
                "RGB" => 3, "CMYK" => 4, "G" or "I" => 1, _ => 0
            };
            if (channels <= 0) return false;
            if (channels > MaxColorComponents) throw new NotSupportedException("PDF image channel limit.");
            long stride = ((long)w * bits * channels + 7) / 8;
            if (stride > int.MaxValue || stride * h != bytes.LongLength)
            {
                Violation(thumbnail ? "12.3.4" : inline ? "8.9.7" : "8.9.3",
                    thumbnail ? "thumbnail-samples" : inline ? "content.inline.samples" : "ImageDataLength",
                    "The decoded byte count must match the sample grid including row padding.");
                return false;
            }
            if (!inline && !thumbnail) diagnostics!.Images.PackedBytes += bytes.LongLength;
            return true;
        }

        // Clause 8.9.5.1. Only the terminal stage determines the image sample
        // representation. Encapsulating filters need not share the final grid.
        internal void CheckImageDepth(Dict image, string codec, object? depth, bool stencil)
        {
            int bits = depth == null && stencil ? 1 : (int)Num(depth);
            if (codec is "CCITTFaxDecode" or "CCF" or "JBIG2Decode" && bits != 1)
                Violation("8.9.5", "image.bilevel", "This filter requires one bit per component.");
            if (codec is "RunLengthDecode" or "RL" && bits != 8)
                Violation("8.9.5", "image.byteDepth", "RunLengthDecode delivers eight-bit image samples.");
            // The predictor belongs to the final filter, after any ASCII
            // wrappers. Its default sample depth is 8, even for packed input.
            if (codec is "FlateDecode" or "Fl" or "LZWDecode" or "LZW" &&
                LastOptions(image) is { } options && Num(options.Get("Predictor"),1) > 1 &&
                bits > 0 && Num(options.Get("BitsPerComponent"),8) != bits)
                Violation("8.9.5.1","image.predictorDepth","The predictor sample depth must match the image sample depth.");
            if (codec is "CCITTFaxDecode" or "CCF")
            {
                var parameters = FaxParameters.Read(this, LastOptions(image) ?? new());
                if (Num(image.Get("Width")) != parameters.Columns)
                    Violation("7.4.6", "image.faxColumns", "The CCITT scan line width disagrees with the image width.");
            }
        }

        internal void InspectImageSamples(Dict image, string codec, ref long remainingPixels)
        {
            var stats = diagnostics!.Images;
            if (!DataAvailable(image)) return;
            if (WasStreamed(image))
            {
                if (completedPlanes.Contains(image)) stats.Streamed++;
                return;
            }
            if (codec is "JBIG2Decode" or "DCTDecode" or "DCT" or "JPXDecode")
            {
                if (!checkedSamples.Contains(image))
                    CheckImagePayload(image,codec == "DCT" ? "DCTDecode" : codec,ref remainingPixels);
                if (!checkedSamples.Contains(image)) return;
                switch (codec)
                {
                    case "JBIG2Decode": stats.Jbig2++; break;
                    case "JPXDecode": stats.Jpeg2000++; break;
                    default: stats.Jpeg++; break;
                }
                return;
            }
            if (checkedFilterData.Contains(image) && !decoded.ContainsKey(image)) return;
            if (CheckGrid(image, Resolve(image.Get("ColorSpace")), false)) stats.Packed++;
        }

        long inlinePixels = 160_000_000;
        internal void InspectInlineSamples(Dict image, object? space, string codec)
        {
            var stats = diagnostics!.Images;
            stats.Inline++;
            CheckImageDepth(image,codec,Resolve(image.Get("BitsPerComponent")),image.Get("ImageMask") is true);
            if (codec is "JBIG2Decode" or "JPXDecode") return;
            if (codec is "DCT" or "DCTDecode")
            {
                CheckDctImage(image);
                CheckImagePayload(image,"DCTDecode",ref inlinePixels);
                if (checkedSamples.Contains(image)) stats.InlineInspections++;
            }
            else if (CheckGrid(image,space,true)) stats.InlineInspections++;
        }
    }
}
