namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    readonly HashSet<Dict> checkedSamples = [];
    readonly Dictionary<Dict,(int Width,int Height)> payloadGrids = [];
    internal void CheckedImageSamples(Dict image) => checkedSamples.Add(image);

    // A JPEG 2000 image may supply its own colour layout. Compare colour-key
    // values with the native channel precisions before the display conversion
    // to 8 or 16 bits. The image dictionary's BPC does not govern that range.
    internal void CheckJpxSamples(Dict image,Jpx.Samples samples,int ordinary)
    {
        if (checkedSamples.Contains(image) || ordinary <= 0 || ordinary > samples.Depths.Length) return;
        var space = Resolve(image.Get("ColorSpace"));
        bool embedded = space == null && Resolve(image.Get("ImageMask")) is not true;
        if (Resolve(image.Get("Mask")) is object?[] values)
        {
            if (values.Length != 2 * ordinary)
            {
                if (embedded) Violation("8.9.6.4","image.keyCount","Expected one colour-key pair per ordinary channel.");
            }
            else
            {
                for (int c=0;c<ordinary;c++)
                {
                    if (Num(values[2*c+1]) < Math.ScaleB(1,samples.Depths[c])) continue;
                    Violation("8.9.6.4","image.keyRange","A colour key exceeds the encoded component precision.");
                    break;
                }
            }
        }
        if (!embedded || Dictionary(image.Get("SMask")) is not { Stream:not null } mask ||
            Resolve(mask.Get("Matte")) is not object?[] matte) return;
        if (matte.Length != ordinary || matte.Any(x => Resolve(x) is not double v || v is < 0 or > 1))
            Violation(Version == "2.0" ? "11.6.5.2" : "11.6.5.3","image.matte",
                "The matte must describe all ordinary parent colour channels in their component range.");
    }

    // Bytes returned by Decode may still be a compressed image. Verify the
    // terminal codec even for invisible images and pass-through JPEGs.
    void CheckImagePayload(Dict image, string codec, ref long remainingPixels)
    {
        if (codec is not ("JBIG2Decode" or "DCTDecode" or "JPXDecode")) return;
        // Use the encoded dimensions for entropy validation. A false or
        // missing image dictionary entry must neither mask damaged data nor
        // cause an untrusted, oversized allocation.
        string clause = codec switch { "JBIG2Decode" => "7.4.7", "DCTDecode" => "7.4.8", _ => "7.4.9" };
        var options = LastOptions(image);
        var encoded = DecodeImage(image);
        try
        {
            (int w,int h) = codec == "JBIG2Decode"
                ? Jbig2.FilterGrid(encoded,diagnostics!.Cancellation) : payloadGrids.GetValueOrDefault(image);
            if (w <= 0 || h <= 0)
            {
                if (codec == "JPXDecode")
                    (w,h) = Jpx.EncodedGrid(encoded,(int)Num(image.Get("Width")),(int)Num(image.Get("Height")));
                else if (codec == "DCTDecode" && Dct.Describe(encoded) is { } header)
                {
                    w = header.Width;
                    h = header.Height > 0 ? header.Height : (int)Num(image.Get("Height"));
                }
                if (w <= 0 || h <= 0) throw new InvalidDataException("Missing compressed image dimensions.");
            }
            long pixels = (long)w * h;
            if (w > 100_000 || h > 100_000 || pixels > 40_000_000 || pixels > remainingPixels)
            {
                diagnostics!.Add(clause, "ImagePayloadLimit", "Image sample validation budget exceeded.", "Limitation");
                return;
            }
            remainingPixels -= pixels;
            switch (codec)
            {
                case "JBIG2Decode":
                    var globals = Dictionary(options?.Get("JBIG2Globals"));
                    Jbig2.Decode(encoded, globals == null ? [] : Decode(globals), w, h);
                    break;
                case "DCTDecode":
                    Dct.Decode(encoded, w, h, (int)Num(options?.Get("ColorTransform"), -1), out _, out _);
                    break;
                case "JPXDecode":
                    var space = Resolve(image.Get("ColorSpace"));
                    var name = PaintFamily(space);
                    bool mask = Num(image.Get("SMaskInData")) != 0;
                    var jpx = Jpx.Decode(encoded, w, h, name == "Indexed", space == null, mask, Version == "2.0");
                    int channels = jpx.Channels;
                    int components = name switch
                    {
                        "DeviceGray" or "CalGray" or "Indexed" or "Separation" => 1,
                        "DeviceRGB" or "CalRGB" or "Lab" => 3,
                        "DeviceCMYK" => 4,
                        "DeviceN" => Array(Array(space).ElementAtOrDefault(1)).Length,
                        "ICCBased" => (int)Num(Dictionary(Array(space).ElementAtOrDefault(1))?.Get("N")),
                        _ => 0
                    };
                    bool alpha = jpx.HasOpacity(components, mask);
                    CheckJpxSamples(image,jpx,channels - (alpha ? 1 : 0));
                    if (components > 0 && channels - (alpha ? 1 : 0) != components)
                        Violation(clause, "JpxComponents", "JPEG 2000 colour channels disagree with the image colour space.");
                    if (mask && !alpha)
                        Violation(clause, "JpxOpacity", "SMaskInData requires one opacity channel covering all colour channels.");
                    break;
            }
            CheckedImageSamples(image);
        }
        catch (NotSupportedException ex)
        {
            diagnostics!.Add(clause, "ImagePayloadUnsupported", ex.Message, "Limitation");
        }
        catch (InvalidDataException ex) when (!ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase))
        {
            Violation(clause, "ImagePayload", ex.Message);
        }
    }
}
